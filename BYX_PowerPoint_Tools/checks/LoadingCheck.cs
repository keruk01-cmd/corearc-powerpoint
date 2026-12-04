using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using Byx.PowerPointTools;
internal static class LoadingCheck {
    static readonly BindingFlags Private=BindingFlags.NonPublic|BindingFlags.Instance;
    static void Check(bool ok,string text){if(!ok)throw new Exception(text);Console.WriteLine("PASS "+text);}
    static void WaitLibrary(ToolPane pane){var watch=Stopwatch.StartNew();while((bool)typeof(ToolPane).GetField("libraryReading",Private).GetValue(pane)){Application.DoEvents();Thread.Sleep(20);if(watch.Elapsed.TotalSeconds>60)throw new Exception("Library timeout");}Application.DoEvents();}
    [STAThread] static void Main(string[] args){
        try {
            Application.EnableVisualStyles();
            using(var form=new Form{Width=460,Height=700,ShowInTaskbar=false})
            using(var pane=new ToolPane(new SymbolLibrary(Path.Combine(args[0],"assets-v2")),new SymbolLibrary(Path.Combine(args[1],"templates")))){
                form.Controls.Add(pane);pane.Dock=DockStyle.Fill;form.Show();Application.DoEvents();
                var ensure=typeof(ToolPane).GetMethod("EnsureLibrary",Private);
                var reload=typeof(ToolPane).GetMethod("ReloadLibrary",Private);
                var watch=Stopwatch.StartNew();ensure.Invoke(pane,null);watch.Stop();
                Console.WriteLine("Catalog initial ms="+watch.ElapsedMilliseconds);
                WaitLibrary(pane);
                var before=typeof(ToolPane).GetField("libraryItems",Private).GetValue(pane);
                watch.Restart();for(int n=0;n<30;n++)ensure.Invoke(pane,null);watch.Stop();
                Console.WriteLine("Cached 30 tab entries ms="+watch.Elapsed.TotalMilliseconds.ToString("0.000"));
                Check(object.ReferenceEquals(before,typeof(ToolPane).GetField("libraryItems",Private).GetValue(pane)),"tab revisit reuses catalog instance");
                watch.Restart();reload.Invoke(pane,null);watch.Stop();Console.WriteLine("Explicit catalog reload ms="+watch.ElapsedMilliseconds);
                WaitLibrary(pane);
                Check(!object.ReferenceEquals(before,typeof(ToolPane).GetField("libraryItems",Private).GetValue(pane)),"explicit refresh rebuilds catalog");
                var filter=typeof(ToolPane).GetMethod("FilterLibrary",Private);
                watch.Restart();for(int n=0;n<30;n++)filter.Invoke(pane,null);watch.Stop();
                Console.WriteLine("Unchanged 30 filter calls ms="+watch.Elapsed.TotalMilliseconds.ToString("0.000"));
                using(var notice=(LoadingNotice)LoadingNotice.Begin(pane,"로딩 애니메이션 검사")) {
                    Thread.Sleep(1400); // Deliberately no main-thread message pump.
                    Check(notice.AnimationFrames>=3,"animation advances while the Office/UI thread is blocked");
                    Console.WriteLine("Animation frames during blocked UI="+notice.AnimationFrames);
                }
                var parent=LoadingNotice.Begin(pane,"outer");var current=LoadingNotice.Current;
                var child=LoadingNotice.Begin(pane,"inner");parent.Dispose();
                Check(!current.Completed,"nested async scope keeps spinner alive");child.Dispose();
                Check(current.Completed,"spinner ends after last scope");
                Application.DoEvents();Thread.Sleep(150);form.Close();
            }
        }catch(Exception error){Console.WriteLine(error);Environment.ExitCode=1;}
    }
}
