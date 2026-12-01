using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Drawing;
using System.Windows.Forms;
using System.Xml.Linq;
using Byx.PowerPointTools;

internal static class LiveCheck
{
    static void Assert(bool value, string message) { if (!value) throw new Exception(message); Console.WriteLine("PASS " + message); }
    [STAThread]
    static void Main(string[] args)
    {
        string root = Path.GetFullPath(args[0]);
        string output = Path.GetFullPath(args[1]); Directory.CreateDirectory(output);
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        dynamic doc = null;
        try
        {
            doc = app.Presentations.Open(Path.Combine(root,"checks","Fixture.pptx"), 0, -1, -1);
            doc.SaveAs(Path.Combine(output,"live.pptx"),24);
            doc.Windows.Item(1).Activate();
            doc.Windows.Item(1).ViewType = 9;
            doc.Windows.Item(1).View.GotoSlide(1);
            var session = new PowerPointSession((object)app);
            var entries = session.LiveEntries(true);
            Assert(entries.Count(x => x.Picture) == 2, "only two pictures, text excluded");
            var entry = entries.First(x => x.SlideNumber == 1 && x.Picture);
            dynamic original = session.LiveShape(entry.Key);
            float left=(float)original.Left, top=(float)original.Top, w=(float)original.Width,h=(float)original.Height;
            float cropW=(float)original.PictureFormat.Crop.PictureWidth;
            float cropX=(float)original.PictureFormat.Crop.PictureOffsetX;
            int slideId=entry.SlideId;
            original.Select(-1);
            var watch=Stopwatch.StartNew(); session.LockSelection(); watch.Stop();
            Console.WriteLine("Lock ms="+watch.ElapsedMilliseconds);
            Assert(session.LiveEntries(true).Any(x=>x.Key==entry.Key && x.Locked),"fast lock tag");
            original.Select(-1); session.GuardSelection();
            Assert(!session.HasShapeSelection(), "locked selection cleared");
            watch.Restart(); session.Unlock(session.LiveEntries(true).Where(x=>x.Locked).ToList()); watch.Stop();
            Console.WriteLine("Unlock ms="+watch.ElapsedMilliseconds);
            Assert(!session.LiveEntries(true).Any(x=>x.Locked), "unlock immediate");
            watch.Restart(); session.Connect(entry.Key,Path.Combine(root,"checks","Replacement.png"),true); watch.Stop();
            Console.WriteLine("Replace ms="+watch.ElapsedMilliseconds);
            var changed=session.LiveEntries(true).First(x=>x.Picture && x.SlideNumber==1);
            dynamic picture=session.LiveShape(changed.Key);
            Assert(Math.Abs((float)picture.Left-left)<0.1 && Math.Abs((float)picture.Top-top)<0.1 &&
                Math.Abs((float)picture.Width-w)<0.1 && Math.Abs((float)picture.Height-h)<0.1,"frame preserved");
            Assert(Math.Abs((float)picture.PictureFormat.Crop.PictureWidth-cropW)<0.1 &&
                Math.Abs((float)picture.PictureFormat.Crop.PictureOffsetX-cropX)<0.1,"crop preserved");
            Assert(changed.Source!=null,"replacement source tag");
            Assert(session.SelectedPictureKeys().Contains(changed.Key),"selection identity after replacement");
            using(var thumb=session.Thumbnail(changed)) thumb.Save(Path.Combine(output,"thumbnail.png"));
            doc.Save(); session.ExportSavedPictures((object)doc);
            Assert(Directory.GetFiles(Path.Combine(output,"live_images")).Length==2,"save extracts two embedded pictures");
            var path=ImageSource.Resolve(Path.Combine(output,"live.pptx"),session.LiveEntries(true).First(x=>x.Picture).Source);
            Assert(File.Exists(path) && path.StartsWith(Path.Combine(output,"live_images")),"relative source resolves beside deck");
            using(var package=new PresentationPackage(Path.Combine(output,"live.pptx"),false))
                Assert(package.Items.Where(x=>x.Picture).All(x=>ImageSource.Decode(x.Source).StartsWith("R|")),"relative tags persisted");
            var library=new SymbolLibrary(Path.Combine(output,"library"));
            picture.Select(-1); session.CaptureToLibrary(library,"슬라이드 그림");
            Assert(File.Exists(Path.Combine(output,"library","슬라이드 그림.png")),"selected picture saved as flat PNG");
            watch.Restart(); library.Put("테스트 이미지", "symbol.png",(p,v)=>File.Copy(Path.Combine(root,"checks","Replacement.png"),p)); watch.Stop();
            Console.WriteLine("Image library add ms="+watch.ElapsedMilliseconds);
            Assert(File.Exists(Path.Combine(output,"library","테스트 이미지.png")),"flat named image");
            library.Put("테스트 이미지","symbol.png",(p,v)=>File.Copy(Path.Combine(root,"checks","Replacement.png"),p));
            Assert(library.Read().Count()==3,"duplicate name preserved");
            library.Delete(library.Read().First()); Assert(library.Read().Count()==2,"library delete");
            dynamic text=doc.Slides.Item(1).Shapes.Item(1); text.Select(-1);
            library.Put("편집 가능 텍스트", "symbol.pptx",session.CaptureSymbol);
            Assert(library.Read().Any(x=>x.Native),"editable text symbol saved");
            session.InsertSymbol(library.Read().First(x=>x.Native).File);
            Assert((int)doc.Slides.Item(1).Shapes.Count==3,"editable symbol inserted");
            dynamic slide = doc.Slides.Item(1);
            dynamic box = slide.Shapes.AddShape(1,20,400,70,40);
            dynamic label = slide.Shapes.AddTextbox(1,100,400,90,40); label.TextFrame.TextRange.Text = "그룹 테스트";
            dynamic group = slide.Shapes.Range(new object[] { (string)box.Name,(string)label.Name }).Group();
            group.Select(-1); library.Put("편집 가능 그룹","symbol.pptx",session.CaptureSymbol);
            session.InsertSymbol(library.Read().First(x=>x.Name=="편집 가능 그룹").File);
            Assert((int)doc.Windows.Item(1).Selection.ShapeRange.Item(1).Type==6,"group symbol remains editable group");
            var xml=XDocument.Parse(new AddIn().GetCustomUI(""));
            Assert(xml.Descendants().Any(x=>(string)x.Attribute("onAction")=="AddSymbol"),"context menu symbol action");
            Assert(!xml.Descendants().Attributes("label").Any(x=>x.Value.Contains("BYX")),"branding removed from UI labels");
            string legacy=Path.Combine(output,"library","old-id"); Directory.CreateDirectory(legacy);
            File.WriteAllText(Path.Combine(legacy,"name.txt"),"이전 이미지");
            File.Copy(Path.Combine(root,"checks","Replacement.png"),Path.Combine(legacy,"symbol.png"));
            Assert(library.Read().Any(x=>x.Name=="이전 이미지" && Path.GetDirectoryName(x.File)==Path.Combine(output,"library")),"legacy library flattened");
            var guid=new Guid("914934C2-5A91-11CF-8700-00AA0060263B"); int events=0;
            Action<object> onSave=delegate(object value) { events++; session.ExportSavedPictures(value); };
            ComEventsHelper.Combine((object)app,guid,2005,onSave);
            try { doc.Save(); Assert(events>0,"save event subscription"); }
            finally { ComEventsHelper.Remove((object)app,guid,2005,onSave); }
            var dispatcher = new Control(); var handle = dispatcher.Handle;
            Action<object> onSelection=delegate(object value) { dispatcher.BeginInvoke((MethodInvoker)delegate { session.GuardSelection(); }); };
            ComEventsHelper.Combine((object)app,guid,2001,onSelection);
            try
            {
                dynamic candidate=doc.Slides.Item(1).Shapes.Item(1); candidate.Select(-1); session.LockSelection();
                candidate.Select(-1);
                for (int wait = 0; wait < 20 && session.HasShapeSelection(); wait++)
                { System.Threading.Thread.Sleep(50); Application.DoEvents(); }
                Assert(!session.HasShapeSelection(),"selection event enforces lock after event dispatch");
                session.Unlock(session.LiveEntries(true).Where(x=>x.Locked).ToList());
            }
            finally { ComEventsHelper.Remove((object)app,guid,2001,onSelection); dispatcher.Dispose(); }
            using(var form=new Form { ClientSize=new Size(445,680) })
            using(var pane=new ToolPane(library) { Dock=DockStyle.Fill })
            {
                form.Controls.Add(pane); pane.Bind(session,Path.Combine(output,"live.pptx")); form.Show();
                pane.ShowTab(1); Application.DoEvents();
                for(int i=0;i<8;i++) { System.Threading.Thread.Sleep(100); Application.DoEvents(); }
                var list=(ListView)typeof(ToolPane).GetField("images",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                doc.Windows.Item(1).View.GotoSlide(2); pane.SyncSelection();
                Assert(list.Items.Cast<ListViewItem>().Where(x=>((ShapeEntry)x.Tag).SlideNumber==2).All(x=>x.BackColor!=Color.White),"current slide rows highlighted");
                var second=session.LiveEntries(true).First(x=>x.Picture && x.SlideNumber==2);
                session.LiveShape(second.Key).Select(-1); pane.SyncSelection();
                Assert(list.SelectedItems.Count==1 && ((ShapeEntry)list.SelectedItems[0].Tag).Key==second.Key,"selected picture row highlighted");
                using(var bitmap=new Bitmap(445,680)) { pane.DrawToBitmap(bitmap,new Rectangle(0,0,445,680)); bitmap.Save(Path.Combine(output,"image-pane.png")); }
                pane.ShowTab(2); Application.DoEvents();
                using(var bitmap=new Bitmap(445,680)) { pane.DrawToBitmap(bitmap,new Rectangle(0,0,445,680)); bitmap.Save(Path.Combine(output,"symbol-pane.png")); }
                form.Close();
            }
            doc.Slides.Item(1).Export(Path.Combine(output,"slide.png"),"PNG",960,540);
            Console.WriteLine("ALL LIVE CHECKS PASSED");
        }
        catch(Exception error) { Console.WriteLine("FAIL: " + error.Message); Environment.ExitCode = 1; }
        finally { if(doc!=null) { doc.Saved=-1; doc.Close(); } Marshal.ReleaseComObject(app); }
    }
}
