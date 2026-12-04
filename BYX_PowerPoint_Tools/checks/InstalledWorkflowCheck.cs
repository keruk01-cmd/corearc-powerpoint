using System;
using System.Collections;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal static class InstalledWorkflowCheck
{
    const BindingFlags Flags=BindingFlags.Instance|BindingFlags.Public|BindingFlags.NonPublic;
    static object Call(object target,string name,params object[] args){return target.GetType().GetMethod(name,Flags).Invoke(target,args);}
    static object Field(object target,string name){return target.GetType().GetField(name,Flags).GetValue(target);}
    static void Check(bool ok,string text){if(!ok)throw new Exception(text);Console.WriteLine("PASS "+text);}
    static void Pump(Func<bool> done,int milliseconds){var watch=Stopwatch.StartNew();while(!done() && watch.ElapsedMilliseconds<milliseconds){Application.DoEvents();System.Threading.Thread.Sleep(20);}Check(done(),"queued UI action completed");}
    static System.Collections.Generic.IEnumerable<Control> Children(Control parent){foreach(Control child in parent.Controls){yield return child;foreach(var nested in Children(child))yield return nested;}}
    [STAThread] static void Main(string[] args)
    {
        try {Run(args);}catch(Exception error){while(error is TargetInvocationException && error.InnerException!=null)error=error.InnerException;Console.WriteLine("FAIL "+error);Environment.ExitCode=1;}
    }
    static void Run(string[] args)
    {
        if(Process.GetProcessesByName("POWERPNT").Length!=0)throw new Exception("Close PowerPoint before installed workflow checks.");
        Application.EnableVisualStyles();
        var assembly=Assembly.LoadFrom(args[0]);Check(assembly.GetName().Version.ToString()=="0.4.19.0","installed DLL is 0.4.19");
        string output=Path.GetFullPath(args[1]);Directory.CreateDirectory(output);
        string original=Path.Combine(output,"original.png");
        var files=new[]{Path.Combine(output,"xplan_1.png"),Path.Combine(output,"xplan_2.png")};
        foreach(string file in files.Concat(new[]{original}))using(var bitmap=new Bitmap(200,100)){using(var graphics=Graphics.FromImage(bitmap))graphics.Clear(file==files[0]?Color.Red:file==files[1]?Color.Blue:Color.Gray);bitmap.Save(file);}
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        dynamic doc=null,addin=null;bool connected=false;
        try {
            addin=app.COMAddIns.Item("BYX.PowerPointTools");connected=(bool)addin.Connect;Check(connected,"installed add-in automatically loaded");addin.Connect=false;
            doc=app.Presentations.Add(-1);
            for(int i=0;i<3;i++){dynamic slide=doc.Slides.Add(i+1,12);dynamic picture=slide.Shapes.AddPicture(original,0,-1,80,60,240,120);picture.Name="original_"+i;}
            string deck=Path.Combine(output,"installed-workflow.pptx");doc.SaveAs(deck,24);
            var session=Activator.CreateInstance(assembly.GetType("Byx.PowerPointTools.PowerPointSession"),Flags,null,new object[]{(object)app},null);
            using(var pane=(Control)Activator.CreateInstance(assembly.GetType("Byx.PowerPointTools.ToolPane")))
            using(var form=new Form {Text="COREARC installed workflow QA",Width=470,Height=760}) {
                form.Controls.Add(pane);pane.Dock=DockStyle.Fill;form.Show();Call(pane,"Bind",session,deck);Application.DoEvents();
                var images=(ListView)Field(pane,"images");
                Check(images.Items.Count==3,"installed image tab lists all slides");
                images.Items[0].Selected=true;images.Items[1].Selected=true;images.Focus();
                Check(images.SelectedItems.Count==2,"two images remain selected before replace");
                bool matched=false;string dialogError=null;
                using(var timer=new Timer {Interval=100}) {
                    int ticks=0;
                    timer.Tick+=delegate {
                        var dialog=Application.OpenForms.Cast<Form>().FirstOrDefault(x=>x.GetType().Name=="BatchImageDialog");
                        if(dialog==null){if(++ticks>100){timer.Stop();dialogError="No batch dialog";}return;}
                        timer.Stop();
                        try {
                            Check(((DataGridView)Field(dialog,"grid")).Rows.Count==2,"replace button opens two-row matching dialog");
                            Call(dialog,"AddFiles",(object)files);Call(dialog,"SetFile",0,files[0]);Call(dialog,"SetFile",1,files[1]);
                            using(var bitmap=new Bitmap(dialog.Width,dialog.Height)){dialog.DrawToBitmap(bitmap,new Rectangle(Point.Empty,dialog.Size));bitmap.Save(Path.Combine(output,"installed-batch-dialog.png"));}
                            matched=true;((Button)Field(dialog,"apply")).PerformClick();
                        }catch(Exception error){dialogError=error.Message;dialog.DialogResult=DialogResult.Cancel;dialog.Close();}
                    };
                    timer.Start();
                    Children(pane).OfType<Button>().First(b=>b.Text=="이미지 교체…").PerformClick();
                    Check(matched && dialogError==null,"matching confirmation returned successfully");
                }
                Pump(()=>images.Items.Cast<ListViewItem>().Count(x=>((string)Field(x.Tag,"Name")).StartsWith("xplan_"))==2,30000);
                for(int i=0;i<2;i++) {
                    dynamic shape=doc.Slides.Item(i+1).Shapes.Item(1);
                    Check((string)shape.Name=="xplan_"+(i+1),"installed button replaced slide "+(i+1));
                    Check(Math.Abs((double)shape.Width-240)<.1 && Math.Abs((double)shape.Left-80)<.1,"replacement retains frame");
                }
                Check((string)doc.Slides.Item(3).Shapes.Item(1).Name=="original_2","unselected image unchanged");
                images.SelectedItems.Clear();images.Items[0].Selected=true;images.Items[1].Selected=true;
                app.ActiveWindow.Activate();app.ActiveWindow.Panes.Item(1).Activate();
                var toggle=(Button)Field(pane,"imageLockToggle");toggle.PerformClick();
                Check(images.Items.Cast<ListViewItem>().Count(x=>(bool)Field(x.Tag,"Locked"))==2,"image list locks multiple images");
                foreach(ListViewItem row in images.Items)row.Selected=(bool)Field(row.Tag,"Locked");
                Check(toggle.Text=="잠금 해제","single lock button switches to unlock");
                Pump(()=>{Call(pane,"LoadNextThumbnail");return images.Items.Cast<ListViewItem>().Where(x=>(bool)Field(x.Tag,"Locked")).All(x=>x.ImageKey.EndsWith("|locked"));},10000);
                Check(images.Items.Cast<ListViewItem>().Where(x=>(bool)Field(x.Tag,"Locked")).All(x=>x.ImageKey.EndsWith("|locked")),"locked thumbnails display padlock overlay");
                using(var bitmap=new Bitmap(pane.Width,pane.Height)){pane.DrawToBitmap(bitmap,new Rectangle(Point.Empty,pane.Size));bitmap.Save(Path.Combine(output,"installed-image-locks.png"));}
                toggle.PerformClick();
                Check(images.Items.Cast<ListViewItem>().All(x=>!(bool)Field(x.Tag,"Locked")),"image list unlocks multiple images");
                images.SelectedItems.Clear();images.Items[2].Selected=true;images.Items[2].Focused=true;
                typeof(ListView).GetMethod("OnItemActivate",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(images,new object[]{EventArgs.Empty});
                Check((string)app.ActiveWindow.Selection.ShapeRange.Item(1).Name=="original_2","double-click activation selects focused picture on its slide");
                app.ActiveWindow.Activate();app.ActiveWindow.Panes.Item(1).Activate();
                Call(session,"InsertManaged",files[0],true);
                dynamic inserted=app.ActiveWindow.Selection.ShapeRange.Item(1);
                Check((int)inserted.LockAspectRatio==-1,"COREARC insertion locks aspect ratio");
                double height=(double)inserted.Height;inserted.Width=(double)inserted.Width*1.5;
                Check(Math.Abs((double)inserted.Height-height*1.5)<.1,"resizing width scales height proportionally");
                Call(pane,"ShowTab",2);
                Pump(()=>!(bool)Field(pane,"libraryReading"),30000);
                var symbols=(ListView)Field(pane,"symbols");Check(symbols.Items.Count==60,"installed symbol page is bounded at 60");
                var search=(TextBox)Field(pane,"symbolSearch");Check(search.Visible && search.Width>=150,"symbol search remains visible");
                using(var bitmap=new Bitmap(pane.Width,pane.Height)){pane.DrawToBitmap(bitmap,new Rectangle(Point.Empty,pane.Size));bitmap.Save(Path.Combine(output,"installed-symbols.png"));}
                var tabs=Field(pane,"tabs");var order=(int[])tabs.GetType().GetProperty("Order",Flags).GetValue(tabs,null);
                Call(tabs,"SetOrder",(object)new[]{3,0,1,2});Call(pane,"ShowTabPosition",0);
                Check((int)tabs.GetType().GetProperty("SelectedIndex",Flags).GetValue(tabs,null)==3,"installed numeric tab routing follows reordered tabs");
                Call(tabs,"SetOrder",(object)order);form.Close();
            }
        }finally {
            if(doc!=null){doc.Saved=-1;doc.Close();Marshal.ReleaseComObject((object)doc);}
            if(addin!=null){addin.Connect=connected;Marshal.ReleaseComObject((object)addin);}
            if((int)app.Presentations.Count==0)app.Quit();Marshal.ReleaseComObject((object)app);
        }
    }
}
