using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Runtime.InteropServices;
using Byx.PowerPointTools;

[ComVisible(true),Guid("08FF4B06-4F38-4C1D-8054-9B74E82C3981"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IInProcessCheck { [DispId(1)] string Check(string folder); [DispId(2)] string Verify(); [DispId(3)] string VerifySelection(); [DispId(4)] string VerifyGroupShortcuts(); }
[ComVisible(true),Guid("08FF4B06-4F38-4C1D-8054-9B74E82C3982"),ProgId("COREARC.InProcessCheck"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IInProcessCheck))]
public class InProcessCheck : IInProcessCheck,IAddInLifecycle {
    private dynamic app;
    private System.Windows.Forms.Control dispatcher;
    private dynamic doc;
    private PowerPointSession session;
    private string first,second,before,after,deck,output;
    private bool unmanaged;
    private static void Pump() {var clock=System.Diagnostics.Stopwatch.StartNew();while(clock.ElapsedMilliseconds<500){System.Windows.Forms.Application.DoEvents();System.Threading.Thread.Sleep(10);}}
    public void OnConnection(object application,ConnectMode mode,object instance,ref Array custom){app=application;dispatcher=new System.Windows.Forms.Control();var handle=dispatcher.Handle;((dynamic)instance).Object=this;}
    public void OnDisconnection(DisconnectMode mode,ref Array custom){}
    public void OnStartupComplete(ref Array custom){}
    public void OnBeginShutdown(ref Array custom){}
    public void OnAddInsUpdate(ref Array custom){}
    public string Check(string folder) {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<string,string>(Check),folder);
        try {
            output=folder;Directory.CreateDirectory(folder);before=Path.Combine(folder,"before.png");after=Path.Combine(folder,"after.png");deck=Path.Combine(folder,"inprocess.pptx");
            using(var b=new Bitmap(120,60)){using(var g=Graphics.FromImage(b))g.Clear(Color.Red);b.Save(before);}
            using(var b=new Bitmap(60,120)){using(var g=Graphics.FromImage(b))g.Clear(Color.Blue);b.Save(after);}
            doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);doc.SaveAs(deck,24);
            session=new PowerPointSession((object)app);
            session.InsertManaged(before,true);first=session.SelectedPictureKeys().Single();
            session.InsertManaged(before,true);second=session.SelectedPictureKeys().Single();
            session.LiveShape(second).Left=300;
            unmanaged=folder.EndsWith("unmanaged");
            if(unmanaged) {
                foreach(string key in new[]{first,second}){dynamic shape=session.LiveShape(key);shape.Tags.Delete(ImageSource.SourceTag);shape.Tags.Delete(ImageSource.HashTag);}
                if(folder.EndsWith("saved-unmanaged"))doc.Save();
                session.InvalidateLive();
            }
            if(folder.EndsWith("group")){slide.Shapes.Range(new object[]{1,2}).Group();session.InvalidateLive();}
            var clock=System.Diagnostics.Stopwatch.StartNew();var savedBytes=File.ReadAllBytes(deck);
            session.ConnectWithRelated(first,after,true);
            File.WriteAllText(Path.Combine(folder,"replacement-timing.txt"),"Replacement milliseconds="+clock.ElapsedMilliseconds);
            if(!File.ReadAllBytes(deck).SequenceEqual(savedBytes) || (int)doc.Saved!=0)throw new Exception("replacement unexpectedly saved the original document");
            if(session.LiveEntries(true).Count(x=>ImageSource.Resolve(deck,x.Source)==after)!=2)throw new Exception("duplicate replacement failed");
            return "READY";
        }catch(Exception error){if(doc!=null){doc.Saved=-1;doc.Close();doc=null;}return "FAIL "+error;}
    }
    public string Verify() {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<string>(Verify));
        try {
            app.CommandBars.ExecuteMso("Undo");Pump();session.InvalidateLive();
            var entries=session.LiveEntries(true);
            if(entries.Count(x=>unmanaged?string.IsNullOrEmpty(x.Source):ImageSource.Resolve(deck,x.Source)==before)!=2)throw new Exception("Undo refs (original "+first+","+second+"): "+string.Join(";",entries.Select(x=>x.Key+":"+ImageSource.Display(x.Source))));
            doc.SaveCopyAs(Path.Combine(output,"undone.pptx"),24);
            using(var package=new PresentationPackage(Path.Combine(output,"undone.pptx"),false))
                foreach(string key in new[]{first,second}){string extension;if(!package.ImageBytes(key,out extension).SequenceEqual(File.ReadAllBytes(before)))throw new Exception("single Undo did not restore bytes");}
            return "PASS in-process duplicate replacement and one-step Undo";
        }catch(Exception error){return "FAIL "+error;}
        finally{if(doc!=null){doc.Saved=-1;doc.Close();}}
    }
    public string VerifySelection() {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<string>(VerifySelection));
        try {
            var entries=session.LiveEntries(true);string oldHash=ImageAsset.Read(after).Hash;
            using(var bitmap=new Bitmap(70,80)){using(var g=Graphics.FromImage(bitmap))g.Clear(Color.Green);bitmap.Save(after);}
            session.RefreshImages(new[]{entries.First()},false);
            entries=session.LiveEntries(true);
            if(entries.Count(x=>x.Hash==oldHash)!=1 || entries.Count(x=>x.Hash==ImageAsset.Read(after).Hash)!=1)throw new Exception("selected refresh expanded to unselected duplicate");
            session.LiveShape(entries.First().Key).Select(-1);
            var addin=new AddIn();typeof(AddIn).GetField("session",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Instance).SetValue(addin,session);
            if(!addin.LockVisible(null) || addin.UnlockVisible(null))throw new Exception("unlocked menu visibility incorrect");
            session.LockSelection();session.LiveShape(entries.First().Key).Select(-1);
            if(addin.LockVisible(null) || !addin.UnlockVisible(null))throw new Exception("locked menu visibility incorrect");
            return "PASS selected refresh excludes identical unselected picture; lock menu is state-dependent";
        }catch(Exception error){return "FAIL "+error;}
        finally{if(doc!=null){doc.Saved=-1;doc.Close();doc=null;}}
    }
    public string VerifyGroupShortcuts() {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<string>(VerifyGroupShortcuts));
        try {
            doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);
            dynamic table=slide.Shapes.AddTable(2,2,30,30,200,100),caption=slide.Shapes.AddTextbox(1,30,150,200,30);
            table.Table.Cell(1,1).Shape.TextFrame.TextRange.Text="editable";
            table.Select(-1);caption.Select(0);session=new PowerPointSession((object)app);
            var addin=new AddIn();var flags=System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Instance;
            typeof(AddIn).GetField("session",flags).SetValue(addin,session);typeof(AddIn).GetField("dispatcher",flags).SetValue(addin,dispatcher);
            var handler=typeof(AddIn).GetMethod("HandleShortcut",flags);
            IntPtr window=System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
            if(!(bool)handler.Invoke(addin,new object[]{(int)'G',false,window}))throw new Exception("Ctrl+G routing rejected");
            System.Windows.Forms.Application.DoEvents();
            if((int)slide.Shapes.Count!=1 || (int)slide.Shapes.Item(1).Type!=6)throw new Exception("Ctrl+G did not group table");
            if(!(bool)handler.Invoke(addin,new object[]{(int)'G',true,window}))throw new Exception("Ctrl+Shift+G routing rejected");
            System.Windows.Forms.Application.DoEvents();
            if((int)slide.Shapes.Count!=2 || (int)app.ActiveWindow.Selection.ShapeRange.Count!=2)throw new Exception("Ctrl+Shift+G did not ungroup");
            if(!string.IsNullOrEmpty((string)doc.Path))throw new Exception("unsaved presentation was saved");
            return "PASS group shortcut dispatch and editable table ungroup in unsaved presentation";
        }catch(Exception error){return "FAIL "+error;}
        finally{if(doc!=null){doc.Saved=-1;doc.Close();doc=null;}}
    }
}
