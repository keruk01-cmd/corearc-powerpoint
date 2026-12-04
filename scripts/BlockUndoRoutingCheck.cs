using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Runtime.InteropServices;
using Byx.PowerPointTools;

[ComVisible(true),Guid("08FF4B06-4F38-4C1D-8054-9B74E82C3981"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IInProcessCheck { [DispId(1)] string Check(string folder); [DispId(2)] string Verify(); [DispId(3)] string VerifySelection(); [DispId(4)] string VerifyGroupShortcuts(); [DispId(5)] string BlockUndo(int step); [DispId(6)] string BlockFeatures(int step); [DispId(7)] void BlockUndoAction(object control,ref bool cancelDefault); [DispId(8)] void BlockRedoAction(object control,ref bool cancelDefault); }
[ComVisible(true),Guid("08FF4B06-4F38-4C1D-8054-9B74E82C3982"),ProgId("COREARC.InProcessCheck"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IInProcessCheck))]
public class InProcessCheck : IInProcessCheck,IAddInLifecycle,IRibbonProvider {
    private dynamic app;
    private System.Windows.Forms.Control dispatcher;
    private dynamic doc;
    private PowerPointSession session;
    private string first,second,before,after,deck,output;
    private AddIn routedAddin;
    private void RouteShortcut(int key) {
        IntPtr window=System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
        bool accepted=(bool)typeof(AddIn).GetMethod("HandleShortcut",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).Invoke(routedAddin,new object[]{key,false,window});
        if(!accepted)throw new Exception("Block shortcut was not routed");
    }
    public string GetCustomUI(string id){return "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><commands><command idMso='Undo' onAction='BlockUndoAction'/><command idMso='Redo' onAction='BlockRedoAction'/></commands></customUI>";}
    public void BlockUndoAction(object control,ref bool cancelDefault){if(routedAddin!=null)routedAddin.BlockUndoAction(control,ref cancelDefault);}
    public void BlockRedoAction(object control,ref bool cancelDefault){if(routedAddin!=null)routedAddin.BlockRedoAction(control,ref cancelDefault);}
    private bool unmanaged;
    public string BlockFeatures(int step) {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<int,string>(BlockFeatures),step);
        try {
            if(step==1) {
                app.CommandBars.ExecuteMso("Undo");Pump();
                if((int)doc.Slides.Item(2).Shapes.Count!=0 || (int)doc.Slides.Item(3).Shapes.Count!=0)throw new Exception("multi-slide copies did not undo together");
                doc.Saved=-1;doc.Close();doc=null;return "PASS multi-slide copy one-step native Undo";
            }
            doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);doc.Slides.Add(2,12);doc.Slides.Add(3,12);app.ActiveWindow.View.GotoSlide(1);
            dynamic a=slide.Shapes.AddShape(1,40,50,100,80),b=slide.Shapes.AddTextbox(1,50,60,60,30);b.TextFrame.TextRange.Text="block";
            a.Select(-1);b.Select(0);session=new PowerPointSession((object)app);
            var addin=new AddIn();typeof(AddIn).GetField("session",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Instance).SetValue(addin,session);
            if(!addin.CreateBlockVisible(null) || addin.DetachBlockVisible(null))throw new Exception("ordinary multi-selection menu");
            string key=session.CreateBlock("feature block");dynamic group=session.LiveShape(key);
            if(addin.CreateBlockVisible(null) || !addin.DetachBlockVisible(null))throw new Exception("block menu");
            group.GroupItems.Item(1).Select(-1);
            bool rejected=false;try{session.CreateBlock("nested");}catch(InvalidOperationException){rejected=true;}
            if(!rejected || session.CanCreateSelectedBlock())throw new Exception("nested block accepted");
            dynamic normal=slide.Shapes.AddShape(1,350,200,90,60);group.Select(-1);normal.Select(0);
            if(addin.CreateBlockVisible(null) || !addin.DetachBlockVisible(null))throw new Exception("mixed-selection menu");
            session.DetachSelectedBlocks();
            if(session.SelectedBlockKeys().Count!=0 || !addin.CreateBlockVisible(null))throw new Exception("mixed-selection detach changed ordinary object or kept block");
            group.Select(-1);key=session.CreateBlock("copied block");normal.Select(0);
            var plan=session.PrepareSlideCopy();
            if(plan.Keys.Count!=2 || plan.Targets.Count!=2)throw new Exception("copy plan selection");
            int copies=session.CopyToSlides(plan,plan.Targets.Select(x=>x.Id));if(copies!=4)throw new Exception("copy count");
            for(int s=2;s<=3;s++) {
                dynamic target=doc.Slides.Item(s);
                if((int)target.Shapes.Count!=2 || (int)target.Shapes.Item(1).Type!=6)throw new Exception("editable group not retained");
                if(Math.Abs((double)target.Shapes.Item(2).Left-350)>.1 || Math.Abs((double)target.Shapes.Item(2).Top-200)>.1)throw new Exception("copy placement changed");
                if((string)target.Shapes.Item(1).Tags.Item(PowerPointSession.BlockIdTag)!=(string)group.Tags.Item(PowerPointSession.BlockIdTag))throw new Exception("block connection lost");
            }
            return "PASS context menus, mixed detach, nested block prevention, multi-slide editable copies and placement";
        }catch(Exception error){if(doc!=null){doc.Saved=-1;doc.Close();doc=null;}return "FAIL "+error;}
    }
    public string BlockUndo(int step) {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<int,string>(BlockUndo),step);
        try {
            if(step==0) {
                doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);
                dynamic shape=slide.Shapes.AddTextbox(1,30,40,200,50);shape.TextFrame.TextRange.Text="before";shape.Select(-1);
                routedAddin=new AddIn();Array custom=new object[0];routedAddin.OnConnection((object)app,ConnectMode.AfterStartup,null,ref custom);session=(PowerPointSession)typeof(AddIn).GetField("session",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(routedAddin);first=session.CreateBlock("Undo block");
                dynamic copy=shape.Duplicate().Item(1);copy.Left=300;
                dynamic other=doc.Slides.Add(2,12);shape.Copy();System.Threading.Thread.Sleep(150);other.Shapes.Paste();
                app.ActiveWindow.View.GotoSlide(1);session.ReadBlocks();
                return "READY";
            }
            if(step==1){session.LiveShape(first).Select(-1);app.CommandBars.ExecuteMso("Bold");return "EDITED";}
            if(step==2){session.SynchronizeBlock(first,false);var records=(System.Collections.IEnumerable)typeof(PowerPointSession).GetField("blockUndoRecords",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(session);string info="";foreach(var r in records){foreach(var f in r.GetType().GetFields(System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic)){var a=f.GetValue(r) as string[];info+=f.Name+"="+(a==null?f.GetValue(r):string.Join("/",a))+";";}}return "SYNCED "+info;}
            if(step==3)RouteShortcut((int)'Z');
            if(step==4)RouteShortcut((int)'Y');
            if(step==5)session.CheckBlocksAutomatically();
            if(step==6)app.CommandBars.ExecuteMso("Undo");
            if(step==7){session.LiveShape(first).Select(-1);app.CommandBars.ExecuteMso("Italic");return "EDITED unrelated formatting";}
            if(step==8)RouteShortcut((int)'Z');
            Pump();
            if(step==8 && ((int)session.LiveShape(first).TextFrame.TextRange.Font.Italic!=0 || (int)session.LiveShape(first).TextFrame.TextRange.Font.Bold!=-1))throw new Exception("Undo consumed unrelated block edit");
            string state="";for(int s=1;s<=(int)doc.Slides.Count;s++)for(int i=1;i<=(int)doc.Slides.Item(s).Shapes.Count;i++)state+=(string)doc.Slides.Item(s).Shapes.Item(i).TextFrame.TextRange.Text+":"+(int)doc.Slides.Item(s).Shapes.Item(i).TextFrame.TextRange.Font.Bold+",";
            if(step==9){doc.Saved=-1;doc.Close();doc=null;}
            return state+" keys="+string.Join("/",session.ReadBlocks().Select(x=>x.Key))+" hash="+(step==9?"":typeof(PowerPointSession).GetMethod("BlockHash",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).Invoke(session,new object[]{first}))+" notice="+session.Notice;
        }catch(Exception error){return "FAIL "+error;}
    }
    private static void Pump() {var clock=System.Diagnostics.Stopwatch.StartNew();while(clock.ElapsedMilliseconds<500){System.Windows.Forms.Application.DoEvents();System.Threading.Thread.Sleep(10);}}
    public void OnConnection(object application,ConnectMode mode,object instance,ref Array custom){app=application;dispatcher=new System.Windows.Forms.Control();var handle=dispatcher.Handle;((dynamic)instance).Object=this;}
    public void OnDisconnection(DisconnectMode mode,ref Array custom){if(routedAddin!=null){routedAddin.OnDisconnection(mode,ref custom);routedAddin=null;}if(doc!=null){try{doc.Saved=-1;doc.Close();}catch{}doc=null;}}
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
