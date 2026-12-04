using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Byx.PowerPointTools;

[ComVisible(true),Guid("B20772C6-329C-47BE-A0DE-85D45A32B5B1"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IBlockTimerCheck {
    [DispId(1)] string Setup(string folder);
    [DispId(2)] string Edit(int scenario);
    [DispId(3)] string Verify();
    [DispId(4)] void Cleanup();
    [DispId(5)] bool IsForeground();
}
[ComVisible(true),Guid("B20772C6-329C-47BE-A0DE-85D45A32B5B2"),ProgId("COREARC.BlockTimerCheck"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IBlockTimerCheck))]
public class BlockTimerCheck : IBlockTimerCheck,IAddInLifecycle {
    private dynamic app,doc;
    private AddIn addin;
    private PowerPointSession session;
    private string source,expected,output;
    private int scenario;
    private System.Windows.Forms.Control dispatcher;
    private PowerPointSession.ClipboardSnapshot clipboard;
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr window,uint flags);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window,out uint process);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr window,System.Text.StringBuilder text,int count);
    private string Diagnostic() {
        var text=new System.Text.StringBuilder(256);GetClassName(GetForegroundWindow(),text,text.Capacity);
        var own=new System.Text.StringBuilder(256);GetClassName(GetAncestor(GetForegroundWindow(),2),own,own.Capacity);
        uint process;GetWindowThreadProcessId(GetForegroundWindow(),out process);
        return "foreground="+KeyboardHook.IsPowerPointForeground()+" class="+text+" rootClass="+own+" process="+process+" own="+System.Diagnostics.Process.GetCurrentProcess().Id+" ticks="+typeof(AddIn).GetField("ticks",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(addin);
    }
    public void OnConnection(object application,ConnectMode mode,object instance,ref Array custom){app=application;dispatcher=new System.Windows.Forms.Control();var handle=dispatcher.Handle;((dynamic)instance).Object=this;}
    public void OnDisconnection(DisconnectMode mode,ref Array custom){Cleanup();}
    public void OnStartupComplete(ref Array custom){}
    public void OnBeginShutdown(ref Array custom){Cleanup();}
    public void OnAddInsUpdate(ref Array custom){}
    public bool IsForeground(){return KeyboardHook.IsPowerPointForeground();}
    public string Setup(string folder) {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<string,string>(Setup),folder);
        try {
            output=folder;Directory.CreateDirectory(folder);
            clipboard=new PowerPointSession.ClipboardSnapshot();
            doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);
            doc.Windows.Item(1).Activate();doc.Windows.Item(1).ViewType=9;app.Activate();
            dynamic box=slide.Shapes.AddShape(1,60,60,160,90),label=slide.Shapes.AddTextbox(1,80,80,120,40);
            label.TextFrame.TextRange.Text="before";
            slide.Shapes.Range(new object[]{(string)box.Name,(string)label.Name}).Select(-1);
            addin=new AddIn();Array custom=new object[0];addin.OnConnection((object)app,ConnectMode.AfterStartup,null,ref custom);
            session=(PowerPointSession)typeof(AddIn).GetField("session",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(addin);
            source=session.CreateBlock("Timer block");dynamic copy=session.LiveShape(source).Duplicate().Item(1);copy.Left=360;
            // Real Office clipboard formats, not the plain-text clipboard used
            // by the older direct-method regression checks.
            session.LiveShape(source).Copy();
            return "READY "+Diagnostic();
        }catch(Exception error){return "FAIL "+error;}
    }
    public string Edit(int value) {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<int,string>(Edit),value);
        try {
            scenario=value;expected="timer edit "+value;
            dynamic sourceShape=session.LiveShape(source);
            if(value==2) {
                dynamic second=doc.Slides.Add(2,12);
                sourceShape.Copy();second.Shapes.Paste();
                doc.Windows.Item(1).View.GotoSlide(1);
            }
            if(value==0)sourceShape.GroupItems.Item(2).Select(-1);
            else {app.ActiveWindow.Selection.Unselect();session.ObserveBlockSelection();}
            sourceShape.GroupItems.Item(2).TextFrame.TextRange.Text=expected;
            return "EDITED "+Diagnostic();
        }catch(Exception error){return "FAIL "+error;}
    }
    public string Verify() {
        if(dispatcher.InvokeRequired)return (string)dispatcher.Invoke(new Func<string>(Verify));
        try {
            // Do not call CheckBlocksAutomatically or Tick here: only the real
            // WinForms timer and COM selection events can update the sibling.
            int count=0;
            for(int s=1;s<=(int)doc.Slides.Count;s++) {
            dynamic slide=doc.Slides.Item(s);
            for(int i=1;i<=(int)slide.Shapes.Count;i++) {
                dynamic shape=slide.Shapes.Item(i);
                if((int)shape.Type!=6)continue;
                if((string)shape.GroupItems.Item(2).TextFrame.TextRange.Text!=expected)
                    return "WAIT notice="+session.Notice+" "+Diagnostic();
                count++;
            }
            }
            if(count!=(scenario==2?3:2))return "FAIL missing editable linked groups";
            doc.SaveCopyAs(Path.Combine(output,"timer-"+scenario+".pptx"),24);
            return "PASS real add-in timer scenario "+scenario;
        }catch(Exception error){return "FAIL "+error;}
    }
    public void Cleanup() {
        if(dispatcher!=null && dispatcher.InvokeRequired){dispatcher.Invoke(new Action(Cleanup));return;}
        if(addin!=null){Array custom=new object[0];addin.OnDisconnection(DisconnectMode.UserClosed,ref custom);addin=null;}
        if(doc!=null){doc.Saved=-1;doc.Close();doc=null;}
        if(clipboard!=null){clipboard.Dispose();clipboard=null;}
    }
}
