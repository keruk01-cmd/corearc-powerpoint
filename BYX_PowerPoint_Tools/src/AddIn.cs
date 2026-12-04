using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Text;

[assembly: ComVisible(false)]
[assembly: AssemblyVersion("0.4.19.0")]
[assembly: AssemblyInformationalVersion("0.4.19")]

namespace Byx.PowerPointTools
{
    [ComVisible(true)]
    public enum ConnectMode { AfterStartup, Startup, External, CommandLine, Solution, UserInterface }
    [ComVisible(true)]
    public enum DisconnectMode { HostShutdown, UserClosed, UiSetupComplete, SolutionClosed }

    [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IAddInLifecycle
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application,
            ConnectMode connectMode, [MarshalAs(UnmanagedType.IDispatch)] object instance,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(DisconnectMode mode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonProvider
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComImport, Guid("000C033D-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IPaneFactory
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.Interface)]
        object CreateCTP([MarshalAs(UnmanagedType.BStr)] string classId,
            [MarshalAs(UnmanagedType.BStr)] string title, [MarshalAs(UnmanagedType.Struct)] object window);
    }

    [ComVisible(true), Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IPaneConsumer
    {
        [DispId(1)] void CTPFactoryAvailable([MarshalAs(UnmanagedType.Interface)] IPaneFactory factory);
    }

    [ComVisible(true), Guid("5D75887C-888B-487C-A414-43802BD990DC"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonActions
    {
        [DispId(101)] void TogglePanel([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(102)] void LockObject([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(103)] void UnlockObject([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(104)] void OpenImages([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(105)] void OpenSymbols([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(106)] void AddSymbol([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(107)] void OpenTemplates([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(108)] void ReplacePicture([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(109)] void CreateBlock([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(110)] void DetachBlock([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(115)] void GroupObjects([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(111)] void OpenBlocks([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(112)] void RibbonLoaded([MarshalAs(UnmanagedType.IDispatch)] object ribbon);
        [DispId(113)] [return: MarshalAs(UnmanagedType.VariantBool)] bool LockVisible([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(114)] [return: MarshalAs(UnmanagedType.VariantBool)] bool UnlockVisible([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(116)] [return: MarshalAs(UnmanagedType.VariantBool)] bool CreateBlockVisible([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(117)] [return: MarshalAs(UnmanagedType.VariantBool)] bool DetachBlockVisible([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(118)] void CopyToSlides([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(119)] void BlockUndoAction([MarshalAs(UnmanagedType.IDispatch)] object control,[In,Out,MarshalAs(UnmanagedType.VariantBool)] ref bool cancelDefault);
        [DispId(120)] void BlockRedoAction([MarshalAs(UnmanagedType.IDispatch)] object control,[In,Out,MarshalAs(UnmanagedType.VariantBool)] ref bool cancelDefault);
    }

    [ComVisible(true), Guid("B975903E-A11B-427C-B155-0872888FC5B7"),
     ProgId("BYX.PowerPointTools"), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonActions))]
    public sealed class AddIn : IAddInLifecycle, IRibbonProvider, IPaneConsumer, IRibbonActions
    {
        private const string UiNamespace = "http://schemas.microsoft.com/office/2009/07/customui";
        private static readonly string[] Menus =
        {
            "ContextMenuPicture", "ContextMenuShape", "ContextMenuObjectsGroup", "ContextMenuTextEdit",
            "ContextMenuTable", "ContextMenuTableWhole", "ContextMenuChartArea", "ContextMenuChartPlotArea"
        };
        private readonly Dictionary<IntPtr, PaneHost> panes = new Dictionary<IntPtr, PaneHost>();
        [DispId(115)] public void GroupObjects(object control){Queue(delegate{session.GroupSelection();});}
        private object application;
        private dynamic ribbonUi;
        public void RibbonLoaded(object ribbon){ribbonUi=ribbon;}
        public bool LockVisible(object control){try{return session!=null && session.ContextCanLock();}catch{return false;}}
        public bool UnlockVisible(object control){try{return session!=null && session.ContextLockedEntries().Count>0;}catch{return false;}}
        public bool CreateBlockVisible(object control){try{return session!=null && session.CanCreateSelectedBlock();}catch{return false;}}
        public bool DetachBlockVisible(object control){try{return session!=null && session.SelectedBlockKeys().Count>0;}catch{return false;}}
        public void BlockUndoAction(object control,ref bool cancelDefault){RouteBlockUndo(false,ref cancelDefault);}
        public void BlockRedoAction(object control,ref bool cancelDefault){RouteBlockUndo(true,ref cancelDefault);}
        private void RouteBlockUndo(bool redo,ref bool cancelDefault){
            if(session!=null && session.RunningBlockUndo && !session.RunningNativeUndo){cancelDefault=true;return;}
            if(session==null || session.RunningNativeUndo || session.Busy || session.DialogOpen || !session.BlockAuto || !session.HasBlockUndo)return;
            cancelDefault=true;Queue(delegate{session.PerformBlockUndo(redo);InvalidateRibbon();});
        }
        private void InvalidateRibbon(){try{if(ribbonUi!=null)ribbonUi.Invalidate();}catch{}}
        private IPaneFactory factory;
        private PowerPointSession session;
        private Control dispatcher;
        private Timer timer;
        private KeyboardHook keyboard;
        private bool showing;
        private DateTime lastMaintenance;
        private DateTime lastBlockList;
        private DateTime lastBlockCheck;
        private int ticks;
        private bool backgroundQueued, creatingPane;
        private DateTime retryPaneAfter, lastBackgroundErrorAt;
        private string lastBackgroundError;
        private readonly Guid eventId = new Guid("914934C2-5A91-11CF-8700-00AA0060263B");
        private Action<object> selectionEvent, saveEvent, slideEvent;
        private int eventsBound;

        private sealed class PaneHost
        {
            public dynamic Pane;
            public ToolPane Control;
            public object Window;
        }

        public void OnConnection(object officeApplication, ConnectMode mode, object instance, ref Array custom)
        {
            application = officeApplication;
            if (mode != ConnectMode.Startup && mode != ConnectMode.UserInterface) Start();
        }

        public void OnStartupComplete(ref Array custom) { Start(); }
        public void OnBeginShutdown(ref Array custom) { Stop(); }
        public void OnDisconnection(DisconnectMode mode, ref Array custom) { Stop(); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void CTPFactoryAvailable(IPaneFactory value) { factory = value; }

        private void Start()
        {
            if (session != null) return;
            try
            {
                session = new PowerPointSession(application);
                dispatcher = new Control();
                var handle = dispatcher.Handle;
                keyboard = new KeyboardHook(HandleShortcut);
                // Never modify PowerPoint selection while its selection-change event is on the stack.
                selectionEvent = delegate(object value) { InvalidateRibbon();QueueBackground(); };
                slideEvent = delegate(object value) { QueueBackground(); };
                saveEvent = delegate(object value) {
                    if(session.Busy || (int)((dynamic)value).Windows.Count==0)return;
                    var owner=panes.Values.Select(x=>x.Control).FirstOrDefault(x=>!x.IsDisposed && x.Visible);
                    using(LoadingNotice.Begin(owner,"저장 이미지 연결 확인"))session.ExportSavedPictures(value);
                };
                ComEventsHelper.Combine(application, eventId, 2001, selectionEvent);
                eventsBound = 1;
                ComEventsHelper.Combine(application, eventId, 2016, slideEvent);
                eventsBound = 2;
                ComEventsHelper.Combine(application, eventId, 2005, saveEvent);
                eventsBound = 3;
                timer = new Timer { Interval = 600 };
                timer.Tick += delegate { Tick(); };
                timer.Start();
            }
            catch (Exception error) { PowerPointSession.Log(error); Stop(); }
        }

        private void Stop()
        {
            if (timer != null) timer.Stop();
            if (eventsBound >= 1) RemoveEvent(2001, selectionEvent);
            if (eventsBound >= 2) RemoveEvent(2016, slideEvent);
            if (eventsBound >= 3) RemoveEvent(2005, saveEvent);
            eventsBound = 0;
            selectionEvent = saveEvent = slideEvent = null;
            if (keyboard != null) { keyboard.Dispose(); keyboard = null; }
            if (timer != null) { timer.Dispose(); timer = null; }
            if (dispatcher != null) { dispatcher.Dispose(); dispatcher = null; }
            foreach (var host in panes.Values)
            {
                try { host.Pane.Delete(); }
                catch (Exception error) { PowerPointSession.Log(error); }
                finally { if (host.Control != null) host.Control.Dispose(); }
            }
            panes.Clear();
            if(session!=null) session.CloseThumbnailCache();
            session = null;
            factory = null;
            application = null;
            backgroundQueued = false;
        }

        private void RemoveEvent(int id, Action<object> handler)
        {
            try { ComEventsHelper.Remove(application, eventId, id, handler); }
            catch (Exception error) { PowerPointSession.Log(error); }
        }

        public string GetCustomUI(string ribbonId)
        {
            string menus = string.Concat(Menus.Select((menu, i) =>
                "<contextMenu idMso='" + menu + "'>" +
                "<button id='ByxLock" + i + "' label='개체 잠금' onAction='LockObject' getVisible='LockVisible'/>" +
                "<button id='ByxUnlock" + i + "' label='잠금 해제' onAction='UnlockObject' getVisible='UnlockVisible'/>" +
                (menu == "ContextMenuPicture" ? "<button id='CorearcReplacePicture' label='이미지 교체…' screentip='비율 유지 · 기존 프레임에 맞춰 크롭' onAction='ReplacePicture'/>" : "") +
                "<button id='AddSymbol" + i + "' label='심볼 라이브러리에 추가' onAction='AddSymbol'/>" +
                "<button id='CorearcGroup" + i + "' label='그룹 만들기' onAction='GroupObjects'/>" +
                "<button id='CorearcCreateBlock" + i + "' label='블록 만들기' onAction='CreateBlock' getVisible='CreateBlockVisible'/>" +
                "<button id='CorearcDetachBlock" + i + "' label='블록 해제' onAction='DetachBlock' getVisible='DetachBlockVisible'/>" +
                "<button id='CorearcCopySlides"+i+"' label='여러 슬라이드에 복사…' onAction='CopyToSlides'/>"+
                "</contextMenu>"));
            return "<customUI xmlns='" + UiNamespace + "' onLoad='RibbonLoaded'><commands><command idMso='Undo' onAction='BlockUndoAction'/><command idMso='Redo' onAction='BlockRedoAction'/></commands><ribbon><tabs><tab id='ByxTab' label='PPT 도구'>" +
                "<group id='ByxPanelGroup' label='COREARC PowerPoint Tools'>" +
                "<button id='ByxPanel' label='도구 패널' onAction='TogglePanel' size='large'/>" +
                "<button id='ByxImagesTab' label='이미지 관리' onAction='OpenImages'/>" +
                "<button id='ByxSymbolsTab' label='심볼 라이브러리' onAction='OpenSymbols'/>" +
                "<button id='CorearcTemplatesTab' label='PPT 양식' onAction='OpenTemplates'/>" +
                "<button id='CorearcBlocksTab' label='블록 관리' onAction='OpenBlocks'/>" +
                "</group></tab></tabs></ribbon><contextMenus>" + menus + "</contextMenus></customUI>";
        }

        private PaneHost ActivePane(bool reveal)
        {
            if (session == null || factory == null) return null;
            if (creatingPane || (!reveal && DateTime.UtcNow < retryPaneAfter)) return null;
            dynamic window = session.Window();
            if (window == null) return null;
            IntPtr id = PowerPointSession.WindowIdentity((object)window);
            string path = session.Deck((object)window);
            PaneHost host;
            if (!panes.TryGetValue(id, out host) || host.Control.IsDisposed)
            {
                if(!reveal && !showing)return null;
                PrunePanes();
                if (host != null)
                {
                    try { host.Pane.Delete(); }
                    catch (COMException) { }
                    panes.Remove(id);
                }
                dynamic pane = null;
                creatingPane = true;
                try {
                    pane = factory.CreateCTP("BYX.PowerPointPane", "COREARC PowerPoint Tools", (object)window);
                    object control = pane.ContentControl;
                    var content = control as ToolPane;
                    if (content == null) throw new InvalidOperationException("PowerPoint에서 작업창을 불러오지 못했습니다.");
                    pane.DockPosition = 2; pane.Width = 445;
                    host = new PaneHost { Pane = pane, Control = content, Window = (object)window };
                    panes[id] = host;
                    content.Bind(session, path);
                    pane.Visible = reveal || showing;
                } catch {
                    panes.Remove(id);
                    if (pane != null) { try { pane.Delete(); } catch (Exception) { } }
                    retryPaneAfter = DateTime.UtcNow.AddSeconds(5);
                    throw;
                } finally { creatingPane = false; }
            }
            else
            {
                host.Control.SetDeck(path);
                if (reveal) host.Pane.Visible = true;
            }
            return host;
        }

        private void Tick()
        {
            if (session == null || session.Busy || session.DialogOpen) return;
            try
            {
                if (++ticks % 10 == 0)
                {
                    PrunePanes();
                }
                if (session.SlideShowRunning()) return;

                session.GuardSelection();
                // Mouse movement is not an edit. Global last-input idle time
                // starved block propagation while the user kept moving the mouse.
                if(!KeyboardHook.IsEditingGesture() && (DateTime.UtcNow-lastBlockCheck).TotalSeconds>=2 && KeyboardHook.IsPowerPointForeground()) {
                    lastBlockCheck=DateTime.UtcNow;session.CheckBlocksAutomatically();
                }
                var host = ActivePane(false);
                if (host == null) return;
                if(host.Control.Visible && (DateTime.UtcNow-lastBlockList).TotalMilliseconds>=600) {
                    lastBlockList=DateTime.UtcNow;host.Control.RefreshBlocks();
                }
                if(session.ObserveSlideCount())host.Control.RefreshState(false);
                if(!host.Control.Visible && !session.Auto)return;
                if(KeyboardHook.IdleMilliseconds()<1200 || (DateTime.UtcNow-lastMaintenance).TotalSeconds<2)return;
                lastMaintenance=DateTime.UtcNow;
                  try { if(host.Control.ImagesVisible || session.Auto)session.CheckSourceChanges(host.Control.CurrentEntries);host.Control.RefreshState(false); host.Control.SyncSelection(); }
                catch (Exception error) { session.Say(error.Message); return; }
                if (session.Auto && KeyboardHook.IdleMilliseconds() >= 4000 && session.IsNormalEditing()
                    && KeyboardHook.IsPowerPointForeground())
                {
                    // Explicit automatic refresh must still discover edits when its pane is hidden.
                    var saved = session.LiveEntries(false);
                    session.CheckAutomatically(saved);
                }
            }
            catch (Exception error) { ReportBackground(error); }
        }

        private void PrunePanes()
        {
            var alive = session.OpenWindows();
            foreach (IntPtr id in panes.Keys.Where(id => !alive.Contains(id) || panes[id].Control.IsDisposed).ToArray()) {
                var host=panes[id]; panes.Remove(id);
                try { host.Pane.Delete(); } catch (COMException) { }
                finally { if(!host.Control.IsDisposed) host.Control.Dispose(); host.Window=null; }
            }
        }

        public void TogglePanel(object control)
        {
            Run(delegate
            {
                dynamic window = session.Window();
                if (window == null) return;
                PaneHost existing;
                if (!panes.TryGetValue(PowerPointSession.WindowIdentity((object)window), out existing) || existing.Control.IsDisposed) {
                    showing = true; ActivePane(true); return;
                }
                var host = ActivePane(false);
                if (host == null) return;
                showing = !(bool)host.Pane.Visible;
                host.Pane.Visible = showing;
            });
        }

        public void OpenImages(object control) { Run(delegate { ShowTab(1); }); }
        public void ReplacePicture(object control) {
            Run(delegate {
                var selected = session.SelectedPictureKeys();
                if (selected.Count != 1) throw new InvalidOperationException("교체할 그림 한 개를 선택하세요.");
                string key = selected.First();
                Queue(delegate {
                    var pane = ShowTab(1);
                    if(pane==null)throw new InvalidOperationException("이미지 작업창을 열지 못했습니다. PPT 도구에서 도구패널을 다시 열어 주세요.");
                    pane.ReplacePictureByKey(key);
                });
            });
        }
        public void AddSymbol(object control) { Queue(delegate { var pane = ShowTab(2); if (pane != null) pane.CaptureSymbol(); }); }

        public void OpenSymbols(object control) { Run(delegate { ShowTab(2); }); }
        public void OpenTemplates(object control) { Run(delegate { ShowTab(3); }); }
        public void OpenBlocks(object control) { Run(delegate {ShowTab(4);}); }
        public void CreateBlock(object control) { Queue(delegate {session.CreateBlock(null);var pane=ShowTab(4);if(pane!=null)pane.RefreshBlocks();}); }
        public void DetachBlock(object control) { Queue(delegate {
            session.DetachSelectedBlocks();InvalidateRibbon();var pane=ShowTab(4);if(pane!=null)pane.RefreshBlocks();
        }); }
        public void CopyToSlides(object control){Queue(delegate{var pane=ShowTab(1);if(pane!=null)pane.CopySelectionToSlides();});}
        public void LockObject(object control) { Queue(delegate { var pane = ShowTab(0); if (pane != null) pane.LockSelection(); }); }
        public void UnlockObject(object control) {
            var targets=session==null?new List<ShapeEntry>():session.ContextLockedEntries().ToList();
            Queue(delegate {if(targets.Count>0){session.Unlock(targets);InvalidateRibbon();}else {var pane=ShowTab(0);if(pane!=null)pane.UnlockSelected(true);}});
        }

        private ToolPane ShowTab(int tab)
        {
            showing = true;
            var host = ActivePane(true);
            if (host == null) return null;
            host.Control.ShowTab(tab);
            return host.Control;
        }

        private bool HandleShortcut(int key, bool shift, IntPtr target)
        {
            if(key=='Z' || key=='Y') {
                if(session!=null && session.RunningBlockUndo && session.OwnsEditingWindow(target))return true;
                if(session==null || session.Busy || session.DialogOpen || !session.BlockAuto || !session.OwnsEditingWindow(target) || Control.FromChildHandle(target) is TextBoxBase || !session.HasBlockUndo)return false;
                bool redo=key=='Y' || shift;Queue(delegate{session.PerformBlockUndo(redo);InvalidateRibbon();});return true;
            }
            if(key>='1' && key<='4') {
                if(shift || session==null || session.Busy || session.DialogOpen || !session.OwnsEditingWindow(target))return false;
                Queue(delegate{showing=true;var host=ActivePane(true);if(host!=null)host.Control.ShowTabPosition(key-'1');});
                return true;
            }
            if (session == null || session.Busy || session.DialogOpen || !session.OwnsEditingWindow(target)
                || Control.FromChildHandle(target) is TextBoxBase || (!shift && !session.HasShapeSelection())
                || (shift && session.HasTextSelection()))
                return false;
            if(key=='G') {
                if(!session.HasShapeSelection() || session.HasTextSelection())return false;
                Queue(delegate{if(shift)session.UngroupSelection();else session.GroupSelection();});
                return true;
            }
            if (shift) UnlockObject(null); else LockObject(null);
            return true;
        }

        private void Queue(Action action)
        {
            if (dispatcher != null && !dispatcher.IsDisposed)
                dispatcher.BeginInvoke((MethodInvoker)delegate { Run(action); });
        }

        private void QueueBackground()
        {
            if (backgroundQueued || dispatcher == null || dispatcher.IsDisposed || session == null || session.DialogOpen || session.Busy) return;
            backgroundQueued = true;
            dispatcher.BeginInvoke((MethodInvoker)delegate {
                backgroundQueued = false;
                if (session == null || session.DialogOpen || session.Busy) return;
                try {

                    session.GuardSelection();
                    session.ObserveBlockSelection();
                    var host = ActivePane(false);
                    if (host != null) {
                        if(session.ObserveSlideCount())host.Control.RefreshState(false);
                        host.Control.SyncSelection();
                    }
                } catch (Exception error) { ReportBackground(error); }
            });
        }

        private void ReportBackground(Exception error)
        {
            string key = error.GetType().FullName + ":" + error.Message;
            if (key != lastBackgroundError || (DateTime.UtcNow - lastBackgroundErrorAt).TotalSeconds >= 30) {
                PowerPointSession.Log(error); lastBackgroundError = key; lastBackgroundErrorAt = DateTime.UtcNow;
            }
            if (session != null) session.Say("자동 갱신을 보류했습니다. " + error.Message);
        }

        private void Run(Action action)
        {
            if (session == null || session.DialogOpen || session.Busy) return;
            try { action(); }
            catch (Exception error)
            {
                PowerPointSession.Log(error);
                session.DialogOpen = true;
                try { MessageBox.Show(error.Message, "COREARC PowerPoint Tools", MessageBoxButtons.OK, MessageBoxIcon.Information); }
                finally { if (session != null) session.DialogOpen = false; }
            }
        }
    }

    internal sealed class KeyboardHook : IDisposable
    {
        private const int GetMessageHook = 3;
        private const int KeyDown = 0x100;
        private readonly HookProc procedure;
        private readonly Func<int, bool, IntPtr, bool> callback;
        private IntPtr hook;
        private bool consumeRepeat;

        [StructLayout(LayoutKind.Sequential)]
        private struct MessageData
        {
            public IntPtr Window;
            public uint Message;
            public UIntPtr WParam;
            public IntPtr LParam;
            public uint Time;
            public int X, Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct LastInput { public uint Size, Tick; }

        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int type, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr value);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr value, int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern short GetKeyState(int key);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")] private static extern bool GetLastInputInfo(ref LastInput input);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr window, uint flag);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder text, int capacity);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();

        public KeyboardHook(Func<int, bool, IntPtr, bool> action)
        {
            callback = action;
            procedure = Filter;
            hook = SetWindowsHookEx(GetMessageHook, procedure, IntPtr.Zero, GetCurrentThreadId());
            if (hook == IntPtr.Zero) PowerPointSession.Log(new InvalidOperationException(
                "단축키를 등록할 수 없습니다. Windows 오류 " + Marshal.GetLastWin32Error()));
        }

        public static bool IsPowerPointForeground() { return IsEditorWindow(GetForegroundWindow()); }

        public static bool IsEditingGesture() {
            // Do not replace siblings during a drag, resize, or held keyboard
            // gesture. Text editing is deferred by the session until it ends.
            foreach(int key in new[]{1,2,4,16,17,18,37,38,39,40})if(GetAsyncKeyState(key)<0)return true;
            return false;
        }

        public static bool IsEditorWindow(IntPtr target)
        {
            var text = new StringBuilder(64);
            GetClassName(GetAncestor(target, 2), text, text.Capacity);
            return text.ToString() == "PPTFrameClass";
        }

        public static uint IdleMilliseconds()
        {
            var information = new LastInput { Size = (uint)Marshal.SizeOf(typeof(LastInput)) };
            return GetLastInputInfo(ref information) ? unchecked((uint)Environment.TickCount - information.Tick) : 0;
        }

        private IntPtr Filter(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                // PM_REMOVE is required. Peeking at the queue must not run the command twice.
                if (code >= 0 && wParam.ToInt64() == 1)
                {
                    var message = (MessageData)Marshal.PtrToStructure(lParam, typeof(MessageData));
                    if (message.Message == KeyDown && (message.WParam.ToUInt64() == 'L' || message.WParam.ToUInt64() == 'G' || message.WParam.ToUInt64()=='Z' || message.WParam.ToUInt64()=='Y' || (message.WParam.ToUInt64()>='1' && message.WParam.ToUInt64()<='4'))
                        && GetKeyState(0x11) < 0 && GetKeyState(0x12) >= 0)
                    {
                        if ((message.LParam.ToInt64() & (1L << 30)) == 0)
                            consumeRepeat = callback((int)message.WParam.ToUInt64(),GetKeyState(0x10) < 0, message.Window);
                        if (consumeRepeat) Marshal.WriteInt32(lParam, IntPtr.Size, 0);
                    }
                }
            }
            catch (Exception error) { PowerPointSession.Log(error); }
            return CallNextHookEx(hook, code, wParam, lParam);
        }

        public void Dispose()
        {
            if (hook != IntPtr.Zero) UnhookWindowsHookEx(hook);
            hook = IntPtr.Zero;
        }
    }
}
