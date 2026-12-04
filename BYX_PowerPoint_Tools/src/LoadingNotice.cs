using System;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    // This thread owns only its small notification window. Office and pane controls
    // are never accessed from it, and no DoEvents/reentrant editing loop is used.
    internal sealed class LoadingNotice : IDisposable
    {
        [ThreadStatic] private static LoadingNotice active;
        private int completed;
        private int frames;
        private int references=1;
        private int disposed;
        private readonly System.Threading.Timer delay;
        internal int AnimationFrames {get{return Interlocked.CompareExchange(ref frames,0,0);}}
        private readonly string caption;
        private readonly Rectangle anchor;
        private readonly IntPtr owner;
        private LoadingNotice(Control control, string text) {
            caption=text;owner=control.Handle;anchor=control.RectangleToScreen(control.ClientRectangle);
            delay=new System.Threading.Timer(delegate {
                if(Interlocked.CompareExchange(ref completed,0,0)!=0)return;
                var thread=new Thread(Display){IsBackground=true,Name="COREARC loading indicator"};
                thread.SetApartmentState(ApartmentState.STA);thread.Start();
            },null,700,Timeout.Infinite);
        }
        internal static IDisposable Begin(Control control,string text) {
            if(control==null || control.IsDisposed || !control.IsHandleCreated || !control.Visible)return null;
            if(active!=null && Interlocked.CompareExchange(ref active.completed,0,0)==0){Interlocked.Increment(ref active.references);return new SharedScope(active);}
            active=new LoadingNotice(control,text);return active;
        }
        internal static LoadingNotice Current {get{return active;}}
        internal bool Completed {get{return Interlocked.CompareExchange(ref completed,0,0)!=0;}}
        public void Dispose(){if(Interlocked.Exchange(ref disposed,1)==0)Release();}
        private void Release(){if(Interlocked.Decrement(ref references)>0)return;Interlocked.Exchange(ref completed,1);delay.Dispose();if(object.ReferenceEquals(active,this))active=null;}
        private sealed class SharedScope : IDisposable {
            private LoadingNotice owner;internal SharedScope(LoadingNotice value){owner=value;}
            public void Dispose(){var value=Interlocked.Exchange(ref owner,null);if(value!=null)value.Release();}
        }
        private void Display() {
            if(Interlocked.CompareExchange(ref completed,0,0)!=0)return;
            try {
                using(var form=new NoticeForm(caption,anchor))
                using(var timer=new System.Windows.Forms.Timer{Interval=70}) {
                    timer.Tick+=delegate {if(Interlocked.CompareExchange(ref completed,0,0)!=0)form.Close();else {form.Step();Interlocked.Increment(ref frames);}};
                    timer.Start();form.Show(new Owner(owner));Application.Run(form);
                }
            } catch(Exception error){PowerPointSession.Log(error);}
        }
        private sealed class Owner : IWin32Window {
            private readonly IntPtr handle;internal Owner(IntPtr value){handle=value;}public IntPtr Handle{get{return handle;}}
        }
        private sealed class NoticeForm : Form {
            private int phase;
            private readonly string caption;
            internal NoticeForm(string text,Rectangle anchor) {
                caption=text;DoubleBuffered=true;FormBorderStyle=FormBorderStyle.None;ShowInTaskbar=false;
                StartPosition=FormStartPosition.Manual;Size=new Size(Math.Min(300,Math.Max(220,anchor.Width-24)),64);
                var screen=Screen.FromRectangle(anchor).WorkingArea;
                Location=new Point(Math.Max(screen.Left,Math.Min(screen.Right-Width,anchor.Right-Width-12)),Math.Max(screen.Top,Math.Min(screen.Bottom-Height,anchor.Bottom-Height-12)));
                BackColor=Color.White;Font=new Font("Malgun Gothic",9);
            }
            protected override bool ShowWithoutActivation{get{return true;}}
            protected override CreateParams CreateParams{get{var p=base.CreateParams;p.ExStyle|=0x08000000;return p;}}
            internal void Step(){phase=(phase+1)%12;Invalidate();}
            protected override void OnPaint(PaintEventArgs e) {
                base.OnPaint(e);e.Graphics.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using(var pen=new Pen(EditorStyle.Line))e.Graphics.DrawRectangle(pen,0,0,Width-1,Height-1);
                using(var track=new Pen(EditorStyle.Line,3))e.Graphics.DrawEllipse(track,17,19,24,24);
                using(var arc=new Pen(EditorStyle.Accent,3)){arc.StartCap=System.Drawing.Drawing2D.LineCap.Round;arc.EndCap=System.Drawing.Drawing2D.LineCap.Round;e.Graphics.DrawArc(arc,17,19,24,24,phase*30,260);}
                TextRenderer.DrawText(e.Graphics,caption,Font,new Rectangle(54,12,Width-64,23),EditorStyle.Ink,TextFormatFlags.EndEllipsis);
                TextRenderer.DrawText(e.Graphics,"로딩 중 · 잠시만 기다려 주세요",Font,new Rectangle(54,35,Width-64,20),EditorStyle.Muted);
            }
            protected override void Dispose(bool disposing){if(disposing)Font.Dispose();base.Dispose(disposing);}
        }
    }
}
