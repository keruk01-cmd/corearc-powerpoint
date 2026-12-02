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
            },null,350,Timeout.Infinite);
        }
        internal static IDisposable Begin(Control control,string text) {
            if(control==null || control.IsDisposed || !control.IsHandleCreated || !control.Visible)return null;
            if(active!=null && Interlocked.CompareExchange(ref active.completed,0,0)==0)return null;
            active=new LoadingNotice(control,text);return active;
        }
        public void Dispose(){Interlocked.Exchange(ref completed,1);delay.Dispose();if(object.ReferenceEquals(active,this))active=null;}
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
                for(int n=0;n<12;n++) {
                    double angle=n*Math.PI/6;int alpha=45+((n+12-phase)%12)*18;
                    using(var brush=new SolidBrush(Color.FromArgb(alpha,EditorStyle.Accent)))e.Graphics.FillEllipse(brush,25+(float)Math.Cos(angle)*11,28+(float)Math.Sin(angle)*11,4,4);
                }
                TextRenderer.DrawText(e.Graphics,caption,Font,new Rectangle(54,12,Width-64,23),EditorStyle.Ink,TextFormatFlags.EndEllipsis);
                TextRenderer.DrawText(e.Graphics,"처리 중입니다…",Font,new Rectangle(54,35,Width-64,20),EditorStyle.Muted);
            }
            protected override void Dispose(bool disposing){if(disposing)Font.Dispose();base.Dispose(disposing);}
        }
    }
}
