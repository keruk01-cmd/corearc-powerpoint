using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    internal sealed class SymbolPositionDialog : Form
    {
        internal PointF Position = new PointF(.5f,.5f);
        internal static PointF Normalize(Point point, Size size) {
            return new PointF(Math.Max(0,Math.Min(1,(float)point.X/Math.Max(1,size.Width))),
                Math.Max(0,Math.Min(1,(float)point.Y/Math.Max(1,size.Height))));
        }
        internal SymbolPositionDialog(Image slide) {
            Text="심볼 삽입 위치";StartPosition=FormStartPosition.CenterParent;
            FormBorderStyle=FormBorderStyle.FixedDialog;MinimizeBox=false;MaximizeBox=false;
            Font=new Font("Malgun Gothic",9);
            int width=720,height=(int)(720f*slide.Height/slide.Width);
            if(height>480){width=(int)(480f*slide.Width/slide.Height);height=480;}
            ClientSize=new Size(Math.Max(400,width+24),height+105);
            var info=new Label{Text="슬라이드에서 심볼의 중심 위치를 클릭한 뒤 삽입하세요.",Dock=DockStyle.Top,Height=32,TextAlign=ContentAlignment.MiddleCenter};
            var canvas=new PictureBox{Image=slide,SizeMode=PictureBoxSizeMode.StretchImage,Size=new Size(width,height),Location=new Point((ClientSize.Width-width)/2,36),Cursor=Cursors.Cross};
            canvas.MouseDown+=delegate(object sender,MouseEventArgs e){if(e.Button!=MouseButtons.Left)return;Position=Normalize(e.Location,canvas.ClientSize);canvas.Invalidate();};
            canvas.Paint+=delegate(object sender,PaintEventArgs e){float x=Position.X*canvas.Width,y=Position.Y*canvas.Height;using(var pen=new Pen(Color.DodgerBlue,2)){e.Graphics.DrawEllipse(pen,x-7,y-7,14,14);e.Graphics.DrawLine(pen,x-14,y,x+14,y);e.Graphics.DrawLine(pen,x,y-14,x,y+14);}};
            var buttons=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=42,FlowDirection=FlowDirection.RightToLeft};
            var cancel=new Button{Text="취소",DialogResult=DialogResult.Cancel};var insert=new Button{Text="여기에 삽입",DialogResult=DialogResult.OK,Width=110};
            EditorStyle.Button(insert,true);EditorStyle.Button(cancel,false);
            buttons.Controls.Add(cancel);buttons.Controls.Add(insert);Controls.Add(canvas);Controls.Add(info);Controls.Add(buttons);
            AcceptButton=insert;CancelButton=cancel;
        }
    }
    internal sealed partial class PowerPointSession
    {
        internal PointF? PickSymbolPosition(IWin32Window owner) {
            string file=Path.Combine(Path.GetTempPath(),"corearc-position-"+Guid.NewGuid().ToString("N")+".png");
            try {
                using(LoadingNotice.Begin(owner as Control,"슬라이드 미리보기"))CurrentSlide().Export(file,"PNG",960);
                using(var image=Image.FromFile(file))using(var dialog=new SymbolPositionDialog(image))
                    return dialog.ShowDialog(owner)==DialogResult.OK?(PointF?)dialog.Position:null;
            } finally {TryDelete(file);}
        }
        internal void InsertLibraryItemAt(SymbolItem item,Color color,Color background,string number,PointF? position) {
            InsertLibraryItem(item,color,background,number);
            if(!position.HasValue || item.Kind=="cover")return;
            dynamic range=SelectedRange(),dimensions=Window().Presentation.PageSetup;
            float x=position.Value.X*(float)dimensions.SlideWidth-(float)range.Width/2;
            float y=position.Value.Y*(float)dimensions.SlideHeight-(float)range.Height/2;
            range.IncrementLeft(x-(float)range.Left);range.IncrementTop(y-(float)range.Top);
            InvalidateLive();
        }
    }
}
