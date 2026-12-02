using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    internal sealed class RgbColorPicker : UserControl
    {
        private readonly NumericUpDown red = Channel("R"), green = Channel("G"), blue = Channel("B");
        private readonly TextBox hex = new TextBox { Width = 73, MaxLength = 7, AccessibleName = "HEX 색상" };
        private readonly Panel chip = new Panel { Width = 25, Height = 23, BorderStyle = BorderStyle.FixedSingle };
        private bool changing;
        private static event EventHandler SwatchesChanged;
        private readonly Button[] swatchButtons=new Button[8];
        internal static Color[] DefaultSwatches() { return new[] {Color.FromArgb(32,32,32),Color.Gray,Color.White,Color.FromArgb(35,85,210),Color.FromArgb(19,140,110),Color.FromArgb(222,70,62),Color.FromArgb(232,172,38),Color.FromArgb(133,80,192)}; }
        internal static Color[] ReadSwatches(string file) {
            try {var lines=File.ReadAllLines(file);if(lines.Length==8)return lines.Select(ColorTranslator.FromHtml).ToArray();}
            catch(Exception error){if(!(error is FileNotFoundException) && !(error is DirectoryNotFoundException))PowerPointSession.Log(error);}
            return DefaultSwatches();
        }
        internal static void WriteSwatches(string file,Color[] colors) {
            if(colors.Length!=8)throw new ArgumentException("팔레트는 8색입니다.");
            Directory.CreateDirectory(Path.GetDirectoryName(file));
            File.WriteAllLines(file,colors.Select(c=>"#"+c.R.ToString("X2")+c.G.ToString("X2")+c.B.ToString("X2")).ToArray());
        }
        private static string SwatchFile {get{return Path.Combine(PowerPointSession.Home,"swatches.txt");}}
        private void ReloadSwatches(object sender,EventArgs e) {
            var colors=ReadSwatches(SwatchFile);
            for(int i=0;i<8;i++){swatchButtons[i].BackColor=colors[i];swatchButtons[i].AccessibleName="팔레트 "+(i+1)+": "+ColorTranslator.ToHtml(colors[i]);}
        }
        private void EditSwatches() {
            using(var form=new Form{Text="팔레트 구성",ClientSize=new Size(370,165),StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,MinimizeBox=false,MaximizeBox=false,Font=Font}) {
                var colors=ReadSwatches(SwatchFile);
                var label=new Label{Text="색상칸을 눌러 변경한 뒤 저장하세요.",Dock=DockStyle.Top,Height=36};
                var grid=new FlowLayoutPanel{Dock=DockStyle.Top,Height=65,Padding=new Padding(10)};
                var buttons=new Button[8];
                for(int i=0;i<8;i++){int index=i;var button=new Button{Width=38,Height=35,BackColor=colors[i],FlatStyle=FlatStyle.Flat,AccessibleName="색상 "+(i+1)};buttons[i]=button;
                    button.Click+=delegate{using(var picker=new ColorDialog{Color=colors[index],FullOpen=true})if(picker.ShowDialog(form)==DialogResult.OK){colors[index]=picker.Color;button.BackColor=picker.Color;}};grid.Controls.Add(button);}
                var actions=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=42,FlowDirection=FlowDirection.RightToLeft};
                var cancel=new Button{Text="취소",DialogResult=DialogResult.Cancel};var save=new Button{Text="저장"};var reset=new Button{Text="기본값"};
                save.Click+=delegate{try{WriteSwatches(SwatchFile,colors);if(SwatchesChanged!=null)SwatchesChanged(this,EventArgs.Empty);form.DialogResult=DialogResult.OK;}catch(Exception error){MessageBox.Show(form,"팔레트를 저장하지 못했습니다. "+error.Message);}};
                reset.Click+=delegate{colors=DefaultSwatches();for(int i=0;i<8;i++)buttons[i].BackColor=colors[i];};
                actions.Controls.Add(cancel);actions.Controls.Add(save);actions.Controls.Add(reset);form.Controls.Add(grid);form.Controls.Add(label);form.Controls.Add(actions);form.CancelButton=cancel;form.ShowDialog(this);
            }
        }
        internal event EventHandler ColorChanged;
        internal Color Value {
            get { return Color.FromArgb((int)red.Value,(int)green.Value,(int)blue.Value); }
            set { Set(value); }
        }
        private static NumericUpDown Channel(string name) { return new NumericUpDown { Minimum=0, Maximum=255, Width=48, AccessibleName=name }; }
        internal RgbColorPicker()
        {
            Width=320; Height=64; Margin=new Padding(0); ForeColor=EditorStyle.Ink;
            foreach(var field in new[]{red,green,blue}) {field.Width=43;field.Margin=new Padding(2,0,4,0);}
            hex.Width=66;hex.Margin=new Padding(2,0,4,0);hex.BorderStyle=BorderStyle.FixedSingle;
            var fields=new FlowLayoutPanel { Dock=DockStyle.Top, Height=29, WrapContents=false, Margin=new Padding(0) };
            foreach(var pair in new[] { Tuple.Create("R",red),Tuple.Create("G",green),Tuple.Create("B",blue) }) {
                fields.Controls.Add(new Label { Text=pair.Item1,AutoSize=true,Padding=new Padding(0,4,0,0),Margin=new Padding(0) }); fields.Controls.Add(pair.Item2);
                pair.Item2.ValueChanged+=delegate { if(!changing) Set(Value); };
            }
            fields.Controls.Add(hex); fields.Controls.Add(chip);
            hex.TextChanged+=delegate {
                int rgb;
                if(!changing && hex.Text.TrimStart('#').Length==6 && int.TryParse(hex.Text.TrimStart('#'),NumberStyles.HexNumber,CultureInfo.InvariantCulture,out rgb)) Set(Color.FromArgb((rgb>>16)&255,(rgb>>8)&255,rgb&255));
            };
            var swatches=new FlowLayoutPanel { Dock=DockStyle.Bottom,Height=29,WrapContents=false,Margin=new Padding(0) };
            int swatchIndex=0;
            foreach(var color in DefaultSwatches()) {
                var button=new Button { BackColor=color,Width=26,Height=22,FlatStyle=FlatStyle.Flat,Margin=new Padding(0,0,4,0),AccessibleName="#"+color.R.ToString("X2")+color.G.ToString("X2")+color.B.ToString("X2") };
                button.Click+=delegate { Set(button.BackColor); };swatchButtons[swatchIndex++]=button; swatches.Controls.Add(button);
            }
            var more=new Button { Text="팔레트",Width=63,Height=24,Margin=new Padding(0) };
            EditorStyle.Button(more,false);
            var menu=new ContextMenuStrip();
            menu.Items.Add("색상 선택…",null,delegate { using(var picker=new ColorDialog { Color=Value,FullOpen=true,AnyColor=true }) if(picker.ShowDialog(this)==DialogResult.OK) Set(picker.Color); });
            menu.Items.Add("팔레트 구성…",null,delegate {EditSwatches();});
            more.Click+=delegate {menu.Show(more,new Point(0,more.Height));};
            SwatchesChanged+=ReloadSwatches;ReloadSwatches(this,EventArgs.Empty);
            Disposed+=delegate {SwatchesChanged-=ReloadSwatches;menu.Dispose();};
            swatches.Controls.Add(more); Controls.Add(fields); Controls.Add(swatches); Set(Color.FromArgb(32,32,32));
        }
        private void Set(Color color)
        {
            changing=true;
            red.Value=color.R; green.Value=color.G; blue.Value=color.B;
            hex.Text="#"+color.R.ToString("X2")+color.G.ToString("X2")+color.B.ToString("X2"); chip.BackColor=color;
            changing=false;
            if(ColorChanged!=null) ColorChanged(this,EventArgs.Empty);
        }
    }

    internal static class ArtworkColor
    {
        internal static Bitmap RefreshBadge(Image source) {
            var result=new Bitmap(source);
            using(var g=Graphics.FromImage(result)) {
                g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                float x=result.Width-25,y=result.Height-25;
                using(var background=new SolidBrush(EditorStyle.Accent))g.FillEllipse(background,x,y,23,23);
                using(var pen=new Pen(Color.White,1.8f)) {
                    g.DrawArc(pen,x+5,y+5,13,13,40,280);
                    g.DrawLines(pen,new[]{new PointF(x+13,y+4),new PointF(x+18,y+6),new PointF(x+17,y+11)});
                }
            }
            return result;
        }
        internal static int Office(Color value) { return value.R | (value.G<<8) | (value.B<<16); }
        internal static void Checker(Graphics g,int width,int height)
        {
            g.Clear(Color.FromArgb(180,185,191));
            using(var brush=new SolidBrush(Color.FromArgb(215,219,224)))
                for(int y=0;y<height;y+=8)for(int x=0;x<width;x+=8)if((x/8+y/8)%2==0)g.FillRectangle(brush,x,y,8,8);
        }
        internal static Bitmap Fit(Image source,int width,int height,bool checker=false)
        {
            var result=new Bitmap(width,height,PixelFormat.Format32bppArgb);
            using(var g=Graphics.FromImage(result)) {
                if(checker)Checker(g,width,height);else g.Clear(Color.White); g.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                double scale=Math.Min((double)width/source.Width,(double)height/source.Height);
                float w=(float)(source.Width*scale),h=(float)(source.Height*scale);
                g.DrawImage(source,(width-w)/2,(height-h)/2,w,h);
            }
            return result;
        }
        internal static Bitmap Recolor(Image source,Color color)
        {
            var result=new Bitmap(source.Width,source.Height,PixelFormat.Format32bppArgb);
            using(var g=Graphics.FromImage(result)) { g.CompositingMode=System.Drawing.Drawing2D.CompositingMode.SourceCopy; g.DrawImage(source,0,0,source.Width,source.Height); }
            var data=result.LockBits(new Rectangle(0,0,result.Width,result.Height),ImageLockMode.ReadWrite,PixelFormat.Format32bppArgb);
            try {
                var pixels=new byte[data.Stride*data.Height]; Marshal.Copy(data.Scan0,pixels,0,pixels.Length);
                for(int i=0;i<pixels.Length;i+=4) { pixels[i]=color.B;pixels[i+1]=color.G;pixels[i+2]=color.R; }
                Marshal.Copy(pixels,0,data.Scan0,pixels.Length);
            } finally { result.UnlockBits(data); }
            return result;
        }
    }
}
