using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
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
        internal event EventHandler ColorChanged;
        internal Color Value {
            get { return Color.FromArgb((int)red.Value,(int)green.Value,(int)blue.Value); }
            set { Set(value); }
        }
        private static NumericUpDown Channel(string name) { return new NumericUpDown { Minimum=0, Maximum=255, Width=48, AccessibleName=name }; }
        internal RgbColorPicker()
        {
            Width=370; Height=64; Margin=new Padding(0);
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
            foreach(var color in new[] { Color.FromArgb(32,32,32),Color.Gray,Color.White,Color.FromArgb(35,85,210),Color.FromArgb(19,140,110),Color.FromArgb(222,70,62),Color.FromArgb(232,172,38),Color.FromArgb(133,80,192) }) {
                var button=new Button { BackColor=color,Width=26,Height=22,FlatStyle=FlatStyle.Flat,Margin=new Padding(0,0,4,0),AccessibleName="#"+color.R.ToString("X2")+color.G.ToString("X2")+color.B.ToString("X2") };
                Color choice=color; button.Click+=delegate { Set(choice); }; swatches.Controls.Add(button);
            }
            var more=new Button { Text="팔레트",Width=63,Height=24,Margin=new Padding(0) };
            more.Click+=delegate { using(var picker=new ColorDialog { Color=Value,FullOpen=true,AnyColor=true }) if(picker.ShowDialog(this)==DialogResult.OK) Set(picker.Color); };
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
