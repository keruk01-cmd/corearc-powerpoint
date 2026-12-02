using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    internal static class ImageFilters
    {
        internal static readonly string[] Names = { "원본", "색조 입히기", "모자이크", "블러", "비네팅", "흑백", "세피아", "밝기", "대비", "채도", "선명도" };
        private static byte Clamp(double value) { return (byte)Math.Max(0, Math.Min(255, Math.Round(value))); }

        internal static Bitmap Render(Image source, int kind, int amount, Color tint)
        {
            if ((long)source.Width * source.Height > 24000000) throw new InvalidOperationException("필터는 2,400만 화소 이하 이미지에서 사용할 수 있습니다.");
            var result = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(result)) { g.CompositingMode = System.Drawing.Drawing2D.CompositingMode.SourceCopy; g.DrawImage(source, 0, 0, source.Width, source.Height); }
            if (kind == 0) return result;
            int w = result.Width, h = result.Height;
            var data = result.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try {
                var pixels = new byte[w * h * 4];
                Marshal.Copy(data.Scan0, pixels, 0, pixels.Length);
                double strength = amount / 100.0;
                if (kind == 2 && amount > 0) {
                    int block = Math.Max(2, (int)(Math.Min(w, h) * .08 * strength));
                    for (int y = 0; y < h; y += block) for (int x = 0; x < w; x += block) {
                        int right = Math.Min(w, x + block), bottom = Math.Min(h, y + block);
                        long b = 0, g = 0, r = 0, alpha = 0;
                        for (int yy = y; yy < bottom; yy++) for (int xx = x; xx < right; xx++) {
                            int i = (yy * w + xx) * 4; int a = pixels[i + 3];
                            b += pixels[i] * a; g += pixels[i + 1] * a; r += pixels[i + 2] * a; alpha += a;
                        }
                        if (alpha == 0) continue;
                        for (int yy = y; yy < bottom; yy++) for (int xx = x; xx < right; xx++) {
                            int i = (yy * w + xx) * 4;
                            pixels[i] = (byte)(b / alpha); pixels[i + 1] = (byte)(g / alpha); pixels[i + 2] = (byte)(r / alpha);
                        }
                    }
                } else if ((kind == 3 || kind == 10) && amount > 0) {
                    var blurred = Blur(pixels, w, h, kind == 10 ? 1 : Math.Max(1, (int)(Math.Min(w, h) * .025 * strength)));
                    if (kind == 3) pixels = blurred;
                    else for (int i = 0; i < pixels.Length; i++) if (i % 4 != 3) pixels[i] = Clamp(pixels[i] + (pixels[i] - blurred[i]) * strength * 2);
                } else {
                    for (int y = 0; y < h; y++) for (int x = 0; x < w; x++) {
                        int i = (y * w + x) * 4;
                        double b = pixels[i], g = pixels[i + 1], r = pixels[i + 2];
                        double luma = .299 * r + .587 * g + .114 * b;
                        switch (kind) {
                            case 1:
                                // Add hue along a zero-luminance vector, limited to the RGB gamut.
                                // Pure white and black stay neutral; source luminance and alpha are preserved.
                                double tl = .299*tint.R+.587*tint.G+.114*tint.B;
                                double dr=tint.R-tl,dg=tint.G-tl,db=tint.B-tl;
                                double positive=Math.Max(dr,Math.Max(dg,db)),negative=Math.Min(dr,Math.Min(dg,db));
                                double chroma=positive>0 && negative<0 ? Math.Min((255-luma)/positive,luma/-negative) : 0;
                                r=r*(1-strength)+(luma+dr*chroma)*strength;
                                g=g*(1-strength)+(luma+dg*chroma)*strength;
                                b=b*(1-strength)+(luma+db*chroma)*strength; break;
                            case 4:
                                double dx = (x + .5) / w * 2 - 1, dy = (y + .5) / h * 2 - 1;
                                double fade = 1 - Math.Min(1, (dx * dx + dy * dy) / 2) * strength;
                                r *= fade; g *= fade; b *= fade; break;
                            case 5: r += (luma - r) * strength; g += (luma - g) * strength; b += (luma - b) * strength; break;
                            case 6:
                                double sr = .393 * r + .769 * g + .189 * b, sg = .349 * r + .686 * g + .168 * b, sb = .272 * r + .534 * g + .131 * b;
                                r += (sr - r) * strength; g += (sg - g) * strength; b += (sb - b) * strength; break;
                            case 7: r += (amount - 50) * 2.55; g += (amount - 50) * 2.55; b += (amount - 50) * 2.55; break;
                            case 8: double contrast = Math.Pow(2, (amount - 50) / 25.0); r = (r - 128) * contrast + 128; g = (g - 128) * contrast + 128; b = (b - 128) * contrast + 128; break;
                            case 9: r = luma + (r - luma) * strength * 2; g = luma + (g - luma) * strength * 2; b = luma + (b - luma) * strength * 2; break;
                        }
                        pixels[i] = Clamp(b); pixels[i + 1] = Clamp(g); pixels[i + 2] = Clamp(r);
                    }
                }
                Marshal.Copy(pixels, 0, data.Scan0, pixels.Length);
            } catch { result.UnlockBits(data); result.Dispose(); throw; }
            result.UnlockBits(data); return result;
        }

        // Separable sliding box filter: runtime is independent of the radius.
        private static byte[] Blur(byte[] input, int w, int h, int radius)
        {
            var premultiplied = (byte[])input.Clone();
            for (int i = 0; i < input.Length; i += 4) for (int c = 0; c < 3; c++) premultiplied[i + c] = (byte)(input[i + c] * input[i + 3] / 255);
            var horizontal = new byte[input.Length]; var output = new byte[input.Length];
            for (int y = 0; y < h; y++) for (int c = 0; c < 4; c++) {
                int sum = 0;
                for (int x = -radius; x <= radius; x++) sum += premultiplied[(y * w + Math.Max(0, Math.Min(w - 1, x))) * 4 + c];
                for (int x = 0; x < w; x++) {
                    horizontal[(y * w + x) * 4 + c] = (byte)(sum / (radius * 2 + 1));
                    sum -= premultiplied[(y * w + Math.Max(0, x - radius)) * 4 + c];
                    sum += premultiplied[(y * w + Math.Min(w - 1, x + radius + 1)) * 4 + c];
                }
            }
            for (int x = 0; x < w; x++) for (int c = 0; c < 4; c++) {
                int sum = 0;
                for (int y = -radius; y <= radius; y++) sum += horizontal[(Math.Max(0, Math.Min(h - 1, y)) * w + x) * 4 + c];
                for (int y = 0; y < h; y++) {
                    output[(y * w + x) * 4 + c] = (byte)(sum / (radius * 2 + 1));
                    sum -= horizontal[(Math.Max(0, y - radius) * w + x) * 4 + c];
                    sum += horizontal[(Math.Min(h - 1, y + radius + 1) * w + x) * 4 + c];
                }
            }
            for (int i = 0; i < output.Length; i += 4) if (output[i + 3] > 0)
                for (int c = 0; c < 3; c++) output[i + c] = Clamp(output[i + c] * 255.0 / output[i + 3]);
            return output;
        }
    }

    internal sealed class FilterDialog : Form
    {
        private readonly PictureBox preview = new PictureBox { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.White };
        private readonly ComboBox kind = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 125 };
        private readonly TrackBar amount = new TrackBar { Minimum = 0, Maximum = 100, Value = 50, TickFrequency = 10, Width = 210 };
        private readonly Label value = new Label { AutoSize = true, Padding = new Padding(0, 8, 0, 0) };
        private readonly Timer debounce = new Timer { Interval = 150 };
        private readonly Bitmap source;
        private readonly RgbColorPicker colors = new RgbColorPicker();
        private readonly Button apply = new Button { Text = "적용", DialogResult = DialogResult.OK };
        internal int Kind { get { return kind.SelectedIndex; } }
        internal int Amount { get { return amount.Value; } }
        internal Color Tint { get { return colors.Value; } }
        internal FilterDialog(FilterInput input):this(input.File,input.Kind,input.Amount,input.Tint,input.ExistingFilter && !input.KnownSettings) { }
        internal FilterDialog(string file,int initialKind=0,int initialAmount=50,Color? initialTint=null,bool legacy=false)
        {
            Text = "COREARC · 이미지 필터"; Font = new Font("Malgun Gothic", 9); ClientSize = new Size(760, 640);
            BackColor=EditorStyle.Canvas;ForeColor=EditorStyle.Ink;
            MinimumSize = new Size(660, 580); StartPosition = FormStartPosition.CenterParent;
            using (var full = Image.FromFile(file)) {
                double scale = Math.Min(1, 720.0 / Math.Max(full.Width, full.Height));
                source = new Bitmap(full, Math.Max(1, (int)(full.Width * scale)), Math.Max(1, (int)(full.Height * scale)));
            }
            colors.Value = initialTint??Color.FromArgb(55,100,220);amount.Value=initialAmount;
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(12) };
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 56));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32)); layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            layout.Controls.Add(preview, 0, 0);
            var options = new FlowLayoutPanel { Dock = DockStyle.Fill };
            kind.Items.AddRange(ImageFilters.Names); kind.SelectedIndex = initialKind;
            options.Controls.AddRange(new Control[] { kind, amount, value }); layout.Controls.Add(options, 0, 1);
            layout.Controls.Add(colors,0,2);
            layout.Controls.Add(new Label { Text = legacy?"이전 버전 필터는 설정값이 없습니다. 미리보기는 원본이며 새 필터를 선택해야 변경됩니다.":"색조는 흰색·검정과 명암을 유지합니다. 밝기·대비·채도의 중립값은 50입니다.", Dock = DockStyle.Fill }, 0, 3);
            var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
            var cancel = new Button { Text = "취소", DialogResult = DialogResult.Cancel };
            apply.Enabled=!legacy;
            var reset = new Button { Text = "초기화" }; reset.Click += delegate { kind.SelectedIndex = 0; amount.Value = 50; Queue(); };
            foreach(var button in new[]{cancel,apply,reset}) {button.Height=32;EditorStyle.Button(button,button==apply);}
            actions.Controls.AddRange(new Control[] { cancel, apply, reset }); layout.Controls.Add(actions, 0, 4);
            Controls.Add(layout); AcceptButton = apply; CancelButton = cancel;
            kind.SelectedIndexChanged += delegate { Queue(); };
            amount.ValueChanged += delegate { Queue(); };
            colors.ColorChanged += delegate { Queue(); };
            debounce.Tick += delegate { debounce.Stop(); UpdatePreview(); }; UpdatePreview();
        }
        private void Queue() { apply.Enabled=true;debounce.Stop(); debounce.Start(); }
        private void UpdatePreview() { using(LoadingNotice.Begin(this,"필터 미리보기")){value.Text = amount.Value.ToString(); var old = preview.Image; preview.Image = ImageFilters.Render(source, Kind, Amount, Tint); if (old != null) old.Dispose();} }
        protected override void Dispose(bool disposing) { if (disposing) { debounce.Dispose(); source.Dispose(); if (preview.Image != null) preview.Image.Dispose(); } base.Dispose(disposing); }
    }
}
