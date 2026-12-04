using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;

namespace Byx.PowerPointTools
{
    internal static class LibraryArtwork
    {
        internal static Image Preview(SymbolItem item,Color color,Color background,string number,int width,int height)
        {
            if(item.Kind=="icon") {
                using(var source=Image.FromFile(item.File)) using(var colored=ArtworkColor.Recolor(source,color)) {
                    var result=new Bitmap(width,height,PixelFormat.Format32bppArgb);
                    using(var g=Graphics.FromImage(result)) {
                        bool light=color.R*.299+color.G*.587+color.B*.114>210;
                        g.Clear(light?Color.FromArgb(112,120,132):Color.White);
                        g.InterpolationMode=InterpolationMode.HighQualityBicubic;
                        float padding=Math.Min(width,height)*.18f;
                        float scale=Math.Min((width-padding*2)/colored.Width,(height-padding*2)/colored.Height);
                        float w=colored.Width*scale,h=colored.Height*scale;g.DrawImage(colored,(width-w)/2,(height-h)/2,w,h);
                    }
                    return result;
                }
            }
            if(item.Kind!="badge" && item.Kind!="cover") {
                if(!File.Exists(item.Preview)) return null;
                using(var source=Image.FromFile(item.Preview)) return ArtworkColor.Fit(source,width,height,true);
            }
            var image=new Bitmap(width,height);
            using(var g=Graphics.FromImage(image)) {
                g.SmoothingMode=SmoothingMode.AntiAlias;if(item.Kind=="cover")g.Clear(background);else ArtworkColor.Checker(g,width,height);
                if(item.Kind=="badge") {
                    float size=Math.Min(width,height)*.74f;var bounds=new RectangleF((width-size)/2,(height-size)/2,size,size);
                    using(var brush=new SolidBrush(color)) using(var pen=new Pen(color,Math.Max(1,size*.025f))) {
                        if(item.Style=="outline")g.DrawEllipse(pen,bounds);
                        else if(item.Style=="square")g.FillRectangle(brush,bounds);else g.FillEllipse(brush,bounds);
                        using(var font=new Font("Arial",Math.Max(6,size*.38f),FontStyle.Bold,GraphicsUnit.Pixel))
                        using(var text=new SolidBrush(item.Style=="outline"?color:Contrast(color)))
                        using(var format=new StringFormat { Alignment=StringAlignment.Center,LineAlignment=StringAlignment.Center })g.DrawString(number,font,text,bounds,format);
                    }
                } else {
                    using(var brush=new SolidBrush(color)) using(var pen=new Pen(color,Math.Max(1,width/640f))) {
                        if(item.Style=="split") { g.FillRectangle(brush,width*.66f,0,width*.34f,height);g.FillRectangle(brush,width*.08f,height*.78f,width*.4f,Math.Max(1,height*.007f)); }
                        else if(item.Style=="grid") for(int y=0;y<4;y++)for(int x=0;x<5;x++)g.DrawRectangle(pen,width*(.56f+x*.086f),height*(.14f+y*.208f),width*.07f,height*.166f);
                        else for(int i=0;i<16;i++){float x=width*(.55f+i*.015f),y=height*(.14f+i*.011f);g.DrawLines(pen,new[]{new PointF(x,height),new PointF(x,y),new PointF(x+width*(.2f-i*.003f),y-height*.07f),new PointF(x+width*(.2f-i*.003f),height)});}
                    }
                }
            }
            return image;
        }
        internal static Color Contrast(Color color) { return color.R*.299+color.G*.587+color.B*.114>150?Color.FromArgb(25,25,25):Color.White; }
    }

    internal sealed partial class PowerPointSession
    {
        internal const string ArtworkKind="COREARC_ARTWORK_KIND",ArtworkRole="COREARC_ARTWORK_ROLE",IconFile="COREARC_ICON_FILE";
        internal void InsertLibraryItem(SymbolItem item,Color color,Color background,string number)
        {
            if(item.Kind=="badge") { InsertBadge(item.Style,number,color); return; }
            if(item.Kind=="cover") { InsertCover(item.Style,color,background); return; }
            if(item.Kind!="icon") { InsertSymbol(item.File); return; }
            string file=ColoredIconFile(item.File,color);
            try {
                dynamic shape=InsertPicture(file,ImageAsset.Read(file));
                shape.LockAspectRatio=-1;shape.Width=48;
                shape.Left=((float)Window().Presentation.PageSetup.SlideWidth-(float)shape.Width)/2;
                shape.Top=((float)Window().Presentation.PageSetup.SlideHeight-(float)shape.Height)/2;
                shape.Tags.Add(ArtworkKind,"icon");shape.Tags.Add(IconFile,ImageSource.Encode(Path.Combine(Home,"library.pptx"),item.File,false));
                shape.Tags.Add("PPTTOOLS_NO_EXPORT","1");shape.Name=item.Name;
                InvalidateLive();
            } finally { TryDelete(file); }
        }
        private static string ColoredIconFile(string source,Color color)
        {
            string file=Path.Combine(Path.GetTempPath(),"corearc-icon-"+Guid.NewGuid().ToString("N")+".png");
            using(var image=Image.FromFile(source))using(var bitmap=ArtworkColor.Recolor(image,color))bitmap.Save(file,ImageFormat.Png);
            return file;
        }
        internal void InsertBadge(string style,string number,Color color)
        {
            dynamic slide=CurrentSlide(),doc=Window().Presentation;
            dynamic badge=slide.Shapes.AddShape(style=="square"?1:9,(float)doc.PageSetup.SlideWidth/2-30,(float)doc.PageSetup.SlideHeight/2-30,60,60);
            badge.Tags.Add(ArtworkKind,"badge");badge.Tags.Add(ArtworkRole,style=="outline"?"outline":"primary");
            badge.TextFrame.TextRange.Text=string.IsNullOrWhiteSpace(number)?"01":number;
            badge.TextFrame.TextRange.Font.Name="Arial";badge.TextFrame.TextRange.Font.Size=Math.Min(24,80f/Math.Max(2,number==null?2:number.Length));badge.TextFrame.TextRange.Font.Bold=-1;
            badge.TextFrame.MarginLeft=0;badge.TextFrame.MarginRight=0;badge.TextFrame.MarginTop=0;badge.TextFrame.MarginBottom=0;
            badge.TextFrame.VerticalAnchor=3;badge.TextFrame.TextRange.ParagraphFormat.Alignment=2;
            ColorArtwork((object)badge,color,Color.White);badge.Select(-1);InvalidateLive();
        }
        internal void InsertCover(string style,Color color,Color background)
        {
            dynamic slide=CurrentSlide(),doc=Window().Presentation;
            float w=(float)doc.PageSetup.SlideWidth,h=(float)doc.PageSetup.SlideHeight;
            var names=new List<string>();
            Action<float,float,float,float,bool,string> add=(x,y,width,height,line,role)=> {
                dynamic shape=line?slide.Shapes.AddLine(x,y,x+width,y+height):slide.Shapes.AddShape(1,x,y,width,height);
                shape.Tags.Add(ArtworkRole,role);names.Add((string)shape.Name);
            };
            add(0,0,w,h,false,"background");
            if(style=="split") {add(w*.66f,0,w*.34f,h,false,"primary");add(w*.08f,h*.78f,w*.4f,h*.007f,false,"primary");}
            else if(style=="grid")for(int y=0;y<4;y++)for(int x=0;x<5;x++)add(w*(.56f+x*.086f),h*(.14f+y*.208f),w*.07f,h*.166f,false,"outline");
            else for(int i=0;i<16;i++) {
                float x=w*(.55f+i*.015f),y=h*(.14f+i*.011f),dx=w*(.2f-i*.003f);
                add(x,y,0,h-y,true,"line");add(x,y,dx,-h*.07f,true,"line");add(x+dx,y-h*.07f,0,h-y+h*.07f,true,"line");
            }
            dynamic group=slide.Shapes.Range(names.Cast<object>().ToArray()).Group();group.Tags.Add(ArtworkKind,"cover");
            ColorArtwork((object)group,color,background);group.ZOrder(1);group.Select(-1);InvalidateLive();
        }
        private static void ColorArtwork(object value,Color color,Color background)
        {
            dynamic shape=value;
            if((int)shape.Type==6) {for(int i=1;i<=(int)shape.GroupItems.Count;i++)ColorArtwork((object)shape.GroupItems.Item(i),color,background);return;}
            string role=ReadTag(value,ArtworkRole);
            if(role=="background" || role=="primary") {shape.Fill.Visible=-1;shape.Fill.Solid();shape.Fill.ForeColor.RGB=ArtworkColor.Office(role=="background"?background:color);shape.Line.Visible=0;}
            else {if(role!="line")shape.Fill.Visible=0;shape.Line.Visible=-1;shape.Line.ForeColor.RGB=ArtworkColor.Office(color);shape.Line.Weight=role=="outline"?1.5f:1f;}
            if((int)shape.HasTextFrame==-1 && (int)shape.TextFrame.HasText==-1)shape.TextFrame.TextRange.Font.Color.RGB=ArtworkColor.Office(role=="outline"?color:LibraryArtwork.Contrast(color));
        }
        internal void RecolorSelectedArtwork(Color color,Color background)
        {
            dynamic selected=SelectedRange();
            if((int)selected.Count!=1)throw new InvalidOperationException("색상을 바꿀 아이콘·배지·표지 한 개를 선택하세요.");
            dynamic shape=selected.Item(1);string kind=ReadTag((object)shape,ArtworkKind);
            if(ContainsLock((object)shape))throw new InvalidOperationException("잠금을 해제한 뒤 색상을 바꾸세요.");
            if(kind=="badge" || kind=="cover")ColorArtwork((object)shape,color,background);
            else if(kind=="icon") {
                string source=ImageSource.Resolve(Path.Combine(Home,"library.pptx"),ReadTag((object)shape,IconFile));
                if(source==null || !File.Exists(source))throw new IOException("원본 아이콘이 없습니다. 라이브러리에서 다시 삽입하세요.");
                string file=ColoredIconFile(source,color);
                try {string next=ReplaceLivePicture(CurrentSlideId()+":"+(int)shape.Id,ImageAsset.Read(file),"");LiveShape(next).Tags.Add("PPTTOOLS_NO_EXPORT","1");}
                finally {TryDelete(file);}
            } else throw new InvalidOperationException("새 라이브러리에서 삽입한 아이콘·번호 배지·표지를 선택하세요.");
            InvalidateLive();Say("선택 개체의 색상을 바꿨습니다.");
        }
    }
}
