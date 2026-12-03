using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using Byx.PowerPointTools;

internal static class ImageEditingCheck {
    static void Check(bool ok,string text){if(!ok)throw new Exception(text);Console.WriteLine("PASS "+text);}
    static void Near(double a,double b,string text){Check(Math.Abs(a-b)<.15,text+" ("+a+", "+b+")");}
    static void ImageFile(string file,float dx,float dy){using(var b=new Bitmap(840,1188)){b.SetResolution(dx,dy);using(var g=Graphics.FromImage(b)){g.Clear(Color.White);g.DrawEllipse(Pens.Black,200,300,300,300);g.DrawRectangle(Pens.Red,10,10,800,1150);}b.Save(file,System.Drawing.Imaging.ImageFormat.Jpeg);}}
    [STAThread] static void Main(string[] args) {
        if(Process.GetProcessesByName("POWERPNT").Length>0)throw new Exception("Close PowerPoint first.");
        Directory.CreateDirectory(args[0]);string deck=Path.Combine(args[0],"images.pptx"),original=Path.Combine(args[0],"a3.jpg"),unequal=Path.Combine(args[0],"a3-unequal-dpi.jpg");
        ImageFile(original,144,144);ImageFile(unequal,72,144);
        dynamic app=null,doc=null;
        try {
            app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));doc=app.Presentations.Add(-1);
            dynamic slide=doc.Slides.Add(1,12);doc.Windows.Item(1).ViewType=9;
            dynamic picture=slide.Shapes.AddPicture(original,0,-1,80,70,210,297);
            picture.LockAspectRatio=0;dynamic crop=picture.PictureFormat.Crop;
            crop.ShapeWidth=150;crop.ShapeHeight=190;crop.PictureWidth=210;crop.PictureHeight=297;crop.PictureOffsetX=12;crop.PictureOffsetY=-18;
            picture.Rotation=17;picture.Name="cropped A3";
            float left=(float)picture.Left,top=(float)picture.Top,width=(float)picture.Width,height=(float)picture.Height;
            float pw=(float)crop.PictureWidth,ph=(float)crop.PictureHeight,ox=(float)crop.PictureOffsetX,oy=(float)crop.PictureOffsetY;
            doc.SaveAs(deck,24);var session=new PowerPointSession((object)app);
            string key=(int)slide.SlideID+":"+(int)picture.Id;
            dynamic natural=slide.Shapes.AddPicture(unequal,0,-1,10,10,-1,-1);
            Console.WriteLine("Office natural ratio="+((double)natural.PictureFormat.Crop.PictureWidth/(double)natural.PictureFormat.Crop.PictureHeight)+" pixel ratio="+ImageAsset.Read(unequal).AspectRatio);natural.Delete();
            for(int n=0;n<3;n++) {
                session.Connect(key,unequal,true);key=session.CurrentImageKey(key);picture=session.LiveShape(key);crop=picture.PictureFormat.Crop;
                Near((double)crop.PictureWidth/(double)crop.PictureHeight,840.0/1188,"A3 pixel aspect survives unequal DPI replacement");
                Near((double)picture.Left,left,"frame left preserved");Near((double)picture.Top,top,"frame top preserved");Near((double)picture.Width,width,"frame width preserved");Near((double)picture.Height,height,"frame height preserved");
                Near((double)crop.PictureWidth,pw,"same-aspect crop width does not drift");Near((double)crop.PictureHeight,ph,"same-aspect crop height does not drift");Near((double)crop.PictureOffsetX,ox,"crop X preserved");Near((double)crop.PictureOffsetY,oy,"crop Y preserved");
            }
            dynamic copy=picture.Duplicate().Item(1);string copyKey=(int)slide.SlideID+":"+(int)copy.Id;
            string oldHash=(string)picture.Tags.Item(ImageSource.HashTag);var bytes=File.ReadAllBytes(unequal);
            session.RenameImage(key,"renamed A3");string renamed=Path.Combine(args[0],"renamed A3.jpg");
            Check(File.Exists(renamed) && !File.Exists(unequal) && File.ReadAllBytes(renamed).SequenceEqual(bytes),"rename moves source without changing pixels");
            Check((string)picture.Name=="renamed A3" && (string)picture.Tags.Item(ImageSource.HashTag)==oldHash,"rename preserves image hash and changes selected name");
            foreach(string target in new[]{key,copyKey})Check(ImageSource.Resolve(deck,(string)session.LiveShape(target).Tags.Item(ImageSource.SourceTag))==renamed,"all current PPT references follow renamed file");
            File.WriteAllText(Path.Combine(args[0],"collision.jpg"),"existing");bool refused=false;try{session.RenameImage(key,"collision");}catch(IOException){refused=true;}
            Check(refused && File.Exists(renamed) && (string)picture.Name=="renamed A3","file name collision leaves source and object untouched");
            doc.Save();doc.Close();doc=null;doc=app.Presentations.Open(deck,0,0,-1);picture=doc.Slides.Item(1).Shapes.Item("renamed A3");
            Near((double)picture.PictureFormat.Crop.PictureWidth/(double)picture.PictureFormat.Crop.PictureHeight,840.0/1188,"pixel aspect survives save and reopen");
            Check(ImageSource.Resolve(deck,(string)picture.Tags.Item(ImageSource.SourceTag))==renamed,"renamed source reference survives save and reopen");
            Console.WriteLine("ALL IMAGE EDITING CHECKS PASSED");
        }catch(Exception error){Console.WriteLine(error);Environment.ExitCode=1;}
        finally{try{if(doc!=null){doc.Saved=-1;doc.Close();}if(app!=null && (int)app.Presentations.Count==0)app.Quit();}catch{}}
    }
}
