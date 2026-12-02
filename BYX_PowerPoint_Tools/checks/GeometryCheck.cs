using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Byx.PowerPointTools;

internal static class GeometryCheck
{
    static double[] Geometry(dynamic s) {
        dynamic c=s.PictureFormat.Crop;
        return new double[]{(double)s.Left,(double)s.Top,(double)s.Width,(double)s.Height,
            (double)c.PictureWidth,(double)c.PictureHeight,(double)c.PictureOffsetX,(double)c.PictureOffsetY};
    }
    [STAThread] static void Main(string[] args) {
        if(Process.GetProcessesByName("POWERPNT").Length!=0){Console.WriteLine("BLOCKED: Close PowerPoint before geometry checks.");Environment.ExitCode=2;return;}
        string output=Path.GetFullPath(args[0]);Directory.CreateDirectory(output);
        string image=Path.Combine(output,"ratio.png");
        using(var b=new Bitmap(600,300))using(var g=Graphics.FromImage(b)){
            g.Clear(Color.White);g.FillEllipse(Brushes.Red,150,20,260,260);g.FillRectangle(Brushes.Blue,0,0,70,70);b.Save(image);
        }
        string portrait=Path.Combine(output,"portrait.png");
        using(var b=new Bitmap(300,600))using(var g=Graphics.FromImage(b)){
            g.Clear(Color.White);g.FillEllipse(Brushes.Red,20,150,260,260);g.FillRectangle(Brushes.Blue,20,260,60,40);b.Save(portrait);
        }
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));dynamic doc=null,addin=null;bool connected=false;
        int failures=0;
        try {
            addin=app.COMAddIns.Item("BYX.PowerPointTools");connected=(bool)addin.Connect;addin.Connect=false;
            doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);
            doc.SaveAs(Path.Combine(output,"geometry.pptx"),24);
            var session=new PowerPointSession((object)app);
            for(int n=0;n<18;n++){
                dynamic s=slide.Shapes.AddPicture(image,0,-1,80,80,300,150);
                s.LockAspectRatio=0;
                if(n%2==1){s.PictureFormat.CropLeft=60;s.PictureFormat.CropRight=25;s.PictureFormat.CropTop=20;s.PictureFormat.CropBottom=10;}
                if(n>=4 && n<8){s.Width=210;s.Height=130;}
                if(n%4>=2){s.Rotation=27;s.Flip(0);}
                s.LockAspectRatio=-1;
                dynamic group=null;
                if(n>=12){
                    dynamic box=slide.Shapes.AddShape(1,420,90,40,40);
                    group=slide.Shapes.Range(new object[]{(string)s.Name,(string)box.Name}).Group();s=group.GroupItems.Item(1);
                }
                string key=(int)slide.SlideID+":"+(int)s.Id;
                double[] before=Geometry(s);s.Export(Path.Combine(output,"before-"+n+".png"),2);
                double rotation=(double)s.Rotation;int flip=(int)s.HorizontalFlip;
                doc.Windows.Item(1).Panes.Item(1).Activate();
                string replacement=n>=8?portrait:image;
                if(n>=15){replacement=Path.Combine(output,"portrait.jpg");using(var b=new Bitmap(portrait))b.Save(replacement,System.Drawing.Imaging.ImageFormat.Jpeg);}
                session.Connect(key,replacement,true);
                string changed=session.SelectedPictureKeys().Single();dynamic next=session.LiveShape(changed);
                double[] after=Geometry(next);next.Export(Path.Combine(output,"after-"+n+".png"),2);
                Console.WriteLine("CASE "+n+" BEFORE "+string.Join(",",before)+" AFTER "+string.Join(",",after));
                bool match=before.Take(4).Zip(after.Take(4),(a,b)=>Math.Abs(a-b)<0.15).All(x=>x);
                if(n>=12){group=slide.Shapes.Item(1);match &= (int)group.Type==6 && (int)group.GroupItems.Count==2;}
                match &= Math.Abs(after[4]/after[5]-(n>=8?.5:2))<.001;
                match &= Math.Abs((double)next.Rotation-rotation)<.1;
                if(n<12)match &= (int)next.HorizontalFlip==flip;
                else {
                    string stored=Path.Combine(output,"group-check.pptx");doc.SaveCopyAs(stored,24);
                    using(var package=new PresentationPackage(stored,false))match &= (package.ImageFlip(changed)&1)==(flip==-1?1:0);
                    int baseline=8+n%4;
                    using(var actual=new Bitmap(Path.Combine(output,"after-"+n+".png")))using(var expected=new Bitmap(Path.Combine(output,"after-"+baseline+".png"))) {
                        double error=0;int samples=0;
                        if(actual.Size!=expected.Size)match=false;
                        else {for(int y=0;y<actual.Height;y+=3)for(int x=0;x<actual.Width;x+=3){var a=actual.GetPixel(x,y);var b=expected.GetPixel(x,y);error+=Math.Abs(a.R-b.R)+Math.Abs(a.G-b.G)+Math.Abs(a.B-b.B);samples++;}error/=Math.Max(1,samples*3);match &= error<5;}
                        Console.WriteLine("GROUP rendered comparison="+error);
                    }
                }
                match &= after[4]+.1>=after[2] && after[5]+.1>=after[3];
                match &= Math.Abs(after[6])<=(after[4]-after[2])/2+.1 && Math.Abs(after[7])<=(after[5]-after[3])/2+.1;
                if(n<4)match &= before.Zip(after,(a,b)=>Math.Abs(a-b)<.15).All(x=>x);
                if(n<4)
                using(var a=new Bitmap(Path.Combine(output,"before-"+n+".png")))using(var b=new Bitmap(Path.Combine(output,"after-"+n+".png"))){
                    double error=0;int count=0;
                    if(a.Size!=b.Size)match=false;
                    else {for(int y=0;y<a.Height;y+=3)for(int x=0;x<a.Width;x+=3){var p=a.GetPixel(x,y);var q=b.GetPixel(x,y);error+=Math.Abs(p.R-q.R)+Math.Abs(p.G-q.G)+Math.Abs(p.B-q.B);count++;}error/=Math.Max(1,count*3);if(error>2)match=false;}
                    Console.WriteLine("PIXEL mean error="+error);
                }
                Console.WriteLine((match?"PASS":"FAIL")+" ratio/crop/render "+n);if(!match)failures++;
                if(group!=null)group.Delete();else next.Delete();session.InvalidateLive();
            }
        } catch(Exception error){Console.WriteLine(error);failures++;} finally {
            if(doc!=null){doc.Saved=-1;doc.Close();Marshal.ReleaseComObject((object)doc);}
            if(addin!=null){addin.Connect=connected;Marshal.ReleaseComObject((object)addin);}
            if((int)app.Presentations.Count==0)app.Quit();Marshal.ReleaseComObject((object)app);
        }
        if(failures>0){Console.WriteLine(failures+" geometry cases failed");Environment.ExitCode=1;}
    }
}
