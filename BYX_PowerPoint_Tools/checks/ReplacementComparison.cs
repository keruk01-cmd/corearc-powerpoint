using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Byx.PowerPointTools;
class ReplacementComparison {
 internal static double[] Frame(dynamic s){dynamic c=s.PictureFormat.Crop;return new[]{(double)s.Left,(double)s.Top,(double)s.Width,(double)s.Height,(double)c.PictureWidth,(double)c.PictureHeight,(double)c.PictureOffsetX,(double)c.PictureOffsetY,(double)s.Rotation,(double)(int)s.HorizontalFlip};}
 internal static void Restore(dynamic s,double[] f,double ratio,bool fit) {
  s.LockAspectRatio=0;dynamic c=s.PictureFormat.Crop;
  var p=PicturePlacement.Fill((float)f[2],(float)f[3],(float)f[4],(float)f[5],(float)f[6],(float)f[7],ratio);
  c.PictureWidth=fit?p.Width:f[4];c.PictureHeight=fit?p.Height:f[5];c.ShapeWidth=f[2];c.ShapeHeight=f[3];
  c.PictureOffsetX=fit?p.OffsetX:f[6];c.PictureOffsetY=fit?p.OffsetY:f[7];s.Rotation=f[8];s.Left=f[0];s.Top=f[1];
 }
 [STAThread] static void Main(string[] args) {
  if(Process.GetProcessesByName("POWERPNT").Length>0){Console.WriteLine("BLOCKED: Close PowerPoint.");Environment.ExitCode=2;return;}
  string output=Path.GetFullPath(args[0]);Directory.CreateDirectory(output);
  string landscape=Path.Combine(output,"landscape.png"),portrait=Path.Combine(output,"portrait.png");
  foreach(string file in new[]{landscape,portrait})using(var b=new Bitmap(file==landscape?600:300,file==landscape?300:600))using(var g=Graphics.FromImage(b)){g.Clear(Color.White);g.FillEllipse(Brushes.Red,(b.Width-240)/2,(b.Height-240)/2,240,240);g.FillRectangle(Brushes.Blue,0,0,60,60);b.Save(file);}
  using(var clipboard=new PowerPointSession.ClipboardSnapshot()) {
   dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application")),doc=null,addin=null;bool connected=false;
   try {
    addin=app.COMAddIns.Item("BYX.PowerPointTools");connected=(bool)addin.Connect;addin.Connect=false;
    doc=app.Presentations.Add(-1);doc.Slides.Add(1,12);doc.SaveAs(Path.Combine(output,"comparison.pptx"),24);
    var session=new PowerPointSession((object)app);
    using(var report=new StreamWriter(Path.Combine(output,"comparison.csv"))) {
     report.WriteLine("method,case,grouped,identity,frame,ratio,ms,error");
     foreach(string method in new[]{"current","native-preserve","native-fit"})for(int n=0;n<6;n++) {
      dynamic slide=doc.Slides.Add((int)doc.Slides.Count+1,12);doc.Windows.Item(1).View.GotoSlide((int)slide.SlideIndex);
      dynamic picture=slide.Shapes.AddPicture(landscape,0,-1,80,80,300,150),group=null;
      if(n%3!=0){picture.PictureFormat.CropLeft=55;picture.PictureFormat.CropRight=20;picture.PictureFormat.CropTop=15;}
      if(n%3==2){picture.Flip(0);picture.Rotation=27;}
      bool grouped=n>=3;
      if(grouped){dynamic box=slide.Shapes.AddShape(1,410,80,60,60);group=slide.Shapes.Range(new object[]{(string)picture.Name,(string)box.Name}).Group();picture=group.GroupItems.Item(1);}
      picture.Select(-1);int id=(int)picture.Id;string key=(int)slide.SlideID+":"+id;
      double[] before=Frame(picture);string replacement=n%3==0?landscape:portrait;var watch=Stopwatch.StartNew();
      bool sameId=false,frame=false,ratio=false;string error="";
      try {
       if(method=="current"){session.InvalidateLive();session.Connect(key,replacement,true);picture=session.LiveShape(session.SelectedPictureKeys().Single());}
       else {
        using(var image=Image.FromFile(replacement))using(var png=new MemoryStream()) {
         image.Save(png,ImageFormat.Png);png.Position=0;var data=new DataObject();data.SetData("PNG",false,png);data.SetData(DataFormats.Bitmap,true,image);Clipboard.SetDataObject(data,true);
         app.StartNewUndoEntry();app.CommandBars.ExecuteMso("PictureChangeFromClipboard");
         Restore(picture,before,replacement==landscape?2:.5,method=="native-fit");
        }
       }
       double[] after=Frame(picture);sameId=(int)picture.Id==id;frame=before.Take(4).Zip(after.Take(4),(a,b)=>Math.Abs(a-b)<.15).All(x=>x)&&Math.Abs(after[8]-before[8])<.15&&after[9]==before[9];
       ratio=Math.Abs(after[4]/after[5]-(replacement==landscape?2:.5))<.001;
       picture.Export(Path.Combine(output,method+"-"+n+".png"),2);
      }catch(Exception e){error=e.Message.Replace(',',';').Replace('\r',' ').Replace('\n',' ');}
      watch.Stop();string row=method+","+n+","+grouped+","+sameId+","+frame+","+ratio+","+watch.ElapsedMilliseconds+","+error;Console.WriteLine(row);report.WriteLine(row);
     }
    }
    doc.Save();
   }finally{if(doc!=null){doc.Saved=-1;doc.Close();Marshal.ReleaseComObject((object)doc);}if(addin!=null){addin.Connect=connected;Marshal.ReleaseComObject((object)addin);}if((int)app.Presentations.Count==0)app.Quit();Marshal.ReleaseComObject((object)app);}
  }
 }
}
