using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;

internal static class ImagePerformanceCheck {
    const BindingFlags F=BindingFlags.Instance|BindingFlags.NonPublic|BindingFlags.Public;
    static object Call(object obj,string name,params object[] args){return obj.GetType().GetMethod(name,F).Invoke(obj,args);}
    [STAThread] static void Main(string[] args){try{Run(args);}catch(Exception e){Console.WriteLine(e);Environment.ExitCode=1;}}
    static void Run(string[] args){
        if(Process.GetProcessesByName("POWERPNT").Length!=0)throw new Exception("Close PowerPoint before test.");
        var assembly=Assembly.LoadFrom(args[0]);Directory.CreateDirectory(args[1]);
        string file=Path.Combine(args[1],"plan.png");
        using(var bmp=new Bitmap(1200,800)){using(var g=Graphics.FromImage(bmp)){g.Clear(Color.White);for(int i=0;i<80;i++)g.DrawRectangle(Pens.Black,i*6,i*4,600,400);}bmp.Save(file);}
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));dynamic doc=null,addin=null;bool connected=false;
        try {
            addin=app.COMAddIns.Item("BYX.PowerPointTools");connected=(bool)addin.Connect;addin.Connect=false;
            doc=app.Presentations.Add(-1);string key=null;
            for(int i=0;i<40;i++){
                dynamic slide=doc.Slides.Add(i+1,12);
                for(int j=0;j<8;j++){dynamic shape=slide.Shapes.AddPicture(file,0,-1,20+j*20,20+j*15,150,100);if(key==null)key=(int)slide.SlideID+":"+(int)shape.Id;}
            }
            doc.SaveAs(Path.Combine(args[1],"performance.pptx"),24);
            object session=Activator.CreateInstance(assembly.GetType("Byx.PowerPointTools.PowerPointSession"),F,null,new object[]{(object)app},null);
            Console.WriteLine("Fixture: 40 slides, 320 pictures, 1200x800 PNG. Same engine, full refresh vs affected-slide refresh.");
            // Warm the Office image replacement path before comparing refresh strategies.
            Call(session,"LiveEntries",true,false,false);Call(session,"Connect",key,file,true,false);key=(string)Call(session,"CurrentImageKey",key);
            foreach(bool delta in new[]{false,true,false,true}) {
                Call(session,"LiveEntries",true,false,false);
                var watch=Stopwatch.StartNew();
                using(var scope=delta?(IDisposable)Call(session,"BeginImageListUpdate"):null)Call(session,"Connect",key,file,true,false);
                key=(string)Call(session,"CurrentImageKey",key);
                Call(session,"LiveEntries",!delta,false,false);
                Console.WriteLine((delta?"Changed-slide":"Full-deck")+" replace+list ms="+watch.ElapsedMilliseconds);
            }
        }finally{
            if(doc!=null){doc.Saved=-1;doc.Close();Marshal.ReleaseComObject((object)doc);}
            if(addin!=null){addin.Connect=connected;Marshal.ReleaseComObject((object)addin);}
            if((int)app.Presentations.Count==0)app.Quit();Marshal.ReleaseComObject((object)app);
        }
    }
}
