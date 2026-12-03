using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using Byx.PowerPointTools;

internal static class UserImageReplacementCheck {
    static void Check(bool ok,string message){if(!ok)throw new Exception(message);Console.WriteLine("PASS "+message);}
    static Dictionary<string,string> Hashes(string file){using(var p=new PresentationPackage(file,false))return p.Items.Where(x=>x.Picture).ToDictionary(x=>x.Key,x=>{string ext;return PowerPointSession.ContentDigest(p.ImageBytes(x.Key,out ext));});}
    [STAThread]static void Main(string[] args) {
        if(Process.GetProcessesByName("POWERPNT").Length>0)throw new Exception("Close PowerPoint first.");
        string root=Path.GetFullPath("qa/user-deck-20261203"),input=Path.Combine(root,"current.pptx"),image=Path.Combine(root,"recovered-images/slide-31-그림 178.png");
        string output=Path.Combine(args[0],"single-replacement-test.pptx");
        var before=Hashes(input);string original=PowerPointSession.ContentDigest(File.ReadAllBytes(input));
        dynamic app=null,doc=null;
        try {
            app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));doc=app.Presentations.Open(input,0,0,-1);doc.Windows.Item(1).ViewType=9;doc.Windows.Item(1).View.GotoSlide(31);
            string control=Path.Combine(args[0],"office-save-control.pptx");doc.SaveAs(control,24);before=Hashes(control);
            dynamic slide=doc.Slides.Item(31),shape=slide.Shapes.Item("그림 178");string key=(int)slide.SlideID+":"+(int)shape.Id;
            var session=new PowerPointSession((object)app);var watch=Stopwatch.StartNew();session.Connect(key,image,true);watch.Stop();Console.WriteLine("Single broken-picture replacement milliseconds="+watch.ElapsedMilliseconds);
            string next=session.CurrentImageKey(key);doc.SaveAs(output,24);doc.Close();doc=null;
            var after=Hashes(output);
            foreach(var pair in before.Where(x=>x.Key!=key && (!after.ContainsKey(x.Key) || after[x.Key]!=x.Value)))Console.WriteLine("Unexpected image change: "+pair.Key);
            Check(after[next]==ImageAsset.Read(image).Hash,"broken picture reconnects with exactly the explicitly selected image bytes");
            Check(before.Where(x=>x.Key!=key).All(x=>after.ContainsKey(x.Key) && after[x.Key]==x.Value),"every other picture including other broken pictures remains unchanged");
            Check(original==PowerPointSession.ContentDigest(File.ReadAllBytes(input)),"diagnostic input PPT file was never changed");
            doc=app.Presentations.Open(output,0,0,-1);Check((int)doc.Slides.Count==92,"replaced real-document copy reopens with all slides");
            Console.WriteLine("ALL USER IMAGE REPLACEMENT CHECKS PASSED");
        }catch(Exception error){Console.WriteLine(error);Environment.ExitCode=1;}
        finally{try{if(doc!=null){doc.Saved=-1;doc.Close();}if(app!=null && (int)app.Presentations.Count==0)app.Quit();}catch{}}
    }
}
