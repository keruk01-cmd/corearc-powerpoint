using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Byx.PowerPointTools;

internal static class CollaborationCheck
{
    static void Check(bool ok,string message) { if(!ok)throw new Exception(message);Console.WriteLine("PASS "+message); }
    static string Tag(dynamic shape,string name) { return (string)shape.Tags.Item(name); }
    static string Hash(string file,string name) {
        using(var package=new PresentationPackage(file,false)) {
            string ext;var entry=package.Items.First(x=>x.Name==name);
            using(var sha=System.Security.Cryptography.SHA256.Create())return BitConverter.ToString(sha.ComputeHash(package.ImageBytes(entry.Key,out ext))).Replace("-","");
        }
    }
    static void Picture(string file,Color color) {using(var image=new Bitmap(80,60)){using(var g=Graphics.FromImage(image))g.Clear(color);image.Save(file,System.Drawing.Imaging.ImageFormat.Png);}}
    [STAThread] static void Main(string[] args) {
        if(Process.GetProcessesByName("POWERPNT").Length!=0)throw new InvalidOperationException("Close PowerPoint first; never reuse a user's session.");
        string output=Path.GetFullPath(args[0]);Directory.CreateDirectory(output);
        string deck=Path.Combine(output,"project.pptx"),folder=Path.Combine(output,"project_images");Directory.CreateDirectory(folder);
        string source=Path.Combine(folder,"source.png");Picture(source,Color.CornflowerBlue);
        dynamic app=null,doc=null,addin=null;bool connected=false;
        try {
            app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
            addin=app.COMAddIns.Item("BYX.PowerPointTools");connected=(bool)addin.Connect;addin.Connect=false;
            Check(!(bool)addin.Connect,"installed add-in disabled throughout non-plugin round trip");
            doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);
            doc.Windows.Item(1).ViewType=9;
            dynamic picture=slide.Shapes.AddPicture(source,0,-1,30,30,160,120);picture.Name="ManagedRelative";
            string reference=ImageSource.Encode(deck,source,true),hash=ImageAsset.Read(source).Hash;
            picture.Tags.Add(ImageSource.SourceTag,reference);picture.Tags.Add(ImageSource.HashTag,hash);
            dynamic absolute=slide.Shapes.AddPicture(source,0,-1,220,30,160,120);absolute.Name="ManagedAbsolute";
            string absReference=ImageSource.Encode(deck,source,false);absolute.Tags.Add(ImageSource.SourceTag,absReference);absolute.Tags.Add(ImageSource.HashTag,hash);
            dynamic text=slide.Shapes.AddTextbox(1,30,180,200,40);text.Name="BlockText";text.TextFrame.TextRange.Text="before";
            text.Tags.Add(PowerPointSession.BlockIdTag,"collaboration-block");text.Tags.Add(PowerPointSession.BlockNameTag,"shared block");text.Tags.Add(PowerPointSession.BlockHashTag,"baseline");
            dynamic locked=slide.Shapes.AddShape(1,30,250,80,40);locked.Name="FastLocked";locked.Select(-1);
            var session=new PowerPointSession((object)app);session.LockSelection();
            string lockFrame=Tag(locked,PowerPointSession.LockFrameTag);
            doc.SaveAs(deck,24);doc.Close();doc=null;
            doc=app.Presentations.Open(deck,0,0,-1);doc.Windows.Item(1).ViewType=9;slide=doc.Slides.Item(1);
            slide.Shapes.Item("BlockText").TextFrame.TextRange.Text="edited without plugin";
            picture=slide.Shapes.Item("ManagedRelative");picture.Left=55;picture.PictureFormat.CropLeft=5;
            slide.Shapes.Item("FastLocked").Left=180;
            dynamic duplicated=picture.Duplicate();duplicated.Item(1).Name="Duplicated";
            doc.Save();doc.Close();doc=null;
            Check(Hash(deck,"ManagedRelative")==hash,"embedded image bytes survive non-plugin edit/save");
            doc=app.Presentations.Open(deck,0,0,-1);doc.Windows.Item(1).ViewType=9;slide=doc.Slides.Item(1);
            picture=slide.Shapes.Item("ManagedRelative");
            Check(Tag(picture,ImageSource.SourceTag)==reference && Tag(picture,ImageSource.HashTag)==hash,"relative source and hash tags survive non-plugin save/reopen");
            Check(Tag(slide.Shapes.Item("ManagedAbsolute"),ImageSource.SourceTag)==absReference,"absolute source tag survives non-plugin save/reopen");
            Check(Tag(slide.Shapes.Item("Duplicated"),ImageSource.SourceTag)==reference,"native duplicate preserves source tag");
            Check(string.Equals(Tag(slide.Shapes.Item("BlockText"),PowerPointSession.BlockIdTag),"collaboration-block",StringComparison.OrdinalIgnoreCase) && (string)slide.Shapes.Item("BlockText").TextFrame.TextRange.Text=="edited without plugin","block tag and collaborator text edit survive");
            locked=slide.Shapes.Item("FastLocked");
            Check(Math.Abs((float)locked.Left-180)<.1 && Tag(locked,PowerPointSession.LockFrameTag)==lockFrame,"without plugin fast-locked shape can move while old lock frame persists");
            session=new PowerPointSession((object)app);session.RestoreLockedGeometry();
            Check(Math.Abs((float)locked.Left-30)<.1,"plugin lock restore reverts collaborator position to old locked frame");
            // This is an ordinary delete-and-insert, not PowerPoint's Change Picture command.
            dynamic old=slide.Shapes.Item("ManagedAbsolute");old.Delete();
            dynamic replacement=slide.Shapes.AddPicture(source,0,-1,220,30,160,120);replacement.Name="ManagedAbsolute";
            Check(string.IsNullOrEmpty(Tag(replacement,ImageSource.SourceTag)),"delete and reinsert creates unlinked picture");
            doc.Save();doc.Close();doc=null;
            string only=Path.Combine(output,"ppt-only");Directory.CreateDirectory(only);string transferred=Path.Combine(only,"project.pptx");File.Copy(deck,transferred);
            Check(!File.Exists(ImageSource.Resolve(transferred,reference)) && Hash(transferred,"ManagedRelative")==hash,"PPT-only transfer loses external source availability but preserves embedded image");
            string bundled=Path.Combine(output,"bundle");Directory.CreateDirectory(Path.Combine(bundled,"project_images"));
            File.Copy(source,Path.Combine(bundled,"project_images","source.png"));string bundledDeck=Path.Combine(bundled,"project.pptx");File.Copy(deck,bundledDeck);
            Check(File.Exists(ImageSource.Resolve(bundledDeck,reference)),"PPT plus same relative folder layout resolves at new location");
            Check(ImageSource.Resolve(bundledDeck,absReference)==source,"absolute path stays tied to originating machine location");
            doc=app.Presentations.Open(transferred,0,0,-1);doc.Windows.Item(1).ViewType=9;session=new PowerPointSession((object)app);
            session.ExportSavedPictures((object)doc);
            var exported=session.LiveEntries(true).First(x=>x.Name=="ManagedRelative");
            Check(File.Exists(ImageSource.Resolve(transferred,exported.Source)),"save export rebuilds missing source from current embedded image");
            // Existing project source is preserved even if the embedded picture content diverged elsewhere.
            // Simulate that situation using native deletion/insertion plus the old metadata, explicitly.
            string foreign=Path.Combine(output,"foreign.png");Picture(foreign,Color.OrangeRed);
            dynamic changed=doc.Slides.Item(1).Shapes.Item("ManagedRelative");string staleSource=Tag(changed,ImageSource.SourceTag),staleHash=Tag(changed,ImageSource.HashTag);changed.Delete();
            dynamic edited=doc.Slides.Item(1).Shapes.AddPicture(foreign,0,-1,30,30,160,120);edited.Name="ManagedRelative";edited.Tags.Add(ImageSource.SourceTag,staleSource);edited.Tags.Add(ImageSource.HashTag,staleHash);
            doc.Save();session.ExportSavedPictures((object)doc);session.InvalidateLive();
            var stale=session.LiveEntries(true).First(x=>x.Name=="ManagedRelative");session.ProbeSource(ImageSource.Resolve(transferred,stale.Source));
            Check(Hash(transferred,"ManagedRelative")!=stale.Hash && session.SourceStatus(transferred,stale)=="상대경로","modeled stale metadata: source status does not detect embedded-content divergence");
            Check(!(bool)addin.Connect,"installed add-in remained disabled during all fixture operations");
            Console.WriteLine("ALL COLLABORATION CHECKS PASSED; app="+(string)app.Version);
        } catch(Exception error) {Console.WriteLine(error);Environment.ExitCode=1;} finally {
            try {
                if(doc!=null){doc.Saved=-1;doc.Close();Marshal.ReleaseComObject(doc);}
                if(addin!=null){addin.Connect=connected;Marshal.ReleaseComObject(addin);}
                if(app!=null){if((int)app.Presentations.Count==0)app.Quit();Marshal.ReleaseComObject(app);}
                Console.WriteLine("PASS restored add-in connection and closed test application");
            }catch(Exception error){Console.WriteLine("CLEANUP FAILED: "+error);Environment.ExitCode=1;}
        }
    }
}
