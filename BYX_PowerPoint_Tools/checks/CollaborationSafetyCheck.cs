using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Byx.PowerPointTools;

internal static class CollaborationSafetyCheck {
    static void Check(bool value,string text){if(!value)throw new Exception(text);Console.WriteLine("PASS "+text);}
    static void WriteImage(string file,Color color){using(var b=new Bitmap(80,60)){using(var g=Graphics.FromImage(b))g.Clear(color);b.Save(file,System.Drawing.Imaging.ImageFormat.Png);}}
    static string Tag(dynamic shape,string name){return (string)shape.Tags.Item(name);}
    static string Hash(string file,string name){using(var p=new PresentationPackage(file,false)){string ext;var e=p.Items.First(x=>x.Name==name);return PowerPointSession.ContentDigest(p.ImageBytes(e.Key,out ext));}}
    static ShapeEntry Entry(PowerPointSession session,string name){return session.LiveEntries(true).First(x=>x.Name==name);}
    static object AddPicture(object slideValue,string file,string name,string reference,string baseline) {
        dynamic slide=slideValue,p=slide.Shapes.AddPicture(file,0,-1,30,30,160,120);p.Name=name;
        if(reference!=null)p.Tags.Add(ImageSource.SourceTag,reference);
        if(baseline!=null)p.Tags.Add(ImageSource.HashTag,baseline);
        return (object)p;
    }
    [STAThread] static void Main(string[] args) {
        if(Process.GetProcessesByName("POWERPNT").Length!=0)throw new InvalidOperationException("PowerPoint must be closed before tests.");
        string output=Path.GetFullPath(args[0]);Directory.CreateDirectory(output);
        string original=Path.Combine(output,"original.png"),edited=Path.Combine(output,"edited.png"),future=Path.Combine(output,"future.png");
        WriteImage(original,Color.Blue);WriteImage(edited,Color.OrangeRed);WriteImage(future,Color.LimeGreen);
        string originalHash=ImageAsset.Read(original).Hash,editedHash=ImageAsset.Read(edited).Hash,futureHash=ImageAsset.Read(future).Hash;
        string deck=Path.Combine(output,"handoff.pptx"),reference=ImageSource.Encode(deck,original,true);
        dynamic app=null,doc=null,keeper=null;
        var completed=new System.Collections.Generic.List<object>();
        try {
            app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
            Check(!(bool)app.COMAddIns.Item("BYX.PowerPointTools").Connect,"test starts without loading/unloading installed add-in");
            keeper=app.Presentations.Add(0); // Keep Office alive across last-visible-document round trips.
            doc=app.Presentations.Add(-1);dynamic slide=doc.Slides.Add(1,12);doc.Windows.Item(1).ViewType=9;
            dynamic locked=slide.Shapes.AddShape(1,30,220,80,40);locked.Name="Locked";locked.Select(-1);
            var session=new PowerPointSession((object)app);session.LockSelection();session.RestoreLockedGeometry();
            locked.Left=180;session.RestoreLockedGeometry();Check(Math.Abs((float)locked.Left-30)<.1,"same-session dragging is still prevented");
            doc.SaveAs(deck,24);doc.Close();doc=null;
            doc=app.Presentations.Open(deck,0,0,-1);doc.Windows.Item(1).ViewType=9;doc.Slides.Item(1).Shapes.Item("Locked").Left=180;doc.Save();doc.Close();doc=null;
            doc=app.Presentations.Open(deck,0,0,-1);doc.Windows.Item(1).ViewType=9;slide=doc.Slides.Item(1);
            session.RestoreLockedGeometry();locked=slide.Shapes.Item("Locked");
            Check(Math.Abs((float)locked.Left-180)<.1 && Tag(locked,PowerPointSession.FastLockTag)=="1","same session reopening accepts collaborator position and keeps lock");
            locked.Left=250;session.RestoreLockedGeometry();Check(Math.Abs((float)locked.Left-180)<.1,"new accepted position becomes lock baseline");
            AddPicture((object)slide,edited,"ChangedOnOpen",reference,originalHash);
            AddPicture((object)slide,original,"Unchanged",reference,originalHash);
            AddPicture((object)slide,edited,"UnknownBaseline",reference,null);
            doc.Save();
            var beforeList=File.ReadAllBytes(deck);
            var readOnlyList=session.LiveEntries(true,false,false);
            Check((int)doc.Saved!=0 && Tag(slide.Shapes.Item("ChangedOnOpen"),ImageSource.SourceTag)==reference && File.ReadAllBytes(deck).SequenceEqual(beforeList),"list-only refresh does not modify tags, embedded pixels, or saved file");
            ShapeEntry changed=Entry(session,"ChangedOnOpen"),unknown=Entry(session,"UnknownBaseline");
            Check(changed.ExternalEdit && changed.Source==null && unknown.ExternalEdit,"open/read detects changed or unverifiable picture and disables old link");
            Check(session.SourceStatus(deck,changed).Contains("PPT 편집 보존"),"image manager reports protected document edits");
            doc.Save();session.RefreshImages(new[]{changed,unknown},false);session.RefreshImages(new[]{changed,unknown},true);
            session.ExportSavedPictures((object)doc);doc.Save();
            Check(Hash(deck,"ChangedOnOpen")==editedHash && Hash(deck,"UnknownBaseline")==editedHash,"manual refresh automatic refresh and save never revert protected pictures");
            // Saving directly, before the pane or LiveEntries sees a modified picture.
            AddPicture((object)slide,edited,"ChangedAtSave",reference,originalHash);doc.Save();session.ExportSavedPictures((object)doc);
            Check(Tag(slide.Shapes.Item("ChangedAtSave"),ImageSource.SourceTag)=="" && Hash(deck,"ChangedAtSave")==editedHash,"save event alone catches stale source metadata without reverting content");
            // Same source path must not make a collaborator edit a related-replacement target.
            var stable=Entry(session,"Unchanged");doc.Save();session.ConnectWithRelated(stable.Key,future,true);doc.Save();
            Check(Hash(deck,"ChangedOnOpen")==editedHash && Hash(deck,"ChangedAtSave")==editedHash && Hash(deck,"future")==futureHash,"related replacement excludes externally edited pictures");
            // An unchanged embedded baseline still permits the user's normal source update.
            AddPicture((object)slide,original,"NormalUpdate",reference,originalHash);doc.Save();var normal=Entry(session,"NormalUpdate");
            File.Copy(future,original,true);session.RefreshImages(new[]{normal},false);doc.Save();
            Check(Hash(deck,"NormalUpdate")==futureHash,"normal verified source updates still work");
            // Unsaved picture edits must also be inspected instead of trusting the last saved PPT.
            AddPicture((object)slide,edited,"UnsavedEdit",reference,originalHash);session.InvalidateLive();
            var unsaved=Entry(session,"UnsavedEdit");session.RefreshImages(new[]{unsaved},false);doc.Save();
            Check(Hash(deck,"UnsavedEdit")==editedHash && Entry(session,"UnsavedEdit").ExternalEdit,"unsaved picture change is protected before refresh");
            // Explicit folder repair cannot bypass the content guard.
            AddPicture((object)slide,edited,"FolderRepair",reference,originalHash);session.InvalidateLive();var repair=Entry(session,"FolderRepair");
            session.RepairImageFolder(repair,output);doc.Save();Check(Hash(deck,"FolderRepair")==editedHash,"folder repair cannot restore stale source over collaborator edit");
            // A group member is checked by its actual current bytes too.
            dynamic gp=AddPicture((object)slide,edited,"GroupChanged",reference,originalHash),box=slide.Shapes.AddShape(1,250,50,20,20);
            slide.Shapes.Range(new object[]{(string)gp.Name,(string)box.Name}).Group();session.InvalidateLive();
            var grouped=Entry(session,"GroupChanged");session.RefreshImages(new[]{grouped},false);doc.Save();
            Check(Hash(deck,"GroupChanged")==editedHash && Entry(session,"GroupChanged").ExternalEdit,"group picture edits are protected");
            // Users may deliberately establish a new link; old links are never silently revived.
            changed=Entry(session,"ChangedOnOpen");session.EditImageSource(changed.Key,future,false);doc.Save();session.ExportSavedPictures((object)doc);
            Check(ImageSource.Decode(Entry(session,"ChangedOnOpen").Source).StartsWith("A|"),"explicit absolute path survives save without rebasing");
            Check(Hash(deck,"ChangedOnOpen")==editedHash,"editing a path does not change current image");
            session.RefreshImages(new[]{Entry(session,"ChangedOnOpen")},false);doc.Save();Check(Hash(deck,"ChangedOnOpen")==futureHash,"explicitly relinked picture can be refreshed intentionally");
            Check(session.BlockAuto,"block auto propagation uses fresh session baselines for returned documents");
            completed.Add((object)doc);doc=null;

            // Filter archive travels inside the PPTX across a non-plugin save and folder-only transfer.
            string filterDeck=Path.Combine(output,"filters.pptx");
            doc=app.Presentations.Add(-1);slide=doc.Slides.Add(1,12);doc.Windows.Item(1).ViewType=9;
            AddPicture((object)slide,edited,"FilterPicture",null,null);doc.SaveAs(filterDeck,24);
            session=new PowerPointSession((object)app);var filter=Entry(session,"FilterPicture");
            using(var input=session.PrepareFilter(filter.Key))session.ApplyFilter(filter.Key,input,5,100,Color.Black);
            doc.Save();filter=Entry(session,"FilterPicture");string filteredHash=Hash(filterDeck,"FilterPicture");
            Check(filteredHash!=editedHash && Tag(session.LiveShape(filter.Key),PowerPointSession.FilterEmbedded)==editedHash,"filter original stored inside PPT with content hash");
            doc.Close();doc=null;
            string transfer=Path.Combine(output,"filter-transfer");Directory.CreateDirectory(transfer);string received=Path.Combine(transfer,"filters.pptx");File.Copy(filterDeck,received);
            doc=app.Presentations.Open(received,0,0,-1);doc.Windows.Item(1).ViewType=9;
            doc.Slides.Item(1).Shapes.AddTextbox(1,300,20,100,30).TextFrame.TextRange.Text="collaborator edit";doc.Save();doc.Close();doc=null;
            doc=app.Presentations.Open(received,0,0,-1);doc.Windows.Item(1).ViewType=9;session=new PowerPointSession((object)app);filter=Entry(session,"FilterPicture");
            Check(!Directory.Exists(Path.Combine(transfer,"filters_images")),"received PPT has no external filter-original folder");
            using(var input=session.PrepareFilter(filter.Key))Check(input.ExistingFilter && ImageAsset.Read(input.File).Hash==editedHash,"embedded filter original survives no-plugin save and PPT-only transfer");
            session.RestoreFilter(filter.Key);doc.Save();Check(Hash(received,"FilterPicture")==editedHash,"filter restoration succeeds from PPT alone");
            filter=Entry(session,"FilterPicture");using(var input=session.PrepareFilter(filter.Key))session.ApplyFilter(filter.Key,input,5,100,Color.Black);doc.Save();
            filter=Entry(session,"FilterPicture");dynamic old=session.LiveShape(filter.Key);
            var tags=new System.Collections.Generic.Dictionary<string,string>();for(int i=1;i<=(int)old.Tags.Count;i++)tags[(string)old.Tags.Name(i)]=(string)old.Tags.Value(i);
            old.Delete();dynamic newPicture=AddPicture((object)doc.Slides.Item(1),future,"FilterPicture",null,null);foreach(var pair in tags)newPicture.Tags.Add(pair.Key,pair.Value);doc.Save();
            string filterKey=(int)doc.Slides.Item(1).SlideID+":"+(int)newPicture.Id;bool refused=false;
            try{session.RestoreFilter(filterKey);}catch(InvalidOperationException){refused=true;}
            doc.Save();Check(refused && Hash(received,"FilterPicture")==futureHash,"changed filtered picture cannot be restored to obsolete filter original");
            doc.Close();doc=null;

            // Upgrade an existing sidecar-backed filter while its original still exists.
            string legacyDeck=Path.Combine(output,"legacy.pptx"),legacyFolder=Path.Combine(output,"legacy_images","filter-originals");Directory.CreateDirectory(legacyFolder);
            string legacyOriginal=Path.Combine(legacyFolder,editedHash+".png");File.Copy(edited,legacyOriginal);
            doc=app.Presentations.Add(-1);slide=doc.Slides.Add(1,12);doc.Windows.Item(1).ViewType=9;
            dynamic legacy=AddPicture((object)slide,future,"Legacy",null,futureHash);legacy.Tags.Add(PowerPointSession.FilterOriginal,ImageSource.Encode(legacyDeck,legacyOriginal,true));legacy.Tags.Add("PPTTOOLS_NO_EXPORT","1");
            doc.SaveAs(legacyDeck,24);session=new PowerPointSession((object)app);session.ExportOnSave=false;session.ExportSavedPictures((object)doc);
            Check(Tag(legacy,PowerPointSession.FilterEmbedded)==editedHash,"saving migrates a verified legacy filter original into PPT");
            var legacyEntry=Entry(session,"Legacy");
            dynamic parts=doc.CustomXMLParts.SelectByNamespace("urn:corearc:powerpoint:filter-originals:v1");
            var corrupt=System.Xml.Linq.XDocument.Parse((string)parts.Item(1).XML);corrupt.Root.Value=Convert.ToBase64String(File.ReadAllBytes(future));parts.Item(1).Delete();doc.CustomXMLParts.Add(corrupt.ToString(),Type.Missing);
            bool archiveRefused=false;try{session.RestoreFilter(legacyEntry.Key);}catch(InvalidDataException){archiveRefused=true;}
            doc.Save();Check(archiveRefused && Hash(legacyDeck,"Legacy")==futureHash,"corrupt embedded filter backup cannot replace the current picture");
            doc.Save();Console.WriteLine("ALL COLLABORATION SAFETY CHECKS PASSED; Office "+(string)app.Version);
        } catch(Exception error){Console.WriteLine(error);Environment.ExitCode=1;}
        finally {
            try {
                if(doc!=null){doc.Saved=-1;doc.Close();}
                foreach(dynamic finished in completed){finished.Saved=-1;finished.Close();}
                if(keeper!=null){keeper.Saved=-1;keeper.Close();}
                if(app!=null && (int)app.Presentations.Count==0)app.Quit();
            }catch(Exception error){Console.WriteLine("Cleanup: "+error.Message);Environment.ExitCode=1;}
        }
    }
}
