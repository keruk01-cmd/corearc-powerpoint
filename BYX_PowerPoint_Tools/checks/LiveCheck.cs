using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Drawing;
using System.Windows.Forms;
using System.Xml.Linq;
using Byx.PowerPointTools;

internal static class LiveCheck
{
    static string EmbeddedHash(string file,string key) {
        using(var package=new PresentationPackage(file,false))using(var sha=System.Security.Cryptography.SHA256.Create()) {
            string ext;return BitConverter.ToString(sha.ComputeHash(package.ImageBytes(key,out ext))).Replace("-","");
        }
    }
    static void Assert(bool value, string message) { if (!value) throw new Exception(message); Console.WriteLine("PASS " + message); }
    [STAThread]
    static void Main(string[] args)
    {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        string root = Path.GetFullPath(args[0]);
        string output = Path.GetFullPath(args[1]); Directory.CreateDirectory(output);
        if (Process.GetProcessesByName("POWERPNT").Length != 0) {
            Console.WriteLine("BLOCKED: Close PowerPoint before live checks; existing user sessions must not be reused.");
            Environment.ExitCode=2;return;
        }
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        dynamic doc = null;
        try
        {
            doc = app.Presentations.Open(Path.Combine(root,"checks","Fixture.pptx"), 0, -1, -1);
            doc.SaveAs(Path.Combine(output,"live.pptx"),24);
            doc.Windows.Item(1).Activate();
            doc.Windows.Item(1).ViewType = 9;
            doc.Windows.Item(1).View.GotoSlide(1);
            var session = new PowerPointSession((object)app);
            var entries = session.LiveEntries(true);
            Assert(entries.Count(x => x.Picture) == 2, "only two pictures, text excluded");
            var entry = entries.First(x => x.SlideNumber == 1 && x.Picture);
            dynamic original = session.LiveShape(entry.Key);
            float left=(float)original.Left, top=(float)original.Top, w=(float)original.Width,h=(float)original.Height;
            float cropW=(float)original.PictureFormat.Crop.PictureWidth;
            float cropH=(float)original.PictureFormat.Crop.PictureHeight;
            float cropX=(float)original.PictureFormat.Crop.PictureOffsetX;
            float cropY=(float)original.PictureFormat.Crop.PictureOffsetY;
            int slideId=entry.SlideId;
            original.Select(-1);
            var watch=Stopwatch.StartNew(); session.LockSelection(); watch.Stop();
            Console.WriteLine("Lock ms="+watch.ElapsedMilliseconds);
            Assert(session.LiveEntries(true).Any(x=>x.Key==entry.Key && x.Locked),"fast lock tag");
            original.Select(-1); session.GuardSelection();
            Assert(!session.HasShapeSelection(), "locked selection cleared");
            watch.Restart(); session.Unlock(session.LiveEntries(true).Where(x=>x.Locked).ToList()); watch.Stop();
            Console.WriteLine("Unlock ms="+watch.ElapsedMilliseconds);
            Assert(!session.LiveEntries(true).Any(x=>x.Locked), "unlock immediate");
            watch.Restart(); session.Connect(entry.Key,Path.Combine(root,"checks","Replacement.png"),true); watch.Stop();
            Console.WriteLine("Replace ms="+watch.ElapsedMilliseconds);
            var changed=session.LiveEntries(true).First(x=>x.Picture && x.SlideNumber==1);
            dynamic picture=session.LiveShape(changed.Key);
            Assert(Math.Abs((float)picture.Left-left)<0.1 && Math.Abs((float)picture.Top-top)<0.1 &&
                Math.Abs((float)picture.Width-w)<0.1 && Math.Abs((float)picture.Height-h)<0.1,"frame preserved");
            var replacementAsset=ImageAsset.Read(Path.Combine(root,"checks","Replacement.png"));
            var expectedCrop=PicturePlacement.Fill(w,h,cropW,cropH,cropX,cropY,(double)replacementAsset.Width/replacementAsset.Height);
            Assert(Math.Abs((float)picture.PictureFormat.Crop.PictureWidth-expectedCrop.Width)<0.1 &&
                Math.Abs((float)picture.PictureFormat.Crop.PictureHeight-expectedCrop.Height)<0.1 &&
                Math.Abs((float)picture.PictureFormat.Crop.PictureOffsetX-expectedCrop.OffsetX)<0.1 &&
                Math.Abs((float)picture.PictureFormat.Crop.PictureOffsetY-expectedCrop.OffsetY)<0.1,"ratio and crop placement preserved");
            cropW=(float)picture.PictureFormat.Crop.PictureWidth;
            Assert(changed.Source!=null,"replacement source tag");
            Assert(changed.Name=="Replacement","manual replacement uses source filename without extension");
            Assert(session.SelectedPictureKeys().Contains(changed.Key),"selection identity after replacement");
            using(var thumb=session.Thumbnail(changed)) thumb.Save(Path.Combine(output,"thumbnail.png"));
            doc.Save(); session.ExportSavedPictures((object)doc);
            Assert(Directory.GetFiles(Path.Combine(output,"live_images")).Length==1,"save extracts unmanaged picture without rebasing explicitly linked picture");
            var path=ImageSource.Resolve(Path.Combine(output,"live.pptx"),session.LiveEntries(true).First(x=>x.Picture).Source);
            Assert(File.Exists(path) && string.Equals(path,Path.Combine(root,"checks","Replacement.png"),StringComparison.OrdinalIgnoreCase),"explicit original path survives save");
            using(var package=new PresentationPackage(Path.Combine(output,"live.pptx"),false))
                Assert(package.Items.Where(x=>x.Picture).All(x=>ImageSource.Decode(x.Source).StartsWith("R|")),"relative tags persisted");
            var library=new SymbolLibrary(Path.Combine(output,"library"));
            picture.Select(-1); session.CaptureToLibrary(library,"슬라이드 그림");
            Assert(File.Exists(Path.Combine(output,"library","슬라이드 그림.png")),"selected picture saved as flat PNG");
            watch.Restart(); library.Put("테스트 이미지", "symbol.png",(p,v)=>File.Copy(Path.Combine(root,"checks","Replacement.png"),p)); watch.Stop();
            Console.WriteLine("Image library add ms="+watch.ElapsedMilliseconds);
            Assert(File.Exists(Path.Combine(output,"library","테스트 이미지.png")),"flat named image");
            library.Put("테스트 이미지","symbol.png",(p,v)=>File.Copy(Path.Combine(root,"checks","Replacement.png"),p));
            Assert(library.Read().Count()==3,"duplicate name preserved");
            library.Delete(library.Read().First()); Assert(library.Read().Count()==2,"library delete");
            dynamic text=doc.Slides.Item(1).Shapes.Item(1); text.Select(-1);
            library.Put("편집 가능 텍스트", "symbol.pptx",session.CaptureSymbol);
            Assert(library.Read().Any(x=>x.Native),"editable text symbol saved");
            session.InsertSymbol(library.Read().First(x=>x.Native).File);
            Assert((int)doc.Slides.Item(1).Shapes.Count==3,"editable symbol inserted");
            dynamic slide = doc.Slides.Item(1);
            dynamic box = slide.Shapes.AddShape(1,20,400,70,40);
            dynamic label = slide.Shapes.AddTextbox(1,100,400,90,40); label.TextFrame.TextRange.Text = "그룹 테스트";
            dynamic group = slide.Shapes.Range(new object[] { (string)box.Name,(string)label.Name }).Group();
            group.Select(-1); library.Put("편집 가능 그룹","symbol.pptx",session.CaptureSymbol);
            session.InsertSymbol(library.Read().First(x=>x.Name=="편집 가능 그룹").File);
            Assert((int)doc.Windows.Item(1).Selection.ShapeRange.Item(1).Type==6,"group symbol remains editable group");
            var xml=XDocument.Parse(new AddIn().GetCustomUI(""));
            Assert(xml.Descendants().Any(x=>(string)x.Attribute("onAction")=="AddSymbol"),"context menu symbol action");
            Assert(xml.Descendants().Any(x=>(string)x.Attribute("idMso")=="ContextMenuPicture" && x.Descendants().Any(y=>(string)y.Attribute("onAction")=="ReplacePicture")),"native PowerPoint picture menu has image replacement");
            Assert(!xml.Descendants().Attributes("label").Any(x=>x.Value.Contains("BYX")),"branding removed from UI labels");
            string legacy=Path.Combine(output,"library","old-id"); Directory.CreateDirectory(legacy);
            File.WriteAllText(Path.Combine(legacy,"name.txt"),"이전 이미지");
            File.Copy(Path.Combine(root,"checks","Replacement.png"),Path.Combine(legacy,"symbol.png"));
            Assert(library.Read().Any(x=>x.Name=="이전 이미지" && Path.GetDirectoryName(x.File)==Path.Combine(output,"library")),"legacy library flattened");
            var guid=new Guid("914934C2-5A91-11CF-8700-00AA0060263B"); int events=0;
            Action<object> onSave=delegate(object value) { events++; session.ExportSavedPictures(value); };
            ComEventsHelper.Combine((object)app,guid,2005,onSave);
            try { doc.Save(); Assert(events>0,"save event subscription"); }
            finally { ComEventsHelper.Remove((object)app,guid,2005,onSave); }
            var dispatcher = new Control(); var handle = dispatcher.Handle;
            Action<object> onSelection=delegate(object value) { dispatcher.BeginInvoke((MethodInvoker)delegate { session.GuardSelection(); }); };
            ComEventsHelper.Combine((object)app,guid,2001,onSelection);
            try
            {
                dynamic candidate=doc.Slides.Item(1).Shapes.Item(1); candidate.Select(-1); session.LockSelection();
                candidate.Select(-1);
                for (int wait = 0; wait < 20 && session.HasShapeSelection(); wait++)
                { System.Threading.Thread.Sleep(50); Application.DoEvents(); }
                Assert(!session.HasShapeSelection(),"selection event enforces lock after event dispatch");
                session.Unlock(session.LiveEntries(true).Where(x=>x.Locked).ToList());
            }
            finally { ComEventsHelper.Remove((object)app,guid,2001,onSelection); dispatcher.Dispose(); }
            using(var form=new Form { ClientSize=new Size(445,680) })
            using(var pane=new ToolPane(library) { Dock=DockStyle.Fill })
            {
                form.Controls.Add(pane); pane.Bind(session,Path.Combine(output,"live.pptx")); form.Show();
                pane.ShowTab(1); Application.DoEvents();
                for(int i=0;i<8;i++) { System.Threading.Thread.Sleep(100); Application.DoEvents(); }
                var list=(ListView)typeof(ToolPane).GetField("images",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                doc.Windows.Item(1).View.GotoSlide(2); pane.SyncSelection();
                Assert(list.Items.Cast<ListViewItem>().Where(x=>((ShapeEntry)x.Tag).SlideNumber==2).All(x=>x.BackColor!=Color.White),"current slide rows highlighted");
                var second=session.LiveEntries(true).First(x=>x.Picture && x.SlideNumber==2);
                session.LiveShape(second.Key).Select(-1); pane.SyncSelection();
                Assert(list.SelectedItems.Count==1 && ((ShapeEntry)list.SelectedItems[0].Tag).Key==second.Key,"selected picture row highlighted");
                var pathLabel=(Label)typeof(ToolPane).GetField("imagePath",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                Assert(pathLabel.Text.Contains(Path.GetDirectoryName(ImageSource.Resolve(Path.Combine(output,"live.pptx"),second.Source))),"relative source detail exposes resolved folder");
                using(var bitmap=new Bitmap(445,680)) { pane.DrawToBitmap(bitmap,new Rectangle(0,0,445,680)); bitmap.Save(Path.Combine(output,"image-pane.png")); }
                pane.ShowTab(2); Application.DoEvents();
                using(var bitmap=new Bitmap(445,680)) { pane.DrawToBitmap(bitmap,new Rectangle(0,0,445,680)); bitmap.Save(Path.Combine(output,"symbol-pane.png")); }
                form.Close();
            }
            doc.Slides.Item(1).Export(Path.Combine(output,"slide.png"),"PNG",960,540);
            doc.Windows.Item(1).View.GotoSlide(1);
            var targetEntry = session.LiveEntries(true).First(x => x.Picture && x.SlideNumber == 1);
            string originalHash,filteredHash;
            using (var input = session.PrepareFilter(targetEntry.Key)) {
                originalHash = ImageAsset.Read(input.File).Hash;
                string expected=Path.Combine(output,"expected-filter.png");
                using(var source=Image.FromFile(input.File))using(var result=ImageFilters.Render(source,5,100,Color.CadetBlue))result.Save(expected,System.Drawing.Imaging.ImageFormat.Png);
                filteredHash=ImageAsset.Read(expected).Hash;
                session.ApplyFilter(targetEntry.Key, input, 5, 100, Color.CadetBlue);
            }
            var filtered = session.LiveEntries(true).First(x => x.Filtered);
            Assert(filtered.Source == null, "filtered picture disconnected from automatic source refresh");
            dynamic filteredShape = session.LiveShape(filtered.Key);
            string rendered=Path.Combine(output,"filtered-render.png");filteredShape.Export(rendered,2);
            using(var renderedImage=new Bitmap(rendered)) {
                bool visiblePixel=false,grayPixels=true;
                for(int y=renderedImage.Height/10;y<renderedImage.Height*9/10;y+=3)for(int x=renderedImage.Width/10;x<renderedImage.Width*9/10;x+=3) {
                    var p=renderedImage.GetPixel(x,y);if(p.A<128)continue;visiblePixel=true;
                    if(Math.Abs(p.R-p.G)>3 || Math.Abs(p.G-p.B)>3)grayPixels=false;
                }
                Assert(visiblePixel && grayPixels,"PowerPoint rendered picture visibly contains grayscale filter");
            }
            Assert(Math.Abs((float)filteredShape.Left-left)<0.1 && Math.Abs((float)filteredShape.Width-w)<0.1 &&
                Math.Abs((float)filteredShape.PictureFormat.Crop.PictureWidth-cropW)<0.1, "filter frame and crop preserved");
            doc.Save(); session.ExportSavedPictures((object)doc);
            Assert(EmbeddedHash(Path.Combine(output,"live.pptx"),filtered.Key)==filteredHash,"saved PPT embeds filtered pixels, not original pixels");
            session.CloseThumbnailCache();doc.Close();Marshal.ReleaseComObject((object)doc);
            doc=app.Presentations.Open(Path.Combine(output,"live.pptx"),0,0,-1);
            session=new PowerPointSession((object)app);
            Assert(session.LiveEntries(true).Any(x=>x.Key==filtered.Key && x.Filtered),"filter metadata survives close and reopen");
            session.RefreshImages(session.LiveEntries(true),true);doc.Save();
            Assert(EmbeddedHash(Path.Combine(output,"live.pptx"),filtered.Key)==filteredHash,"filter pixels survive reopen and automatic refresh");
            Assert(session.LiveEntries(true).First(x=>x.Filtered).Source == null, "save extraction does not relink filter output");
            using (var input = session.PrepareFilter(filtered.Key)) {
                Assert(ImageAsset.Read(input.File).Hash == originalHash, "repeated filters use original bytes");
                Assert(input.KnownSettings && input.Kind==5 && input.Amount==100 && input.Tint.ToArgb()==Color.CadetBlue.ToArgb(),"filter settings survive save and reopen");
                using(var dialog=new FilterDialog(input))Assert(dialog.Kind==5 && dialog.Amount==100 && dialog.Tint.ToArgb()==Color.CadetBlue.ToArgb(),"reopened filter dialog restores saved settings");
            }
            session.RestoreFilter(filtered.Key);
            var restored = session.LiveEntries(true).First(x=>x.Picture && x.SlideNumber==1);
            Assert(!restored.Filtered && restored.Source != null, "restore reinstates original connection");
            using (var input = session.PrepareFilter(restored.Key)) Assert(ImageAsset.Read(input.File).Hash == originalHash, "restore reproduces original embedded bytes");
            string template = Path.Combine(output, "template.pptx"); doc.SaveCopyAs(template,24);
            byte[] templateBytes = File.ReadAllBytes(template);
            session.TemplatePreview(template, Path.Combine(output,"template-preview.png"));
            session.OpenTemplate(template);
            dynamic newDoc = app.ActivePresentation;
            Assert((string)newDoc.Path == "" && (int)newDoc.Slides.Count == (int)doc.Slides.Count, "template opens as unsaved copy");
            newDoc.Saved=-1; newDoc.Close(); Marshal.ReleaseComObject((object)newDoc);
            Assert(templateBytes.SequenceEqual(File.ReadAllBytes(template)), "template source unchanged");
            doc.Windows.Item(1).Activate();
            var templateLibrary = new SymbolLibrary(Path.Combine(output,"templates"), true);
            templateLibrary.Put("테스트 양식", "template.pptx", (file, thumb) => { File.Copy(template,file); session.TemplatePreview(file,thumb); });
            string potx = Path.Combine(output,"template.potx"); doc.SaveCopyAs(potx,26);
            templateLibrary.Put("POTX 양식", "template.potx", (file, thumb) => { File.Copy(potx,file); session.TemplatePreview(file,thumb); });
            session.OpenTemplate(potx);
            dynamic fromPotx = app.ActivePresentation;
            Assert((string)fromPotx.Path == "", "POTX opens as unsaved presentation");
            fromPotx.Saved=-1; fromPotx.Close(); Marshal.ReleaseComObject((object)fromPotx);
            doc.Windows.Item(1).Activate();
            var modernLibrary=new SymbolLibrary(Path.Combine(root,"assets-v2"));
            var modern=modernLibrary.Read().ToList();
            var windowIdentity=PowerPointSession.WindowIdentity((object)app.ActiveWindow);
            Assert(Enumerable.Range(0,100).All(i=>PowerPointSession.WindowIdentity((object)doc.Windows.Item(1))==windowIdentity),"stable document window identity across 100 lookups");
            session.InsertLibraryItem(modern.First(x=>x.Kind=="badge"),Color.Red,Color.White,"12");
            dynamic badge=app.ActiveWindow.Selection.ShapeRange.Item(1);
            Assert((string)badge.TextFrame.TextRange.Text=="12","badge is native editable text");
            badge.TextFrame.TextRange.Text="25";
            session.RecolorSelectedArtwork(Color.Blue,Color.White);
            Assert((string)badge.TextFrame.TextRange.Text=="25","badge recolor preserves edited number");
            session.InsertLibraryItemAt(modern.First(x=>x.Kind=="icon" && x.Style=="tabler"),Color.Blue,Color.White,"",new PointF(.25f,.75f));
            dynamic positioned=app.ActiveWindow.Selection.ShapeRange;
            Assert(Math.Abs((float)positioned.Left+(float)positioned.Width/2-(float)doc.PageSetup.SlideWidth*.25f)<.1f &&
                Math.Abs((float)positioned.Top+(float)positioned.Height/2-(float)doc.PageSetup.SlideHeight*.75f)<.1f,"icon center matches chosen slide position");
            session.InsertLibraryItemAt(modern.First(x=>x.Kind=="badge"),Color.Blue,Color.White,"42",new PointF(.7f,.3f));
            positioned=app.ActiveWindow.Selection.ShapeRange;
            Assert(Math.Abs((float)positioned.Left+(float)positioned.Width/2-(float)doc.PageSetup.SlideWidth*.7f)<.1f,"editable badge supports chosen position");
            session.InsertLibraryItem(modern.First(x=>x.Kind=="cover" && x.Style=="split"),Color.Red,Color.White,"");
            dynamic cover=app.ActiveWindow.Selection.ShapeRange.Item(1);
            Assert((int)cover.Type==6,"cover consists of editable grouped shapes");
            session.RecolorSelectedArtwork(Color.Blue,Color.Beige);
            Assert((int)cover.GroupItems.Item(1).Fill.ForeColor.RGB==ArtworkColor.Office(Color.Beige),"cover background recolors independently");
            foreach(string iconStyle in new[]{"tabler","lucide"}) {
            var icon=modern.First(x=>x.Kind=="icon" && x.Style==iconStyle);string iconHash=ImageAsset.Read(icon.File).Hash;
            string expectedIcon=Path.Combine(output,"expected-icon-"+iconStyle+".png");
            using(var source=Image.FromFile(icon.File))using(var result=ArtworkColor.Recolor(source,Color.Blue))result.Save(expectedIcon,System.Drawing.Imaging.ImageFormat.Png);
            session.InsertLibraryItem(icon,Color.Red,Color.White,"");
            dynamic iconShape=app.ActiveWindow.Selection.ShapeRange.Item(1);float iconLeft=(float)iconShape.Left;
            session.RecolorSelectedArtwork(Color.Blue,Color.White);
            dynamic recoloredIcon=app.ActiveWindow.Selection.ShapeRange.Item(1);
            Assert(Math.Abs((float)recoloredIcon.Left-iconLeft)<.1 && ImageAsset.Read(icon.File).Hash==iconHash,"icon recolor preserves position and library source");
            doc.Save();
            string iconKey=session.CurrentSlideId()+":"+(int)recoloredIcon.Id;
            Assert(EmbeddedHash(Path.Combine(output,"live.pptx"),iconKey)==ImageAsset.Read(expectedIcon).Hash,"recolored icon pixels persist in saved PPT");
            }
            using(var form=new Form { ClientSize=new Size(445,680) })
            using(var pane=new ToolPane(modernLibrary, templateLibrary) { Dock=DockStyle.Fill }) {
                form.Controls.Add(pane); pane.Bind(session,Path.Combine(output,"live.pptx")); form.Show(); pane.ShowTab(2); Application.DoEvents();
                pane.ShowTab(0);
                dynamic lockTarget=doc.Slides.Item(doc.Windows.Item(1).View.Slide.SlideIndex).Shapes.AddShape(1,15,15,25,25);
                lockTarget.Select(-1);pane.LockSelection();
                var lockRows=(ListView)typeof(ToolPane).GetField("locks",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                Assert(lockRows.Items.Cast<ListViewItem>().Any(x=>((ShapeEntry)x.Tag).ShapeId==(int)lockTarget.Id),"locking updates list immediately without idle timer");
                foreach(ListViewItem row in lockRows.Items)row.Selected=((ShapeEntry)row.Tag).ShapeId==(int)lockTarget.Id;
                pane.UnlockSelected(false);
                Assert(session.HasShapeSelection() && (int)app.ActiveWindow.Selection.ShapeRange.Item(1).Id==(int)lockTarget.Id,"unified unlock selects ordinary shape for editing");
                pane.ShowTab(1);Application.DoEvents();
                int beforeCopy=pane.CurrentEntries.Count;
                dynamic duplicate=doc.Slides.Item(1).Duplicate();
                Assert(session.ObserveSlideCount(),"slide duplicate invalidates cached list before idle timeout");
                pane.RefreshState(false);
                Assert(pane.CurrentEntries.Count>beforeCopy,"copied slide pictures appear without manual refresh");
                duplicate.Delete();
                Assert(session.ObserveSlideCount(),"slide deletion invalidates cached list immediately");
                pane.RefreshState(false);
                Assert(pane.CurrentEntries.Count==beforeCopy,"deleted slide pictures leave list automatically");
                var imageRows=(ListView)typeof(ToolPane).GetField("images",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                var load=typeof(ToolPane).GetMethod("LoadNextThumbnail",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic);
                for(int i=0;i<10;i++)load.Invoke(pane,null);
                Application.DoEvents();
                using(var paint=new PaintWatch(imageRows.Handle)) {
                    var first=imageRows.Items[0];
                    for(int i=0;i<10;i++){pane.RefreshState(false);load.Invoke(pane,null);Application.DoEvents();}
                    Assert(object.ReferenceEquals(first,imageRows.Items[0]),"unchanged monitoring preserves image list rows");
                    Assert(paint.Count==0,"idle thumbnail checks do not repaint image list");
                }
                pane.ShowTab(2);Application.DoEvents();
                var symbolList=(ListView)typeof(ToolPane).GetField("symbols",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                Assert(symbolList.Items.Count>100 && symbolList.Items.Cast<ListViewItem>().Where(x=>((SymbolItem)x.Tag).Kind=="icon").All(x=>((SymbolItem)x.Tag).Style=="tabler"), "initial symbol tab shows the modern default pack");
                using(var bitmap=new Bitmap(445,680)) { pane.DrawToBitmap(bitmap,new Rectangle(0,0,445,680)); bitmap.Save(Path.Combine(output,"new-symbol-pane.png")); }
                var search=(TextBox)typeof(ToolPane).GetField("symbolSearch",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                search.Text="인포"; Application.DoEvents();
                Assert(symbolList.Items.Count == 1, "live Korean synonym search shows one icon concept");
                symbolList.Items[0].Selected = true; Application.DoEvents();
                using(var bitmap=new Bitmap(445,680)) { pane.DrawToBitmap(bitmap,new Rectangle(0,0,445,680)); bitmap.Save(Path.Combine(output,"symbol-search.png")); }
                pane.ShowTab(3); Application.DoEvents();
                var templateRows=(ListView)typeof(ToolPane).GetField("templateList",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic).GetValue(pane);
                Assert(templateRows.Items.Count == 2, "PPTX and POTX template list and thumbnails");
                using(var bitmap=new Bitmap(445,680)) { pane.DrawToBitmap(bitmap,new Rectangle(0,0,445,680)); bitmap.Save(Path.Combine(output,"template-pane.png")); }
                form.Close();
            }
            using (var dialog = new FilterDialog(Path.Combine(root,"checks","Replacement.png"))) {
                dialog.Show(); Application.DoEvents();
                using(var bitmap = new Bitmap(dialog.Width,dialog.Height)) { dialog.DrawToBitmap(bitmap,new Rectangle(0,0,dialog.Width,dialog.Height)); bitmap.Save(Path.Combine(output,"filter-dialog.png")); }
                dialog.Close();
            }
            string named=Path.Combine(output,"named-image.png");File.Copy(Path.Combine(root,"checks","Replacement.png"),named);
            session.InsertManaged(named,true);
            dynamic namedShape=app.ActiveWindow.Selection.ShapeRange.Item(1);
            Assert((string)namedShape.Name=="named-image","managed file insertion preserves source filename");
            string namedKey=session.CurrentSlideId()+":"+(int)namedShape.Id;
            using(var changedSource=new Bitmap(70,50)){using(var g=Graphics.FromImage(changedSource))g.Clear(Color.Magenta);changedSource.Save(named,System.Drawing.Imaging.ImageFormat.Png);}
            var sourceEntries=session.LiveEntries(true);
            for(int i=0;i<sourceEntries.Count;i++)session.CheckSourceChanges(sourceEntries);
            Assert(!session.Auto && session.SourceStatus(Path.Combine(output,"live.pptx"),sourceEntries.First(x=>x.Key==namedKey))=="업데이트 필요","relative source change is flagged with automatic replacement disabled");
            int progressCount=0, lastProgress=-1;
            session.RefreshProgress += delegate(int percent,string message) {
                if(percent>=0) { Assert(percent>=lastProgress,"refresh percentage is monotonic"); lastProgress=percent;progressCount++; }
            };
            int activeSlide=session.CurrentSlideId();
            session.RefreshImages(sourceEntries.Where(x=>x.Key==namedKey).ToList(),false);
            Assert(progressCount>=3 && lastProgress==100 && !session.Busy,"refresh reports completion and clears busy guard");
            Assert(session.CurrentSlideId()==activeSlide,"refresh does not navigate between slides");
            var updatedEntry=session.LiveEntries(true).Single(x=>x.Name=="named-image");
            Assert(updatedEntry.Hash==ImageAsset.Read(named).Hash,"refresh embeds changed source");
            string unchangedKey=updatedEntry.Key;
            lastProgress=-1;session.RefreshImages(new[]{updatedEntry},false);
            Assert(session.LiveEntries(true).Any(x=>x.Key==unchangedKey),"unchanged refresh retains picture identity");
            File.Delete(named);lastProgress=-1;session.RefreshImages(new[]{updatedEntry},false);
            Assert(session.Notice.Contains("원본 없음 1") && !session.Busy,"missing source is counted and original remains");
            string priorNotice=session.Notice;
            updatedEntry.Source=ImageSource.Encode(Path.Combine(output,"live.pptx"),@"\\corearc-test-offline\share\image.png",false);
            session.RefreshImages(new[]{updatedEntry},true);
            Assert(session.Notice==priorNotice && !session.Busy,"automatic refresh defers network sources without false failure");
            string oldFolder=Path.Combine(output,"old-sources"),newFolder=Path.Combine(output,"new-sources");
            Directory.CreateDirectory(oldFolder);Directory.CreateDirectory(newFolder);
            foreach(string filename in new[]{"anchor.png","sibling.png","same.png"})File.Copy(Path.Combine(root,"checks","Replacement.png"),Path.Combine(oldFolder,filename));
            using(var b=new Bitmap(40,70)){using(var g=Graphics.FromImage(b))g.Clear(Color.Blue);b.Save(Path.Combine(oldFolder,"sibling.png"));}
            foreach(string filename in new[]{"anchor-new.png","sibling.png"})using(var b=new Bitmap(60,120)){using(var g=Graphics.FromImage(b))g.Clear(Color.Lime);b.Save(Path.Combine(newFolder,filename));}
            File.Copy(Path.Combine(oldFolder,"same.png"),Path.Combine(newFolder,"same.png"));
            var folderKeys=new System.Collections.Generic.List<string>();
            foreach(string filename in new[]{"anchor.png","sibling.png","same.png","anchor.png"}){
                session.InsertManaged(Path.Combine(oldFolder,filename),true);folderKeys.Add(session.SelectedPictureKeys().Single());
            }
            dynamic unlinked=app.ActiveWindow.View.Slide.Shapes.AddPicture(Path.Combine(oldFolder,"anchor.png"),0,-1,20,20,100,80);
            string unlinkedKey=session.CurrentSlideId()+":"+(int)unlinked.Id;
            session.InvalidateLive();
            lastProgress=-1;session.ConnectWithRelated(folderKeys[0],Path.Combine(newFolder,"anchor-new.png"),true);
            var folderEntries=session.LiveEntries(true);
            Assert(folderEntries.Count(x=>ImageSource.Resolve(Path.Combine(output,"live.pptx"),x.Source)==Path.Combine(newFolder,"anchor-new.png"))>=4,"same source, identical bytes and unlinked embedded duplicates update together");
            Assert(folderEntries.Single(x=>x.Key==folderKeys[1]).Hash==ImageAsset.Read(Path.Combine(oldFolder,"sibling.png")).Hash && ImageSource.Resolve(Path.Combine(output,"live.pptx"),folderEntries.Single(x=>x.Key==folderKeys[1]).Source)==Path.Combine(oldFolder,"sibling.png"),"different picture in same folder is untouched by manual replacement");
            app.CommandBars.ExecuteMso("Undo");Application.DoEvents();session.InvalidateLive();
            Assert(ImageSource.Resolve(Path.Combine(output,"live.pptx"),session.LiveEntries(true).Single(x=>x.Key==folderKeys[0]).Source)==Path.Combine(oldFolder,"anchor.png"),"one Undo restores anchor source before replacement");
            string undoFile=Path.Combine(output,"undo.pptx");doc.SaveCopyAs(undoFile,24);
            Assert(new[]{folderKeys[0],folderKeys[2],folderKeys[3],unlinkedKey}.All(k=>EmbeddedHash(undoFile,k)==ImageAsset.Read(Path.Combine(oldFolder,"anchor.png")).Hash),"one Undo restores all duplicate image bytes together");
            lastProgress=-1;session.ConnectWithRelated(folderKeys[0],Path.Combine(newFolder,"anchor-new.png"),true);
            folderEntries=session.LiveEntries(true);
            lastProgress=-1;session.RepairImageFolder(folderEntries.Single(x=>x.Key==folderKeys[1]),newFolder);
            Assert(session.LiveEntries(true).Single(x=>x.Name=="sibling").Hash==ImageAsset.Read(Path.Combine(newFolder,"sibling.png")).Hash,"explicit folder recovery still updates moved source");
            Assert(session.CurrentSlideId()==activeSlide,"related updates restore active slide");
            Console.WriteLine("ALL LIVE CHECKS PASSED");
        }
        catch(Exception error) { Console.WriteLine("FAIL: " + error); Environment.ExitCode = 1; }
        finally
        {
            try
            {
                if(doc!=null) { doc.Saved=-1; doc.Close(); }
                // Never quit if another document was opened during the test.
                if ((int)app.Presentations.Count == 0) app.Quit();
                else { Console.WriteLine("Cleanup: other presentations remain; PowerPoint was left open."); Environment.ExitCode = 1; }
            }
            catch(Exception error) { Console.WriteLine("Cleanup failed: " + error.Message); Environment.ExitCode = 1; }
            finally
            {
                if (doc != null && Marshal.IsComObject((object)doc)) Marshal.ReleaseComObject((object)doc);
                Marshal.ReleaseComObject((object)app);
            }
        }
    }
    private sealed class PaintWatch : NativeWindow,IDisposable {
        internal int Count;
        internal PaintWatch(IntPtr handle){AssignHandle(handle);}
        protected override void WndProc(ref Message message){if(message.Msg==15)Count++;base.WndProc(ref message);}
        public void Dispose(){ReleaseHandle();}
    }
}
