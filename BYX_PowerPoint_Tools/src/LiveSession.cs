using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    internal sealed partial class PowerPointSession
    {
        internal const string FastLockTag = "PPTTOOLS_SELECTION_LOCK";
        private IList<ShapeEntry> liveCache;
        private string liveDeck;
        private int liveSlideCount;
        private DateTime liveScan;
        internal bool LiveScanDue {get{return liveCache==null || (DateTime.UtcNow-liveScan).TotalSeconds>=8;}}
        private bool guarding, exporting;
        private PresentationPackage thumbnailPackage;
        private string thumbnailPackageStamp;
        internal void CloseThumbnailCache() { if(thumbnailPackage!=null) thumbnailPackage.Dispose(); thumbnailPackage=null; thumbnailPackageStamp=null; }
        public bool ExportOnSave = true;
        public int Revision { get; private set; }
        public void InvalidateLive() { liveCache = null; Revision++; }
        // Slide copy/delete must not wait for the eight-second content cache or idle gate.
        // Keep existing thumbnails: a slide-count change does not change their pixels.
        internal bool ObserveSlideCount() {
            if(liveCache==null)return false;
            dynamic window=Window();
            if(window==null || (Deck((object)window)??"")!=liveDeck)return false;
            if((int)window.Presentation.Slides.Count==liveSlideCount)return false;
            liveCache=null;
            return true;
        }

        internal dynamic LiveShape(string key)
        {
            var parts = key.Split(':');
            dynamic slide = Window().Presentation.Slides.FindBySlideID(int.Parse(parts[0]));
            dynamic shape = FindShape((object)slide.Shapes, int.Parse(parts[1]));
            if (shape == null) throw new InvalidOperationException("개체가 삭제되었습니다. 목록을 새로고침하세요.");
            return shape;
        }

        public IList<ShapeEntry> LiveEntries(bool force, bool reportProgress = false, bool inspectSaved = true)
        {
            dynamic window = Window();
            if (window == null) return new List<ShapeEntry>();
            string path = Deck((object)window) ?? "";
            if (!force && liveCache != null && path == liveDeck && (DateTime.UtcNow - liveScan).TotalSeconds < 8)
                return liveCache;
            var result = new List<ShapeEntry>();
            var blockedSlides = new HashSet<int>();
            dynamic slides = window.Presentation.Slides;
            for (int n = 1; n <= (int)slides.Count; n++)
            {
                if (reportProgress) ReportRefresh(0, "이미지 목록 확인 · 슬라이드 " + n + "/" + (int)slides.Count);
                dynamic slide = slides.Item(n);
                if (!ScanShapes((object)slide.Shapes, (int)slide.SlideID, n, true, result)) blockedSlides.Add((int)slide.SlideID);
            }
            if (blockedSlides.Count > 0) {
                var known = new HashSet<string>(result.Select(x => x.Key));
                foreach (var entry in SnapshotEntries((object)window.Presentation))
                    if (blockedSlides.Contains(entry.SlideId) && (entry.Locked || entry.Picture) && known.Add(entry.Key)) result.Add(entry);
            }
            if(inspectSaved)InspectSavedPictures((object)window.Presentation,result);
            liveCache = result; liveDeck = path; liveSlideCount=(int)slides.Count; liveScan = DateTime.UtcNow;
            return result;
        }

        private static bool ScanShapes(object collection, int slideId, int number, bool top, List<ShapeEntry> result, bool parentLocked=false)
        {
            bool complete = true;
            dynamic shapes = collection;
            for (int i = 1; i <= (int)shapes.Count; i++)
            {
                try {
                dynamic shape = shapes.Item(i);
                int type = (int)shape.Type;
                // Only actual PowerPoint pictures, never filled shapes, text, OLE or media.
                bool picture = type == 13 || type == 11;
                bool locked = !string.IsNullOrEmpty(ReadTag((object)shape, FastLockTag)) ||
                    !string.IsNullOrEmpty(ReadTag((object)shape, ImageSource.LockTag));
                if (picture || locked)
                {
                    string source = picture ? ReadTag((object)shape, ImageSource.SourceTag) : null;
                    result.Add(new ShapeEntry { SlideId = slideId, SlideNumber = number,
                        ShapeId = (int)shape.Id, Name = (string)shape.Name, TopLevel = top,
                        Picture = picture, EditablePicture = picture && !parentLocked, Locked = locked,
                        Source = string.IsNullOrEmpty(source) ? null : source,
                        Hash = picture ? ReadTag((object)shape, ImageSource.HashTag) : null });
                    result[result.Count - 1].Filtered = !string.IsNullOrEmpty(ReadTag((object)shape, FilterOriginal));
                    result[result.Count - 1].ExternalEdit = !string.IsNullOrEmpty(ReadTag((object)shape, ExternalEditTag));
                    result[result.Count - 1].PackageLocked = !string.IsNullOrEmpty(ReadTag((object)shape, ImageSource.LockTag));
                }
                if (type == 6 && !ScanShapes((object)shape.GroupItems, slideId, number, false, result,parentLocked || locked)) complete = false;
                } catch (ArgumentException) { complete = false; }
                catch (COMException) { complete = false; }
            }
            return complete;
        }

        private IList<ShapeEntry> SnapshotEntries(object presentation)
        {
            dynamic doc = presentation;
            string path = (string)doc.FullName;
            if (Convert.ToBoolean(doc.Saved) && IsPptx(path) && File.Exists(path))
                return Entries(path);
            string snapshot = Path.Combine(Path.GetTempPath(), "corearc-locks-" + Guid.NewGuid().ToString("N") + ".pptx");
            try {
                doc.SaveCopyAs(snapshot, 24);
                using (var package = new PresentationPackage(snapshot, false)) return package.Items.ToList();
            } finally { TryDelete(snapshot); }
        }

        public HashSet<string> SelectedPictureKeys()
        {
            var result = new HashSet<string>();
            if (!HasShapeSelection()) return result;
            int slide = CurrentSlideId();
            dynamic range = SelectedRange();
            for (int i = 1; i <= (int)range.Count; i++)
            {
                dynamic shape = range.Item(i);
                if ((int)shape.Type == 13 || (int)shape.Type == 11) result.Add(slide + ":" + (int)shape.Id);
            }
            return result;
        }

        public void GuardSelection()
        {
            if (guarding || Busy || DialogOpen || !IsNormalEditing()) return;
            RestoreLockedGeometry();
            if (!HasShapeSelection() && !HasTextSelection()) return;
            guarding = true;
            try
            {
                dynamic selection = Window().Selection;
                dynamic range = selection.ShapeRange;
                bool blocked = false;
                var available = new List<object>();
                for (int i = 1; i <= (int)range.Count; i++)
                {
                    object shape=(object)range.Item(i);
                    if(ContainsLock(shape))blocked=true;else available.Add(shape);
                }
                if (blocked) {
                    blockedKeys=SelectionKeys();blockedAt=DateTime.UtcNow;
                    selection.Unselect();
                    bool first=true;
                    foreach(dynamic shape in available){shape.Select(first?-1:0);first=false;}
                    Say(available.Count==0?"잠긴 개체입니다. 잠금 목록에서 해제하세요.":"잠긴 개체를 제외한 "+available.Count+"개 개체를 선택했습니다.");
                }
            }
            catch (COMException) { }
            catch (ArgumentException) { }
            finally { guarding = false; }
        }

        private static bool ContainsLock(object value)
        {
            dynamic shape = value;
            if (!string.IsNullOrEmpty(ReadTag(value, FastLockTag))) return true;
            if ((int)shape.Type == 6)
                for (int i = 1; i <= (int)shape.GroupItems.Count; i++)
                    if (ContainsLock((object)shape.GroupItems.Item(i))) return true;
            return false;
        }

        private static bool HasAnimation(object slideValue, int id)
        {
            dynamic slide = slideValue;
            var sequences = new List<object> { (object)slide.TimeLine.MainSequence };
            for (int i = 1; i <= (int)slide.TimeLine.InteractiveSequences.Count; i++)
                sequences.Add((object)slide.TimeLine.InteractiveSequences.Item(i));
            foreach (dynamic sequence in sequences)
                for (int i = 1; i <= (int)sequence.Count; i++)
                {
                    dynamic effect = sequence.Item(i);
                    if ((int)effect.Shape.Id == id) return true;
                    try { if ((int)effect.Timing.TriggerShape.Id == id) return true; }
                    catch (Exception) { }
                }
            return false;
        }

        private string ReplaceLivePicture(string key, ImageAsset asset, string reference, bool preserveFilter = false, bool select = true, ShapeEntry knownEntry = null, string replacementName = null)
        {
            using(BeginImageUndo())return ReplaceLivePictureCore(key,asset,reference,preserveFilter,select,knownEntry,replacementName);
        }
        private string ReplaceLivePictureCore(string key, ImageAsset asset, string reference, bool preserveFilter, bool select, ShapeEntry knownEntry, string replacementName)
        {
            string mapped=CurrentImageKey(key);if(mapped!=key){key=mapped;knownEntry=null;}
            dynamic old = LiveShape(key);
            int type = (int)old.Type;
            if (type != 13 && type != 11) throw new InvalidOperationException("이미지 개체만 교체할 수 있습니다.");
            if (!string.IsNullOrEmpty(ReadTag((object)old, ImageSource.LockTag)) || ContainsLock((object)old))
                throw new InvalidOperationException("잠금을 해제한 뒤 이미지를 교체하세요.");
            var entry = knownEntry ?? LiveEntries(false).FirstOrDefault(x => x.Key == key);
            if (entry == null)throw new InvalidOperationException("교체할 그림을 찾지 못했습니다.");
            MarkImageListChange(entry.SlideId);
            if(!entry.TopLevel)return ReplaceGroupPicture(key,asset,reference,preserveFilter,select,entry,replacementName);
            dynamic slide = Window().Presentation.Slides.FindBySlideID(entry.SlideId);
            if (HasAnimation((object)slide, (int)old.Id))
                throw new InvalidOperationException("애니메이션 또는 트리거가 연결된 그림은 보호를 위해 교체하지 않습니다.");
            try{dynamic available=old.PictureFormat.Crop;float testWidth=available.PictureWidth,testHeight=available.PictureHeight;}
            catch(ArgumentException){return ReplaceDamagedPicture(key,asset,reference,entry,replacementName,select);}
            catch(COMException){return ReplaceDamagedPicture(key,asset,reference,entry,replacementName,select);}
            string snapshot = Path.Combine(Path.GetTempPath(), "ppttools_" + Guid.NewGuid().ToString("N") + "." + asset.Extension);
            dynamic replacement = null;
            bool committed = false;
            try
            {
                File.WriteAllBytes(snapshot, asset.Bytes);
                float left = (float)old.Left, top = (float)old.Top, width = (float)old.Width, height = (float)old.Height;
                int z = (int)old.ZOrderPosition;
                dynamic crop = old.PictureFormat.Crop;
                float pw = (float)crop.PictureWidth, ph = (float)crop.PictureHeight;
                float ox = (float)crop.PictureOffsetX, oy = (float)crop.PictureOffsetY;
                // Insert at intrinsic size. Starting with the cropped frame dimensions can
                // establish a stretched picture transform before Office copies its crop/style.
                replacement = slide.Shapes.AddPicture(snapshot, 0, -1, left, top, -1, -1);
                if (!preserveFilter) {
                    // DPI can differ on the two axes. Office's inserted physical size
                    // then distorts pixels; preserve the oriented pixel aspect instead.
                    var fit = PicturePlacement.Fill(width, height, pw, ph, ox, oy, asset.AspectRatio);
                    pw = fit.Width; ph = fit.Height; ox = fit.OffsetX; oy = fit.OffsetY;
                }
                old.PickUp(); replacement.Apply();
                replacement.LockAspectRatio = 0;
                dynamic target = replacement.PictureFormat.Crop;
                target.PictureWidth = pw; target.PictureHeight = ph;
                target.ShapeWidth = width; target.ShapeHeight = height;
                target.PictureOffsetX = ox; target.PictureOffsetY = oy;
                replacement.Left = left; replacement.Top = top;
                if ((int)old.HorizontalFlip == -1) replacement.Flip(0);
                if ((int)old.VerticalFlip == -1) replacement.Flip(1);
                // Flip changes Office's rotation representation; restore the angle last.
                replacement.Rotation = old.Rotation;
                replacement.PictureFormat.Brightness = old.PictureFormat.Brightness;
                replacement.PictureFormat.Contrast = old.PictureFormat.Contrast;
                replacement.PictureFormat.ColorType = old.PictureFormat.ColorType;
                replacement.LockAspectRatio = old.LockAspectRatio;
                // Never commit a replacement if Office silently couples width/height or
                // changes the crop. The original remains intact when validation fails.
                if (Math.Abs((float)replacement.Left - left) > .15f || Math.Abs((float)replacement.Top - top) > .15f ||
                    Math.Abs((float)replacement.Rotation - (float)old.Rotation) > .15f ||
                    (int)replacement.HorizontalFlip != (int)old.HorizontalFlip || (int)replacement.VerticalFlip != (int)old.VerticalFlip ||
                    Math.Abs((float)replacement.Width - width) > .15f || Math.Abs((float)replacement.Height - height) > .15f ||
                    Math.Abs((float)target.PictureWidth - pw) > .15f || Math.Abs((float)target.PictureHeight - ph) > .15f ||
                    Math.Abs((float)target.PictureOffsetX - ox) > .15f || Math.Abs((float)target.PictureOffsetY - oy) > .15f)
                    throw new InvalidOperationException("그림 비율 또는 크롭을 그대로 유지할 수 없어 교체를 취소했습니다. 기존 그림은 유지됩니다.");
                replacement.Name = replacementName ?? old.Name;
                replacement.AlternativeText = old.AlternativeText;
                for (int i = 1; i <= (int)old.Tags.Count; i++)
                    replacement.Tags.Add((string)old.Tags.Name(i), (string)old.Tags.Value(i));
                for (int i = 1; i <= 2; i++)
                {
                    dynamic action = old.ActionSettings.Item(i);
                    if ((int)action.Action != 0)
                        throw new InvalidOperationException("동작 또는 하이퍼링크가 있는 그림은 보호를 위해 교체하지 않습니다.");
                }
                replacement.Tags.Add(ImageSource.SourceTag, reference);
                replacement.Tags.Add(ImageSource.HashTag, asset.Hash);
                EstablishPictureBaseline((object)replacement,asset.Hash);
                replacement.Tags.Delete("PPTTOOLS_NO_EXPORT");
                if (!preserveFilter) {
                    replacement.Tags.Delete(FilterOriginal); replacement.Tags.Delete(FilterSource); replacement.Tags.Delete(FilterNoExport); replacement.Tags.Delete(FilterSettings);
                    replacement.Tags.Delete(FilterEmbedded);
                }
                while ((int)replacement.ZOrderPosition > z + 1) replacement.ZOrder(3);
                VerifyReplacementContent(entry.SlideId+":"+(int)replacement.Id,asset);
                old.Delete(); committed = true;
                if (select) replacement.Select(-1);
                string nextKey=entry.SlideId + ":" + (int)replacement.Id;imageKeyAliases[key]=nextKey;return nextKey;
            }
            finally
            {
                if (!committed && replacement != null) replacement.Delete();
                TryDelete(snapshot);
            }
        }

        public Image Thumbnail(ShapeEntry entry)
        {
            dynamic window=Window();
            string path=Deck((object)window);
            if(IsPptx(path) && File.Exists(path) && (entry.PackageLocked || Convert.ToBoolean(window.Presentation.Saved))) {
                try {
                    string stamp=path+"|"+Stamp(path);
                    if(thumbnailPackageStamp!=stamp) { CloseThumbnailCache(); thumbnailPackage=new PresentationPackage(path,false); thumbnailPackageStamp=stamp; }
                    var cached=thumbnailPackage.PictureThumbnail(entry.Key,96,64);
                    if(cached!=null) return cached;
                } catch(Exception error) { Log(error); CloseThumbnailCache(); }
            }
            if (entry.PackageLocked) {
                var placeholder = new Bitmap(96,64);
                using (var g = Graphics.FromImage(placeholder)) {
                    g.Clear(Color.FromArgb(238,242,240));
                    using (var font = new Font("Malgun Gothic",10)) g.DrawString("잠금",font,Brushes.DimGray,27,22);
                }
                return placeholder;
            }
            string temp = Path.Combine(Path.GetTempPath(), "pptthumb_" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                dynamic shape = LiveShape(entry.Key);
                double scale=Math.Min(192.0/Math.Max(1,(double)shape.Width),128.0/Math.Max(1,(double)shape.Height));
                dynamic setup=window.Presentation.PageSetup;
                // Export dimensions refer to the whole slide, not this picture.
                shape.Export(temp, 2, Math.Max(1,(int)((double)setup.SlideWidth*scale)),Math.Max(1,(int)((double)setup.SlideHeight*scale)),1);
                using (var image = Image.FromFile(temp)) return ArtworkColor.Fit(image,96,64);
            }
            finally { TryDelete(temp); }
        }

        public void CaptureToLibrary(SymbolLibrary library, string name)
        {
            dynamic range = SelectedRange();
            if ((int)range.Count == 1)
            {
                dynamic shape = range.Item(1);
                if ((int)shape.Type == 13 || (int)shape.Type == 11)
                {
                    library.Put(name, "symbol.png", (file, preview) => shape.Export(file, 2));
                    return;
                }
            }
            library.Put(name, "symbol.pptx", CaptureSymbol);
        }

        public void ExportSavedPictures(object presentation)
        {
            if (exporting || Busy) return;
            dynamic doc = presentation;
            string path = (string)doc.FullName;
            if (!IsPptx(path) || !File.Exists(path) || Convert.ToBoolean(doc.ReadOnly)) return;
            exporting = true;
            int changed = 0;
            try
            {
                string folder = Path.Combine(Path.GetDirectoryName(path), Path.GetFileNameWithoutExtension(path) + "_images");
                using (var package = new PresentationPackage(path, false))
                {
                    foreach (var entry in package.Items.Where(x => x.Picture))
                    {
                        dynamic slide = doc.Slides.FindBySlideID(entry.SlideId);
                        dynamic shape = FindShape((object)slide.Shapes, entry.ShapeId);
                        if (shape == null || ((int)shape.Type != 13 && (int)shape.Type != 11)) continue;
                        string ext;
                        byte[] bytes = package.ImageBytes(entry.Key, out ext);
                        entry.Filtered=!string.IsNullOrEmpty(ReadTag((object)shape,FilterOriginal));
                        entry.Source=ReadTag((object)shape,ImageSource.SourceTag);if(string.IsNullOrEmpty(entry.Source))entry.Source=null;
                        entry.Hash=ReadTag((object)shape,ImageSource.HashTag);
                        bool alreadyProtected=!string.IsNullOrEmpty(ReadTag((object)shape,ExternalEditTag));
                        if(!ProtectExternalPicture(entry,ContentDigest(bytes),(object)shape)){if(!alreadyProtected)changed++;continue;}
                        if(EmbedLegacyFilterOriginal((object)doc,(object)shape,path))changed++;
                        if(!ExportOnSave)continue;
                        if (ReadTag((object)shape, "PPTTOOLS_NO_EXPORT") == "1") continue;
                        string existingSource = ReadTag((object)shape, ImageSource.SourceTag);
                        // Saving must never reinterpret a user's link, including missing paths and Save As.
                        if(!string.IsNullOrEmpty(existingSource))continue;
                        if (bytes == null || (ext != ".png" && ext != ".jpg" && ext != ".jpeg")) continue;
                        string hash;
                        using (var sha = SHA256.Create()) hash = BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "");
                        Directory.CreateDirectory(folder);
                        string file = Path.Combine(folder, SymbolLibrary.SafeName(entry.Name) + "_" + hash.Substring(0, 12) + ext);
                        if(File.Exists(file) && ContentDigest(File.ReadAllBytes(file))!=hash)file=Path.Combine(folder,SymbolLibrary.SafeName(entry.Name)+"_"+hash+"_"+Guid.NewGuid().ToString("N")+ext);
                        if (!File.Exists(file)) File.WriteAllBytes(file, bytes);
                        string reference = ImageSource.Encode(path, file, true);
                        if (existingSource != reference || ReadTag((object)shape, ImageSource.HashTag) != hash)
                        {
                            shape.Tags.Add(ImageSource.SourceTag, reference);
                            shape.Tags.Add(ImageSource.HashTag, hash);
                            EstablishPictureBaseline((object)shape,hash);
                            changed++;
                        }
                    }
                }
                if (changed > 0) { doc.Save(); InvalidateLive(); Say("현재 PPT 그림을 보존하고 이미지 연결·필터 원본 보관 정보를 저장했습니다."); }
            }
            catch (Exception error) { Log(error); Say("PPT 저장 완료 · 이미지 내보내기 확인 필요: " + error.Message); }
            finally { exporting = false; }
        }
    }
}
