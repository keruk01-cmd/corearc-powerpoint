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
        private DateTime liveScan;
        private bool guarding, exporting;
        public bool ExportOnSave = true;
        public int Revision { get; private set; }
        public void InvalidateLive() { liveCache = null; Revision++; }

        internal dynamic LiveShape(string key)
        {
            var parts = key.Split(':');
            dynamic slide = Window().Presentation.Slides.FindBySlideID(int.Parse(parts[0]));
            dynamic shape = FindShape((object)slide.Shapes, int.Parse(parts[1]));
            if (shape == null) throw new InvalidOperationException("개체가 삭제되었습니다. 목록을 새로고침하세요.");
            return shape;
        }

        public IList<ShapeEntry> LiveEntries(bool force)
        {
            dynamic window = Window();
            if (window == null) return new List<ShapeEntry>();
            string path = Deck((object)window) ?? "";
            if (!force && liveCache != null && path == liveDeck && (DateTime.UtcNow - liveScan).TotalSeconds < 8)
                return liveCache;
            var result = new List<ShapeEntry>();
            dynamic slides = window.Presentation.Slides;
            for (int n = 1; n <= (int)slides.Count; n++)
            {
                dynamic slide = slides.Item(n);
                ScanShapes((object)slide.Shapes, (int)slide.SlideID, n, true, result);
            }
            liveCache = result; liveDeck = path; liveScan = DateTime.UtcNow;
            return result;
        }

        private static void ScanShapes(object collection, int slideId, int number, bool top, List<ShapeEntry> result)
        {
            dynamic shapes = collection;
            for (int i = 1; i <= (int)shapes.Count; i++)
            {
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
                        Picture = picture, EditablePicture = picture && top, Locked = locked,
                        Source = string.IsNullOrEmpty(source) ? null : source,
                        Hash = picture ? ReadTag((object)shape, ImageSource.HashTag) : null });
                }
                if (type == 6) ScanShapes((object)shape.GroupItems, slideId, number, false, result);
            }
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
            if (!HasShapeSelection() && !HasTextSelection()) return;
            guarding = true;
            try
            {
                dynamic selection = Window().Selection;
                dynamic range = selection.ShapeRange;
                bool blocked = false;
                for (int i = 1; i <= (int)range.Count; i++)
                    if (ContainsLock((object)range.Item(i))) { blocked = true; break; }
                if (blocked) { selection.Unselect(); Say("잠긴 개체입니다. 잠금 목록에서 해제하세요."); }
            }
            catch (COMException) { }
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

        private void ReplaceLivePicture(string key, ImageAsset asset, string reference)
        {
            dynamic old = LiveShape(key);
            int type = (int)old.Type;
            if (type != 13 && type != 11) throw new InvalidOperationException("이미지 개체만 교체할 수 있습니다.");
            if (!string.IsNullOrEmpty(ReadTag((object)old, ImageSource.LockTag)) || ContainsLock((object)old))
                throw new InvalidOperationException("잠금을 해제한 뒤 이미지를 교체하세요.");
            var entry = LiveEntries(false).FirstOrDefault(x => x.Key == key);
            if (entry == null || !entry.TopLevel)
                throw new InvalidOperationException("그룹 내부 그림은 그룹을 해제한 뒤 교체하세요.");
            dynamic slide = Window().Presentation.Slides.FindBySlideID(entry.SlideId);
            if (HasAnimation((object)slide, (int)old.Id))
                throw new InvalidOperationException("애니메이션 또는 트리거가 연결된 그림은 보호를 위해 교체하지 않습니다.");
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
                replacement = slide.Shapes.AddPicture(snapshot, 0, -1, left, top, width, height);
                old.PickUp(); replacement.Apply();
                replacement.LockAspectRatio = 0;
                dynamic target = replacement.PictureFormat.Crop;
                target.ShapeWidth = width; target.ShapeHeight = height;
                target.PictureWidth = pw; target.PictureHeight = ph;
                target.PictureOffsetX = ox; target.PictureOffsetY = oy;
                replacement.Left = left; replacement.Top = top;
                replacement.Rotation = old.Rotation;
                if ((int)old.HorizontalFlip == -1) replacement.Flip(0);
                if ((int)old.VerticalFlip == -1) replacement.Flip(1);
                replacement.PictureFormat.Brightness = old.PictureFormat.Brightness;
                replacement.PictureFormat.Contrast = old.PictureFormat.Contrast;
                replacement.PictureFormat.ColorType = old.PictureFormat.ColorType;
                replacement.LockAspectRatio = old.LockAspectRatio;
                replacement.Name = old.Name;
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
                replacement.Tags.Delete("PPTTOOLS_NO_EXPORT");
                while ((int)replacement.ZOrderPosition > z + 1) replacement.ZOrder(3);
                old.Delete(); committed = true;
                replacement.Select(-1);
            }
            finally
            {
                if (!committed && replacement != null) replacement.Delete();
                TryDelete(snapshot);
            }
        }

        public Image Thumbnail(ShapeEntry entry)
        {
            string temp = Path.Combine(Path.GetTempPath(), "pptthumb_" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                dynamic shape = LiveShape(entry.Key);
                shape.Export(temp, 2, 144, 96, 4);
                using (var image = Image.FromFile(temp)) return new Bitmap(image, 96, 64);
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
            if (!ExportOnSave || exporting || Busy) return;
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
                        if (ReadTag((object)shape, "PPTTOOLS_NO_EXPORT") == "1") continue;
                        string ext;
                        byte[] bytes = package.ImageBytes(entry.Key, out ext);
                        if (bytes == null || (ext != ".png" && ext != ".jpg" && ext != ".jpeg")) continue;
                        string hash;
                        using (var sha = SHA256.Create()) hash = BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "");
                        string existingSource = ReadTag((object)shape, ImageSource.SourceTag);
                        string existing = ImageSource.Resolve(path, existingSource);
                        // Keep an existing project-side source: it may have been edited externally.
                        if (existing != null && File.Exists(existing) && existing.StartsWith(folder + Path.DirectorySeparatorChar,
                            StringComparison.OrdinalIgnoreCase) && ImageSource.Decode(existingSource).StartsWith("R|")) continue;
                        Directory.CreateDirectory(folder);
                        string file = Path.Combine(folder, SymbolLibrary.SafeName(entry.Name) + "_" + hash.Substring(0, 12) + ext);
                        if (!File.Exists(file)) File.WriteAllBytes(file, bytes);
                        string reference = ImageSource.Encode(path, file, true);
                        if (existingSource != reference || ReadTag((object)shape, ImageSource.HashTag) != hash)
                        {
                            shape.Tags.Add(ImageSource.SourceTag, reference);
                            shape.Tags.Add(ImageSource.HashTag, hash);
                            changed++;
                        }
                    }
                }
                if (changed > 0) { doc.Save(); InvalidateLive(); Say(changed + "개 원본을 PPT 옆 이미지 폴더에 저장하고 상대경로로 연결했습니다."); }
            }
            catch (Exception error) { Log(error); Say("PPT 저장 완료 · 이미지 내보내기 확인 필요: " + error.Message); }
            finally { exporting = false; }
        }
    }
}
