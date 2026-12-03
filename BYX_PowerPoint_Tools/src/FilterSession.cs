using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;

namespace Byx.PowerPointTools
{
    internal sealed class FilterInput : IDisposable
    {
        internal string File, Source, NoExport, PreviewBaseline;
        internal bool Temporary;
        internal bool ExistingFilter, KnownSettings;
        internal int Kind, Amount=50;
        internal Color Tint=Color.FromArgb(55,100,220);
        public void Dispose() { if (Temporary) PowerPointSession.TryDelete(File); }
    }

    internal sealed partial class PowerPointSession
    {
        internal const string FilterOriginal = "COREARC_FILTER_ORIGINAL", FilterSource = "COREARC_FILTER_SOURCE", FilterNoExport = "COREARC_FILTER_NOEXPORT";
        internal const string FilterSettings = "COREARC_FILTER_SETTINGS";

        internal FilterInput PrepareFilter(string key)
        {
            string deck = RequireDeck(true);
            if (deck == null) throw new InvalidOperationException("필터 원본을 보관하려면 PPTX를 먼저 저장하세요.");
            var entry = LiveEntries(true).FirstOrDefault(x => x.Key == key);
            if (entry == null || !entry.EditablePicture || entry.Locked) throw new InvalidOperationException("그림과 상위 그룹의 잠금을 해제한 뒤 선택하세요.");
            dynamic shape = LiveShape(key);
            ReadCurrentContentHashes(new[]{entry});
            ProtectExternalPicture(entry,entry.ContentHash,(object)shape);
            dynamic slide = Window().Presentation.Slides.FindBySlideID(entry.SlideId);
            if (HasAnimation((object)slide, entry.ShapeId)) throw new InvalidOperationException("애니메이션·트리거가 있는 그림은 필터를 지원하지 않습니다.");
            for (int i = 1; i <= 2; i++) if ((int)shape.ActionSettings.Item(i).Action != 0)
                throw new InvalidOperationException("동작·하이퍼링크가 있는 그림은 필터를 지원하지 않습니다.");
            string original = ReadTag((object)shape, FilterOriginal);
            if (!string.IsNullOrEmpty(original)) {
                string file=ExtractEmbeddedOriginal((object)Window().Presentation,ReadTag((object)shape,FilterEmbedded));
                bool embedded=file!=null;
                if(file==null)file = ImageSource.Resolve(deck, original);
                if (file == null || !System.IO.File.Exists(file)) throw new InvalidOperationException("필터 원본이 없습니다. PPT 옆 이미지 폴더를 함께 복원하세요.");
                if(!embedded)ReadLegacyFilterAsset(file,ReadTag((object)shape,FilterEmbedded));
                var input=new FilterInput { File = file, Temporary=embedded, PreviewBaseline=entry.ContentHash, Source = ReadTag((object)shape, FilterSource), NoExport = ReadTag((object)shape, FilterNoExport), ExistingFilter=true };
                var fields=(ReadTag((object)shape,FilterSettings)??"").Split('|');
                int k,a,r,g,b;
                if(fields.Length==5 && int.TryParse(fields[0],out k) && int.TryParse(fields[1],out a) && int.TryParse(fields[2],out r) && int.TryParse(fields[3],out g) && int.TryParse(fields[4],out b) && k>0 && k<ImageFilters.Names.Length && a>=0 && a<=100 && r>=0 && r<=255 && g>=0 && g<=255 && b>=0 && b<=255) {
                    input.Kind=k;input.Amount=a;input.Tint=Color.FromArgb(r,g,b);input.KnownSettings=true;
                }
                return input;
            }
            string snapshot = Path.Combine(Path.GetTempPath(), "corearc-filter-" + Guid.NewGuid().ToString("N") + ".pptx");
            try {
                // SaveCopyAs includes current unsaved picture edits without closing or saving the user's document.
                Window().Presentation.SaveCopyAs(snapshot, 24);
                using (var package = new PresentationPackage(snapshot, false)) {
                    string extension;
                    byte[] bytes = package.ImageBytes(key, out extension);
                    if (bytes == null || !new[] { ".png", ".jpg", ".jpeg" }.Contains(extension))
                        throw new InvalidOperationException("필터는 PPT에 포함된 JPG·PNG 그림을 지원합니다.");
                    string file = Path.ChangeExtension(snapshot, extension);
                    System.IO.File.WriteAllBytes(file, bytes);
                    return new FilterInput { File = file, Temporary = true, PreviewBaseline=entry.ContentHash, Source = entry.Source, NoExport = ReadTag((object)shape, "PPTTOOLS_NO_EXPORT") };
                }
            } finally { TryDelete(snapshot); }
        }

        internal void ApplyFilter(string key, FilterInput input, int kind, int amount, Color tint)
        {
            if (kind == 0) {
                if (!string.IsNullOrEmpty(ReadTag((object)LiveShape(key), FilterOriginal))) RestoreFilter(key);
                return;
            }
            string deck = RequireDeck(true);
            if (deck == null) return;
            var current=LiveEntries(true).FirstOrDefault(x=>x.Key==key);
            if(current==null)throw new InvalidOperationException("그림이 변경되어 필터 적용을 보류했습니다.");
            ReadCurrentContentHashes(new[]{current});
            if(!ContentMatches(input.PreviewBaseline,current.ContentHash))throw new InvalidOperationException("필터 창을 연 뒤 그림이 바뀌었습니다. 현재 그림을 보존하고 적용을 취소합니다.");
            var original = ImageAsset.Read(input.File);
            string embeddedHash=StoreEmbeddedOriginal((object)Window().Presentation,original);
            string folder = Path.Combine(Path.GetDirectoryName(deck), Path.GetFileNameWithoutExtension(deck) + "_images", "filter-originals");
            string backup = Path.Combine(folder, original.Hash + "." + original.Extension);
            try {Directory.CreateDirectory(folder);if (!System.IO.File.Exists(backup)) System.IO.File.WriteAllBytes(backup, original.Bytes);}
            catch(IOException error){Log(error);}catch(UnauthorizedAccessException error){Log(error);}
            string result = Path.Combine(Path.GetTempPath(), "corearc-result-" + Guid.NewGuid().ToString("N") + ".png");
            try {
                using (var source = Image.FromFile(input.File))
                using (var bitmap = ImageFilters.Render(source, kind, amount, tint)) bitmap.Save(result, ImageFormat.Png);
                string next = ReplaceLivePicture(key, ImageAsset.Read(result), "", true);
                dynamic shape = LiveShape(next);
                shape.Tags.Add(FilterOriginal, ImageSource.Encode(deck, backup, true));
                shape.Tags.Add(FilterEmbedded,embeddedHash);
                shape.Tags.Add(FilterSource, input.Source ?? "");
                shape.Tags.Add(FilterNoExport, input.NoExport ?? "");
                shape.Tags.Add(FilterSettings,string.Join("|",new[]{kind,amount,(int)tint.R,(int)tint.G,(int)tint.B}));
                shape.Tags.Add("PPTTOOLS_NO_EXPORT", "1");
                InvalidateLive();
                Say("필터를 적용하고 원본을 PPT 내부에 보관했습니다. PPT 파일만 전달해도 복원할 수 있습니다.");
            } finally { TryDelete(result); }
        }

        internal void RestoreFilter(string key)
        {
            dynamic shape = LiveShape(key);
            if (string.IsNullOrEmpty(ReadTag((object)shape, FilterOriginal))) throw new InvalidOperationException("필터가 적용된 그림을 선택하세요.");
            using (var input = PrepareFilter(key)) {
                if(!input.ExistingFilter)throw new InvalidOperationException("PPT에서 바뀐 그림을 보존했습니다. 이전 필터 원본으로 되돌리지 않습니다.");
                string next = ReplaceLivePicture(key, ImageAsset.Read(input.File), input.Source ?? "");
                if (input.NoExport == "1") LiveShape(next).Tags.Add("PPTTOOLS_NO_EXPORT", "1");
            }
            InvalidateLive(); Say("필터 원본과 이전 이미지 연결을 복원했습니다.");
        }
    }
}
