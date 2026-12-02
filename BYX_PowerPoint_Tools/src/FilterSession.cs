using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;

namespace Byx.PowerPointTools
{
    internal sealed class FilterInput : IDisposable
    {
        internal string File, Source, NoExport;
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
            dynamic slide = Window().Presentation.Slides.FindBySlideID(entry.SlideId);
            if (HasAnimation((object)slide, entry.ShapeId)) throw new InvalidOperationException("애니메이션·트리거가 있는 그림은 필터를 지원하지 않습니다.");
            for (int i = 1; i <= 2; i++) if ((int)shape.ActionSettings.Item(i).Action != 0)
                throw new InvalidOperationException("동작·하이퍼링크가 있는 그림은 필터를 지원하지 않습니다.");
            string original = ReadTag((object)shape, FilterOriginal);
            if (!string.IsNullOrEmpty(original)) {
                string file = ImageSource.Resolve(deck, original);
                if (file == null || !System.IO.File.Exists(file)) throw new InvalidOperationException("필터 원본이 없습니다. PPT 옆 이미지 폴더를 함께 복원하세요.");
                var input=new FilterInput { File = file, Source = ReadTag((object)shape, FilterSource), NoExport = ReadTag((object)shape, FilterNoExport), ExistingFilter=true };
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
                    return new FilterInput { File = file, Temporary = true, Source = entry.Source, NoExport = ReadTag((object)shape, "PPTTOOLS_NO_EXPORT") };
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
            var original = ImageAsset.Read(input.File);
            string folder = Path.Combine(Path.GetDirectoryName(deck), Path.GetFileNameWithoutExtension(deck) + "_images", "filter-originals");
            Directory.CreateDirectory(folder);
            string backup = Path.Combine(folder, original.Hash + "." + original.Extension);
            if (!System.IO.File.Exists(backup)) System.IO.File.WriteAllBytes(backup, original.Bytes);
            else if (ImageAsset.Read(backup).Hash != original.Hash) throw new IOException("보관된 필터 원본이 변경되었습니다. 이미지 폴더를 확인하세요.");
            string result = Path.Combine(Path.GetTempPath(), "corearc-result-" + Guid.NewGuid().ToString("N") + ".png");
            try {
                using (var source = Image.FromFile(input.File))
                using (var bitmap = ImageFilters.Render(source, kind, amount, tint)) bitmap.Save(result, ImageFormat.Png);
                string next = ReplaceLivePicture(key, ImageAsset.Read(result), "", true);
                dynamic shape = LiveShape(next);
                shape.Tags.Add(FilterOriginal, ImageSource.Encode(deck, backup, true));
                shape.Tags.Add(FilterSource, input.Source ?? "");
                shape.Tags.Add(FilterNoExport, input.NoExport ?? "");
                shape.Tags.Add(FilterSettings,string.Join("|",new[]{kind,amount,(int)tint.R,(int)tint.G,(int)tint.B}));
                shape.Tags.Add("PPTTOOLS_NO_EXPORT", "1");
                InvalidateLive();
                Say("필터를 적용했습니다. 원본 복원 전까지 이미지 자동 갱신·자동 추출을 보류합니다.");
            } finally { TryDelete(result); }
        }

        internal void RestoreFilter(string key)
        {
            dynamic shape = LiveShape(key);
            if (string.IsNullOrEmpty(ReadTag((object)shape, FilterOriginal))) throw new InvalidOperationException("필터가 적용된 그림을 선택하세요.");
            using (var input = PrepareFilter(key)) {
                string next = ReplaceLivePicture(key, ImageAsset.Read(input.File), input.Source ?? "");
                if (input.NoExport == "1") LiveShape(next).Tags.Add("PPTTOOLS_NO_EXPORT", "1");
            }
            InvalidateLive(); Say("필터 원본과 이전 이미지 연결을 복원했습니다.");
        }
    }
}
