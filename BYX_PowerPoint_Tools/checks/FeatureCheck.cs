using System;
using System.Drawing;
using System.IO;
using System.Linq;
using Byx.PowerPointTools;

internal static class FeatureCheck
{
    private static void Check(bool value, string message) { if (!value) throw new Exception(message); Console.WriteLine("PASS " + message); }
    [STAThread]
    private static void Main(string[] args)
    {
        var library = new SymbolLibrary(Path.Combine(args[0], "library"));
        Check(!PowerPointSession.ContentMatches(null,"ABC") && !PowerPointSession.ContentMatches("ABC",null) && !PowerPointSession.ContentMatches("ABC","DEF") && PowerPointSession.ContentMatches("ABC","abc"),"image refresh fails closed for missing or changed content baselines");
        var entries = library.Read().ToList();
        SymbolLibrary.PrepareDisplayHashes(entries);library.SaveCatalog(entries);
        Check(library.Read().All(x=>x.Kind!="icon" || x.DisplayHash!=null),"cached catalog preserves duplicate-detection hashes");
        Check(entries.Count == 9104, "existing 1394 assets plus 7710 complete line-pack entries found");
        Check(entries.Count(x=>x.Style=="tabler")==5528 && entries.Count(x=>x.Style=="lucide")==2182,"both expanded icon packs installed completely (over ten times each)");
        foreach(string style in new[]{"tabler","lucide"}) {
            foreach(string word in new[]{"아파트","엘리베이터","회의","카페","비행기"})Check(entries.Any(x=>x.Style==style && SymbolLibrary.Matches(x,"전체",word)),style+" Korean search: "+word);
        }
        Check(File.Exists(Path.Combine(args[0],"library/.licenses/Tabler-LICENSE.txt")) && File.Exists(Path.Combine(args[0],"library/.licenses/Lucide-LICENSE.txt")),"upstream licenses accompany both packs");
        Check(entries.Count(x => x.Style=="rounded" && SymbolLibrary.Matches(x, "전체", "인포")) == 1, "Korean synonym search");
        Check(entries.All(x=>!x.Category.Contains("Google") && !x.Category.Contains("COREARC")),"categories contain purposes, not vendor names");
        foreach(string name in new[]{"비행기","선박","버스 정류장","기차","아파트","빌라","다세대주택","단독주택","연립주택","어린이집","유치원","학교","중학교","고등학교","사우나","찜질방","목욕탕","회사","판매시설","소매점","음식점","카페","소품점","패션 매장","전시장","미술관","청사"})
            Check(entries.Any(x=>x.Name==name && x.Style=="rounded"),"requested program: "+name);
        Check(entries.Any(x => SymbolLibrary.Matches(x, "전체", "mechanical parking")), "English multi-word search");
        Check(!entries.Any(x => SymbolLibrary.Matches(x, "PPT 표지", "elevator")), "category isolation");
        var tagged=entries.First(x=>x.Kind=="icon");string originalTags=tagged.Keywords;
        library.SetKeywords(tagged,"사용자태그 custom-tag");
        Check(library.Read().Single(x=>x.File==tagged.File).Keywords=="사용자태그 custom-tag","custom tags override bundled metadata after reload");
        library.SetKeywords(tagged,"");
        Check(library.Read().Single(x=>x.File==tagged.File).Keywords=="","empty tags remain empty after reload");
        library.SetKeywords(tagged,originalTags);
        var before=SymbolLibrary.DisplayItems(entries,"전체").Select(x=>x.File).ToArray();
        SymbolLibrary.PrepareDisplayHashes(entries);
        Check(before.SequenceEqual(SymbolLibrary.DisplayItems(entries,"전체").Select(x=>x.File)),"size-based hash optimization preserves duplicate filtering");
        library.Put("사용자 심볼", "user.png", (file, preview) => File.Copy(entries[0].File, file));
        Check(library.Read().Any(x => x.Category == "내 심볼" && x.Name == "사용자 심볼"), "user files remain directly accessible");
        using (var source = new Bitmap(64, 48)) {
            using (var g = Graphics.FromImage(source)) { g.Clear(Color.FromArgb(128, 230, 70, 30)); g.FillRectangle(Brushes.Blue, 0, 0, 20, 20); }
            for (int kind = 0; kind < ImageFilters.Names.Length; kind++)
                using (var result = ImageFilters.Render(source, kind, 65, Color.CadetBlue)) Check(result.Width == 64 && result.Height == 48, "filter dimensions " + kind);
            using (var gray = ImageFilters.Render(source, 5, 100, Color.Black)) {
                Color pixel = gray.GetPixel(30, 30);
                Check(pixel.R == pixel.G && pixel.G == pixel.B && pixel.A == 128, "grayscale and alpha preserved");
            }
            using (var same = ImageFilters.Render(source, 7, 50, Color.Black)) Check(Math.Abs(same.GetPixel(30,30).R - source.GetPixel(30,30).R) <= 1, "neutral brightness");
            using (var blur = ImageFilters.Render(source, 3, 100, Color.Black)) Check(blur.GetPixel(19,19).R > source.GetPixel(19,19).R, "blur mixes edge pixels");
            using (var vignette = ImageFilters.Render(source, 4, 100, Color.Black)) Check(vignette.GetPixel(60,44).R < source.GetPixel(60,44).R, "vignette darkens corners");
        }
        using(var source=new Bitmap(3,1)) {
            source.SetPixel(0,0,Color.White);source.SetPixel(1,0,Color.Black);source.SetPixel(2,0,Color.FromArgb(150,128,128,128));
            using(var tinted=ImageFilters.Render(source,1,100,Color.Red)) {
                Check(tinted.GetPixel(0,0).ToArgb()==Color.White.ToArgb(),"tint preserves white");
                Check(tinted.GetPixel(1,0).ToArgb()==Color.Black.ToArgb(),"tint preserves black");
                var pixel=tinted.GetPixel(2,0);
                Check(Math.Abs(.299*pixel.R+.587*pixel.G+.114*pixel.B-128)<2 && pixel.R>pixel.G && pixel.A==150,"tint adds hue while preserving luminance and alpha");
            }
            using(var recolored=ArtworkColor.Recolor(source,Color.FromArgb(30,80,220))) {
                var pixel=recolored.GetPixel(2,0);Check(pixel.A==150 && Math.Abs(pixel.B-220)<2,"icon RGB replacement preserves alpha");
            }
        }
        using(var package=new PresentationPackage(Path.Combine(args[0],"verified.pptx"),false)) {
            foreach(var picture in package.Items.Where(x=>x.Picture))using(var thumbnail=package.PictureThumbnail(picture.Key,96,64))
                Check(thumbnail!=null && thumbnail.Width==96 && thumbnail.Height==64,"package thumbnail decodes with crop and fixed bounds");
        }
        string linked=Path.Combine(args[0],"relative-source.png"),deck=Path.Combine(args[0],"verified.pptx");
        File.Copy(entries.First(x=>x.Kind=="icon").File,linked);
        var monitored=new ShapeEntry {Source=ImageSource.Encode(deck,linked,true),Hash=ImageAsset.Read(linked).Hash,EditablePicture=true};
        var session=new PowerPointSession(null);session.ProbeSource(linked);
        Check(session.SourceStatus(deck,monitored)=="상대경로","unchanged relative source status");
        using(var replacement=new Bitmap(23,19)){using(var g=Graphics.FromImage(replacement))g.Clear(Color.Magenta);replacement.Save(linked,System.Drawing.Imaging.ImageFormat.Png);}
        string changedHash=ImageAsset.Read(linked).Hash;session.ProbeSource(linked);
        Check(!session.Auto && session.SourceStatus(deck,monitored)=="업데이트 필요","changed relative source warns without automatic replacement");
        Check(ImageAsset.Read(linked).Hash==changedHash,"source monitoring never writes to external file");
        Console.WriteLine("ALL FEATURE CHECKS PASSED");
    }
}
