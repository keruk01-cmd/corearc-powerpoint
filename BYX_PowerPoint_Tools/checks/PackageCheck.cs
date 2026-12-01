using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using Byx.PowerPointTools;

internal static class PackageCheck
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static void Assert(bool valid, string check)
    {
        if (!valid) throw new InvalidDataException("Verification failed: " + check);
    }

    private static XElement Shape(ZipArchive zip, int slide, string kind)
    {
        using (var input = zip.GetEntry("ppt/slides/slide" + slide + ".xml").Open())
            return XDocument.Load(input).Descendants(P + kind).First();
    }

    private static string Geometry(string file)
    {
        using (var stream = File.OpenRead(file))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        {
            var picture = Shape(zip, 1, "pic");
            return picture.Element(P + "spPr").ToString(SaveOptions.DisableFormatting) +
                picture.Element(P + "blipFill").Element(A + "srcRect").ToString(SaveOptions.DisableFormatting) +
                picture.Descendants(A + "lum").First().ToString(SaveOptions.DisableFormatting);
        }
    }

    private static void Main(string[] args)
    {
        string file = Path.Combine(args[1], "verified.pptx");
        File.Copy(Path.Combine(args[0], "Fixture.pptx"), file);
        string source = Path.Combine(args[0], "Replacement.png");
        string relative = ImageSource.Encode(file, Path.Combine(args[1], "한글 #10.png"), true);
        Assert(ImageSource.Resolve(file, relative) == Path.Combine(args[1], "한글 #10.png"), "relative Hangul path");
        string absolute = ImageSource.Encode(file, source, false);
        Assert(ImageSource.Resolve(file, absolute) == source, "absolute path");

        string geometry = Geometry(file);
        string pictureKey, textKey, duplicateKey;
        var image = ImageAsset.Read(source);
        using (var package = new PresentationPackage(file, true))
        {
            pictureKey = package.Items.Single(x => x.Picture && x.SlideNumber == 1).Key;
            duplicateKey = package.Items.Single(x => x.Picture && x.SlideNumber == 2).Key;
            textKey = package.Items.First(x => x.Name == "Editable Text").Key;
            package.SetLock(pictureKey, true);
            package.SetLock(textKey, true);
            package.SetImage(pictureKey, absolute, image);
            package.Save();
        }
        Assert(geometry == Geometry(file), "crop, frame, and brightness preservation");
        using (var stream = File.OpenRead(file))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        {
            var pic = Shape(zip, 1, "pic");
            Assert((string)pic.Descendants(A + "picLocks").First().Attribute("noSelect") == "1", "selection lock");
            Assert((string)pic.Descendants(A + "picLocks").First().Attribute("noCrop") == "1", "crop lock");
            Assert(pic.Descendants(A + "blip").First().Attribute(R + "link") == null, "no external image link");
            Assert(zip.Entries.Any(x => x.FullName == "ppt/media/image1.png"), "other slide still references original image");
            Assert(zip.Entries.Any(x => x.FullName == "ppt/media/byx_" + image.Hash + ".png"), "new embedded image");
        }
        using (var package = new PresentationPackage(file, true))
        {
            Assert(package.Items.Single(x => x.Key == pictureKey).Locked, "picture lock tag");
            Assert(package.Items.Single(x => x.Key == textKey).Locked, "text lock tag");
            Assert(package.Items.Single(x => x.Key == pictureKey).Source == absolute, "embedded source metadata");
            Assert(package.Items.Single(x => x.Key == duplicateKey).Source == null, "independent picture occurrences");
            package.SetLock(pictureKey, false);
            package.SetLock(textKey, false);
            package.Detach(pictureKey);
            package.Save();
        }
        using (var package = new PresentationPackage(file, false))
        {
            Assert(!package.Items.Any(x => x.Locked), "lock flags restored");
            Assert(package.Items.Single(x => x.Key == pictureKey).Source == null, "source detached");
        }
        using (var stream = File.OpenRead(file))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        {
            var pic = Shape(zip, 1, "pic");
            var prior = pic.Descendants(A + "picLocks").First();
            Assert((string)prior.Attribute("noChangeAspect") == "1" && prior.Attribute("noSelect") == null, "original lock flags");
            Assert(zip.Entries.Any(x => x.FullName == "ppt/media/byx_" + image.Hash + ".png"), "detach retains embedded bytes");
        }
        Console.WriteLine("Verified PowerPoint package: embedded image, crop and style, shared media, lock and unlock.");
    }
}
