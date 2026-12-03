using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace Byx.PowerPointTools
{
    internal sealed class ShapeEntry
    {
        public int SlideId, SlideNumber, ShapeId;
        public string Name, Source, Hash, PackageLockKey;
        internal string ContentHash;
        public bool Picture, EditablePicture, Locked, TopLevel, ExternalEdit;
        public bool Filtered { get; set; }
        public bool PackageLocked { get; set; }
        public string Key { get { return SlideId + ":" + ShapeId; } }
    }

    internal sealed class ImageAsset
    {
        public byte[] Bytes;
        public string Extension, Hash;
        public int Width, Height;
        public double AspectRatio;

        public static ImageAsset Read(string path)
        {
            byte[] bytes;
            using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (file.Length > 128L * 1024 * 1024)
                    throw new InvalidDataException("지원하는 이미지 크기는 최대 128 MB입니다.");
                bytes = new byte[(int)file.Length];
                int offset = 0;
                while (offset < bytes.Length)
                {
                    int read = file.Read(bytes, offset, bytes.Length - offset);
                    if (read == 0) throw new EndOfStreamException();
                    offset += read;
                }
            }
            return FromBytes(bytes);
        }
        internal static ImageAsset FromBytes(byte[] bytes)
        {
            if(bytes==null || bytes.Length==0 || bytes.Length>128L*1024*1024)throw new InvalidDataException("이미지 데이터 크기를 확인하세요.");
            using (var data = new MemoryStream(bytes))
            using (var image = Image.FromStream(data, false, true))
            using (var sha = SHA256.Create())
            {
                var format = image.RawFormat.Guid;
                string extension = format == ImageFormat.Png.Guid ? "png" :
                    format == ImageFormat.Jpeg.Guid ? "jpeg" : null;
                if (extension == null) throw new InvalidDataException("JPG와 PNG 이미지를 사용할 수 있습니다.");
                int orientation=1;
                if(image.PropertyIdList.Contains(0x112)) {
                    var value=image.GetPropertyItem(0x112).Value;
                    if(value.Length>=2)orientation=BitConverter.ToUInt16(value,0);
                }
                return new ImageAsset
                {
                    Bytes = bytes, Extension = extension, Width = image.Width, Height = image.Height,
                    AspectRatio=orientation>=5 && orientation<=8?(double)image.Height/image.Width:(double)image.Width/image.Height,
                    Hash = BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "")
                };
            }
        }
    }

    internal static class ImageSource
    {
        public const string SourceTag = "BYX_XREF_V1";
        public const string HashTag = "BYX_XREF_HASH";
        public const string LockTag = "BYX_LOCK_V1";

        public static string Encode(string deck, string file, bool relative)
        {
            string full = Path.GetFullPath(file);
            if (!relative) return EncodeText("A|" + full);
            string directory = Path.GetFullPath(Path.GetDirectoryName(deck));
            string deckRoot = Path.GetPathRoot(directory), imageRoot = Path.GetPathRoot(full);
            if (!string.Equals(deckRoot, imageRoot, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("상대경로는 PPT와 같은 드라이브 또는 네트워크 공유에서 사용할 수 있습니다.");
            var separator = new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar };
            var from = directory.Substring(deckRoot.Length).Split(separator, StringSplitOptions.RemoveEmptyEntries);
            var to = full.Substring(imageRoot.Length).Split(separator, StringSplitOptions.RemoveEmptyEntries);
            int common = 0;
            while (common < from.Length && common < to.Length &&
                string.Equals(from[common], to[common], StringComparison.OrdinalIgnoreCase)) common++;
            string value = string.Join(Path.DirectorySeparatorChar.ToString(),
                Enumerable.Repeat("..", from.Length - common).Concat(to.Skip(common)));
            return EncodeText("R|" + value);
        }

        private static string EncodeText(string value)
        {
            return BitConverter.ToString(Encoding.UTF8.GetBytes(value)).Replace("-", "");
        }

        public static string Decode(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length % 2 != 0) return null;
            try
            {
                var bytes = new byte[value.Length / 2];
                for (int i = 0; i < bytes.Length; i++)
                    bytes[i] = byte.Parse(value.Substring(i * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                string text = new UTF8Encoding(false, true).GetString(bytes);
                return text.Length > 2 && (text.StartsWith("A|") || text.StartsWith("R|")) ? text : null;
            }
            catch (FormatException) { return null; }
            catch (ArgumentException) { return null; }
        }

        public static string Display(string source)
        {
            var decoded = Decode(source);
            return decoded == null ? "" : decoded.Substring(2);
        }

        public static string Resolve(string deck, string source)
        {
            source = Decode(source);
            if (source == null) return null;
            string path = source.Substring(2);
            if (source.StartsWith("A|", StringComparison.Ordinal) && Path.IsPathRooted(path))
                return Path.GetFullPath(path);
            if (source.StartsWith("R|", StringComparison.Ordinal) && !Path.IsPathRooted(path))
                return Path.GetFullPath(Path.Combine(Path.GetDirectoryName(deck), path));
            return null;
        }
    }

    internal sealed class PresentationPackage : IDisposable
    {
        private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string Types = "[Content_Types].xml";
        private const string Main = "ppt/presentation.xml";

        private static readonly Dictionary<string, string[]> LockKinds = new Dictionary<string, string[]>
        {
            { "sp", new[] { "cNvSpPr", "spLocks", "noTextEdit" } },
            { "pic", new[] { "cNvPicPr", "picLocks", "noCrop" } },
            { "grpSp", new[] { "cNvGrpSpPr", "grpSpLocks" } },
            { "cxnSp", new[] { "cNvCxnSpPr", "cxnSpLocks" } },
            { "graphicFrame", new[] { "cNvGraphicFramePr", "graphicFrameLocks" } },
            { "contentPart", new[] { "cNvContentPartPr", "cpLocks" } }
        };

        private sealed class ShapeNode
        {
            public ShapeEntry Entry;
            public XElement Shape, Nv, DataRef;
            public string Part, TagPart;
            public XDocument Tags;
        }

        private readonly ZipArchive zip;
        private readonly Dictionary<string, XDocument> xml = new Dictionary<string, XDocument>();
        private readonly HashSet<string> dirty = new HashSet<string>();
        private readonly Dictionary<string, byte[]> media = new Dictionary<string, byte[]>();
        private readonly Dictionary<string, ShapeNode> nodes = new Dictionary<string, ShapeNode>();
        private readonly HashSet<string> oldRelationships = new HashSet<string>();
        private readonly HashSet<string> oldMedia = new HashSet<string>();
        private readonly List<ShapeEntry> items = new List<ShapeEntry>();
        public IList<ShapeEntry> Items { get { return items.AsReadOnly(); } }
        public bool HasChanges { get { return dirty.Count > 0 || media.Count > 0; } }

        public PresentationPackage(string file, bool writable)
        {
            var mode = writable ? ZipArchiveMode.Update : ZipArchiveMode.Read;
            var stream = new FileStream(file, FileMode.Open, writable ? FileAccess.ReadWrite : FileAccess.Read,
                writable ? FileShare.None : FileShare.ReadWrite | FileShare.Delete);
            try { zip = new ZipArchive(stream, mode, false); }
            catch { stream.Dispose(); throw; }
            try
            {
                if (writable && zip.Entries.Any(x => x.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("디지털 서명된 프레젠테이션은 변경할 수 없습니다.");
                Index();
            }
            catch { zip.Dispose(); throw; }
        }

        private XDocument Xml(string part)
        {
            XDocument result;
            if (xml.TryGetValue(part, out result)) return result;
            var entry = zip.GetEntry(part);
            if (entry == null) return null;
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 64L * 1024 * 1024
            }))
                result = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
            xml.Add(part, result);
            return result;
        }

        private static string Relationships(string part)
        {
            int lastSlash = part.LastIndexOf('/');
            return part.Substring(0, lastSlash + 1) + "_rels/" + part.Substring(lastSlash + 1) + ".rels";
        }

        private static string InternalPart(string owner, XElement relationship)
        {
            if (relationship == null || (string)relationship.Attribute("TargetMode") == "External") return null;
            var target = (string)relationship.Attribute("Target");
            if (string.IsNullOrEmpty(target)) return null;
            var baseUri = new Uri("https://package.invalid/" + owner);
            var resolved = new Uri(baseUri, target);
            return resolved.Host == baseUri.Host ? Uri.UnescapeDataString(resolved.AbsolutePath.TrimStart('/')) : null;
        }

        private XElement FindRelationship(string part, string id)
        {
            var document = Xml(Relationships(part));
            if (id == null || document == null) return null;
            return document.Root.Elements(Rel + "Relationship").FirstOrDefault(x => (string)x.Attribute("Id") == id);
        }

        private string AddRelationship(string part, string kind, string target)
        {
            string relPart = Relationships(part);
            var document = Xml(relPart);
            if (document == null)
            {
                document = new XDocument(new XElement(Rel + "Relationships"));
                xml.Add(relPart, document);
            }
            var found = document.Root.Elements(Rel + "Relationship").FirstOrDefault(x =>
                (string)x.Attribute("Type") == R.NamespaceName + "/" + kind && InternalPart(part, x) == target);
            if (found != null) return (string)found.Attribute("Id");
            string id = "rIdBYX" + Guid.NewGuid().ToString("N");
            var origin = new Uri("https://package.invalid/" + part);
            var destination = new Uri("https://package.invalid/" + target);
            document.Root.Add(new XElement(Rel + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", R.NamespaceName + "/" + kind),
                new XAttribute("Target", origin.MakeRelativeUri(destination).OriginalString)));
            dirty.Add(relPart);
            return id;
        }

        private void Index()
        {
            var document = Xml(Main);
            if (document == null || document.Root.Name != P + "presentation")
                throw new InvalidDataException("PowerPoint 표준 PPTX 파일을 열어 주세요.");
            var slides = document.Root.Element(P + "sldIdLst");
            if (slides == null) return;
            int slideNumber = 0;
            foreach (var slide in slides.Elements(P + "sldId"))
            {
                slideNumber++;
                string part = InternalPart(Main, FindRelationship(Main, (string)slide.Attribute(R + "id")));
                if (part == null) continue;
                var slideXml = Xml(part);
                if (slideXml == null) continue;
                var common = slideXml.Root.Element(P + "cSld");
                var shapes = common == null ? null : common.Element(P + "spTree");
                if (shapes != null) IndexShapes(part, (int)slide.Attribute("id"), slideNumber, shapes, true);
            }
        }

        private void IndexShapes(string part, int slideId, int number, XElement parent, bool topLevel, string ancestorLock = null)
        {
            foreach (var shape in parent.Elements())
            {
                if (shape.Name.Namespace != P || !LockKinds.ContainsKey(shape.Name.LocalName)) continue;
                var nv = shape.Elements().FirstOrDefault(x => x.Element(P + "cNvPr") != null);
                if (nv == null) continue;
                var info = nv.Element(P + "cNvPr");
                var props = nv.Element(P + "nvPr");
                var data = props == null ? null : props.Element(P + "custDataLst");
                var tagRef = data == null ? null : data.Element(P + "tags");
                var node = new ShapeNode { Shape = shape, Nv = nv, Part = part, DataRef = tagRef };
                node.TagPart = tagRef == null ? null : InternalPart(part,
                    FindRelationship(part, (string)tagRef.Attribute(R + "id")));
                node.Tags = node.TagPart == null ? null : Xml(node.TagPart);
                bool picture = shape.Name == P + "pic" && props != null &&
                    !props.Descendants().Any(x => x.Name.LocalName == "videoFile" ||
                        x.Name.LocalName == "audioFile" || x.Name.LocalName == "media");
                var lockKind = LockKinds[shape.Name.LocalName];
                var nonVisual = nv.Element(P + lockKind[0]);
                var lockElement = nonVisual == null ? null : nonVisual.Element(A + lockKind[1]);
                string noSelect = lockElement == null ? null : (string)lockElement.Attribute("noSelect");
                bool packageLocked = Tag(node, ImageSource.LockTag) != null || noSelect == "1" || noSelect == "true" || ancestorLock != null;
                node.Entry = new ShapeEntry
                {
                    SlideId = slideId, SlideNumber = number, ShapeId = (int)info.Attribute("id"),
                    Name = (string)info.Attribute("name"), TopLevel = topLevel, Picture = picture,
                    EditablePicture = picture && CanReplace(node),
                    Locked = packageLocked || Tag(node, "PPTTOOLS_SELECTION_LOCK") != null, PackageLocked = packageLocked,
                    PackageLockKey = packageLocked ? (ancestorLock ?? slideId + ":" + (int)info.Attribute("id")) : null,
                    Source = Tag(node, ImageSource.SourceTag), Hash = Tag(node, ImageSource.HashTag),
                    Filtered = Tag(node, "COREARC_FILTER_ORIGINAL") != null
                };
                nodes.Add(node.Entry.Key, node);
                items.Add(node.Entry);
                if (shape.Name == P + "grpSp") IndexShapes(part, slideId, number, shape, false, node.Entry.PackageLockKey);
            }
        }

        private static XElement Blip(ShapeNode node)
        {
            var fill = node.Shape.Element(P + "blipFill");
            return fill == null ? null : fill.Element(A + "blip");
        }

        private bool CanReplace(ShapeNode node)
        {
            var blip = Blip(node);
            if (blip == null || node.Nv.Element(P + "nvPr") == null) return false;
            // Alternate image layers carry a pre-rendered bitmap or SVG which PowerPoint may prefer.
            if (blip.Descendants().Any(x => x.Attributes().Any(a => a.Name == R + "embed" || a.Name == R + "link")))
                return false;
            var original = InternalPart(node.Part, FindRelationship(node.Part, (string)blip.Attribute(R + "embed")));
            if (original == null) return blip.Attribute(R + "link") != null;
            string extension = Path.GetExtension(original).ToLowerInvariant();
            return extension == ".png" || extension == ".jpg" || extension == ".jpeg";
        }

        private static string Tag(ShapeNode node, string name)
        {
            if (node.Tags == null) return null;
            var entry = node.Tags.Root.Elements(P + "tag").FirstOrDefault(x =>
                string.Equals((string)x.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));
            return entry == null ? null : (string)entry.Attribute("val");
        }

        private void SetTags(ShapeNode node, IDictionary<string, string> values)
        {
            if (node.Tags == null)
            {
                var props = node.Nv.Element(P + "nvPr");
                var data = props.Element(P + "custDataLst");
                if (data == null)
                {
                    data = new XElement(P + "custDataLst");
                    var ext = props.Element(P + "extLst");
                    if (ext == null) props.Add(data); else ext.AddBeforeSelf(data);
                }
                string part = "ppt/tags/byx_" + Guid.NewGuid().ToString("N") + ".xml";
                node.Tags = new XDocument(new XElement(P + "tagLst"));
                node.TagPart = part;
                xml.Add(part, node.Tags);
                string id = AddRelationship(node.Part, "tags", part);
                if (node.DataRef == null)
                {
                    node.DataRef = new XElement(P + "tags");
                    data.Add(node.DataRef);
                }
                node.DataRef.SetAttributeValue(R + "id", id);
                EnsureType("Override", "PartName", "/" + part,
                    "application/vnd.openxmlformats-officedocument.presentationml.tags+xml");
                dirty.Add(node.Part);
            }
            foreach (var change in values)
            {
                var existing = node.Tags.Root.Elements(P + "tag").FirstOrDefault(x =>
                    string.Equals((string)x.Attribute("name"), change.Key, StringComparison.OrdinalIgnoreCase));
                if (change.Value == null)
                {
                    if (existing != null) existing.Remove();
                }
                else if (existing != null) existing.SetAttributeValue("val", change.Value);
                else node.Tags.Root.Add(new XElement(P + "tag", new XAttribute("name", change.Key),
                    new XAttribute("val", change.Value)));
            }
            dirty.Add(node.TagPart);
        }

        private void EnsureType(string element, string key, string value, string contentType)
        {
            var types = Xml(Types);
            if (types.Root.Elements(Ct + element).Any(x =>
                    string.Equals((string)x.Attribute(key), value, StringComparison.OrdinalIgnoreCase))) return;
            types.Root.Add(new XElement(Ct + element, new XAttribute(key, value),
                new XAttribute("ContentType", contentType)));
            dirty.Add(Types);
        }

        private ShapeNode Node(string key)
        {
            ShapeNode node;
            if (!nodes.TryGetValue(key, out node))
                throw new InvalidOperationException("선택한 개체가 저장된 슬라이드에 없습니다.");
            return node;
        }

        public void SetLock(string key, bool locked)
        {
            var node = Node(key);
            if (locked == node.Entry.Locked) return;
            var kind = LockKinds[node.Shape.Name.LocalName];
            var nonVisual = node.Nv.Element(P + kind[0]);
            if ((locked && !node.Entry.TopLevel) || nonVisual == null || node.Nv.Element(P + "nvPr") == null)
                throw new InvalidOperationException("슬라이드의 그림, 도형, 텍스트 상자 또는 그룹 전체를 선택해 주세요.");
            var flags = new[] { "noSelect", "noMove", "noResize", "noGrp" }.Concat(kind.Skip(2)).ToArray();
            var lockElement = nonVisual.Element(A + kind[1]);
            if (locked)
            {
                bool created = lockElement == null;
                if (created)
                {
                    lockElement = new XElement(A + kind[1]);
                    nonVisual.AddFirst(lockElement);
                }
                string original = (created ? "1" : "0") + "|" + string.Join("|", flags.Select(
                    name => (string)lockElement.Attribute(name) ?? "-"));
                foreach (var name in flags) lockElement.SetAttributeValue(name, "1");
                SetTags(node, new Dictionary<string, string> { { ImageSource.LockTag, original } });
            }
            else
            {
                string legacy = Tag(node, ImageSource.LockTag);
                if (legacy != null)
                {
                    var original = legacy.Split('|');
                    if (original.Length != flags.Length + 1) throw new InvalidDataException("잠금 정보를 읽을 수 없습니다.");
                    if (lockElement != null) {
                        for (int i = 0; i < flags.Length; i++)
                            lockElement.SetAttributeValue(flags[i], original[i + 1] == "-" ? null : original[i + 1]);
                        if (original[0] == "1" && !lockElement.HasAttributes && !lockElement.HasElements) lockElement.Remove();
                    }
                }
                // Explicit unlock also removes a native selection lock without a BYX tag.
                if (lockElement != null) lockElement.SetAttributeValue("noSelect", null);
                SetTags(node, new Dictionary<string, string> { { ImageSource.LockTag, null }, { "PPTTOOLS_SELECTION_LOCK", null } });
            }
            node.Entry.Locked = locked;
            node.Entry.PackageLocked = locked;
            dirty.Add(node.Part);
        }

        public void SetImage(string key, string source, ImageAsset image,bool repairMissing=false)
        {
            var node = Node(key);
            var blip = Blip(node);
            bool missing=blip!=null && !blip.DescendantsAndSelf().Attributes().Any(a=>a.Name==R+"embed" || a.Name==R+"link");
            if (!node.Entry.EditablePicture && !(repairMissing && missing))
                throw new InvalidOperationException("일반 JPG·PNG 그림을 선택해 주세요. 고급 이미지 필터가 적용된 그림은 연결할 수 없습니다.");
            string part = "ppt/media/byx_" + image.Hash + "." + image.Extension;
            if (zip.GetEntry(part) == null && !media.ContainsKey(part)) media.Add(part, image.Bytes);
            EnsureType("Default", "Extension", image.Extension, "image/" + image.Extension);
            string newId = AddRelationship(node.Part, "image", part);
            foreach (var name in new[] { "embed", "link" })
            {
                string oldId = (string)blip.Attribute(R + name);
                if (oldId != null && oldId != newId) oldRelationships.Add(node.Part + "|" + oldId);
            }
            blip.SetAttributeValue(R + "embed", newId);
            blip.SetAttributeValue(R + "link", null);
            SetTags(node, new Dictionary<string, string>
            {
                { ImageSource.SourceTag, source }, { ImageSource.HashTag, image.Hash }
            });
            dirty.Add(node.Part);
        }

        public void Detach(string key)
        {
            var node = Node(key);
            if (node.Entry.Source == null) return;
            SetTags(node, new Dictionary<string, string>
            {
                { ImageSource.SourceTag, null }, { ImageSource.HashTag, null }
            });
        }
        internal PicturePlacement StoredCrop(string key,float width,float height) {
            var crop=Node(key).Shape.Element(P+"blipFill").Element(A+"srcRect");
            Func<string,double> read=n=>crop==null?0:((double?)crop.Attribute(n)??0)/100000;
            double l=read("l"),r=read("r"),t=read("t"),b=read("b");
            if(1-l-r<=0 || 1-t-b<=0)throw new InvalidDataException("저장된 크롭 범위가 올바르지 않습니다.");
            float pw=(float)(width/(1-l-r)),ph=(float)(height/(1-t-b));
            return new PicturePlacement{Width=pw,Height=ph,OffsetX=(float)((r-l)*pw/2),OffsetY=(float)((b-t)*ph/2)};
        }
        internal void SetImagePlacement(string key,string source,ImageAsset image,float width,float height,float pw,float ph,float ox,float oy,bool preserveFilter,string name,int flipH,int flipV,bool repairMissing=false) {
            SetImage(key,source,image,repairMissing);var node=Node(key);
            var fill=node.Shape.Element(P+"blipFill");var crop=fill.Element(A+"srcRect");
            if(crop==null){crop=new XElement(A+"srcRect");fill.Element(A+"blip").AddAfterSelf(crop);}
            crop.SetAttributeValue("l",(int)Math.Round(((pw-width)/2-ox)/pw*100000));
            crop.SetAttributeValue("r",(int)Math.Round(((pw-width)/2+ox)/pw*100000));
            crop.SetAttributeValue("t",(int)Math.Round(((ph-height)/2-oy)/ph*100000));
            crop.SetAttributeValue("b",(int)Math.Round(((ph-height)/2+oy)/ph*100000));
            if(name!=null)node.Nv.Element(P+"cNvPr").SetAttributeValue("name",name);
            var transform=node.Shape.Element(P+"spPr").Element(A+"xfrm");
            transform.SetAttributeValue("flipH",flipH==-1?"1":null);transform.SetAttributeValue("flipV",flipV==-1?"1":null);
            var tags=new Dictionary<string,string>{{"PPTTOOLS_NO_EXPORT",null}};
            if(!preserveFilter)foreach(string tag in new[]{"COREARC_FILTER_ORIGINAL","COREARC_FILTER_SOURCE","COREARC_FILTER_NOEXPORT","COREARC_FILTER_SETTINGS"})tags[tag]=null;
            SetTags(node,tags);dirty.Add(node.Part);
        }
        internal string GroupShapes(IList<string> keys,float left,float top,float width,float height) {
            var selected=keys.Select(Node).ToList();if(selected.Count<2 || selected.Any(x=>!x.Entry.TopLevel || x.Part!=selected[0].Part))throw new InvalidOperationException("같은 슬라이드의 개체를 두 개 이상 선택하세요.");
            var tree=selected[0].Shape.Parent;
            int id=tree.Descendants(P+"cNvPr").Max(x=>(int)x.Attribute("id"))+1;
            Func<string,string,float,string,float,XElement> pair=(element,a,x,b,y)=>new XElement(A+element,new XAttribute(a,(long)Math.Round(x*12700)),new XAttribute(b,(long)Math.Round(y*12700)));
            var group=new XElement(P+"grpSp",new XElement(P+"nvGrpSpPr",new XElement(P+"cNvPr",new XAttribute("id",id),new XAttribute("name","도표 그룹")),new XElement(P+"cNvGrpSpPr"),new XElement(P+"nvPr")),
                new XElement(P+"grpSpPr",new XElement(A+"xfrm",pair("off","x",left,"y",top),pair("ext","cx",width,"cy",height),pair("chOff","x",left,"y",top),pair("chExt","cx",width,"cy",height))));
            var shapes=tree.Elements().Where(x=>selected.Any(n=>n.Shape==x)).ToList();shapes.Last().AddAfterSelf(group);
            foreach(var shape in shapes){shape.Remove();group.Add(shape);}dirty.Add(selected[0].Part);return selected[0].Entry.SlideId+":"+id;
        }
        internal int ImageFlip(string key) {
            var transform=Node(key).Shape.Element(P+"spPr").Element(A+"xfrm");
            string h=(string)transform.Attribute("flipH"),v=(string)transform.Attribute("flipV");return (h=="1" || h=="true"?1:0)+(v=="1" || v=="true"?2:0);
        }

        public byte[] ImageBytes(string key, out string extension)
        {
            extension = null;
            var node = Node(key);
            if (!node.Entry.Picture) return null;
            var blip = Blip(node);
            if (blip == null) return null;
            string part = InternalPart(node.Part, FindRelationship(node.Part, (string)blip.Attribute(R + "embed")));
            if (part == null) return null;
            extension = Path.GetExtension(part).ToLowerInvariant();
            var entry = zip.GetEntry(part);
            if (entry == null || entry.Length > 128L * 1024 * 1024) return null;
            using (var input = entry.Open())
            using (var output = new MemoryStream()) { input.CopyTo(output); return output.ToArray(); }
        }

        internal Image PictureThumbnail(string key, int width, int height)
        {
            string extension; byte[] bytes=ImageBytes(key,out extension);
            if(bytes==null) return null;
            var node=Node(key);
            var fill=node.Shape.Element(P+"blipFill");
            var crop=fill==null?null:fill.Element(A+"srcRect");
            Func<string,double> edge=name=>crop==null?0:((double?)crop.Attribute(name)??0)/100000.0;
            var transform=node.Shape.Element(P+"spPr");
            var xfrm=transform==null?null:transform.Element(A+"xfrm");
            var extent=xfrm==null?null:xfrm.Element(A+"ext");
            using(var stream=new MemoryStream(bytes))
            using(var source=Image.FromStream(stream)) {
                float l=(float)edge("l"),t=(float)edge("t"),r=(float)edge("r"),b=(float)edge("b");
                float cw=Math.Max(.01f,source.Width*(1-l-r)),ch=Math.Max(.01f,source.Height*(1-t-b));
                double ratio=extent==null?cw/ch:((double?)extent.Attribute("cx")??cw)/Math.Max(1,(double?)extent.Attribute("cy")??ch);
                  if(ratio<=0 || double.IsNaN(ratio) || double.IsInfinity(ratio))ratio=1;
                  float angle=xfrm==null?0:(float)(((double?)xfrm.Attribute("rot")??0)/60000.0);
                  double radians=angle*Math.PI/180,cos=Math.Abs(Math.Cos(radians)),sin=Math.Abs(Math.Sin(radians));
                  double scale=Math.Min(width/(ratio*cos+sin),height/(ratio*sin+cos));
                  float dw=(float)(ratio*scale),dh=(float)scale;
                var bitmap=new Bitmap(width,height);
                using(var g=Graphics.FromImage(bitmap)) {
                    g.Clear(Color.White);g.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                      g.TranslateTransform(width/2f,height/2f);g.RotateTransform(angle);
                      if(xfrm!=null)g.ScaleTransform((string)xfrm.Attribute("flipH")=="1" || (string)xfrm.Attribute("flipH")=="true"?-1:1,(string)xfrm.Attribute("flipV")=="1" || (string)xfrm.Attribute("flipV")=="true"?-1:1);
                      g.DrawImage(source,new RectangleF(-dw/2,-dh/2,dw,dh),new RectangleF(source.Width*l,source.Height*t,cw,ch),GraphicsUnit.Pixel);
                }
                return bitmap;
            }
        }

        private void PruneUnusedMedia()
        {
            foreach (var pending in oldRelationships)
            {
                var keys = pending.Split('|');
                var slide = Xml(keys[0]);
                if (slide.Descendants().Attributes().Any(x => x.Name.Namespace == R && x.Value == keys[1])) continue;
                var relationship = FindRelationship(keys[0], keys[1]);
                if (relationship == null || (string)relationship.Attribute("Type") != R.NamespaceName + "/image")
                    continue;
                string part = InternalPart(keys[0], relationship);
                if (part != null) oldMedia.Add(part);
                relationship.Remove();
                dirty.Add(Relationships(keys[0]));
            }
            if (oldMedia.Count == 0) return;
            var related = zip.Entries.Select(x => x.FullName).Concat(dirty).Distinct()
                .Where(x => x.EndsWith(".rels", StringComparison.Ordinal)).ToArray();
            foreach (var relPart in related)
            {
                int separator = relPart.LastIndexOf("_rels/", StringComparison.Ordinal);
                if (separator < 0) continue;
                string owner = relPart.Substring(0, separator) +
                    relPart.Substring(separator + 6, relPart.Length - separator - 11);
                foreach (var rel in Xml(relPart).Root.Elements(Rel + "Relationship"))
                    oldMedia.Remove(InternalPart(owner, rel));
                if (oldMedia.Count == 0) return;
            }
            foreach (var part in oldMedia.Where(x => x.StartsWith("ppt/media/", StringComparison.Ordinal)))
            {
                var existing = zip.GetEntry(part);
                if (existing != null) existing.Delete();
                var types = Xml(Types);
                var overrides = types.Root.Elements(Ct + "Override")
                    .Where(x => (string)x.Attribute("PartName") == "/" + part).ToArray();
                foreach (var entry in overrides) entry.Remove();
                if (overrides.Length > 0) dirty.Add(Types);
                media.Remove(part);
            }
        }

        public void Save()
        {
            PruneUnusedMedia();
            foreach (string part in dirty)
            {
                var previous = zip.GetEntry(part);
                if (previous != null) previous.Delete();
                using (var stream = zip.CreateEntry(part, CompressionLevel.Fastest).Open())
                    xml[part].Save(stream, SaveOptions.DisableFormatting);
            }
            foreach (var blob in media)
                using (var stream = zip.CreateEntry(blob.Key, CompressionLevel.NoCompression).Open())
                    stream.Write(blob.Value, 0, blob.Value.Length);
        }

        public void Dispose() { zip.Dispose(); }
    }
}
