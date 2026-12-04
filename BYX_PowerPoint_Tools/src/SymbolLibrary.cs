using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using System.Xml.Linq;

namespace Byx.PowerPointTools
{
    internal sealed class SymbolItem
    {
        public string Name, File, Preview, Category, Keywords, Kind, Style;
        public bool Native;
        internal string DisplayHash;
        internal string CacheStamp;
    }

    internal sealed class SymbolLibrary
    {
        private readonly string root;
        private readonly bool templates;
        private Dictionary<string,SymbolItem> catalog=new Dictionary<string,SymbolItem>(StringComparer.OrdinalIgnoreCase);
        private string CatalogFile {get{return Path.Combine(root,".corearc-catalog.xml");}}
        private static string AssetStamp(string file,string metadata,string keywords) {
            var info=new FileInfo(file);
            return info.Length+"|"+info.LastWriteTimeUtc.Ticks+"|"+File.GetLastWriteTimeUtc(metadata).Ticks+"|"+File.GetLastWriteTimeUtc(keywords).Ticks;
        }
        private void LoadCatalog() {
            catalog.Clear();
            if(!File.Exists(CatalogFile))return;
            try {
                using(var reader=XmlReader.Create(CatalogFile,new XmlReaderSettings {DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=32*1024*1024}))
                foreach(var item in XDocument.Load(reader).Root.Elements("item")) {
                    string file=Path.GetFullPath(Path.Combine(root,(string)item.Attribute("file")));
                    if(!file.StartsWith(root+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))continue;
                    catalog[file]=new SymbolItem {File=file,Name=(string)item.Attribute("name"),Category=(string)item.Attribute("category"),Keywords=(string)item.Attribute("keywords"),Kind=(string)item.Attribute("kind"),Style=(string)item.Attribute("style"),DisplayHash=(string)item.Attribute("hash"),CacheStamp=(string)item.Attribute("stamp")};
                }
            }catch(Exception error){catalog.Clear();PowerPointSession.Log(error);}
        }
        internal void SaveCatalog(IList<SymbolItem> items) {
            string temp=CatalogFile+"."+Guid.NewGuid().ToString("N");
            try {
                var document=new XDocument(new XElement("catalog",items.Where(x=>x.CacheStamp!=null).Select(x=>new XElement("item",
                    new XAttribute("file",x.File.Substring(root.Length+1)),new XAttribute("name",x.Name??""),new XAttribute("category",x.Category??""),
                    new XAttribute("keywords",x.Keywords??""),new XAttribute("kind",x.Kind??""),new XAttribute("style",x.Style??""),
                    new XAttribute("stamp",x.CacheStamp),x.DisplayHash==null?null:new XAttribute("hash",x.DisplayHash)))));
                document.Save(temp);if(File.Exists(CatalogFile))File.Replace(temp,CatalogFile,null);else File.Move(temp,CatalogFile);
            }catch(Exception error){PowerPointSession.Log(error);}finally{try{if(File.Exists(temp))File.Delete(temp);}catch{}}
        }
        private static readonly Dictionary<string,string> displayHashes=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        internal static void PrepareDisplayHashes(IList<SymbolItem> items)
        {
            // Persist content hashes so later loads never decode or hash unchanged icons.
            foreach(var group in items.Where(x=>x.Kind=="icon" && x.DisplayHash==null).GroupBy(x=>new FileInfo(x.File).Length)) {
                foreach(var item in group) {
                    string key=item.File+"|"+File.GetLastWriteTimeUtc(item.File).Ticks+"|"+group.Key;
                    lock(displayHashes) {
                        string hash;
                        if(!displayHashes.TryGetValue(key,out hash)) {
                            using(var stream=File.OpenRead(item.File))using(var sha=System.Security.Cryptography.SHA256.Create())hash=BitConverter.ToString(sha.ComputeHash(stream));
                            if(displayHashes.Count>16384)displayHashes.Clear();displayHashes[key]=hash;
                        }
                        item.DisplayHash=hash;
                    }
                }
            }
        }
        internal static IEnumerable<SymbolItem> DisplayItems(IEnumerable<SymbolItem> items,string category)
        {
            var concepts=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var hashes=new HashSet<string>(StringComparer.Ordinal);
            foreach(var item in items.OrderBy(x=>x.Category.StartsWith("건축 프로그램") || x.Category.StartsWith("교통")?0:1).ThenBy(x=>x.Style=="rounded"?0:1)) {
                if(item.Kind=="icon") {
                    if((string.IsNullOrEmpty(category) || category=="전체") && !concepts.Add(Path.GetFileNameWithoutExtension(item.File)))continue;
                    string hash=item.DisplayHash;
                    if(hash==null) {
                    string key=item.File+"|"+File.GetLastWriteTimeUtc(item.File).Ticks;
                    lock(displayHashes) {
                    if(!displayHashes.TryGetValue(key,out hash)) {
                        using(var stream=File.OpenRead(item.File))using(var sha=System.Security.Cryptography.SHA256.Create())hash=BitConverter.ToString(sha.ComputeHash(stream));
                        if(displayHashes.Count>4096)displayHashes.Clear();displayHashes[key]=hash;
                    }
                    item.DisplayHash=hash;
                    }
                    }
                    if(!hashes.Add(hash))continue;
                }
                yield return item;
            }
        }
        public SymbolLibrary() : this(Path.Combine(PowerPointSession.Home, "library")) { }
        internal SymbolLibrary(string directory) : this(directory, false) { }
        internal SymbolLibrary(string directory, bool templateLibrary) { root = Path.GetFullPath(directory); templates = templateLibrary; }
        public void Open()
        {
            Directory.CreateDirectory(root);
            System.Diagnostics.Process.Start("explorer.exe", "\"" + root + "\"");
        }

        internal static string SafeName(string name)
        {
            string result = new string((name ?? "").Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c).ToArray()).Trim().TrimEnd('.');
            if (result.Length > 70) result = result.Substring(0, 70);
            if (string.IsNullOrWhiteSpace(result)) result = "심볼";
            string stem = result.Split('.')[0].ToUpperInvariant();
            if (new[] { "CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9" }.Contains(stem)) result = "_" + result;
            return result;
        }

        public IEnumerable<SymbolItem> Read()
        {
            if (!Directory.Exists(root)) return Enumerable.Empty<SymbolItem>();
            if (!templates) MigrateLegacy();
            LoadCatalog();
            return ReadFolder(root).OrderBy(x => x.Category).ThenBy(x => x.Name).ToList();
        }

        private IEnumerable<SymbolItem> ReadFolder(string folder)
        {
            foreach (string file in Directory.GetFiles(folder).Where(IsSupported))
            {
                bool native = new[] { ".pptx", ".potx" }.Contains(Path.GetExtension(file).ToLowerInvariant());
                bool recipe=Path.GetExtension(file).Equals(".symbol",StringComparison.OrdinalIgnoreCase);
                string keywords = file + ".keywords.txt";
                var item = new SymbolItem { Name = Path.GetFileNameWithoutExtension(file), File = file, Native = native,Kind="",Style="",
                    Category = folder == root ? (templates ? "내 양식" : "내 심볼") : folder.Substring(root.Length + 1).Replace('\\', '/'),
                    Keywords = "",
                    Preview = native || recipe ? Path.Combine(folder, ".previews", Path.GetFileName(file) + ".png") : file };
                string metadata=recipe?file:file+".asset.xml";
                string cacheStamp=AssetStamp(file,metadata,keywords);
                SymbolItem cached;
                if(catalog.TryGetValue(file,out cached) && cached.CacheStamp==cacheStamp) {
                    cached.Native=native;cached.Preview=item.Preview;yield return cached;continue;
                }
                item.CacheStamp=cacheStamp;
                if(File.Exists(metadata)) {
                    try {
                        using(var reader=XmlReader.Create(metadata,new XmlReaderSettings { DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=65536 })) {
                            var asset=XDocument.Load(reader).Root;
                            item.Kind=(string)asset.Attribute("kind")??"";item.Style=(string)asset.Attribute("style")??"";
                            item.Name=(string)asset.Attribute("name")??item.Name;item.Keywords=(string)asset.Attribute("keywords")??item.Keywords;
                            item.Category=(string)asset.Attribute("category")??item.Category;
                        }
                    } catch(Exception error) { PowerPointSession.Log(error); }
                }
                if(item.Category.StartsWith("Google Rounded/")){item.Style="rounded";item.Category=item.Category.Substring("Google Rounded/".Length);}
                else if(item.Category.StartsWith("Google Outlined/")){item.Style="outlined";item.Category=item.Category.Substring("Google Outlined/".Length);}
                else if(item.Category.StartsWith("COREARC 편집/"))item.Category=item.Category.Substring("COREARC 편집/".Length);
                // User tags override bundled metadata, including an intentionally empty value.
                if(File.Exists(keywords))item.Keywords=File.ReadAllText(keywords);
                yield return item;
            }
            foreach (string child in Directory.GetDirectories(folder).Where(x => !Path.GetFileName(x).StartsWith(".") &&
                (File.GetAttributes(x) & FileAttributes.ReparsePoint) == 0))
                foreach (var item in ReadFolder(child)) yield return item;
        }

        private bool IsSupported(string file)
        {
            if (Path.GetFileName(file).StartsWith(".")) return false;
            return templates ? new[] { ".pptx", ".potx" }.Contains(Path.GetExtension(file).ToLowerInvariant()) : IsAsset(file);
        }

        internal static bool Matches(SymbolItem item, string category, string query)
        {
            if (!string.IsNullOrEmpty(category) && category != "전체" && item.Category != category &&
                !item.Category.StartsWith(category + "/", StringComparison.OrdinalIgnoreCase)) return false;
            string text = item.Name + " " + item.Category + " " + item.Keywords;
            return (query ?? "").Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .All(word => text.IndexOf(word, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private void MigrateLegacy()
        {
            foreach (string folder in Directory.GetDirectories(root).Where(x => !Path.GetFileName(x).StartsWith(".")))
            {
                string label = Path.Combine(folder, "name.txt");
                string file = Directory.GetFiles(folder, "symbol.*").FirstOrDefault(IsAsset);
                if (file == null || !File.Exists(label)) continue;
                string marker = Path.Combine(folder, ".flattened");
                if (!File.Exists(marker))
                {
                    Put(File.ReadAllText(label), Path.GetFileName(file), (target, preview) => {
                        File.Copy(file, target);
                        string oldPreview = Path.Combine(folder, "preview.png");
                        if (File.Exists(oldPreview)) File.Copy(oldPreview, preview);
                    });
                    File.WriteAllText(marker, "1");
                }
                string archive = Path.Combine(root, ".legacy"); Directory.CreateDirectory(archive);
                string destination = Path.Combine(archive, Path.GetFileName(folder));
                if (!Directory.Exists(destination)) Directory.Move(folder, destination);
            }
        }

        private static bool IsAsset(string file)
        {
            return new[] { ".png", ".jpg", ".jpeg", ".pptx", ".symbol" }.Contains(Path.GetExtension(file).ToLowerInvariant()) && !Path.GetFileName(file).StartsWith(".");
        }

        public void Put(string title, string assetName, Action<string, string> write)
        {
            Directory.CreateDirectory(root);
            string name = SafeName(title), extension = Path.GetExtension(assetName);
            string target = Path.Combine(root, name + extension);
            for (int suffix = 2; File.Exists(target); suffix++) target = Path.Combine(root, name + " (" + suffix + ")" + extension);
            string stage = Path.Combine(root, ".pending_" + Guid.NewGuid().ToString("N") + extension);
            string preview = stage + ".png";
            try
            {
                write(stage, preview);
                if (!File.Exists(stage)) throw new IOException("심볼을 저장하지 못했습니다.");
                if (File.Exists(preview))
                {
                    string previews = Path.Combine(root, ".previews"); Directory.CreateDirectory(previews);
                    File.Move(preview, Path.Combine(previews, Path.GetFileName(target) + ".png"));
                }
                File.Move(stage, target);
            }
            finally { PowerPointSession.TryDelete(stage); PowerPointSession.TryDelete(preview); }
        }

        internal void SetKeywords(SymbolItem item,string value)
        {
            string full=Path.GetFullPath(item.File);
            if(!full.StartsWith(root+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase) || !File.Exists(full))
                throw new InvalidOperationException("라이브러리 안의 심볼을 선택하세요.");
            File.WriteAllText(full+".keywords.txt",value);
            item.Keywords=value;
        }

        public void Delete(SymbolItem item)
        {
            string full = Path.GetFullPath(item.File);
            if (!full.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("라이브러리 밖의 파일은 삭제할 수 없습니다.");
            string trash = Path.Combine(root, ".trash", DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(trash);
            File.Move(full, Path.Combine(trash, Path.GetFileName(full)));
            if (File.Exists(full + ".keywords.txt")) File.Move(full + ".keywords.txt", Path.Combine(trash, "keywords.txt"));
            if (File.Exists(full + ".asset.xml")) File.Move(full + ".asset.xml", Path.Combine(trash, "asset.xml"));
            if (item.Preview != item.File && File.Exists(item.Preview))
                File.Move(item.Preview, Path.Combine(trash, "preview.png"));
        }
    }
}
