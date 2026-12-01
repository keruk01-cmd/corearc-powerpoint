using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Byx.PowerPointTools
{
    internal sealed class SymbolItem
    {
        public string Name, File, Preview;
        public bool Native;
    }

    internal sealed class SymbolLibrary
    {
        private readonly string root;
        public SymbolLibrary() : this(Path.Combine(PowerPointSession.Home, "library")) { }
        internal SymbolLibrary(string directory) { root = Path.GetFullPath(directory); }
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
            MigrateLegacy();
            var result = Directory.GetFiles(root).Where(IsAsset).Select(file => new SymbolItem {
                Name = Path.GetFileNameWithoutExtension(file), File = file,
                Native = Path.GetExtension(file).Equals(".pptx", StringComparison.OrdinalIgnoreCase),
                Preview = Path.GetExtension(file).Equals(".pptx", StringComparison.OrdinalIgnoreCase) ?
                    Path.Combine(root, ".previews", Path.GetFileName(file) + ".png") : file }).ToList();
            // Read existing v0.1 libraries without deleting or moving the user's data.
            foreach (string folder in Directory.GetDirectories(root).Where(x => !Path.GetFileName(x).StartsWith(".")))
            {
                string label = Path.Combine(folder, "name.txt");
                string file = Directory.GetFiles(folder, "symbol.*").FirstOrDefault(IsAsset);
                if (file == null || !File.Exists(label)) continue;
                bool native = Path.GetExtension(file).Equals(".pptx", StringComparison.OrdinalIgnoreCase);
                result.Add(new SymbolItem { Name = File.ReadAllText(label), File = file, Native = native,
                    Preview = native ? Path.Combine(folder, "preview.png") : file });
            }
            return result.OrderBy(x => x.Name).ToList();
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
            return new[] { ".png", ".jpg", ".jpeg", ".pptx" }.Contains(Path.GetExtension(file).ToLowerInvariant()) && !Path.GetFileName(file).StartsWith(".");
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

        public void Delete(SymbolItem item)
        {
            string full = Path.GetFullPath(item.File);
            if (!full.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("라이브러리 밖의 파일은 삭제할 수 없습니다.");
            string trash = Path.Combine(root, ".trash", DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(trash);
            File.Move(full, Path.Combine(trash, Path.GetFileName(full)));
            if (item.Preview != item.File && File.Exists(item.Preview))
                File.Move(item.Preview, Path.Combine(trash, "preview.png"));
        }
    }
}
