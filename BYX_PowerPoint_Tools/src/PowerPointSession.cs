using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    internal sealed partial class PowerPointSession
    {
        internal static readonly string Home = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "BYX", "PowerPointTools");
        private const int NormalView = 9, SlideView = 1, ShapeSelection = 2, TextSelection = 3;
        private readonly dynamic app;
        private readonly Dictionary<string, DeckCache> decks =
            new Dictionary<string, DeckCache>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, SourceProbe> probes =
            new Dictionary<string, SourceProbe>(StringComparer.OrdinalIgnoreCase);
        private DateTime lastAuto, retryAutoAfter;
        public bool Busy { get; private set; }
        public bool DialogOpen { get; set; }
        public bool Auto { get; set; }
        public string LastLock { get; private set; }
        public int LastLockSlide { get; private set; }
        public string LastLockDeck { get; private set; }
        public string Notice { get; private set; }
        public int Tab { get; set; }
        public event Action<string> Message;
        internal event Action<int, string> RefreshProgress;

        private void ReportRefresh(int percent, string text)
        {
            if (RefreshProgress != null) RefreshProgress(percent, text);
        }

        private sealed class DeckCache
        {
            public string Stamp;
            public IList<ShapeEntry> Entries;
        }

        private sealed class SourceProbe
        {
            public string Stamp, Hash;
        }

        public PowerPointSession(object application)
        {
            app = application;
            Auto = false;
            Tab = 1;
        }

        internal static void Log(Exception error)
        {
            try
            {
                Directory.CreateDirectory(Home);
                string log = Path.Combine(Home, "addin.log");
                if (File.Exists(log) && new FileInfo(log).Length > 1048576) File.Delete(log);
                File.AppendAllText(log, DateTime.Now.ToString("s") + " " + error + Environment.NewLine);
            }
            catch { }
        }

        public void Say(string value)
        {
            Notice = value;
            if (Message != null) Message(value);
        }

        public dynamic Window()
        {
            try { return app.ActiveWindow; }
            catch (COMException) { return null; }
        }

        public string Deck(object activeWindow)
        {
            if (activeWindow == null) return null;
            dynamic window = activeWindow;
            dynamic doc = window.Presentation;
            string path = (string)doc.FullName;
            return Path.IsPathRooted(path) ? path : null;
        }

        public HashSet<IntPtr> OpenWindows()
        {
            var result = new HashSet<IntPtr>();
            dynamic windows = app.Windows;
            for (int i = 1; i <= (int)windows.Count; i++)
                result.Add(WindowIdentity((object)windows.Item(i)));
            return result;
        }

        public static IntPtr WindowIdentity(object window)
        {
            // Prefer the native document-window handle. COM wrappers can be re-created
            // when focus enters a custom task pane; their pointer is not a durable UI key.
            try { dynamic value = window; long hwnd = Convert.ToInt64(value.HWND); if(hwnd!=0) return new IntPtr(hwnd); }
            catch (Exception) { }
            IntPtr identity = Marshal.GetIUnknownForObject(window);
            Marshal.Release(identity);
            return identity;
        }

        private static bool IsPptx(string path)
        {
            return path != null && string.Equals(Path.GetExtension(path), ".pptx",
                StringComparison.OrdinalIgnoreCase);
        }

        public string RequireDeck(bool offerSave)
        {
            dynamic window = Window();
            if (window == null) throw new InvalidOperationException("PowerPoint 프레젠테이션을 열어 주세요.");
            dynamic doc = window.Presentation;
            string path = Deck((object)window);
            if (path == null && offerSave)
            {
                using (var dialog = new SaveFileDialog
                {
                    DefaultExt = "pptx", Filter = "PowerPoint 프레젠테이션 (*.pptx)|*.pptx",
                    AddExtension = true, FileName = (string)doc.Name
                })
                {
                    DialogOpen = true;
                    try
                    {
                        if (dialog.ShowDialog() != DialogResult.OK) return null;
                        doc.SaveAs(dialog.FileName, 24, -2);
                        path = Deck((object)window);
                    }
                    finally { DialogOpen = false; }
                }
            }
            if (!IsPptx(path) || !File.Exists(path))
                throw new InvalidOperationException("먼저 로컬 파일 또는 네트워크 공유에 표준 .pptx로 저장해 주세요.");
            if (Convert.ToBoolean(doc.ReadOnly))
                throw new InvalidOperationException("읽기 전용 프레젠테이션입니다.");
            return path;
        }

        public bool SlideShowRunning() { return (int)app.SlideShowWindows.Count > 0; }

        public bool IsNormalEditing()
        {
            dynamic window = Window();
            if (window == null) return false;
            int viewType = (int)window.ViewType;
            return viewType == NormalView || viewType == SlideView;
        }

        public bool OwnsEditingWindow(IntPtr target)
        {
            if (!IsNormalEditing() || SlideShowRunning() || target == IntPtr.Zero) return false;
            return KeyboardHook.IsEditorWindow(target);
        }

        public bool HasShapeSelection()
        {
            dynamic window = Window();
            return window != null && (int)window.Selection.Type == ShapeSelection;
        }

        public bool HasTextSelection()
        {
            dynamic window = Window();
            return window != null && (int)window.Selection.Type == TextSelection;
        }

        private dynamic CurrentSlide()
        {
            if (!IsNormalEditing()) throw new InvalidOperationException("슬라이드 기본 보기에서 실행해 주세요.");
            dynamic window = Window();
            dynamic slide = window.View.Slide;
            if (slide == null) throw new InvalidOperationException("슬라이드를 선택해 주세요.");
            return slide;
        }

        public int CurrentSlideId()
        {
            if (!IsNormalEditing()) return 0;
            return (int)CurrentSlide().SlideID;
        }

        private dynamic SelectedRange()
        {
            if (!HasShapeSelection() && !HasTextSelection()) throw new InvalidOperationException("슬라이드에서 개체를 선택해 주세요.");
            dynamic window = Window();
            dynamic selection = window.Selection;
            if (Convert.ToBoolean(selection.HasChildShapeRange)) return selection.ChildShapeRange;
            return selection.ShapeRange;
        }

        private List<string> SelectionKeys()
        {
            int id = CurrentSlideId();
            dynamic range = SelectedRange();
            var keys = new List<string>();
            for (int i = 1; i <= (int)range.Count; i++) keys.Add(id + ":" + (int)range.Item(i).Id);
            return keys;
        }

        private static string Stamp(string path)
        {
            var info = new FileInfo(path);
            return info.Exists ? info.Length + ":" + info.LastWriteTimeUtc.Ticks : null;
        }

        public IList<ShapeEntry> Entries(string path)
        {
            if (!IsPptx(path)) return new List<ShapeEntry>();
            string stamp = Stamp(path);
            if (stamp == null) return new List<ShapeEntry>();
            DeckCache cache;
            if (decks.TryGetValue(path, out cache) && cache.Stamp == stamp) return cache.Entries;
            using (var package = new PresentationPackage(path, false))
            {
                IList<ShapeEntry> entries = package.Items.ToList();
                decks[path] = new DeckCache { Stamp = stamp, Entries = entries };
                return entries;
            }
        }

        public bool HasUnsavedChanges()
        {
            dynamic window = Window();
            return window != null && !Convert.ToBoolean(window.Presentation.Saved);
        }

        public IList<ShapeEntry> IncludeUnsavedPictures(IList<ShapeEntry> saved)
        {
            dynamic window = Window();
            if (window == null) return saved;
            dynamic slides = window.Presentation.Slides;
            var result = new List<ShapeEntry>();
            var known = saved.ToDictionary(x => x.Key);
            for (int number = 1; number <= (int)slides.Count; number++)
            {
                dynamic slide = slides.Item(number);
                int id = (int)slide.SlideID;
                AddLivePictures((object)slide.Shapes, id, number, known, result);
            }
            return result;
        }

        private static void AddLivePictures(object collection, int slideId, int number,
            Dictionary<string, ShapeEntry> known, List<ShapeEntry> result)
        {
            dynamic shapes = collection;
            for (int i = 1; i <= (int)shapes.Count; i++)
            {
                dynamic shape = shapes.Item(i);
                int type = (int)shape.Type, id = (int)shape.Id;
                ShapeEntry saved;
                known.TryGetValue(slideId + ":" + id, out saved);
                if (type == 13 || type == 11 || (saved != null && saved.Locked))
                {
                    bool picture = type == 13 || type == 11;
                    string source = saved == null && picture ? ReadTag((object)shape, ImageSource.SourceTag) :
                        (saved == null ? null : saved.Source);
                    if (string.IsNullOrEmpty(source)) source = null;
                    result.Add(new ShapeEntry
                    {
                        SlideId = slideId, SlideNumber = number, ShapeId = id, Name = (string)shape.Name,
                        Picture = picture, Locked = saved != null && saved.Locked, Source = source,
                        Hash = saved == null && source != null ? ReadTag((object)shape, ImageSource.HashTag) :
                            (saved == null ? null : saved.Hash),
                        EditablePicture = saved == null ? source != null : saved.EditablePicture
                    });
                }
                if (type == 6) AddLivePictures((object)shape.GroupItems, slideId, number, known, result);
            }
        }

        private static string ReadTag(object value, string name)
        {
            dynamic shape = value;
            try { return (string)shape.Tags.Item(name); }
            catch (COMException) { return null; }
            catch (ArgumentException) { return null; }
        }

        private static dynamic FindShape(object collection, int id)
        {
            dynamic shapes = collection;
            for (int i = 1; i <= (int)shapes.Count; i++)
            {
                try {
                dynamic shape = shapes.Item(i);
                if ((int)shape.Id == id) return shape;
                if ((int)shape.Type == 6)
                {
                    object found = FindShape((object)shape.GroupItems, id);
                    if (found != null) return found;
                }
                } catch (ArgumentException) { }
                catch (COMException) { }
            }
            return null;
        }

        public void Navigate(ShapeEntry entry, bool select)
        {
            dynamic window = Window();
            if (window == null) return;
            dynamic slide = window.Presentation.Slides.FindBySlideID(entry.SlideId);
            if (!IsNormalEditing()) window.ViewType = NormalView;
            window.View.GotoSlide((int)slide.SlideIndex);
            if (!select || entry.Locked) return;
            dynamic shape = FindShape((object)slide.Shapes, entry.ShapeId);
            if (shape != null)
            {
                try { shape.Select(-1); }
                catch (COMException) { Say("슬라이드 " + entry.SlideNumber + "로 이동했습니다."); }
            }
        }

        public void LockSelection()
        {
            var keys = SelectionKeys();
            int slide = CurrentSlideId();
            foreach (string key in keys)
            {
                dynamic shape = LiveShape(key);
                shape.Tags.Add(FastLockTag, "1");
                SessionLockFrame((object)shape,slide,true);
            }
            LastLock = keys.Last(); LastLockSlide = slide; LastLockDeck = Deck((object)Window());
            Window().Selection.Unselect();
            InvalidateLive();
            Say(keys.Count + "개 개체를 잠갔습니다. 플러그인 실행 중 선택을 방지합니다.");
        }

        internal void LockSelectionStrict()
        {
            var keys=SelectionKeys();string path=RequireDeck(true);if(path==null)return;
            DialogOpen=true;
            try {
                if(MessageBox.Show("완전 잠금은 클릭·선택·이동을 PowerPoint 자체에서 차단합니다. 적용과 해제 때 현재 문서를 저장하고 자동으로 다시 열며 실행 취소 기록이 초기화됩니다. 프로그램 종료는 필요 없습니다. 계속할까요?","COREARC PowerPoint Tools",MessageBoxButtons.OKCancel,MessageBoxIcon.Information)!=DialogResult.OK)return;
            }finally{DialogOpen=false;}
            Window().Presentation.Save();
            if(Change(path,package=>{foreach(string key in keys)package.SetLock(key,true);},false)) {
                InvalidateLive();Say("완전 잠금을 적용했습니다. 해제는 잠금 탭에서 진행하세요.");
            }
        }

        public void Unlock(IList<ShapeEntry> entries)
        {
            Unlock(entries, true);
        }

        internal void Unlock(IList<ShapeEntry> entries, bool confirmPackageChange)
        {
            // noSelect blocks Shapes.Item itself, so choose the package path before any COM shape access.
            var legacy = entries.Where(x => x.PackageLocked).ToList();
            if (legacy.Count > 0)
            {
                string path = RequireDeck(false);
                if (confirmPackageChange) {
                    DialogOpen = true;
                    try {
                        if (MessageBox.Show("이 개체에는 PowerPoint의 완전 선택 잠금이 적용되어 있습니다. 해제를 위해 현재 문서를 저장하고 자동으로 다시 엽니다. PowerPoint 프로그램 종료는 필요 없으며 실행 취소 기록은 초기화됩니다. 계속할까요?",
                            "COREARC PowerPoint Tools", MessageBoxButtons.OKCancel, MessageBoxIcon.Information) != DialogResult.OK) return;
                    } finally { DialogOpen = false; }
                }
                var targets = legacy.Select(x => x.PackageLockKey ?? x.Key).Distinct().ToList();
                if (!Change(path, package => { foreach (string key in targets) package.SetLock(key, false); }, false)) return;
                InvalidateLive();
            }
            foreach (var entry in entries.Where(x => !x.PackageLocked))
            {
                dynamic shape = LiveShape(entry.Key);
                shape.Tags.Delete(FastLockTag);
                shape.Tags.Delete(LockFrameTag);
            }
            InvalidateLive();
            Say("선택 개체의 잠금을 해제했습니다.");
        }

        public void Attach(string pathToImage, bool relative)
        {
            var selection = SelectionKeys();
            if (selection.Count != 1) throw new InvalidOperationException("그림 한 개를 선택해 주세요.");
            Connect(selection[0], pathToImage, relative);
        }

        internal void RenameShape(string key,string name) {
            if(string.IsNullOrWhiteSpace(name))throw new ArgumentException("그림 이름을 입력하세요.");
            dynamic shape=LiveShape(CurrentImageKey(key));
            if(!string.IsNullOrEmpty(ReadTag((object)shape,ImageSource.LockTag)))throw new InvalidOperationException("완전 잠금을 해제한 뒤 이름을 변경하세요.");
            app.StartNewUndoEntry();
            shape.Name=name.Trim();
            InvalidateLive();Say("PPT 개체 이름을 변경했습니다. 원본 파일명과 연결 경로는 유지됩니다.");
        }
        internal void EditImageSource(string key,string file,bool relative)
        {
            string path=RequireDeck(true);if(path==null)return;
            var entry=LiveEntries(true).FirstOrDefault(x=>x.Key==key);
            if(entry==null || !entry.Picture || entry.Locked || !entry.EditablePicture)throw new InvalidOperationException("잠금 해제된 이미지를 선택하세요.");
            if(!File.Exists(file))throw new FileNotFoundException("원본 이미지 파일이 없습니다.",file);
            ImageAsset.Read(file); // Validate before changing any document tags.
            string reference=ImageSource.Encode(path,file,relative);
            dynamic shape=LiveShape(key);
            ReadCurrentContentHashes(new[]{entry});
            app.StartNewUndoEntry();
            shape.Tags.Add(entry.Filtered?FilterSource:ImageSource.SourceTag,reference);
            EstablishPictureBaseline((object)shape,entry.ContentHash);
            shape.Tags.Add(ImageSource.HashTag,entry.ContentHash);
            if(!entry.Filtered)shape.Tags.Delete("PPTTOOLS_NO_EXPORT");
            InvalidateLive();Say(entry.Filtered?"연결 경로를 저장했습니다. 필터 원본 복원 후 갱신할 수 있습니다.":"연결 경로를 저장했습니다. 갱신하면 새 원본이 반영됩니다.");
        }

        public void Connect(string key, string pathToImage, bool relative, bool select = true)
        {
            var watch=System.Diagnostics.Stopwatch.StartNew();LastImageVerificationMilliseconds=0;
            Say("이미지 파일 읽는 중…");
            string path = RequireDeck(true);
            if (path == null) return;
            var asset = ImageAsset.Read(pathToImage);
            LastImageReadMilliseconds=watch.ElapsedMilliseconds;
            string reference = ImageSource.Encode(path, pathToImage, relative);
            key=CurrentImageKey(key);
            dynamic slide=Window().Presentation.Slides.FindBySlideID(int.Parse(key.Split(':')[0]));
            var selectedSlide=new List<ShapeEntry>();
            ScanShapes((object)slide.Shapes,(int)slide.SlideID,(int)slide.SlideIndex,true,selectedSlide);
            var entry=selectedSlide.FirstOrDefault(x=>x.Key==key);
            if(entry==null || !entry.EditablePicture || entry.Locked)throw new InvalidOperationException("잠금 해제된 그림 한 개를 선택하세요.");
            if(select){Window().Activate();Navigate(entry,false);}
            Say("PPT 이미지 교체 중…");
            ReplaceLivePicture(key, asset, reference, select:select, knownEntry:entry, replacementName: Path.GetFileNameWithoutExtension(pathToImage));
            InvalidateLive();
            LastImageTotalMilliseconds=watch.ElapsedMilliseconds;
            Say("이미지 교체 완료 · "+watch.Elapsed.TotalSeconds.ToString("0.0")+"초");
        }
        internal long LastImageReadMilliseconds {get;private set;}
        internal long LastImageVerificationMilliseconds {get;private set;}
        internal long LastImageTotalMilliseconds {get;private set;}

        public void InsertManaged(string pathToImage, bool relative)
        {
            string path = RequireDeck(true);
            if (path == null) return;
            string reference = ImageSource.Encode(path, pathToImage, relative);
            var asset = ImageAsset.Read(pathToImage);
            string snapshot = Path.Combine(Path.GetTempPath(), "byx_" + Guid.NewGuid().ToString("N") + "." + asset.Extension);
            dynamic picture = null;
            try
            {
                File.WriteAllBytes(snapshot, asset.Bytes);
                picture = InsertPicture(snapshot, asset);
                MarkImageListChange(CurrentSlideId());
                picture.Name = Path.GetFileNameWithoutExtension(pathToImage);
                picture.Tags.Add(ImageSource.SourceTag, reference);
                picture.Tags.Add(ImageSource.HashTag, asset.Hash);
                EstablishPictureBaseline((object)picture,asset.Hash);
            }
            catch
            {
                if (picture != null) picture.Delete();
                throw;
            }
            finally { TryDelete(snapshot); }
            InvalidateLive();
            Say("관리 이미지를 삽입했습니다.");
        }

        public void Detach(ShapeEntry entry)
        {
            dynamic shape = LiveShape(entry.Key);
            shape.Tags.Delete(ImageSource.SourceTag);
            shape.Tags.Delete(ImageSource.HashTag);
            shape.Tags.Add("PPTTOOLS_NO_EXPORT", "1");
            InvalidateLive();
            Say("연결을 해제했습니다. 포함된 그림은 유지됩니다.");
        }

        private static bool IsLocal(string path)
        {
            if (path.StartsWith(@"\\", StringComparison.Ordinal)) return false;
            var type = new DriveInfo(Path.GetPathRoot(path)).DriveType;
            return type != DriveType.Network && type != DriveType.Unknown && type != DriveType.NoRootDirectory;
        }

        public string SourceStatus(string deck, ShapeEntry entry)
        {
            if(entry.ExternalEdit)return "PPT 편집 보존 · 이전 연결 차단";
            if (entry.PackageLocked) return "완전 잠금 · 목록에서 해제";
            if (entry.Locked) return "빠른 잠금 · 목록에서 해제";
            if (entry.Filtered) return "필터 적용 · 갱신 보류";
            if (entry.Source == null) return "포함 / 미관리";
            if (!entry.EditablePicture) return "상위 그룹 잠금 · 갱신 보류";
            try
            {
                string file = ImageSource.Resolve(deck, entry.Source);
                if (file == null) return "경로 확인";
                if (!IsLocal(file)) return "네트워크 · 수동 갱신";
                string stamp = Stamp(file);
                if (stamp == null) return "원본 없음 · 포함본 유지";
                SourceProbe probe;
                if (!probes.TryGetValue(file, out probe) || probe.Stamp != stamp)return "변경 확인 중";
                if (probe.Hash != entry.Hash) return "업데이트 필요";
            }
            catch (Exception) { return "경로 확인"; }
            return ImageSource.Decode(entry.Source).StartsWith("R|", StringComparison.Ordinal) ? "상대경로" : "절대경로";
        }

        private int sourceProbeCursor;
        internal bool ProbeSource(string file)
        {
            if(file==null || !IsLocal(file))return false;
            string stamp=Stamp(file);SourceProbe cached;
            if(stamp==null || (probes.TryGetValue(file,out cached) && cached.Stamp==stamp))return false;
            string hash;
            using(var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
            using(var sha=System.Security.Cryptography.SHA256.Create())hash=BitConverter.ToString(sha.ComputeHash(stream)).Replace("-","");
            if(stamp==Stamp(file))probes[file]=new SourceProbe {Stamp=stamp,Hash=hash};
            return true;
        }
        internal void CheckSourceChanges(IList<ShapeEntry> entries)
        {
            if(entries==null || entries.Count==0)return;
            var watch=System.Diagnostics.Stopwatch.StartNew();int checkedCount=0;
            for(int i=0;i<entries.Count && checkedCount<2 && watch.ElapsedMilliseconds<30;i++) {
                var entry=entries[sourceProbeCursor++%entries.Count];
                if(sourceProbeCursor>1000000)sourceProbeCursor=0;
                if(entry.Source==null || entry.Filtered)continue;
                try {
                    string file=ImageSource.Resolve(Deck((object)Window()),entry.Source);
                    if(ProbeSource(file))checkedCount++;
                }catch(IOException){}catch(UnauthorizedAccessException){}catch(ArgumentException){}
            }
        }

        public void CheckAutomatically(IList<ShapeEntry> entries)
        {
            if (DateTime.UtcNow < retryAutoAfter || (DateTime.UtcNow - lastAuto).TotalSeconds < 5
                || entries == null || entries.Count == 0) return;
            lastAuto = DateTime.UtcNow;
            dynamic window = Window();
            if (window == null) return;
            dynamic doc = window.Presentation;
            if (!Convert.ToBoolean(doc.Saved) || Convert.ToBoolean(doc.ReadOnly) ||
                (int)doc.Windows.Count != 1) return;
            try { RefreshImages(entries, true); }
            catch (Exception error)
            {
                Log(error);
                retryAutoAfter = DateTime.UtcNow.AddMinutes(1);
                Say("자동 갱신을 잠시 보류했습니다. " + error.Message);
            }
        }

        public void RefreshImages(IList<ShapeEntry> entries, bool automatic)
        {
            if (Busy) return;
            entries=SafeRefreshEntries(entries);
            dynamic window = Window();
            string path = Deck((object)window);
            if (!IsPptx(path)) return;
            var watch = System.Diagnostics.Stopwatch.StartNew();
            int missing = 0, failed = 0, updated = 0, unchanged = 0, completed = 0, deferred = 0;
            IDisposable imageUndo=null;
            Busy = true;
            try {
                if (!automatic) ReportRefresh(0, "이미지 목록 확인 중…");
                entries = entries ?? LiveEntries(true, !automatic);
                var eligible = entries.Where(x => x.Source != null && x.EditablePicture && !x.Filtered && !x.Locked).ToList();
                int total = eligible.Count;
                var groups = new Dictionary<string, List<ShapeEntry>>(StringComparer.OrdinalIgnoreCase);
                foreach (var entry in eligible) {
                    try {
                        string source = ImageSource.Resolve(path, entry.Source);
                        if (source == null) { failed++; completed++; continue; }
                        if (automatic && !IsLocal(source)) { deferred++; completed++; continue; }
                        List<ShapeEntry> group;
                        if (!groups.TryGetValue(source, out group)) { group = new List<ShapeEntry>(); groups.Add(source, group); }
                        group.Add(entry);
                    } catch (Exception error) { Log(error); failed++; completed++; }
                }
                foreach (var group in groups) {
                    string source = group.Key;
                    int groupStart = completed;
                    Action progress = delegate {
                        if (!automatic) ReportRefresh(total == 0 ? 100 : completed * 100 / total,
                            "갱신 " + completed + "/" + total + " (" + (total == 0 ? 100 : completed * 100 / total) + "%) · " +
                            watch.Elapsed.TotalSeconds.ToString("0.0") + "초 · " + Path.GetFileName(source));
                    };
                    progress();
                    try {
                        string stamp = Stamp(source);
                        if (stamp == null) { missing += group.Value.Count; completed += group.Value.Count; continue; }
                        SourceProbe probe;
                        // Manual refresh verifies file contents once per source, without decoding unchanged images.
                        if (!automatic || !probes.TryGetValue(source, out probe) || probe.Stamp != stamp) {
                            string hash;
                            using (var stream = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                            using (var sha = System.Security.Cryptography.SHA256.Create()) hash = BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
                            if (stamp != Stamp(source)) throw new IOException("갱신 중 원본 파일이 변경되었습니다.");
                            probes[source] = new SourceProbe { Stamp = stamp, Hash = hash };
                        }
                        probe = probes[source];
                        var changed = group.Value.Where(x => x.Hash != probe.Hash).ToList();
                        unchanged += group.Value.Count - changed.Count;
                        completed += group.Value.Count - changed.Count;
                        // Keep only one decoded source in memory, even when hundreds of files are linked.
                        if (changed.Count > 0) {
                            if(imageUndo==null)imageUndo=BeginImageUndo();
                            var asset = ImageAsset.Read(source);
                            if (asset.Hash != probe.Hash || stamp != Stamp(source)) throw new IOException("갱신 중 원본 파일이 변경되었습니다.");
                            foreach (var entry in changed) {
                                try { ReplaceLivePicture(entry.Key, asset, entry.Source, false, false, entry); updated++; }
                                catch (Exception error) { Log(error); failed++; }
                                completed++; progress();
                            }
                        }
                    } catch (Exception error) {
                        Log(error);
                        // Entries already counted as unchanged are not failures.
                        int pending = group.Value.Count - (completed - groupStart);
                        failed += pending; completed += pending;
                    }
                    finally { progress(); }
                }
                if (updated > 0) InvalidateLive();
                if (!automatic || updated > 0 || failed > 0)
                    Say("갱신 완료 · 변경 " + updated + " · 동일 " + unchanged + " · 원본 없음 " + missing + " · 실패 " + failed +
                        " · 제외 " + (entries.Count(x => x.Picture) - total + deferred) + " · " + watch.Elapsed.TotalSeconds.ToString("0.0") + "초" +
                        (updated > 0 ? " · 저장하면 반영됩니다." : ""));
                if (!automatic) ReportRefresh(100, Notice);
            } finally { if(imageUndo!=null)imageUndo.Dispose();Busy = false; if (!automatic) ReportRefresh(-1, Notice); }
        }

        private bool Change(string path, Action<PresentationPackage> edit, bool automatic)
        {
            if (Busy) return false;
            dynamic window = Window();
            dynamic doc = window.Presentation;
            if (!string.Equals(Deck((object)window), path, StringComparison.OrdinalIgnoreCase)
                || Convert.ToBoolean(doc.ReadOnly) || SlideShowRunning()) return false;
            if ((int)doc.Windows.Count != 1)
                throw new InvalidOperationException("같은 PPT의 창을 하나만 열고 실행해 주세요.");
            if (!Convert.ToBoolean(doc.Saved))
            {
                if (automatic) return false;
                DialogOpen = true;
                try
                {
                    if (MessageBox.Show("현재 편집 상태를 저장하고 PPT를 다시 열어 변경을 적용합니다.",
                        "COREARC PowerPoint Tools", MessageBoxButtons.OKCancel, MessageBoxIcon.Information) != DialogResult.OK)
                        return false;
                }
                finally { DialogOpen = false; }
                doc.Save();
            }
            string stamp = Stamp(path);
            string token = Guid.NewGuid().ToString("N");
            string directory = Path.GetDirectoryName(path);
            string stage = Path.Combine(directory, ".byx_" + token + ".pptx");
            string backup = Path.Combine(directory, ".byx_" + token + ".backup.pptx");
            int slideId = CurrentSlideId(), view = (int)window.ViewType;
            bool closed = false, replaced = false;
            Busy = true;
            try
            {
                File.Copy(path, stage);
                using (var package = new PresentationPackage(stage, true))
                {
                    edit(package);
                    if (!package.HasChanges) return false;
                    package.Save();
                }
                using (var checkedPackage = new PresentationPackage(stage, false))
                {
                    if (checkedPackage.Items.Count == 0)
                        throw new InvalidDataException("저장 직전 PPT 구조를 확인하지 못했습니다.");
                }
                if (Stamp(path) != stamp || !Convert.ToBoolean(doc.Saved))
                    throw new IOException("작업 중 PPT가 바뀌었습니다. 저장한 뒤 다시 실행해 주세요.");
                doc.Close();
                closed = true;
                if (Stamp(path) != stamp) throw new IOException("PPT 파일이 외부에서 변경됐습니다.");
                File.Replace(stage, path, backup);
                replaced = true;
                decks.Remove(path);
                dynamic opened = app.Presentations.Open(path, 0, 0, -1);
                closed = false;
                RestoreView((object)opened, slideId, view);
                TryDelete(backup);
                return true;
            }
            catch (Exception error)
            {
                if (closed)
                {
                    try
                    {
                        if (replaced) File.Replace(backup, path, null);
                        dynamic restored = app.Presentations.Open(path, 0, 0, -1);
                        RestoreView((object)restored, slideId, view);
                    }
                    catch (Exception recovery)
                    {
                        Log(recovery);
                        string detail = File.Exists(backup) ? " 복구본: " + backup : " 파일: " + path;
                        throw new IOException("PPT를 다시 여는 데 실패했습니다." + detail, error);
                    }
                }
                throw;
            }
            finally
            {
                TryDelete(stage);
                Busy = false;
            }
        }

        private static void RestoreView(object presentation, int slideId, int view)
        {
            try
            {
                dynamic doc = presentation;
                dynamic reopened = doc.Windows.Item(1);
                if ((int)reopened.ViewType != view) reopened.ViewType = view;
                if (slideId > 0) reopened.View.GotoSlide((int)doc.Slides.FindBySlideID(slideId).SlideIndex);
            }
            catch (Exception error) { Log(error); }
        }

        internal static void TryDelete(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        public dynamic InsertPicture(string file, ImageAsset asset)
        {
            dynamic slide = CurrentSlide();
            dynamic window = Window();
            var dimensions = window.Presentation.PageSetup;
            float width = (float)dimensions.SlideWidth, height = (float)dimensions.SlideHeight;
            float scale = Math.Min(Math.Min(width * .55f / asset.Width, height * .55f / asset.Height), .75f);
            float w = asset.Width * scale, h = asset.Height * scale;
            dynamic shape = slide.Shapes.AddPicture(file, 0, -1, (width - w) * .5f, (height - h) * .5f, w, h);
            shape.LockAspectRatio = -1;
            shape.Select(-1);
            return shape;
        }

        public void CaptureSymbol(string output, string preview)
        {
            dynamic source = SelectedRange();
            dynamic temp = app.Presentations.Add(0);
            try
            {
                dynamic slide = temp.Slides.Add(1, 12);
                dynamic pasted = CopyShapes((object)source, (object)slide);
                ClearLibraryLinkTags((object)pasted);
                CenterRange((object)pasted, (float)temp.PageSetup.SlideWidth, (float)temp.PageSetup.SlideHeight);
                temp.SaveAs(output, 24, -2);
                try
                {
                    if ((int)pasted.Count == 1) pasted.Item(1).Export(preview, 2);
                    else slide.Export(preview, "PNG", 480);
                }
                catch (Exception error) { Log(error); }
            }
            finally
            {
                temp.Saved = -1;
                temp.Close();
            }
        }

        public void InsertSymbol(string file)
        {
            if (!string.Equals(Path.GetExtension(file), ".pptx", StringComparison.OrdinalIgnoreCase))
            {
                InsertPicture(file, ImageAsset.Read(file));
                return;
            }
            dynamic slide = CurrentSlide();
            dynamic main = Window();
            dynamic temp = app.Presentations.Open(file, -1, 0, 0);
            try
            {
                dynamic source = temp.Slides.Item(1).Shapes.Range();
                dynamic pasted = CopyShapes((object)source, (object)slide);
                CenterRange((object)pasted, (float)main.Presentation.PageSetup.SlideWidth,
                    (float)main.Presentation.PageSetup.SlideHeight);
                pasted.Select(-1);
            }
            finally { temp.Close(); }
        }

        private static void ClearLibraryLinkTags(object collection)
        {
            dynamic shapes = collection;
            for (int i = 1; i <= (int)shapes.Count; i++)
            {
                dynamic shape = shapes.Item(i);
                dynamic tags = shape.Tags;
                for (int n = (int)tags.Count; n >= 1; n--)
                {
                    string name = (string)tags.Name(n);
                    if (name == ImageSource.SourceTag || name == ImageSource.HashTag || name.StartsWith("COREARC_FILTER_")) tags.Delete(name);
                }
                if ((int)shape.Type == 6) ClearLibraryLinkTags((object)shape.GroupItems);
            }
        }

        private static dynamic CopyShapes(object range, object destination)
        {
            dynamic source = range, slide = destination;
            int expected=1;bool collection=false;
            try {expected=(int)source.Count;collection=true;}catch(Microsoft.CSharp.RuntimeBinder.RuntimeBinderException){}catch(COMException){}
            for (int attempt = 0; ; attempt++) {
                try {
                    source.Copy();
                    System.Threading.Thread.Sleep(100 + attempt * 100);
                    dynamic pasted=slide.Shapes.Paste();
                    int actual=(int)pasted.Count;
                    bool matches=actual==expected;
                    if(matches)for(int i=1;i<=expected;i++)if(!CopiedShapeMatches(collection?(object)source.Item(i):(object)source,(object)pasted.Item(i))){matches=false;break;}
                    if(matches)return pasted;
                    pasted.Delete();
                    if(attempt>=3)throw new InvalidOperationException("개체 복사 결과가 달라 작업을 취소했습니다 ("+expected+" → "+actual+"). 다시 시도해 주세요.");
                } catch (COMException) { if (attempt >= 3) throw; }
            }
        }

        private static bool CopiedShapeMatches(object original,object copied) {
            dynamic a=original,b=copied;
            if((int)a.Type!=(int)b.Type)return false;
            for(int i=1;i<=(int)a.Tags.Count;i++)
                if(ReadTag(copied,(string)a.Tags.Name(i))!=(string)a.Tags.Value(i))return false;
            if((int)a.Type==6) {
                if((int)a.GroupItems.Count!=(int)b.GroupItems.Count)return false;
                for(int i=1;i<=(int)a.GroupItems.Count;i++)if(!CopiedShapeMatches((object)a.GroupItems.Item(i),(object)b.GroupItems.Item(i)))return false;
            }
            return true;
        }

        private static void CenterRange(object value, float width, float height)
        {
            dynamic range = value;
            float dx = (width - (float)range.Width) * .5f - (float)range.Left;
            float dy = (height - (float)range.Height) * .5f - (float)range.Top;
            range.IncrementLeft(dx);
            range.IncrementTop(dy);
        }
    }
}
