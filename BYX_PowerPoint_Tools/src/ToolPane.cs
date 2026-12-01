using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    [ComVisible(true), Guid("689FA757-3C7C-4B52-BEE9-CE6FA6CD9359"),
     ProgId("BYX.PowerPointPane"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed partial class ToolPane : UserControl
    {
        private static readonly Color Ink = Color.FromArgb(20, 25, 25);
        private static readonly Color Muted = Color.FromArgb(75, 89, 85);
        private static readonly Color Base = Color.FromArgb(244, 247, 245);
        private static readonly Color Accent = Color.FromArgb(11, 98, 80);
        private readonly TabControl tabs = new TabControl();
        private readonly ListView locks = new ListView(), images = new ListView(), symbols = new ListView();
        private readonly Label status = new Label(), imagePath = new Label();
        private readonly CheckBox automatic = new CheckBox();
        private readonly ComboBox paths = new ComboBox();
        private readonly PictureBox preview = new PictureBox();
        private readonly ToolTip tips = new ToolTip();
        private readonly SymbolLibrary library;
        private readonly ImageList thumbnails = new ImageList { ImageSize = new Size(96, 64), ColorDepth = ColorDepth.Depth32Bit };
        private readonly Timer thumbnailTimer = new Timer { Interval = 25 };
        private readonly Queue<ShapeEntry> thumbnailQueue = new Queue<ShapeEntry>();
        private readonly CheckBox exportImages = new CheckBox { Text = "저장 시 이미지 추출·상대경로 연결", AutoSize = true, Checked = true };
        private string selectionStamp;
        private int thumbRevision = -1;
        private string thumbnailDeck;
        private PowerPointSession session;
        private string deck, signature, imagePathTip;
        private bool rebuilding, showingTab;
        public ToolPane() : this(new SymbolLibrary()) { }
        internal ToolPane(SymbolLibrary symbolLibrary) : this(symbolLibrary, new SymbolLibrary(Path.Combine(PowerPointSession.Home, "templates"), true)) { }
        internal ToolPane(SymbolLibrary symbolLibrary, SymbolLibrary templateLibrary)
        {
            library = symbolLibrary;
            templates = templateLibrary;
            SuspendLayout();
            Size = new Size(425, 650);
            BackColor = Base;
            ForeColor = Ink;
            Font = new Font("Malgun Gothic", 9);
            var frame = Table();
            frame.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            frame.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            frame.Padding = new Padding(10, 3, 10, 4);
            tabs.Dock = DockStyle.Fill;
            tabs.TabPages.Add(Page("잠금", LockPage()));
            tabs.TabPages.Add(Page("이미지 관리", ImagePage()));
            tabs.TabPages.Add(Page("심볼 라이브러리", SymbolPage()));
            tabs.TabPages.Add(Page("PPT 양식", TemplatePage()));
            tabs.SelectedIndexChanged += delegate
            {
                if(showingTab)return;
                if (session != null) session.Tab = tabs.SelectedIndex;
                if (tabs.SelectedIndex == 1) Run(delegate { RefreshState(false); LoadNextThumbnail(); });
                if (tabs.SelectedIndex == 2) Run(ReloadLibrary);
                if (tabs.SelectedIndex == 3) Run(ReloadTemplates);
            };
            frame.Controls.Add(tabs, 0, 0);
            status.Dock = DockStyle.Fill;
            status.TextAlign = ContentAlignment.MiddleLeft;
            status.ForeColor = Muted;
            status.AutoEllipsis = true;
            frame.Controls.Add(status, 0, 1);
            Controls.Add(frame);
            images.SmallImageList = thumbnails;
            thumbnailTimer.Tick += delegate { LoadNextThumbnail(); };
            thumbnailTimer.Start();
            ResumeLayout();
            Disposed += delegate
            {
                if (session != null) session.Message -= ShowStatus;
                if (preview.Image != null) preview.Image.Dispose();
                tips.Dispose(); thumbnails.Dispose(); thumbnailTimer.Dispose();
                symbolThumbs.Dispose(); templateThumbs.Dispose();
                libraryThumbnailTimer.Dispose();
            };
        }

        internal IList<ShapeEntry> CurrentEntries { get; private set; }
        internal void Bind(PowerPointSession value, string path)
        {
            session = value;
            session.Message += ShowStatus;
            deck = path;
            automatic.Checked = session.Auto;
            exportImages.Checked = session.ExportOnSave;
            ShowTab(session.Tab);
            ShowStatus(session.Notice ?? "슬라이드에서 작업할 개체를 선택하세요.");
            CurrentEntries = new List<ShapeEntry>();
            try { RefreshState(true); }
            catch (Exception error) { PowerPointSession.Log(error); ShowStatus("목록을 읽지 못했습니다. 새로고침으로 다시 확인하세요. " + error.Message); }
        }

        internal void SetDeck(string path)
        {
            if (string.Equals(path, deck, StringComparison.OrdinalIgnoreCase)) return;
            deck = path;
            signature = null;
            RefreshState(true);
        }

        internal void ShowTab(int index)
        {
            showingTab=true;
            try {tabs.SelectedIndex = index;if(session!=null)session.Tab=index;}finally{showingTab=false;}
            // SelectedIndexChanged may not fire before the native tab handle exists.
            if (session != null && index == 2) ReloadLibrary();
            if (session != null && index == 3) ReloadTemplates();
            if (session != null && index == 1) RefreshState(false);
        }

        private void ShowStatus(string value)
        {
            status.Text = value;
            tips.SetToolTip(status, value);
        }

        private Control LockPage()
        {
            SetupList(locks, true, "슬라이드", "잠긴 개체");
            locks.DoubleClick += delegate { Run(delegate { NavigateLock(); }); };
            var page = Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 41));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            page.Controls.Add(Buttons(Button("선택 개체 잠금", LockSelection, true),
                Button("잠금 해제", delegate { UnlockSelected(false); }, false)), 0, 0);
            page.Controls.Add(locks, 0, 1);
            page.Controls.Add(Buttons(Button("완전 잠금",delegate {session.LockSelectionStrict();RefreshState(true);},false),Button("슬라이드로 이동", NavigateLock, false)), 0, 2);
            page.Controls.Add(LabelOf("완전 잠금: 선택 자체 차단 · 적용/해제 시 문서 재열기"), 0, 3);
            return page;
        }

        private Control ImagePage()
        {
            SetupList(images, false, "미리보기", "슬라이드 · 그림", "연결 상태");
            images.ShowGroups = true;
            images.AllowDrop=true;
            images.DragEnter+=delegate(object sender,DragEventArgs e) {e.Effect=AcceptImageDrop(e.Data)?DragDropEffects.Copy:DragDropEffects.None;};
            images.DragDrop+=delegate(object sender,DragEventArgs e) {
                if(!AcceptImageDrop(e.Data))return;
                var files=(string[])e.Data.GetData(DataFormats.FileDrop);
                Run(delegate {foreach(string file in files)session.InsertManaged(file,paths.SelectedIndex==0);RefreshState(true);});
            };
            images.SelectedIndexChanged += delegate
            {
                var entry = SelectedImage();
                UpdateImagePath(entry);
                if (!rebuilding && entry != null) Run(delegate { session.Navigate(entry, true); });
            };
            var page = Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 39));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 39));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 62));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            page.Controls.Add(Buttons(Button("새 이미지 삽입", InsertManaged, true),
                Button("이미지 교체…", ReplaceSelectedImage, false),Button("연결 해제", Detach, false)), 0, 0);
            page.Controls.Add(LabelOf("교체: 배치·크롭을 유지하고 새 파일에 연결합니다."),0,1);
            paths.DropDownStyle = ComboBoxStyle.DropDownList;
            paths.Items.AddRange(new object[] { "상대경로", "절대경로" });
            paths.SelectedIndex = 0;
            paths.Width = 92;
            automatic.Text = "자동 반영 (선택)";
            automatic.AutoSize = true;
            automatic.Margin = new Padding(11, 3, 0, 0);
            automatic.CheckedChanged += delegate { if (session != null) session.Auto = automatic.Checked; };
            var options = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false };
            var line = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0) };
            line.Controls.AddRange(new Control[] { paths, automatic }); options.Controls.Add(line);
            exportImages.CheckedChanged += delegate { if (session != null) session.ExportOnSave = exportImages.Checked; };
            options.Controls.Add(exportImages);
            page.Controls.Add(options, 0, 2);
            page.Controls.Add(images, 0, 3);
            imagePath.TextAlign = ContentAlignment.MiddleLeft;
            imagePath.AutoEllipsis = true;
            imagePath.Dock = DockStyle.Fill;
            imagePath.ForeColor = Muted;
            page.Controls.Add(imagePath, 0, 4);
            page.Controls.Add(Buttons(Button("전체 갱신", RefreshImages, true),
                Button("목록 새로고침", delegate { thumbRevision=-1; RefreshState(true); }, false)), 0, 5);
            page.Controls.Add(Buttons(Button("이미지 필터", OpenFilters, true),
                Button("필터 원본 복원", RestoreFilter, false)), 0, 6);
            return page;
        }

        internal static bool AcceptImageDrop(IDataObject data)
        {
            if(data==null || !data.GetDataPresent(DataFormats.FileDrop))return false;
            var files=data.GetData(DataFormats.FileDrop) as string[];
            return files!=null && files.Length>0 && files.All(file=>File.Exists(file) && new[]{".jpg",".jpeg",".png"}.Contains(Path.GetExtension(file).ToLowerInvariant()));
        }

        private Control SymbolPage()
        {
            SetupList(symbols, false, "심볼", "형식");
            symbols.View=View.LargeIcon;symbols.LargeImageList=symbolThumbs;
            symbols.HandleCreated+=delegate {SetSymbolSpacing();};
            symbols.SelectedIndexChanged += delegate { UpdatePreview(); };
            symbols.DoubleClick += delegate { Run(InsertSymbol); };
            preview.Dock = DockStyle.Fill;
            preview.BackColor = Color.White;
            preview.BorderStyle = BorderStyle.FixedSingle;
            preview.SizeMode = PictureBoxSizeMode.Zoom;
            preview.Margin = new Padding(0, 3, 0, 0);
            var page = Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 66));
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 112));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            page.Controls.Add(Buttons(Button("선택 개체 추가", CaptureSymbol, true),
                Button("JPG·PNG 추가", Import, false)), 0, 0);
            symbolCategory.DropDownStyle = ComboBoxStyle.DropDownList;
            symbolCategory.Width = 130;
            symbolCategory.Items.Add("전체"); symbolCategory.SelectedIndex = 0;
            symbolSearch.Width = 124;
            symbolStyle.DropDownStyle=ComboBoxStyle.DropDownList;symbolStyle.Width=88;
            symbolStyle.Items.AddRange(new object[]{"둥근 선","각진 선"});symbolStyle.SelectedIndex=0;
            symbolStyle.SelectedIndexChanged+=delegate {FilterLibrary();};
            symbolSearch.AccessibleName = "심볼 검색";
            tips.SetToolTip(symbolSearch, "이름·한글·영문 키워드 검색");
            symbolSearch.TextChanged += delegate { FilterLibrary(); };
            symbolCategory.SelectedIndexChanged += delegate { FilterLibrary(); };
            page.Controls.Add(Buttons(symbolCategory,symbolStyle,symbolSearch), 0, 1);
            symbols.SmallImageList = symbolThumbs;
            page.Controls.Add(symbolColor,0,2);
            page.Controls.Add(badgeOptions,0,3);
            page.Controls.Add(backgroundOptions,0,4);
            page.Controls.Add(symbols, 0, 5);
            page.Controls.Add(preview, 0, 6);
            page.Controls.Add(Buttons(Button("슬라이드에 삽입", InsertSymbol, true),
                Button("삭제", DeleteSymbol, false), Button("새로고침", ReloadLibrary, false),
                Button("폴더 열기", library.Open, false)), 0, 7);
            page.Controls.Add(Buttons(Button("선택 개체에 색상 적용",delegate {SavePalette();session.RecolorSelectedArtwork(symbolColor.Value,coverBackground.Value);},false)),0,8);
            SetupArtworkControls();
            return page;
        }

        private static TableLayoutPanel Table()
        {
            return new TableLayoutPanel
            {
                Dock = DockStyle.Fill, ColumnCount = 1, GrowStyle = TableLayoutPanelGrowStyle.AddRows,
                Margin = new Padding(0)
            };
        }

        private static TabPage Page(string name, Control content)
        {
            var page = new TabPage(name) { BackColor = Base, Padding = new Padding(7) };
            page.Controls.Add(content);
            return page;
        }

        private static Label LabelOf(string text)
        {
            return new Label
            {
                Text = text, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Muted, AutoEllipsis = true, Margin = new Padding(0)
            };
        }

        private static FlowLayoutPanel Buttons(params Control[] controls)
        {
            var group = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(0, 3, 0, 0) };
            group.Controls.AddRange(controls);
            return group;
        }

        private Button Button(string title, Action action, bool primary)
        {
            var result = new Button
            {
                Text = title, AutoSize = true, Height = 28, MinimumSize = new Size(0, 27),
                FlatStyle = FlatStyle.Flat, BackColor = primary ? Accent : Color.White,
                ForeColor = primary ? Color.White : Ink, Margin = new Padding(0, 0, 5, 0)
            };
            result.FlatAppearance.BorderColor = primary ? Accent : Color.FromArgb(197, 212, 205);
            result.Click += delegate { Run(action); };
            return result;
        }

        private static void SetupList(ListView list, bool many, params string[] columns)
        {
            list.Dock = DockStyle.Fill;
            list.View = View.Details;
            list.FullRowSelect = true;
            list.HideSelection = false;
            list.MultiSelect = many;
            list.ShowItemToolTips = true;
            list.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            list.Margin = new Padding(0);
            foreach (string column in columns) list.Columns.Add(column);
            list.SizeChanged += delegate
            {
                int remaining = Math.Max(170, list.ClientSize.Width - 19);
                if (columns.Length == 3)
                {
                    list.Columns[0].Width = 104;
                    list.Columns[1].Width = Math.Max(75, remaining - 218);
                    list.Columns[2].Width = 114;
                }
                else
                {
                    list.Columns[0].Width = columns[0] == "슬라이드" ? 60 : remaining - 67;
                    list.Columns[1].Width = columns[0] == "슬라이드" ? remaining - 60 : 67;
                }
            };
        }

        internal void RefreshState(bool force)
        {
            if (session == null || IsDisposed) return;
            if (!force && tabs.SelectedIndex >= 2) return;
            var saved = session.LiveEntries(force);
            CurrentEntries = saved;
            if (!Visible && !force) return;
            if (automatic.Checked != session.Auto) automatic.Checked = session.Auto;
            IList<ShapeEntry> entries = saved;
            var pictures = entries.Where(x => x.Picture)
                .Select(x => new { Entry = x, State = session.SourceStatus(deck, x) }).ToList();
            var locked = entries.Where(x => x.Locked).ToList();
            string stamp = string.Join("\n", locked.Select(x => "L:" + x.Key + ":" + x.Name)
                .Concat(pictures.Select(x => x.Entry.Key + ":" + x.Entry.Name + ":" + x.Entry.Source + ":" +
                    x.Entry.SlideNumber + ":" + x.State)));
            if (!force && stamp == signature && thumbRevision == session.Revision) { SyncSelection(); return; }
            if (thumbnailDeck != deck || thumbRevision != session.Revision) { thumbnails.Images.Clear(); thumbnailQueue.Clear(); thumbRevision = session.Revision; thumbnailDeck=deck; }
            signature = stamp;
            var priorLocks = new HashSet<string>(locks.SelectedItems.Cast<ListViewItem>()
                .Select(x => ((ShapeEntry)x.Tag).Key));
            var priorImage = SelectedImage();
            rebuilding = true;
            locks.BeginUpdate();
            images.BeginUpdate();
            try
            {
                locks.Items.Clear();
                foreach (var entry in locked)
                {
                    var row = Row(entry, entry.SlideNumber.ToString(), entry.Name);
                    locks.Items.Add(row);
                    row.Selected = priorLocks.Contains(entry.Key);
                }
                images.Items.Clear();
                images.Groups.Clear();
                var groups = new Dictionary<string, ListViewGroup>(StringComparer.OrdinalIgnoreCase);
                foreach (var picture in pictures)
                {
                    var entry = picture.Entry;
                    string key = entry.Source ?? "";
                    ListViewGroup group;
                    if (!groups.TryGetValue(key, out group))
                    {
                        string label = key.Length == 0 ? "연결 없는 이미지" : Path.GetFileName(ImageSource.Display(key));
                        group = new ListViewGroup(label);
                        images.Groups.Add(group);
                        groups.Add(key, group);
                    }
                    var row = Row(entry, "", entry.SlideNumber + " · " + entry.Name, picture.State);
                    row.ToolTipText = entry.Source == null ? entry.Name : ImageSource.Display(entry.Source);
                    row.Group = group;
                    if (thumbnails.Images.ContainsKey(entry.Key)) row.ImageKey = entry.Key;
                    else if (!thumbnailQueue.Any(x => x.Key == entry.Key)) thumbnailQueue.Enqueue(entry);
                    images.Items.Add(row);
                    row.Selected = priorImage != null && priorImage.Key == entry.Key;
                }
            }
            finally
            {
                images.EndUpdate();
                locks.EndUpdate();
                rebuilding = false;
            }
            UpdateImagePath(SelectedImage());
            selectionStamp = null; SyncSelection();
        }

        private static ListViewItem Row(ShapeEntry entry, params string[] values)
        {
            return new ListViewItem(values) { Tag = entry, ToolTipText = entry.Name };
        }

        private ShapeEntry SelectedImage()
        {
            return images.SelectedItems.Count == 0 ? null : (ShapeEntry)images.SelectedItems[0].Tag;
        }

        private void UpdateImagePath(ShapeEntry entry)
        {
            string full = entry == null || entry.Source == null ? "" : ImageSource.Display(entry.Source);
            if (full == imagePathTip) return;
            imagePathTip = full;
            imagePath.Text = full.Length==0?"여기에 JPG·PNG를 끌어오면 파일명으로 삽입합니다.":full;
            tips.SetToolTip(imagePath, full);
        }

        private void Run(Action action)
        {
            if (session == null || session.Busy || session.DialogOpen) return;
            try { action(); }
            catch (Exception error)
            {
                PowerPointSession.Log(error);
                session.Say(error.Message);
            }
        }

        internal void LockSelection()
        {
            Run(delegate { session.LockSelection(); });
        }

        internal void UnlockSelected(bool shortcut)
        {
            Run(delegate
            {
                RefreshState(true);
                var entries = locks.SelectedItems.Cast<ListViewItem>().Select(x => (ShapeEntry)x.Tag).ToList();
                if (entries.Count == 0 && shortcut)
                {
                    int slide = session.CurrentSlideId();
                    var sameSlide = CurrentEntries.Where(x => x.Locked && x.SlideId == slide).ToList();
                    var recent = sameSlide.FirstOrDefault(x => x.Key == session.LastLock &&
                        slide == session.LastLockSlide && string.Equals(deck, session.LastLockDeck, StringComparison.OrdinalIgnoreCase));
                    if (recent != null) entries.Add(recent);
                    else if (sameSlide.Count == 1) entries.Add(sameSlide[0]);
                }
                if (entries.Count == 0)
                {
                    locks.Focus();
                    session.Say("잠금 목록에서 해제할 개체를 선택하세요.");
                    return;
                }
                session.Unlock(entries);
            });
        }

        private void NavigateLock()
        {
            if (locks.SelectedItems.Count > 0) session.Navigate((ShapeEntry)locks.SelectedItems[0].Tag, false);
        }

        private string PickImage()
        {
            using (var dialog = new OpenFileDialog
            {
                Filter = "JPG·PNG 이미지|*.jpg;*.jpeg;*.png", CheckFileExists = true, RestoreDirectory = true
            })
            {
                session.DialogOpen = true;
                try { return dialog.ShowDialog(this) == DialogResult.OK ? dialog.FileName : null; }
                finally { session.DialogOpen = false; }
            }
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr window,int message,IntPtr wParam,IntPtr lParam);
        private void SetSymbolSpacing(){SendMessage(symbols.Handle,0x1035,IntPtr.Zero,new IntPtr(90|(100<<16)));}
        private void ReplaceSelectedImage()
        {
            var keys=session.SelectedPictureKeys();
            string key=keys.Count==1?keys.First():null;
            if(key==null){var entry=SelectedImage();if(entry!=null)key=entry.Key;}
            if(key==null)throw new InvalidOperationException("슬라이드나 이미지 목록에서 교체할 그림 한 개를 선택하세요.");
            WithImage(path=>session.Connect(key,path,paths.SelectedIndex==0));
        }
        private void Attach() { WithImage(path => session.Attach(path, paths.SelectedIndex == 0)); }
        private void InsertManaged() { WithImage(path => session.InsertManaged(path, paths.SelectedIndex == 0)); }

        private void Relink()
        {
            var entry = SelectedImage();
            if (entry == null) throw new InvalidOperationException("목록에서 그림을 선택해 주세요.");
            WithImage(path => session.Connect(entry.Key, path, paths.SelectedIndex == 0));
        }

        private void Detach()
        {
            var entry = SelectedImage();
            if (entry == null || entry.Source == null)
                throw new InvalidOperationException("목록에서 연결된 그림을 선택해 주세요.");
            session.Detach(entry);
        }

        private void RefreshImages()
        {
            string path = session.RequireDeck(false);
            if (path != null) session.RefreshImages(session.LiveEntries(true), false);
        }

        private void WithImage(Action<string> action)
        {
            string path = PickImage();
            if (path != null) action(path);
        }

        private void ReloadLibrary()
        {
            libraryItems = library.Read().ToList();
            string category = symbolCategory.SelectedItem as string ?? "전체";
            loadingLibrary = true;
            try {
                symbolCategory.Items.Clear(); symbolCategory.Items.Add("전체");
                foreach (string name in libraryItems.Select(x => x.Category).Distinct().OrderBy(x => x)) symbolCategory.Items.Add(name);
                symbolCategory.SelectedItem = symbolCategory.Items.Contains(category) ? category : "전체";
            } finally { loadingLibrary = false; }
            FilterLibrary();
        }

        private void FilterLibrary()
        {
            if (loadingLibrary) return;
            var selected = SelectedSymbol();
            symbols.BeginUpdate();
            try
            {
                symbols.Items.Clear();
                symbolThumbs.Images.Clear();
                foreach (var entry in SymbolLibrary.DisplayItems(libraryItems.Where(x => (x.Kind!="icon" || x.Style==(symbolStyle.SelectedIndex==1?"outlined":"rounded")) && SymbolLibrary.Matches(x, symbolCategory.SelectedItem as string, symbolSearch.Text)),symbolCategory.SelectedItem as string))
                {
                    var row = new ListViewItem(entry.Name) { Tag = entry, ToolTipText = entry.Name+" · "+entry.Category + " · " + entry.Keywords };
                    symbols.Items.Add(row);
                    row.Selected = selected != null && selected.File == entry.File;
                }
            }
            finally { symbols.EndUpdate(); }
            UpdatePreview();
        }

        private SymbolItem SelectedSymbol()
        {
            return symbols.SelectedItems.Count == 0 ? null : (SymbolItem)symbols.SelectedItems[0].Tag;
        }

        internal void CaptureSymbol()
        {
            string name = AskName();
            if (name == null) return;
            session.CaptureToLibrary(library, name);
            ReloadLibrary();
            session.Say("선택 개체를 심볼 라이브러리에 추가했습니다.");
        }

        private string AskName(string initial = "")
        {
            using (var form = new Form
            {
                Text = "심볼 이름", StartPosition = FormStartPosition.CenterParent, ClientSize = new Size(300, 103),
                FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
                ShowInTaskbar = false, Font = Font
            })
            {
                var name = new TextBox { Left = 14, Top = 13, Width = 270, MaxLength = 100, Text = initial };
                var accept = new Button { Text = "추가", Left = 133, Top = 53, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "취소", Left = 213, Top = 53, DialogResult = DialogResult.Cancel };
                form.Controls.AddRange(new Control[] { name, accept, cancel });
                form.AcceptButton = accept;
                form.CancelButton = cancel;
                session.DialogOpen = true;
                try
                {
                    return form.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(name.Text) ?
                        name.Text.Trim() : null;
                }
                finally { session.DialogOpen = false; }
            }
        }

        private void Import()
        {
            string file = PickImage();
            if (file == null) return;
            string name = AskName(Path.GetFileNameWithoutExtension(file));
            if (name == null) return;
            var asset = ImageAsset.Read(file);
            library.Put(name, "symbol." + asset.Extension,
                (destination, unused) => File.WriteAllBytes(destination, asset.Bytes));
            ReloadLibrary();
            session.Say("이미지 심볼을 추가했습니다.");
        }

        private void InsertSymbol()
        {
            var item = SelectedSymbol();
            if (item == null) throw new InvalidOperationException("삽입할 심볼을 선택해 주세요.");
            SavePalette();
            session.InsertLibraryItem(item,symbolColor.Value,coverBackground.Value,badgeNumber.Text);
            session.InvalidateLive();
            session.Say("슬라이드에 심볼을 삽입했습니다.");
        }

        private void DeleteSymbol()
        {
            var item = SelectedSymbol();
            if (item == null) throw new InvalidOperationException("삭제할 심볼을 선택하세요.");
            library.Delete(item); ReloadLibrary(); UpdatePreview();
            session.Say("심볼을 삭제했습니다. 라이브러리의 .trash 폴더에서 복구할 수 있습니다.");
        }

        private void LoadNextThumbnail()
        {
            if (session == null || session.Busy || session.DialogOpen || !Visible || tabs.SelectedIndex != 1 || thumbnailQueue.Count == 0) return;
            var watch=System.Diagnostics.Stopwatch.StartNew(); int loaded=0;
            var handle=thumbnails.Handle;
            images.BeginUpdate();
            try {
                while(thumbnailQueue.Count>0 && loaded<4 && watch.ElapsedMilliseconds<30) {
                    var entry=thumbnailQueue.Dequeue(); loaded++;
                    try {
                        using(var bitmap=session.Thumbnail(entry)) thumbnails.Images.Add(entry.Key,bitmap);
                        foreach(ListViewItem row in images.Items) if(((ShapeEntry)row.Tag).Key==entry.Key) row.ImageKey=entry.Key;
                    } catch(Exception error) { PowerPointSession.Log(error); }
                }
            } finally { images.EndUpdate(); }
        }

        internal void SyncSelection()
        {
            if (session == null || rebuilding || !Visible || tabs.SelectedIndex != 1) return;
            int slide = session.CurrentSlideId();
            if(thumbnailQueue.Count>1) {
                var prioritized=thumbnailQueue.OrderBy(x=>x.SlideId==slide?0:1).ToArray();
                thumbnailQueue.Clear(); foreach(var entry in prioritized) thumbnailQueue.Enqueue(entry);
            }
            var selected = session.SelectedPictureKeys();
            string stamp = slide + "|" + string.Join(",", selected.OrderBy(x => x));
            if (stamp == selectionStamp) return;
            selectionStamp = stamp;
            rebuilding = true;
            try
            {
                ListViewItem first = null;
                foreach (ListViewItem row in images.Items)
                {
                    var entry = (ShapeEntry)row.Tag;
                    bool changed=row.SubItems.Count>2 && row.SubItems[2].Text=="업데이트 필요";
                    row.BackColor = changed?Color.FromArgb(255,236,184):entry.SlideId == slide ? Color.FromArgb(222, 241, 233) : Color.White;
                    row.Selected = selected.Contains(entry.Key);
                    if (row.Selected || (first == null && entry.SlideId == slide)) first = row;
                }
                if (first != null) first.EnsureVisible();
                UpdateImagePath(SelectedImage());
            }
            finally { rebuilding = false; }
        }

        private void UpdatePreview()
        {
            var previous = preview.Image;
            preview.Image = null;
            if (previous != null) previous.Dispose();
            var item = SelectedSymbol();
            preview.Visible=item!=null;
            var layout=preview.Parent as TableLayoutPanel;
            if(layout!=null)layout.RowStyles[6].Height=item==null?0:item.Kind=="cover"?112:80;
            badgeOptions.Visible=item!=null && item.Kind=="badge";
            backgroundOptions.Visible=item!=null && item.Kind=="cover";
            if (item == null) return;
            try
            {
                preview.Image=LibraryArtwork.Preview(item,symbolColor.Value,coverBackground.Value,badgeNumber.Text,360,203);
            }
            catch (Exception error) { PowerPointSession.Log(error); }
        }
    }

}
