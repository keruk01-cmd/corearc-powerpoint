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
        private static readonly Color Ink = EditorStyle.Ink;
        private static readonly Color Muted = EditorStyle.Muted;
        private static readonly Color Base = EditorStyle.Canvas;
        private static readonly Color Accent = EditorStyle.Accent;
        private readonly RowStyle statusRow = new RowStyle(SizeType.Absolute, 30);
        private readonly NavigationTabs tabs = new NavigationTabs();
        // Preserve the public/ribbon tab IDs while sharing one management page.
        private int ActiveTab { get { return tabs.SelectedIndex+1; } }
        private sealed class BufferedListView : ListView { internal BufferedListView() { DoubleBuffered = true; } }
        private readonly ListView locks = new BufferedListView(), images = new BufferedListView(), symbols = new BufferedListView();
        private readonly Label status = new Label(), imagePath = new Label();
        private readonly ThinProgress refreshProgress = new ThinProgress { Dock = DockStyle.Bottom, Height = 4, Visible = false };
        private readonly CheckBox automatic = new CheckBox();
        private readonly ComboBox paths = new ComboBox();
        private Button imageLockToggle;
        private readonly PictureBox preview = new PictureBox();
        private readonly ToolTip tips = new ToolTip();
        private readonly SymbolLibrary library;
        private readonly ImageList thumbnails = new ImageList { ImageSize = new Size(96, 64), ColorDepth = ColorDepth.Depth32Bit };
        private readonly ImageList lockThumbnails = new ImageList { ImageSize = new Size(96, 64), ColorDepth=ColorDepth.Depth32Bit };
        private readonly Timer thumbnailTimer = new Timer { Interval = 120 };
        private readonly CheckBox exportImages = new CheckBox { Text = "저장 시 이미지 추출·상대경로 연결", AutoSize = true, Checked = true };
        private string selectionStamp;
        private ToolStripDropDown sourcePopup;
        private int thumbRevision = -1;
        private string thumbnailDeck;
        private PowerPointSession session;
        private string deck, signature, structureSignature, imagePathTip;
        private bool rebuilding, showingTab, contextMenuOpen;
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
            DoubleBuffered = true;
            var frame = Table();
            frame.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            frame.RowStyles.Add(statusRow);
            frame.Padding = new Padding(8, 8, 8, 4);
            tabs.Dock = DockStyle.Fill;
            // Keep the legacy lock list initialized for ribbon compatibility; all visible controls are unified.
            SetupList(locks, true, "미리보기", "슬라이드 · 개체", "잠금 방식");
            SetupContextMenu(locks, true);
            locks.Visible=false;
            tabs.AddPage(Page("이미지", ImagePage()));
            tabs.AddPage(Page("심볼", SymbolPage()));
            tabs.AddPage(Page("양식", TemplatePage()));
            tabs.AddPage(Page("블록", BlockPage()));
            EventHandler tabChanged = delegate(object sender,EventArgs e)
            {
                if(showingTab)return;
                if (session != null) session.Tab = ActiveTab;
                if (ActiveTab <= 1) Run(delegate { RefreshState(false); LoadNextThumbnail(); });
                if (ActiveTab == 2) Run(EnsureLibrary);
                if (ActiveTab == 3) Run(EnsureTemplates);
                if (ActiveTab == 4) Run(RefreshBlocks);
            };
            tabs.SelectedIndexChanged += tabChanged;
            try { string file=Path.Combine(PowerPointSession.Home,"tab-order.txt");if(File.Exists(file))tabs.SetOrder(File.ReadAllText(file).Split(',').Select(int.Parse)); }catch(Exception error){PowerPointSession.Log(error);}
            tabs.OrderChanged+=delegate {try{Directory.CreateDirectory(PowerPointSession.Home);File.WriteAllText(Path.Combine(PowerPointSession.Home,"tab-order.txt"),string.Join(",",tabs.Order));}catch(Exception error){PowerPointSession.Log(error);}};
            frame.Controls.Add(tabs, 0, 0);
            status.Dock = DockStyle.Fill;
            status.TextAlign = ContentAlignment.MiddleLeft;
            status.ForeColor = Muted;
            status.AutoEllipsis = true;
            status.Padding = new Padding(8, 0, 8, 4);
            frame.Controls.Add(status, 0, 1);
            status.Controls.Add(refreshProgress);
            Controls.Add(frame);
            images.SmallImageList = thumbnails;
            thumbnailTimer.Tick += delegate { LoadNextThumbnail(); };
            thumbnailTimer.Start();
            ResumeLayout();
            Disposed += delegate
            {
                if (session != null) { session.Message -= ShowStatus; session.RefreshProgress -= ShowRefreshProgress; }
                if (preview.Image != null) preview.Image.Dispose();
                tips.Dispose(); thumbnails.Dispose(); lockThumbnails.Dispose(); thumbnailTimer.Dispose();
                symbolThumbs.Dispose(); templateThumbs.Dispose();
                libraryThumbnailTimer.Dispose();
                if(sourcePopup!=null)sourcePopup.Dispose();
                if(libraryLoadingNotice!=null)libraryLoadingNotice.Dispose();
                locks.Dispose();symbolCategory.Dispose();symbolStyle.Dispose();
            };
        }

        internal IList<ShapeEntry> CurrentEntries { get; private set; }
        internal bool ImagesVisible {get{return Visible && ActiveTab==1;}}
        internal void Bind(PowerPointSession value, string path)
        {
            if (session != null) { session.Message -= ShowStatus; session.RefreshProgress -= ShowRefreshProgress; }
            session = value;
            session.Message += ShowStatus;
            session.RefreshProgress += ShowRefreshProgress;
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
            index=Math.Max(1,index);
            showingTab=true;
            try {tabs.SelectedIndex=index-1;if(session!=null)session.Tab=index;}finally{showingTab=false;}
            // SelectedIndexChanged may not fire before the native tab handle exists.
            if (session != null && index == 2) EnsureLibrary();
            if (session != null && index == 3) EnsureTemplates();
            if (session != null && index == 4) RefreshBlocks();
            if (session != null && index <= 1) RefreshState(false);
        }
        internal void ShowTabPosition(int position) {if(position>=0 && position<tabs.Order.Length)ShowTab(tabs.Order[position]+1);}

        private void ShowStatus(string value)
        {
            status.Text = value;
            tips.SetToolTip(status, value);
        }

        private void ShowRefreshProgress(int percent, string text)
        {
            statusRow.Height = percent >= 0 ? 54 : 30;
            refreshProgress.Visible = percent >= 0;
            if (percent >= 0) refreshProgress.Value = Math.Max(0, Math.Min(100, percent));
            ShowStatus(text);
            // Paint progress without DoEvents: editing commands cannot reenter a replacement transaction.
            status.Update(); refreshProgress.Update();
        }

        private Control LockPage()
        {
            SetupList(locks, true, "미리보기", "슬라이드 · 개체", "잠금 방식");
            locks.SmallImageList=lockThumbnails;
            SetupContextMenu(locks, true);
            locks.DoubleClick += delegate { Run(delegate { NavigateLock(); }); };
            var page = Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 46));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            page.Controls.Add(Section("잠금 관리", "배치를 보호하고, 필요할 때 다시 편집하세요."),0,0);
            page.Controls.Add(Buttons(Button("선택 개체 잠금", LockSelection, true),
                Button("잠금 해제", delegate { UnlockSelected(false); }, false)), 0, 1);
            page.Controls.Add(locks, 0, 2);
            page.Controls.Add(Buttons(Button("슬라이드로 이동", NavigateLock, false),Button("완전 잠금…",delegate {session.LockSelectionStrict();RefreshState(true);},false)), 0, 3);
            page.Controls.Add(LabelOf("우클릭으로 편집 · 완전 잠금은 저장 후 문서를 다시 엽니다."), 0, 4);
            return page;
        }

        private Control ImagePage()
        {
            SetupList(images, true, "미리보기", "슬라이드 · 그림", "연결 상태");
            images.KeyDown+=delegate(object sender,KeyEventArgs e) {
                if(e.Control && e.KeyCode==Keys.A){rebuilding=true;try{foreach(ListViewItem row in images.Items)row.Selected=true;}finally{rebuilding=false;}e.Handled=true;e.SuppressKeyPress=true;}
                if(e.KeyCode==Keys.F2){e.Handled=true;e.SuppressKeyPress=true;Run(RenameSelectedImage);}
            };
            images.ItemActivate+=delegate{NavigateListedImage();};
            SetupContextMenu(images, false);
            images.ShowGroups = false;
            images.AllowDrop=true;
            images.DragEnter+=delegate(object sender,DragEventArgs e) {e.Effect=AcceptImageDrop(e.Data)?DragDropEffects.Copy:DragDropEffects.None;};
            images.DragDrop+=delegate(object sender,DragEventArgs e) {
                if(!AcceptImageDrop(e.Data))return;
                var files=(string[])e.Data.GetData(DataFormats.FileDrop);
                Run(delegate {using(LoadingNotice.Begin(this,"이미지 삽입 중")){using(session.BeginImageListUpdate())foreach(string file in files)session.InsertManaged(file,paths.SelectedIndex==0);RefreshAfterImageChange();}});
            };
            images.SelectedIndexChanged += delegate
            {
                var entry = SelectedImage();
                UpdateImagePath(entry);
                UpdateImageLockToggle();
            };
            var page = Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 0));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 80));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            page.Controls.Add(Section("이미지", "다중 선택으로 교체 · 잠금 · 잠금 해제"),0,0);
            page.Controls.Add(Buttons(Button("새 이미지 삽입", InsertManaged, true),Button("목록 새로고침",RefreshImageList,false),
                MoreButton(new[]{"원본 변경 반영…", "연결 해제", "필터 원본 복원", "원본 폴더 복구…", "관련 이미지 갱신 결과…", "연결 설정 표시 / 숨기기"},
                    new Action[]{RefreshSelectedImages,Detach,RestoreFilter,RepairSourceFolder,ShowRelatedImageReport,
                        delegate {bool open=page.RowStyles[2].Height==0;page.RowStyles[2].Height=open?76:0;page.GetControlFromPosition(0,2).Visible=open;}})), 0, 1);
            paths.DropDownStyle = ComboBoxStyle.DropDownList;
            paths.Items.AddRange(new object[] { "상대경로", "절대경로" });
            paths.SelectedIndex = 0;
            paths.Width = 92;
            automatic.Text = "원본 변경 자동 반영";
            automatic.AutoSize = true;
            automatic.Margin = new Padding(11, 3, 0, 0);
            automatic.CheckedChanged += delegate { if (session != null) session.Auto = automatic.Checked; };
            var options = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, Visible=false };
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
            imagePath.BackColor = Color.White;
            imagePath.Padding = new Padding(10, 6, 10, 6);
            imagePath.Margin = new Padding(0, 8, 0, 4);
            page.Controls.Add(imagePath, 0, 4);
            page.RowStyles[5].Height=80;
            var imageActions=new FlowLayoutPanel {Dock=DockStyle.Fill,WrapContents=true};
            imageLockToggle=Button("잠금",ToggleListedImageLock,false);
            imageActions.Controls.AddRange(new Control[]{Button("이미지 교체…", ReplaceSelectedImage, true),
                imageLockToggle,
                Button("필터 편집…", OpenFilters, false),Button("폴더",OpenSourceFolder,false)});
            page.Controls.Add(imageActions,0,5);
            imagePath.Click+=delegate {Run(ShowSourceDetails);};
            imagePath.Cursor=Cursors.Hand;
            UpdateImagePath(null);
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
            var symbolMenu=new ContextMenuStrip();
            symbolMenu.Items.Add("태그 설정…",null,delegate {Run(EditSymbolTags);});
            symbolMenu.Items.Add("삭제",null,delegate {Run(DeleteSymbol);});
            symbolMenu.Opening+=delegate(object sender,System.ComponentModel.CancelEventArgs e){e.Cancel=SelectedSymbol()==null;};
            symbols.MouseDown+=delegate(object sender,MouseEventArgs e){if(e.Button==MouseButtons.Right){var row=symbols.GetItemAt(e.X,e.Y);symbols.SelectedItems.Clear();if(row!=null){row.Selected=true;row.Focused=true;}}};
            symbols.ContextMenuStrip=symbolMenu;
            symbols.Disposed+=delegate {symbolMenu.Dispose();};
            preview.Dock = DockStyle.Fill;
            preview.BackColor = Color.White;
            preview.BorderStyle = BorderStyle.None;
            preview.SizeMode = PictureBoxSizeMode.Zoom;
            preview.Margin = new Padding(0, 3, 0, 0);
            var page = Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 66));
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 112));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            page.Controls.Add(Section("심볼 라이브러리", "검색하고, 색상을 고르고, 슬라이드에 넣으세요."),0,0);
            symbolCategory.DropDownStyle = ComboBoxStyle.DropDownList;
            symbolCategory.Width = 112;
            symbolCategory.Items.Add("전체"); symbolCategory.SelectedIndex = 0;
            symbolSearch.Width = 104;
            symbolStyle.DropDownStyle=ComboBoxStyle.DropDownList;symbolStyle.Width=128;symbolStyle.DropDownWidth=180;
            symbolStyle.Items.AddRange(new object[]{"Tabler · 모던 라인","Lucide · 미니멀","Material · 둥근 선","Material · 각진 선"});symbolStyle.SelectedIndex=0;
            symbolStyle.SelectedIndexChanged+=delegate {if(!loadingLibrary)ReloadLibraryCore();};
            symbolSearch.AccessibleName = "심볼 검색";
            tips.SetToolTip(symbolSearch, "이름·한글·영문 키워드 검색");
            symbolSearch.TextChanged += delegate { if(symbolSearch.Focused){searchDelay.Stop();searchDelay.Start();}else FilterLibrary(); };
            symbolCategory.SelectedIndexChanged += delegate { FilterLibrary(); };
            symbolSearch.Width=180;
            page.Controls.Add(Buttons(Button("필터…",ShowSymbolFilters,false),symbolSearch), 0, 1);
            symbols.SmallImageList = symbolThumbs;
            page.Controls.Add(symbolColor,0,2);
            page.Controls.Add(badgeOptions,0,3);
            page.Controls.Add(backgroundOptions,0,4);
            page.Controls.Add(PagedSymbols(), 0, 5);
            page.Controls.Add(preview, 0, 6);
            page.Controls.Add(Buttons(Button("삽입", InsertSymbol, true),
                MoreButton(new[]{"선택 개체 추가", "JPG·PNG 추가", "삭제", "새로고침", "폴더 열기"},
                    new Action[]{CaptureSymbol,Import,DeleteSymbol,ReloadLibrary,library.Open})), 0, 7);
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

        private static Control Section(string title, string description)
        {
            var panel = new Panel { Dock=DockStyle.Fill, Margin=new Padding(0) };
            var heading = new Label { Text=title, Dock=DockStyle.Top, Height=30, ForeColor=Ink,
                Font=new Font("Malgun Gothic",13,FontStyle.Bold), TextAlign=ContentAlignment.MiddleLeft };
            var caption = new Label { Text=description, Dock=DockStyle.Bottom, Height=26, ForeColor=Muted, AutoEllipsis=true };
            panel.Controls.Add(heading);panel.Controls.Add(caption);
            panel.Disposed += delegate { heading.Font.Dispose(); };
            return panel;
        }

        private Button MoreButton(string[] labels, Action[] actions)
        {
            var menu = new ContextMenuStrip { ShowImageMargin=false, BackColor=Color.White, ForeColor=Ink, Font=Font };
            for(int i=0;i<labels.Length;i++) {
                var action=actions[i];
                var item=menu.Items.Add(labels[i]);item.Padding=new Padding(8,6,12,6);
                item.Click+=delegate {Run(action);};
            }
            var button=Button("더보기 ▾",delegate {},false);
            button.Click+=delegate {menu.Show(button,new Point(0,button.Height));};
            button.Disposed+=delegate {menu.Dispose();};
            return button;
        }

        private static Panel Page(string name, Control content)
        {
            var page = new Panel { Text=name, AccessibleName=name, Dock=DockStyle.Fill, BackColor = Base, Padding = new Padding(12, 8, 12, 6) };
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
                Text = title, AutoSize = true, Height = 34, MinimumSize = new Size(0, 34), Padding = new Padding(10, 3, 10, 3),
                FlatStyle = FlatStyle.Flat, BackColor = primary ? Accent : Color.White,
                ForeColor = primary ? Color.White : Ink, Margin = new Padding(0, 0, 5, 0)
            };
            EditorStyle.Button(result, primary);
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
            list.BorderStyle = BorderStyle.None;
            list.BackColor = Color.White;
            list.ForeColor = Ink;
            foreach (string column in columns) list.Columns.Add(column);
            list.SizeChanged += delegate
            {
                int remaining = Math.Max(170, list.ClientSize.Width - 4);
                if(columns[0]=="블록 · 연결 수") {
                    list.Columns[0].Width=145;list.Columns[1].Width=60;list.Columns[2].Width=Math.Max(60,remaining-205);
                }
                else if (columns.Length == 3)
                {
                    list.Columns[0].Width = 104;
                    list.Columns[1].Width = Math.Max(60, remaining - 204);
                    list.Columns[2].Width = 100;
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
            if(session==null || IsDisposed || (!force && (!Visible || ActiveTab>=2)))return;
            using(LoadingNotice.Begin(this,"이미지 목록 불러오는 중"))RefreshStateCore(force);
        }
        private void RefreshImageList() {
            if(session==null)return;
            using(LoadingNotice.Begin(this,"현재 이미지 목록 확인")) {
                session.CloseThumbnailCache();session.InvalidateLive();thumbRevision=-1;
                RefreshStateCore(true,false);
            }
            session.Say("목록을 새로고침했습니다. 원본 변경 여부만 확인하며 그림은 교체하지 않습니다.");
        }
        private void RefreshStateCore(bool force, bool inspectSaved = true)
        {
            if (session == null || IsDisposed) return;
            if (contextMenuOpen && !force) return;
            if (!force && ActiveTab >= 2) return;
            var saved = session.LiveEntries(force,false,inspectSaved);
            CurrentEntries = saved;
            if (!Visible && !force) return;
            if (automatic.Checked != session.Auto) automatic.Checked = session.Auto;
            IList<ShapeEntry> entries = saved;
            var pictures = entries.Where(x => x.Picture || x.Locked)
                .Select(x => new { Entry = x, State = session.SourceStatus(deck, x) }).ToList();
            var locked = entries.Where(x => x.Locked).ToList();
            string structure = string.Join("\n", entries.Select(x => x.Key + "|" + x.Name + "|" + x.Source + "|" + x.SlideNumber + "|" + x.Locked));
            string stamp = string.Join("\n", locked.Select(x => "L:" + x.Key + ":" + x.Name)
                .Concat(pictures.Select(x => x.Entry.Key + ":" + x.Entry.Name + ":" + x.Entry.Source + ":" +
                    x.Entry.SlideNumber + ":" + x.State)));
            if (!force && stamp == signature && thumbRevision == session.Revision) { SyncSelection(); return; }
            if (!force && structure == structureSignature && thumbRevision == session.Revision) {
                var states = pictures.ToDictionary(x => x.Entry.Key, x => x.State);
                int currentSlide=session.CurrentSlideId();
                foreach (ListViewItem row in images.Items) {
                    string state=states[((ShapeEntry)row.Tag).Key];
                    if(row.SubItems[2].Text!=state) {
                        row.SubItems[2].Text=state;
                        row.BackColor=state=="업데이트 필요"?Color.FromArgb(255,244,220):((ShapeEntry)row.Tag).SlideId==currentSlide?Color.FromArgb(235,241,255):Color.White;
                        ApplyImageBadge(row);
                    }
                }
                signature = stamp; SyncSelection(); return;
            }
            if (thumbnailDeck != deck || thumbRevision != session.Revision) { thumbnails.Images.Clear();lockThumbnails.Images.Clear(); thumbRevision = session.Revision; thumbnailDeck=deck; }
            signature = stamp;
            structureSignature = structure;
            var priorLocks = new HashSet<string>(locks.SelectedItems.Cast<ListViewItem>()
                .Select(x => ((ShapeEntry)x.Tag).Key));
            var priorImages = new HashSet<string>(images.SelectedItems.Cast<ListViewItem>().Select(x=>session.CurrentImageKey(((ShapeEntry)x.Tag).Key)));
            rebuilding = true;
            locks.BeginUpdate();
            images.BeginUpdate();
            try
            {
                locks.Items.Clear();
                foreach (var entry in locked)
                {
                    var row = Row(entry, "", entry.SlideNumber+" · "+entry.Name,entry.PackageLocked?"완전 잠금":"빠른 잠금");
                    if(lockThumbnails.Images.ContainsKey(entry.Key))row.ImageKey=entry.Key;
                    locks.Items.Add(row);
                    row.Selected = priorLocks.Contains(entry.Key);
                }
                images.Items.Clear();
                images.Groups.Clear();
                foreach (var picture in pictures)
                {
                    var entry = picture.Entry;
                    var row = Row(entry, "", entry.SlideNumber + " · " + entry.Name, picture.State);
                    row.ToolTipText = entry.Source == null ? entry.Name : ImageSource.Display(entry.Source);
                    if (thumbnails.Images.ContainsKey(entry.Key)) row.ImageKey = entry.Key;
                    ApplyImageBadge(row);
                    images.Items.Add(row);
                    row.Selected = priorImages.Contains(entry.Key);
                }
            }
            finally
            {
                images.EndUpdate();
                locks.EndUpdate();
                rebuilding = false;
            }
            UpdateImagePath(SelectedImage());
            UpdateImageLockToggle();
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
        private void RefreshSelectedImages() {
            var selected=images.SelectedItems.Cast<ListViewItem>().Select(x=>(ShapeEntry)x.Tag).ToList();
            if(selected.Count==0){session.Say("갱신할 이미지를 목록에서 선택하세요.");return;}
            using(LoadingNotice.Begin(this,"선택 이미지 갱신"))session.RefreshImages(selected,false);
            RefreshState(true);
        }

        private void UpdateImagePath(ShapeEntry entry)
        {
            string full = entry == null || entry.Source == null ? "" : ImageSource.Display(entry.Source);
            string resolved=null;
            try {if(entry!=null && entry.Source!=null)resolved=ImageSource.Resolve(deck,entry.Source);}catch(Exception){}
            string detailKey = deck+"|"+(entry == null ? "" : entry.Key + entry.Name) + "|" + full;
            if (detailKey == imagePathTip) return;
            imagePathTip = detailKey;
            imagePath.Text = entry == null ? "이미지를 선택해 교체하거나 필터를 편집하세요.\nJPG·PNG 파일을 목록에 끌어와 추가할 수도 있습니다." :
                entry.Name + "\n" + (full.Length==0 ? "포함된 이미지 · 연결된 원본 없음" : "연결: "+full+"\n폴더: "+(resolved==null?"PPT 저장 위치 확인 필요":Path.GetDirectoryName(resolved)));
            tips.SetToolTip(imagePath, imagePath.Text+"\n클릭: 전체 경로 복사·편집");
        }
        private string SelectedSourcePath() {
            var entry=SelectedImage();
            if(entry==null || entry.Source==null)throw new InvalidOperationException("연결된 이미지 한 개를 목록에서 선택하세요.");
            if(string.IsNullOrEmpty(deck))throw new InvalidOperationException("상대경로의 기준이 될 PPT를 먼저 저장하세요.");
            string path=ImageSource.Resolve(deck,entry.Source);
            if(path==null)throw new InvalidOperationException("원본 연결 경로를 확인할 수 없습니다.");
            return path;
        }
        private void OpenSourceFolder() {
            string folder=Path.GetDirectoryName(SelectedSourcePath());
            if(!Directory.Exists(folder))throw new DirectoryNotFoundException("원본 폴더가 없습니다: "+folder);
            System.Diagnostics.Process.Start("explorer.exe","\""+folder+"\"");
        }
        private void ShowSourceDetails() {
            string source=SelectedSourcePath();var entry=SelectedImage();
            if(sourcePopup!=null)sourcePopup.Close();
            var popup=new ToolStripDropDown {AutoClose=true,Padding=Padding.Empty};sourcePopup=popup;
            var panel=new FlowLayoutPanel {Size=new Size(520,250),Padding=new Padding(12),FlowDirection=FlowDirection.TopDown,WrapContents=false,BackColor=Color.White,Font=Font};
            string[] labels={"PPT 기준 폴더","저장된 연결 경로","실제 원본 파일"};
            string[] values={Path.GetDirectoryName(deck),ImageSource.Display(entry.Source),source};
            for(int i=0;i<labels.Length;i++) {
                panel.Controls.Add(new Label {Text=labels[i]+" · 클릭하여 복사",AutoSize=true});
                string value=values[i];
                var text=new TextBox {Text=value,ReadOnly=true,Width=490,Cursor=Cursors.Hand};
                text.Click+=delegate {try {Clipboard.SetText(value);text.SelectAll();session.Say("경로를 복사했습니다.");}catch(Exception error){session.Say(error.Message);}};
                text.KeyDown+=delegate(object sender,KeyEventArgs e){if(e.KeyCode==Keys.Escape){popup.Close();e.SuppressKeyPress=true;}};
                panel.Controls.Add(text);
            }
            var edit=new Button {Text="연결 경로 편집…",AutoSize=true,Enabled=!entry.Locked};
            edit.Click+=delegate {popup.Close();BeginInvoke((MethodInvoker)delegate {Run(delegate {EditSourcePath(entry);});});};
            panel.Controls.Add(edit);
            popup.Items.Add(new ToolStripControlHost(panel){Margin=Padding.Empty,Padding=Padding.Empty});
            popup.Closed+=delegate {contextMenuOpen=false;if(sourcePopup==popup)sourcePopup=null;if(!IsDisposed && IsHandleCreated)BeginInvoke((MethodInvoker)delegate {popup.Dispose();});else popup.Dispose();};
            contextMenuOpen=true;popup.Show(imagePath,new Point(0,0));
        }

        private void EditSourcePath(ShapeEntry entry) {
            string value=AskName(ImageSource.Display(entry.Source),"이미지 연결 경로 (PPT 기준 상대경로 또는 전체 경로)","저장");
            if(value==null)return;
            bool relative=!Path.IsPathRooted(value);
            string full=relative?Path.GetFullPath(Path.Combine(Path.GetDirectoryName(deck),value)):Path.GetFullPath(value);
            session.EditImageSource(entry.Key,full,relative);RefreshState(true);
        }

        private void EditSymbolTags() {
            var item=SelectedSymbol();if(item==null)return;
            string value=AskName(item.Keywords,"심볼 태그 (공백 또는 쉼표로 구분)","저장",true);
            if(value==null)return;
            library.SetKeywords(item,value);libraryFilterStamp=null;FilterLibrary();session.Say("심볼 태그를 저장했습니다.");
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
            Run(delegate { session.LockSelection(); RefreshState(true); LoadNextThumbnail(); });
        }
        private void LockListedImages()
        {
            var entries=images.SelectedItems.Cast<ListViewItem>().Select(x=>(ShapeEntry)x.Tag).Where(x=>!x.Locked).ToList();
            if(entries.Count==0)throw new InvalidOperationException("목록에서 잠글 이미지를 선택하세요.");
            foreach(var entry in entries) {
                session.Navigate(entry,true);
                if(!session.SelectedPictureKeys().Contains(entry.Key))throw new InvalidOperationException(entry.Name+": 그림을 선택할 수 없습니다.");
                session.LockSelection();
            }
            RefreshState(true);
        }
        private void NavigateListedImage() {
            var entry=images.FocusedItem==null?SelectedImage():(ShapeEntry)images.FocusedItem.Tag;
            if(entry==null)return;
            Run(delegate {session.Navigate(entry,true);if(entry.Locked)ShowStatus("잠긴 이미지입니다. 잠금을 해제하면 선택할 수 있습니다.");});
        }
        private void UpdateImageLockToggle() {
            if(imageLockToggle==null)return;
            var selected=images.SelectedItems.Cast<ListViewItem>().Select(x=>(ShapeEntry)x.Tag).ToList();
            imageLockToggle.Enabled=selected.Count>0;
            imageLockToggle.Text=selected.Count>0 && selected.All(x=>x.Locked)?"잠금 해제":"잠금";
        }
        private void ToggleListedImageLock() {
            var selected=images.SelectedItems.Cast<ListViewItem>().Select(x=>(ShapeEntry)x.Tag).ToList();
            if(selected.Count==0)return;
            using(LoadingNotice.Begin(this,"이미지 잠금 변경 중")) {
                if(selected.All(x=>x.Locked))UnlockListedImages();else LockListedImages();
            }
            UpdateImageLockToggle();
        }
        private void UnlockListedImages()
        {
            var entries=images.SelectedItems.Cast<ListViewItem>().Select(x=>(ShapeEntry)x.Tag).Where(x=>x.Locked).ToList();
            if(entries.Count==0)throw new InvalidOperationException("목록에서 잠금 해제할 개체를 선택하세요.");
            UnlockEntries(entries);RefreshState(true);
        }

        internal void UnlockSelected(bool shortcut)
        {
            Run(delegate
            {
                RefreshState(true);
                var entries = images.SelectedItems.Cast<ListViewItem>().Select(x => (ShapeEntry)x.Tag).Where(x=>x.Locked).ToList();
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
                    images.Focus();
                    session.Say("이미지 목록에서 해제할 개체를 선택하세요.");
                    return;
                }
                UnlockEntries(entries);
                RefreshState(true);
            });
        }

        private void NavigateLock()
        {
            if (locks.SelectedItems.Count > 0) session.Navigate((ShapeEntry)locks.SelectedItems[0].Tag, false);
        }

        private void UnlockEntries(IList<ShapeEntry> entries) {
            session.Unlock(entries);
            if(entries.Count!=1)return;
            var current=session.LiveEntries(false).FirstOrDefault(x=>x.Key==entries[0].Key);
            // Unlocked text/shapes leave LiveEntries; select them using their known identity.
            if(current!=null) {if(!current.Locked)session.Navigate(current,true);return;}
            session.Navigate(entries[0],false);
            dynamic shape=session.LiveShape(entries[0].Key);
            shape.Select(-1);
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
            if(images.SelectedItems.Count>1){ReplaceSelectedImagesBatch();return;}
            if(images.SelectedItems.Count==1){var entry=(ShapeEntry)images.SelectedItems[0].Tag;WithImage(path=>session.Connect(entry.Key,path,paths.SelectedIndex==0));return;}
            var keys=session.SelectedPictureKeys();
            string key=keys.Count==1?keys.First():null;
            if(key==null){var entry=SelectedImage();if(entry!=null)key=entry.Key;}
            if(key==null)throw new InvalidOperationException("슬라이드나 이미지 목록에서 교체할 그림 한 개를 선택하세요.");
            WithImage(path=>session.Connect(key,path,paths.SelectedIndex==0));
        }
        internal void ReplacePictureByKey(string key)
        {
            WithImage(path => session.Connect(key, path, paths.SelectedIndex == 0));
        }
        private void Attach() { WithImage(path => session.Attach(path, paths.SelectedIndex == 0)); }
        private void InsertManaged() { WithImage(path => session.InsertManaged(path, paths.SelectedIndex == 0)); }

        private void RenameSelectedImage() {
            if(images.SelectedItems.Count!=1)throw new InvalidOperationException("이미지 목록에서 이름을 바꿀 그림 한 개를 선택하세요.");
            RenameEntry((ShapeEntry)images.SelectedItems[0].Tag);
            RefreshStateCore(true,false);
        }
        private void RenameEntry(ShapeEntry entry) {
            if(entry.PackageLocked)throw new InvalidOperationException("완전 잠금을 해제한 뒤 이름을 변경하세요.");
            string name=AskName(entry.Name,entry.Picture?"그림·원본 파일 이름 변경":"개체 이름 변경","변경",false,
                entry.Picture?"연결 원본의 파일명도 바뀝니다. 다른 PPT의 링크와\n파일명 변경은 실행 취소로 복구되지 않습니다.":null);
            if(name==null || name==entry.Name)return;
            if(entry.Picture)session.RenameImage(entry.Key,name);else session.RenameShape(entry.Key,name);
        }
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
            if (path != null) { using(LoadingNotice.Begin(this,"원본 이미지 갱신"))session.RefreshImages(null, false); RefreshState(true); }
        }

        private void SetupContextMenu(ListView list, bool isLock)
        {
            var menu = new ContextMenuStrip();
            list.ContextMenuStrip = menu;
            list.MouseDown += delegate(object sender, MouseEventArgs e) {
                if (e.Button != MouseButtons.Right) return;
                var row = list.GetItemAt(e.X, e.Y);
                rebuilding = true;
                try {
                    if (row == null || !row.Selected) {
                        foreach (ListViewItem selected in list.SelectedItems.Cast<ListViewItem>().ToArray()) selected.Selected = false;
                        if (row != null) { row.Selected = true; row.Focused = true; }
                    }
                } finally { rebuilding = false; }
            };
            Action<string, Action> add = (title, action) => {
                var item = menu.Items.Add(title);
                item.Click += delegate { Run(delegate { action(); if(title=="그림 이름 변경…")RefreshStateCore(true,false);else RefreshState(true); }); };
            };
            Func<ShapeEntry> selectedEntry = () => list.SelectedItems.Count == 0 ? null : (ShapeEntry)list.SelectedItems[0].Tag;
            add("슬라이드로 이동", () => session.Navigate(selectedEntry(), !isLock));
            if (isLock) {
                add("잠금 해제", () => UnlockEntries(list.SelectedItems.Cast<ListViewItem>().Select(x => (ShapeEntry)x.Tag).ToList()));
            } else {
                add("이미지 교체…", ReplaceSelectedImage);
                add("이미지 일괄 교체…", ReplaceSelectedImagesBatch);
                add("갱신",RefreshSelectedImages);
                add("이미지 필터…", () => OpenFiltersFor(selectedEntry()));
                add("필터 원본 복원", () => session.RestoreFilter(selectedEntry().Key));
                add("연결 해제", Detach);
                add("원본 폴더 열기",OpenSourceFolder);
                add("원본 경로 보기…",ShowSourceDetails);
                add("연결 경로 편집…",()=>EditSourcePath(selectedEntry()));
                add("원본 폴더 복구…",RepairSourceFolder);
                add("빠른 잠금", LockListedImages);
                add("잠금 해제",()=>UnlockEntries(list.SelectedItems.Cast<ListViewItem>().Select(x=>(ShapeEntry)x.Tag).Where(x=>x.Locked).ToList()));
            }
            add(isLock?"이름 변경…":"그림 이름 변경…", () => RenameEntry(selectedEntry()));
            menu.Opening += delegate(object sender, System.ComponentModel.CancelEventArgs e) {
                e.Cancel = session == null || session.Busy || session.DialogOpen || selectedEntry() == null;
                if (e.Cancel) return;
                contextMenuOpen = true;
                var entry = selectedEntry();
                foreach (ToolStripItem item in menu.Items) {
                    item.Enabled = true;
                    if(item.Text=="이미지 일괄 교체…")item.Enabled=list.SelectedItems.Cast<ListViewItem>().All(x=>{var p=(ShapeEntry)x.Tag;return p.EditablePicture && !p.Locked;});
                    if(item.Text=="빠른 잠금")item.Visible=list.SelectedItems.Cast<ListViewItem>().Any(x=>!((ShapeEntry)x.Tag).Locked);
                    if(item.Text=="잠금 해제")item.Visible=list.SelectedItems.Cast<ListViewItem>().Any(x=>((ShapeEntry)x.Tag).Locked);
                    if (item.Text == "이름 변경…" || item.Text == "그림 이름 변경…") item.Enabled = !entry.PackageLocked && list.SelectedItems.Count == 1;
                    if (item.Text == "이미지 교체…" || item.Text == "이미지 필터…" || item.Text == "빠른 잠금") item.Enabled = entry.EditablePicture && !entry.Locked;
                    if (item.Text == "갱신") item.Enabled = list.SelectedItems.Cast<ListViewItem>().Any(x=>{var p=(ShapeEntry)x.Tag;return p.EditablePicture && !p.Locked && !p.Filtered && p.Source!=null;});
                    if(item.Text=="이미지 교체…")item.Enabled=list.SelectedItems.Cast<ListViewItem>().All(x=>{var p=(ShapeEntry)x.Tag;return p.Picture && p.EditablePicture && !p.Locked;});
                    if(item.Text=="이미지 필터…" || item.Text=="필터 원본 복원" || item.Text=="원본 폴더 복구…")item.Enabled &= list.SelectedItems.Count==1;
                    if (item.Text == "필터 원본 복원") item.Enabled = entry.Filtered && entry.EditablePicture && !entry.Locked;
                    if (item.Text == "연결 해제") item.Enabled = entry.Source != null && !entry.Locked;
                    if (item.Text == "원본 폴더 열기" || item.Text == "원본 경로 보기…")item.Enabled=entry.Source!=null;
                }
            };
            menu.Closed += delegate { contextMenuOpen = false; };
            list.Disposed += delegate { menu.Dispose(); };
        }

        private void WithImage(Action<string> action)
        {
            string path = PickImage();
            if(path==null)return;
            // Leave the menu/file-dialog callback before asking Office to enable
            // its picture command; the modal owner is re-enabled on this return.
            BeginInvoke((MethodInvoker)delegate {
                Run(delegate {
                    var watch=System.Diagnostics.Stopwatch.StartNew();
                    using(LoadingNotice.Begin(this,"이미지 반영 중")) {
                        using(session.BeginImageListUpdate())action(path);
                        RefreshAfterImageChange();
                    }
                    ShowStatus("이미지 반영 완료 · "+watch.Elapsed.TotalSeconds.ToString("0.0")+"초");
                });
            });
        }

        private void ReloadLibrary()
        {
            if(libraryReading){libraryReloadRequested=true;return;}
            libraryReading=true;loadingLibrary=true;symbols.Enabled=false;
            ShowStatus("심볼 목록을 불러오는 중입니다…");
            var handle=Handle;
            libraryLoadingNotice=LoadingNotice.Begin(this,"심볼 목록 불러오는 중");
            System.Threading.ThreadPool.QueueUserWorkItem(delegate {
                IList<SymbolItem> items=null;Exception failure=null;
                try{items=library.Read().ToList();SymbolLibrary.PrepareDisplayHashes(items);library.SaveCatalog(items);}catch(Exception error){failure=error;}
                if(IsDisposed || Disposing || !IsHandleCreated)return;
                try {BeginInvoke((MethodInvoker)delegate {
                    libraryReading=false;if(libraryLoadingNotice!=null){libraryLoadingNotice.Dispose();libraryLoadingNotice=null;}if(IsDisposed || Disposing)return;
                    loadingLibrary=false;symbols.Enabled=true;
                    if(libraryReloadRequested){libraryReloadRequested=false;ReloadLibrary();return;}
                    try {
                        if(failure!=null)throw failure;
                        libraryItems=items;ReloadLibraryCore();ShowStatus("심볼 "+libraryItems.Count+"개를 불러왔습니다.");
                    }catch(Exception error){PowerPointSession.Log(error);ShowStatus(error.Message);}
                });}catch(ObjectDisposedException){}catch(InvalidOperationException){}
            });
        }
        private bool libraryReading;
        private IDisposable libraryLoadingNotice;
        private bool libraryReloadRequested;
        private bool libraryLoaded;
        private string libraryFilterStamp;
        private void EnsureLibrary(){if(!libraryLoaded && !libraryReading)ReloadLibrary();}
        private void ReloadLibraryCore()
        {
            libraryLoaded=false;
            libraryFilterStamp=null;symbolThumbs.Images.Clear();
            string category = symbolCategory.SelectedItem as string ?? "전체";
            loadingLibrary = true;
            try {
                symbolCategory.Items.Clear(); symbolCategory.Items.Add("전체");
                foreach (string name in libraryItems.Where(x=>x.Kind!="icon" || x.Style==SelectedIconStyle).Select(x => x.Category).Distinct().OrderBy(x => x)) symbolCategory.Items.Add(name);
                symbolCategory.SelectedItem = symbolCategory.Items.Contains(category) ? category : "전체";
            } finally { loadingLibrary = false; }
            FilterLibrary();
            libraryLoaded=true;
        }

        private void FilterLibrary()
        {
            if (loadingLibrary || IsDisposed || Disposing) return;
            string filterStamp=symbolStyle.SelectedIndex+"|"+symbolCategory.SelectedItem+"|"+symbolSearch.Text;
            if(filterStamp==libraryFilterStamp)return;
            using(LoadingNotice.Begin(this,"심볼 검색")) {
            string style=SelectedIconStyle;
            filteredSymbols=SymbolLibrary.DisplayItems(libraryItems.Where(x => (x.Kind!="icon" || x.Style==style) && SymbolLibrary.Matches(x, symbolCategory.SelectedItem as string, symbolSearch.Text)),symbolCategory.SelectedItem as string).ToList();
            symbolPage=0;RenderSymbolPage();
            libraryFilterStamp=filterStamp;
            UpdatePreview();
            }
        }

        private SymbolItem SelectedSymbol()
        {
            return symbols.SelectedItems.Count == 0 ? null : (SymbolItem)symbols.SelectedItems[0].Tag;
        }

        internal void CaptureSymbol()
        {
            string name = AskName();
            if (name == null) return;
            using(LoadingNotice.Begin(this,"선택 개체를 심볼로 저장"))session.CaptureToLibrary(library, name);
            ReloadLibrary();
            session.Say("선택 개체를 심볼 라이브러리에 추가했습니다.");
        }

        private string AskName(string initial = "", string title = "심볼 이름", string acceptText = "추가", bool allowEmpty = false,string hint = null)
        {
            using (var form = new Form
            {
                Text = title, StartPosition = FormStartPosition.CenterParent, ClientSize = new Size(300, hint==null?103:149),
                FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
                ShowInTaskbar = false, Font = Font
            })
            {
                var name = new TextBox { Left = 14, Top = 13, Width = 270, MaxLength = 32767, Text = initial };
                var accept = new Button { Text = acceptText, Left = 133, Top = 53, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "취소", Left = 213, Top = 53, DialogResult = DialogResult.Cancel };
                form.Controls.AddRange(new Control[] { name, accept, cancel });
                if(hint!=null){form.Controls.Add(new Label{Text=hint,Left=14,Top=44,Width=276,Height=40});accept.Top=99;cancel.Top=99;}
                form.AcceptButton = accept;
                form.CancelButton = cancel;
                session.DialogOpen = true;
                try
                {
                    return form.ShowDialog(this) == DialogResult.OK && (allowEmpty || !string.IsNullOrWhiteSpace(name.Text)) ?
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
            using(LoadingNotice.Begin(this,"이미지 심볼 추가 중")) {
                var asset = ImageAsset.Read(file);
                library.Put(name, "symbol." + asset.Extension,
                    (destination, unused) => File.WriteAllBytes(destination, asset.Bytes));
            }
            ReloadLibrary();
            session.Say("이미지 심볼을 추가했습니다.");
        }

        private void InsertSymbol()
        {
            var item = SelectedSymbol();
            if (item == null) throw new InvalidOperationException("삽입할 심볼을 선택해 주세요.");
            SavePalette();
            using(LoadingNotice.Begin(this,"심볼 삽입"))session.InsertLibraryItem(item,symbolColor.Value,coverBackground.Value,badgeNumber.Text);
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

        private void ApplyImageBadge(ListViewItem row) {
            var entry=(ShapeEntry)row.Tag;
            if(!thumbnails.Images.ContainsKey(entry.Key))return;
            bool pending=row.SubItems.Count>2 && row.SubItems[2].Text=="업데이트 필요";
            string key=entry.Key;
            if(pending) {
                key+="|refresh";
                if(!thumbnails.Images.ContainsKey(key))
                    using(var source=thumbnails.Images[entry.Key])
                    using(var badge=ArtworkColor.RefreshBadge(source))thumbnails.Images.Add(key,badge);
            }
            if(entry.Locked) {
                string baseKey=key;key+="|locked";
                if(!thumbnails.Images.ContainsKey(key))using(var source=thumbnails.Images[baseKey])
                using(var badge=new Bitmap(source)) {
                    using(var g=Graphics.FromImage(badge)) {
                        g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                        using(var background=new SolidBrush(EditorStyle.Accent))g.FillEllipse(background,72,40,23,23);
                        using(var pen=new Pen(Color.White,2))g.DrawArc(pen,79,44,9,11,180,180);
                        g.FillRectangle(Brushes.White,77,49,13,10);
                        using(var pen=new Pen(EditorStyle.Accent,2))g.DrawLine(pen,83,52,83,56);
                    }
                    thumbnails.Images.Add(key,badge);
                }
            }
            if(row.ImageKey!=key)row.ImageKey=key;
            row.ToolTipText=pending?entry.Name+" · 원본 파일이 변경되었습니다. 목록에서 선택하고 갱신하세요. Ctrl+A로 전체 선택할 수 있습니다.":entry.Source==null?entry.Name:ImageSource.Display(entry.Source);
        }

        private void LoadNextThumbnail()
        {
            if (session == null || session.Busy || session.DialogOpen || !Visible || ActiveTab>1) return;
            var list=ActiveTab==0?locks:images;
            var cache=ActiveTab==0?lockThumbnails:thumbnails;
            if(list.Items.Count==0)return;
            var watch=System.Diagnostics.Stopwatch.StartNew(); int loaded=0;
            var handle=cache.Handle;
            if(cache.Images.Count>256){cache.Images.Clear();foreach(ListViewItem row in list.Items)row.ImageKey="";}
            try {
                int start=list.TopItem==null?0:list.TopItem.Index;
                for(int i=start;i<list.Items.Count && loaded<3 && watch.ElapsedMilliseconds<30;i++) {
                    var row=list.Items[i];if(row.Bounds.Top>list.ClientSize.Height)break;
                    var entry=(ShapeEntry)row.Tag;
                    if(!string.IsNullOrEmpty(row.ImageKey))continue;
                    if(cache.Images.ContainsKey(entry.Key)){row.ImageKey=entry.Key;if(list==images)ApplyImageBadge(row);continue;}
                    loaded++;
                    try {
                        using(LoadingNotice.Begin(this,"이미지 미리보기 생성"))
                        using(var bitmap=session.Thumbnail(entry)) cache.Images.Add(entry.Key,bitmap);
                        row.ImageKey=entry.Key;
                        if(list==images)ApplyImageBadge(row);
                    } catch(Exception error) { PowerPointSession.Log(error);row.ImageKey="__unavailable"; }
                }
            } finally { thumbnailTimer.Interval=loaded>0?40:250; }
        }

        internal void SyncSelection()
        {
            if (session == null || rebuilding || contextMenuOpen || !Visible || ActiveTab != 1) return;
            int slide = session.CurrentSlideId();
            var selected = session.SelectedPictureKeys();
            string stamp = slide + "|" + string.Join(",", selected.OrderBy(x => x));
            if (stamp == selectionStamp) return;
            selectionStamp = stamp;
            bool followSlideSelection=!images.ContainsFocus && images.SelectedItems.Count<=1;
            rebuilding = true;
            try
            {
                ListViewItem first = null;
                foreach (ListViewItem row in images.Items)
                {
                    var entry = (ShapeEntry)row.Tag;
                    bool changed=row.SubItems.Count>2 && row.SubItems[2].Text=="업데이트 필요";
                    row.BackColor = changed?Color.FromArgb(255,244,220):entry.SlideId == slide ? Color.FromArgb(235,241,255) : Color.White;
                    if(followSlideSelection)row.Selected = selected.Contains(entry.Key);
                    if (row.Selected || (first == null && entry.SlideId == slide)) first = row;
                }
                if (first != null) first.EnsureVisible();
                UpdateImagePath(SelectedImage());
            }
            finally { rebuilding = false; }
        }

        private void UpdatePreview()
        {
            if(IsDisposed || Disposing || preview.IsDisposed || preview.Disposing)return;
            var previous = preview.Image;
            preview.Image = null;
            if (previous != null) previous.Dispose();
            var item = SelectedSymbol();
            preview.Visible=item!=null;
            var layout=preview.Parent as TableLayoutPanel;
            if(layout!=null && !layout.IsDisposed && !layout.Disposing && layout.RowStyles.Count>6)layout.RowStyles[6].Height=item==null?0:item.Kind=="cover"?112:80;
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
