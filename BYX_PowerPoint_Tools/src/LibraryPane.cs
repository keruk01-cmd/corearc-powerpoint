using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    public sealed partial class ToolPane
    {
        private readonly ComboBox symbolCategory = new ComboBox();
        private readonly ComboBox symbolStyle = new ComboBox();
        private string SelectedIconStyle {get{return new[]{"tabler","lucide","rounded","outlined"}[Math.Max(0,Math.Min(3,symbolStyle.SelectedIndex))];}}
        private readonly TextBox symbolSearch = new TextBox();
        private readonly ImageList symbolThumbs = new ImageList { ImageSize = new Size(64, 64), ColorDepth = ColorDepth.Depth32Bit };
        private readonly ImageList templateThumbs = new ImageList { ImageSize = new Size(128, 72), ColorDepth = ColorDepth.Depth32Bit };
        private IList<SymbolItem> libraryItems = new List<SymbolItem>();
        private bool loadingLibrary;
        private bool templatesLoaded;
        private readonly Timer searchDelay = new Timer {Interval=180};
        private readonly RgbColorPicker symbolColor = new RgbColorPicker();
        private readonly RgbColorPicker coverBackground = new RgbColorPicker();
        private readonly TextBox badgeNumber = new TextBox { Text="01",Width=90,MaxLength=6,AccessibleName="배지 번호" };
        private readonly FlowLayoutPanel badgeOptions = new FlowLayoutPanel { Dock=DockStyle.Fill,Height=30,AutoSize=true };
        private readonly FlowLayoutPanel backgroundOptions = new FlowLayoutPanel { Dock=DockStyle.Fill,AutoSize=true,FlowDirection=FlowDirection.TopDown,WrapContents=false };
        private readonly Timer libraryThumbnailTimer = new Timer { Interval=25 };
        private readonly SymbolLibrary templates;
        private readonly ListView templateList = new BufferedListView();

        private void SetupArtworkControls()
        {
            coverBackground.Value=Color.FromArgb(250,250,250);
            badgeOptions.Controls.Add(new Label { Text="배지 내용",AutoSize=true,Padding=new Padding(0,4,0,0) });badgeOptions.Controls.Add(badgeNumber);
            backgroundOptions.Controls.Add(new Label {Text="표지 배경색",AutoSize=true});backgroundOptions.Controls.Add(coverBackground);
            badgeOptions.Visible=false;backgroundOptions.Visible=false;
            symbolColor.ColorChanged+=delegate { ResetLibraryColors(); };
            coverBackground.ColorChanged+=delegate { ResetLibraryColors(); };
            badgeNumber.TextChanged+=delegate { ResetLibraryColors(); };
            libraryThumbnailTimer.Tick+=delegate { if(ActiveTab==3)LoadTemplateThumbnails();else LoadLibraryThumbnails(); };libraryThumbnailTimer.Start();
            searchDelay.Tick+=delegate {searchDelay.Stop();FilterLibrary();};
            Disposed+=delegate {searchDelay.Dispose();};
            try {
                string file=Path.Combine(PowerPointSession.Home,"palette.txt");
                if(File.Exists(file)) {var values=File.ReadAllLines(file);symbolColor.Value=ColorTranslator.FromHtml(values[0]);if(values.Length>1)coverBackground.Value=ColorTranslator.FromHtml(values[1]);}
            }catch(Exception error){PowerPointSession.Log(error);}
        }
        private void SavePalette()
        {
            try {Directory.CreateDirectory(PowerPointSession.Home);File.WriteAllLines(Path.Combine(PowerPointSession.Home,"palette.txt"),new[]{ColorTranslator.ToHtml(symbolColor.Value),ColorTranslator.ToHtml(coverBackground.Value)});}catch(Exception error){PowerPointSession.Log(error);}
        }
        private void ResetLibraryColors()
        {
            symbolThumbs.Images.Clear();foreach(ListViewItem row in symbols.Items)row.ImageKey="";
            UpdatePreview();
        }
        private void LoadLibraryThumbnails()
        {
            if(!Visible || ActiveTab!=2 || symbols.Items.Count==0 || !symbols.IsHandleCreated)return;
            if(symbolThumbs.Images.Count>384) {symbolThumbs.Images.Clear();foreach(ListViewItem row in symbols.Items)row.ImageKey="";}
            var handle=symbolThumbs.Handle;int loaded=0;
            for(int i=FirstVisibleIndex(symbols);i<symbols.Items.Count && loaded<4;i++) {
                var bounds=symbols.GetItemRect(i);if(bounds.Top>symbols.ClientSize.Height)break;
                if(!symbols.ClientRectangle.IntersectsWith(bounds))continue;
                var row=symbols.Items[i];if(!string.IsNullOrEmpty(row.ImageKey))continue;
                var item=(SymbolItem)row.Tag;
                try {
                    using(LoadingNotice.Begin(this,"심볼 미리보기 생성"))
                    using(var bitmap=LibraryArtwork.Preview(item,symbolColor.Value,coverBackground.Value,badgeNumber.Text,64,64)) {
                        if(bitmap==null){row.ImageKey="__missing";continue;}
                        symbolThumbs.Images.Add(item.File,bitmap);row.ImageKey=item.File;loaded++;
                    }
                }catch(Exception error){row.ImageKey="__missing";PowerPointSession.Log(error);}
            }
            libraryThumbnailTimer.Interval=loaded>0?40:250;
        }
        private static int FirstVisibleIndex(ListView list) {
            int low=0,high=list.Items.Count;
            while(low<high){int mid=(low+high)/2;if(list.GetItemRect(mid).Bottom<0)low=mid+1;else high=mid;}
            return low;
        }
        private void LoadTemplateThumbnails() {
            if(!Visible || !templateList.IsHandleCreated || templateList.Items.Count==0)return;
            int loaded=0;
            if(templateThumbs.Images.Count>128){templateThumbs.Images.Clear();foreach(ListViewItem row in templateList.Items)row.ImageKey="";}
            for(int i=FirstVisibleIndex(templateList);i<templateList.Items.Count && loaded<3;i++) {
                var row=templateList.Items[i];if(row.Bounds.Top>templateList.ClientSize.Height)break;
                if(!string.IsNullOrEmpty(row.ImageKey))continue;
                var item=(SymbolItem)row.Tag;using(LoadingNotice.Begin(this,"양식 미리보기 생성"))AddLibraryThumbnail(templateThumbs,item,row);
                if(string.IsNullOrEmpty(row.ImageKey))row.ImageKey="__missing";loaded++;
            }
            libraryThumbnailTimer.Interval=loaded>0?40:250;
        }

        private static void AddLibraryThumbnail(ImageList list, SymbolItem item, ListViewItem row)
        {
            if (!File.Exists(item.Preview)) return;
            try {
                // Force immediate native copying before disposing each temporary bitmap.
                // Without a handle ImageList defers copying until the tab is first shown.
                var handle = list.Handle;
                using (var source = Image.FromFile(item.Preview))
                using (var bitmap = new Bitmap(list.ImageSize.Width, list.ImageSize.Height))
                using (var g = Graphics.FromImage(bitmap)) {
                    g.Clear(Color.White);
                    float scale = Math.Min((float)bitmap.Width / source.Width, (float)bitmap.Height / source.Height);
                    float w = source.Width * scale, h = source.Height * scale;
                    g.DrawImage(source, (bitmap.Width - w) / 2, (bitmap.Height - h) / 2, w, h);
                    list.Images.Add(item.File, bitmap); row.ImageKey = item.File;
                }
            } catch (Exception error) { PowerPointSession.Log(error); }
        }

        private Control TemplatePage()
        {
            var page = Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            templateList.Dock = DockStyle.Fill;
            templateList.BorderStyle = BorderStyle.None;
            templateList.BackColor = Color.White;
            templateList.ForeColor = Ink;
            templateList.View = View.LargeIcon;
            templateList.LargeImageList = templateThumbs;
            templateList.MultiSelect = false; templateList.HideSelection = false;
            templateList.DoubleClick += delegate { Run(OpenTemplate); };
            page.Controls.Add(Section("PPT 양식", "자주 쓰는 문서를 모아 새로운 작업을 시작하세요."),0,0);
            page.Controls.Add(Buttons(Button("양식 추가", ImportTemplate, false),
                MoreButton(new[]{"새로고침","삭제","폴더 열기"},new Action[]{ReloadTemplates,DeleteTemplate,templates.Open})), 0, 1);
            page.Controls.Add(templateList, 0, 2);
            page.Controls.Add(Buttons(Button("새 PPT로 열기", OpenTemplate, true)), 0, 3);
            page.Controls.Add(LabelOf("PPTX · POTX 지원\n원본 양식은 보존하고 새 문서로 엽니다."), 0, 4);
            return page;
        }

        private void ReloadTemplates()
        {
            using(LoadingNotice.Begin(this,"PPT 양식 불러오기")) {
            templatesLoaded=false;
            templateList.BeginUpdate();
            try {
                templateList.Items.Clear(); templateThumbs.Images.Clear();
                foreach (var item in templates.Read()) {
                    var row = new ListViewItem(item.Name) { Tag = item };
                    templateList.Items.Add(row);
                }
                templatesLoaded=true;
            } finally { templateList.EndUpdate(); }
            }
        }
        private void EnsureTemplates(){if(!templatesLoaded)ReloadTemplates();}

        private void ImportTemplate()
        {
            using (var picker = new OpenFileDialog { Filter = "PPT 양식|*.pptx;*.potx", CheckFileExists = true, RestoreDirectory = true }) {
                session.DialogOpen = true;
                try { if (picker.ShowDialog(this) != DialogResult.OK) return; }
                finally { session.DialogOpen = false; }
                using(LoadingNotice.Begin(this,"양식 추가"))templates.Put(Path.GetFileNameWithoutExtension(picker.FileName), picker.FileName, (file, thumbnail) => {
                    File.Copy(picker.FileName, file);
                    session.TemplatePreview(file, thumbnail);
                });
                ReloadTemplates(); session.Say("PPT 양식을 추가했습니다.");
            }
        }

        private SymbolItem SelectedTemplate()
        {
            if (templateList.SelectedItems.Count == 0) throw new InvalidOperationException("양식을 선택하세요.");
            return (SymbolItem)templateList.SelectedItems[0].Tag;
        }
        private void OpenTemplate() { using(LoadingNotice.Begin(this,"양식으로 새 PPT 열기"))session.OpenTemplate(SelectedTemplate().File); }
        private void DeleteTemplate() { templates.Delete(SelectedTemplate()); ReloadTemplates(); session.Say("양식을 .trash 폴더로 이동했습니다."); }

        private ShapeEntry FilterEntry()
        {
            var selected = session.SelectedPictureKeys();
            if (selected.Count > 1) throw new InvalidOperationException("그림 한 개만 선택하세요.");
            var item = session.LiveEntries(true).FirstOrDefault(x => selected.Contains(x.Key));
            if (item == null) item = SelectedImage();
            if (item == null) throw new InvalidOperationException("필터를 적용할 그림 한 개를 선택하세요.");
            return item;
        }
        private void OpenFilters()
        {
            OpenFiltersFor(FilterEntry());
        }
        private void OpenFiltersFor(ShapeEntry item)
        {
            FilterInput prepared;
            using(LoadingNotice.Begin(this,"필터 원본 불러오기"))prepared=session.PrepareFilter(item.Key);
            using (var input = prepared)
            using (var dialog = new FilterDialog(input)) {
                session.DialogOpen = true;
                try {
                    if (dialog.ShowDialog(this) == DialogResult.OK) using(LoadingNotice.Begin(this,"이미지 필터 적용"))session.ApplyFilter(item.Key, input, dialog.Kind, dialog.Amount, dialog.Tint);
                } finally { session.DialogOpen = false; }
            }
            RefreshState(true);
        }
        private void RestoreFilter() { using(LoadingNotice.Begin(this,"필터 원본 복원"))session.RestoreFilter(FilterEntry().Key); RefreshState(true); }
    }

    internal sealed partial class PowerPointSession
    {
        internal void TemplatePreview(string file, string thumbnail)
        {
            dynamic document = app.Presentations.Open(file, -1, 0, 0);
            try { if ((int)document.Slides.Count > 0) document.Slides.Item(1).Export(thumbnail, "PNG", 640,
                Math.Max(1, (int)(640.0 * (double)document.PageSetup.SlideHeight / (double)document.PageSetup.SlideWidth))); }
            finally { document.Close(); }
        }
        internal void OpenTemplate(string file)
        {
            // Untitled=true opens a new unsaved copy, including when the source is PPTX.
            app.Presentations.Open(file, 0, -1, -1);
            Say("양식으로 새 PPT를 열었습니다. 원하는 이름으로 저장하세요.");
        }
    }
}
