using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    internal sealed class ImageMatch
    {
        internal ShapeEntry Entry;
        internal string File;
    }

    internal static class ImageMatching
    {
        internal static string NameKey(string name)
        {
            return Regex.Replace((name ?? "").ToLowerInvariant(), @"[\s_\-]+", "");
        }

        internal static string OrderKey(string name)
        {
            return Regex.Replace(NameKey(name), @"\d+", m => m.Value.TrimStart('0').PadLeft(24, '0'));
        }

        internal static string Find(ShapeEntry entry, IEnumerable<string> files, string deck)
        {
            var names = new HashSet<string> { NameKey(entry.Name) };
            if (!string.IsNullOrEmpty(entry.Source)) {
                try { names.Add(NameKey(Path.GetFileNameWithoutExtension(ImageSource.Resolve(deck, entry.Source)))); }
                catch { }
            }
            var matches = files.Where(f => names.Contains(NameKey(Path.GetFileNameWithoutExtension(f)))).ToArray();
            return matches.Length == 1 ? matches[0] : null;
        }
    }

    internal sealed class BatchImageDialog : Form
    {
        private readonly DataGridView grid = new DataGridView();
        private readonly List<string> files = new List<string>();
        private readonly List<ImageMatch> matches;
        private readonly Label summary = new Label { AutoSize = true, Padding = new Padding(8) };
        private readonly Button apply = new Button { AutoSize = true, Text = "매칭 확인 · 일괄 교체" };
        private readonly string deck;
        private readonly Button orderButton = new Button();
        private readonly Dictionary<string, Image> filePreviews = new Dictionary<string, Image>(StringComparer.OrdinalIgnoreCase);
        private bool nextOrderDescending;
        private int dragRow = -1, dropRow = -1;
        private Point dragStart;
        private long lastDragScroll;
        private readonly string rowDragFormat="COREARC.ImageMatch."+Guid.NewGuid().ToString("N");
        private int DraggedRow(IDataObject data) {
            if(data==null || !data.GetDataPresent(rowDragFormat,false))return -1;
            int row;return int.TryParse(data.GetData(rowDragFormat,false) as string,out row)?row:-1;
        }
        private sealed class FileChoice {
            public string Value {get;set;}
            public string Name {get;set;}
        }
        internal IList<ImageMatch> Matches { get { return matches.Where(m => m.File != null).ToList(); } }

        internal BatchImageDialog(IList<ShapeEntry> entries, Func<ShapeEntry, Image> thumbnail, string deckPath)
        {
            deck = deckPath;
            matches = entries.Select(e => new ImageMatch { Entry = e }).ToList();
            Text = "이미지 일괄 교체 · 매칭";
            Font = new Font("Malgun Gothic", 9);
            Size = new Size(1160, 780); MinimumSize = new Size(960, 600);
            StartPosition = FormStartPosition.CenterParent;
            BackColor = EditorStyle.Canvas; ForeColor = EditorStyle.Ink;
            AllowDrop = true;
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 5, ColumnCount = 1, Padding = new Padding(22, 16, 22, 12) };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 68));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 72));
            var heading = new Panel { Dock=DockStyle.Fill };
            var title = new Label { Text="이미지 일괄 교체", AutoSize=true, Font=new Font(Font.FontFamily,18,FontStyle.Bold), Location=new Point(0,0) };
            heading.Controls.Add(title);
            heading.Controls.Add(new Label { Text="파일을 추가하면 빈 행부터 순서대로 매칭됩니다. 미리보기를 확인하고 교체하세요.", AutoSize=true, ForeColor=EditorStyle.Muted, Location=new Point(1,39) });
            title.Disposed+=delegate{title.Font.Dispose();};
            layout.Controls.Add(heading,0,0);
            var dropZone=new Label {Dock=DockStyle.Fill,Text="＋  JPG · PNG 파일을 여기에 놓거나 클릭해서 추가",TextAlign=ContentAlignment.MiddleCenter,BackColor=Color.FromArgb(235,242,255),ForeColor=EditorStyle.Accent,BorderStyle=BorderStyle.FixedSingle,Margin=new Padding(0,0,0,12),Cursor=Cursors.Hand,AllowDrop=true};
            dropZone.Click+=delegate{PickFiles();};dropZone.DragEnter+=DropEnter;dropZone.DragOver+=DropEnter;dropZone.DragDrop+=delegate(object sender,DragEventArgs e){ImportDrop(e,-1);};
            layout.Controls.Add(dropZone,0,1);
            var toolbar = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents=false, Margin=new Padding(0,2,0,8) };
            AddButton(toolbar, "파일 추가…", PickFiles);
            AddButton(toolbar, "이름으로 매칭", AutoMatch);
            orderButton.Text="파일명 순서로 매칭 ↑";orderButton.AutoSize=true;orderButton.Height=34;orderButton.Padding=new Padding(8,2,8,2);EditorStyle.Button(orderButton,false);
            orderButton.Click+=delegate{MatchFileOrder();};toolbar.Controls.Add(orderButton);
            AddButton(toolbar, "매칭 초기화", delegate { for (int i = 0; i < matches.Count; i++) SetFile(i, null); UpdateSummary(); });
            layout.Controls.Add(toolbar, 0, 2);
            grid.Dock = DockStyle.Fill; grid.AllowUserToAddRows = false; grid.AllowUserToDeleteRows = false;
            grid.RowHeadersVisible = true; grid.RowHeadersWidth=44; grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect; grid.MultiSelect = false;
            grid.RowTemplate.Height = 110; grid.AllowDrop = true;
            grid.BackgroundColor = Color.White;
            grid.BorderStyle=BorderStyle.None;grid.CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal;
            grid.GridColor=EditorStyle.Line;grid.EnableHeadersVisualStyles=false;grid.AllowUserToResizeRows=false;
            grid.ColumnHeadersHeight=40;grid.ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            grid.ColumnHeadersDefaultCellStyle.BackColor=Color.FromArgb(235,239,245);grid.ColumnHeadersDefaultCellStyle.ForeColor=EditorStyle.Ink;
            grid.ColumnHeadersDefaultCellStyle.Padding=new Padding(8,0,0,0);
            grid.DefaultCellStyle.Padding=new Padding(8);grid.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(248,250,253);
            grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(225, 239, 250);
            grid.DefaultCellStyle.SelectionForeColor = Color.Black;
            grid.Columns.Add(new DataGridViewImageColumn { HeaderText = "현재 이미지", ImageLayout = DataGridViewImageCellLayout.Zoom, FillWeight = 20, ReadOnly = true });
            grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "슬라이드 · 현재 이름", FillWeight = 25, ReadOnly = true });
            grid.Columns.Add(new DataGridViewImageColumn { HeaderText = "교체 이미지", ImageLayout = DataGridViewImageCellLayout.Zoom, FillWeight = 20, ReadOnly = true });
            grid.Columns.Add(new DataGridViewComboBoxColumn { HeaderText = "새 파일", FillWeight = 35, DisplayStyle = DataGridViewComboBoxDisplayStyle.ComboBox, FlatStyle=FlatStyle.Flat });
            foreach (DataGridViewColumn column in grid.Columns) column.SortMode = DataGridViewColumnSortMode.NotSortable;
            grid.Columns[0].DefaultCellStyle.NullValue = null;
            grid.Columns[2].DefaultCellStyle.NullValue = null;
            foreach (var match in matches) {
                int row=grid.Rows.Add(null, match.Entry.SlideNumber + " · " + match.Entry.Name, null, "(건너뛰기)");
                grid.Rows[row].HeaderCell.Value=(row+1).ToString();
            }
            Shown+=delegate {BeginInvoke((MethodInvoker)delegate {
                if(IsDisposed || Disposing)return;
                using(LoadingNotice.Begin(this,"현재 이미지 불러오는 중"))
                for(int i=0;i<matches.Count;i++)try{grid.Rows[i].Cells[0].Value=thumbnail(matches[i].Entry);}catch(Exception error){PowerPointSession.Log(error);}
            });};
            UpdateChoices();
            grid.CellFormatting += delegate(object sender, DataGridViewCellFormattingEventArgs e) {
                if (e.ColumnIndex == 3 && e.RowIndex >= 0 && e.Value is string && (string)e.Value != "(건너뛰기)") {
                    string file = (string)e.Value;
                    grid.Rows[e.RowIndex].Cells[3].ToolTipText = file;
                    e.Value = Path.GetFileName(file);
                    e.FormattingApplied = true;
                }
            };
            grid.CurrentCellDirtyStateChanged += delegate { if (grid.IsCurrentCellDirty) grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            grid.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e) {
                if (e.RowIndex < 0 || e.ColumnIndex != 3) return;
                string file = grid.Rows[e.RowIndex].Cells[3].Value as string;
                SetFile(e.RowIndex, file == "(건너뛰기)" ? null : file); UpdateSummary();
            };
            DragEnter += DropEnter; DragOver+=DropEnter;grid.DragEnter += DropEnter;
            SetupRowDragging();
            DragDrop += delegate(object sender, DragEventArgs e) { ImportDrop(e, -1); };
            grid.DragDrop += delegate(object sender, DragEventArgs e) {
                var point = grid.PointToClient(new Point(e.X, e.Y));
                int row=grid.HitTest(point.X, point.Y).RowIndex;
                int moving=DraggedRow(e.Data);
                if(moving>=0)MoveMapping(moving,row);else ImportDrop(e,row);
                dropRow=-1;grid.Invalidate();
            };
            layout.Controls.Add(grid, 0, 3);
            var footer = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount=2,RowCount=2,Margin=new Padding(0,10,0,0) };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.Absolute,24));footer.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            footer.Controls.Add(new Label {Text="교체 미리보기 또는 행 번호를 드래그해 새 파일의 위치를 바꾸세요.",AutoSize=true,ForeColor=EditorStyle.Muted},0,0);
            footer.SetColumnSpan(footer.GetControlFromPosition(0,0),2);
            apply.Click += delegate { grid.EndEdit(); DialogResult = DialogResult.OK; Close(); };
            apply.Height=36;apply.Padding=new Padding(12,3,12,3);EditorStyle.Button(apply,true);
            var actions=new FlowLayoutPanel {AutoSize=true,WrapContents=false,FlowDirection=FlowDirection.LeftToRight};
            var cancel = new Button { Text = "취소", AutoSize = true, Height=36, DialogResult = DialogResult.Cancel,Padding=new Padding(12,3,12,3) };EditorStyle.Button(cancel,false);
            actions.Controls.Add(cancel);actions.Controls.Add(apply);footer.Controls.Add(actions,1,1);footer.Controls.Add(summary,0,1);CancelButton = cancel;
            layout.Controls.Add(footer, 0, 4); Controls.Add(layout); UpdateSummary();
        }

        private static void AddButton(Control parent, string text, Action action)
        {
            var button = new Button { Text = text, AutoSize = true,Height=34,Padding=new Padding(8,2,8,2) };
            EditorStyle.Button(button,false);
            button.Click += delegate { action(); }; parent.Controls.Add(button);
        }
        private void DropEnter(object sender, DragEventArgs e) {
            e.Effect=ToolPane.AcceptImageDrop(e.Data)?DragDropEffects.Copy:sender==grid && DraggedRow(e.Data)>=0?DragDropEffects.Move:DragDropEffects.None;
        }
        private void ImportDrop(DragEventArgs e, int row)
        {
            if (!ToolPane.AcceptImageDrop(e.Data)) return;
            var incoming = (string[])e.Data.GetData(DataFormats.FileDrop);
            ImportFiles(incoming, !(row>=0 && incoming.Length==1));
            if (row >= 0 && incoming.Length == 1 && files.Contains(Path.GetFullPath(incoming[0]))) SetFile(row, Path.GetFullPath(incoming[0]));
            UpdateSummary();
        }
        private void PickFiles()
        {
            using (var picker = new OpenFileDialog { Filter = "JPG·PNG 이미지|*.jpg;*.jpeg;*.png", Multiselect = true, RestoreDirectory = true })
                if (picker.ShowDialog(this) == DialogResult.OK) AddFiles(picker.FileNames);
        }
        private void AddFiles(IEnumerable<string> incoming) {ImportFiles(incoming,true);}
        private void ImportFiles(IEnumerable<string> incoming, bool fillEmpty)
        {
            var errors = new List<string>();
            using(LoadingNotice.Begin(this,"새 이미지 불러오는 중")) {
            foreach (string file in incoming) {
                string full = Path.GetFullPath(file);
                if (files.Contains(full, StringComparer.OrdinalIgnoreCase)) continue;
                try {
                    var asset=ImageAsset.Read(full);
                    using(var stream=new MemoryStream(asset.Bytes))using(var original=Image.FromStream(stream))filePreviews[full]=ArtworkColor.Fit(original,220,110);
                    files.Add(full);
                }
                catch (Exception error) { errors.Add(Path.GetFileName(file) + ": " + error.Message); }
            }
            UpdateChoices();
            if(fillEmpty) {
                var used=new HashSet<string>(Matches.Select(m=>m.File),StringComparer.OrdinalIgnoreCase);
                var remaining=new Queue<string>(OrderedFiles().Where(f=>!used.Contains(f)));
                for(int i=0;i<matches.Count && remaining.Count>0;i++)if(matches[i].File==null)SetFile(i,remaining.Dequeue());
            }
            UpdateSummary();
            }
            if (errors.Count > 0) MessageBox.Show(this, string.Join("\n", errors), "추가하지 못한 파일");
        }
        private IEnumerable<string> OrderedFiles() {return files.OrderBy(f=>ImageMatching.OrderKey(Path.GetFileName(f)),StringComparer.OrdinalIgnoreCase).ThenBy(f=>f,StringComparer.OrdinalIgnoreCase);}
        private void MatchFileOrder() {
            using(LoadingNotice.Begin(this,"파일 순서 매칭 중")) {
                var ordered=OrderedFiles();if(nextOrderDescending)ordered=ordered.Reverse();var sorted=ordered.ToArray();
                for(int i=0;i<matches.Count;i++)SetFile(i,i<sorted.Length?sorted[i]:null);
                nextOrderDescending=!nextOrderDescending;
                orderButton.Text=nextOrderDescending?"파일명 역순으로 매칭 ↓":"파일명 순서로 매칭 ↑";
                UpdateSummary();
            }
        }
        private void MoveMapping(int from,int to) {
            if(from<0 || to<0 || from>=matches.Count || to>=matches.Count || from==to)return;
            using(LoadingNotice.Begin(this,"매칭 위치 변경 중")) {
                var arranged=matches.Select(x=>x.File).ToList();string moved=arranged[from];arranged.RemoveAt(from);arranged.Insert(to,moved);
                for(int i=Math.Min(from,to);i<=Math.Max(from,to);i++)SetFile(i,arranged[i]);
                grid.CurrentCell=grid.Rows[to].Cells[2];UpdateSummary();
            }
        }
        private void SetupRowDragging() {
            grid.CellMouseDown+=delegate(object sender,DataGridViewCellMouseEventArgs e) {
                dragRow=e.Button==MouseButtons.Left && e.RowIndex>=0 && (e.ColumnIndex==2 || e.ColumnIndex==-1)?e.RowIndex:-1;
                dragStart=grid.PointToClient(Cursor.Position);
            };
            grid.MouseMove+=delegate(object sender,MouseEventArgs e) {
                if(e.Button!=MouseButtons.Left || dragRow<0)return;
                if(Math.Abs(e.X-dragStart.X)<SystemInformation.DragSize.Width && Math.Abs(e.Y-dragStart.Y)<SystemInformation.DragSize.Height)return;
                int row=dragRow;dragRow=-1;
                var payload=new DataObject();payload.SetData(rowDragFormat,false,row.ToString());
                try{grid.DoDragDrop(payload,DragDropEffects.Move);}finally{dropRow=-1;grid.Invalidate();}
            };
            grid.DragLeave+=delegate{dropRow=-1;grid.Invalidate();};
            grid.DragOver+=delegate(object sender,DragEventArgs e) {
                if(ToolPane.AcceptImageDrop(e.Data)){dropRow=-1;e.Effect=DragDropEffects.Copy;grid.Invalidate();return;}
                if(DraggedRow(e.Data)<0){e.Effect=DragDropEffects.None;return;}
                var point=grid.PointToClient(new Point(e.X,e.Y));
                long now=DateTime.UtcNow.Ticks/TimeSpan.TicksPerMillisecond;
                if(now-lastDragScroll>140 && grid.Rows.Count>0) {
                    int first=grid.FirstDisplayedScrollingRowIndex;
                    if(point.Y<grid.ColumnHeadersHeight+25 && first>0){grid.FirstDisplayedScrollingRowIndex=first-1;lastDragScroll=now;}
                    else if(point.Y>grid.Height-25 && first>=0 && first<grid.Rows.Count-1){grid.FirstDisplayedScrollingRowIndex=first+1;lastDragScroll=now;}
                }
                dropRow=grid.HitTest(point.X,point.Y).RowIndex;e.Effect=dropRow<0?DragDropEffects.None:DragDropEffects.Move;grid.Invalidate();
            };
            grid.RowPostPaint+=delegate(object sender,DataGridViewRowPostPaintEventArgs e) {
                if(e.RowIndex!=dropRow)return;
                using(var pen=new Pen(EditorStyle.Accent,3))e.Graphics.DrawRectangle(pen,new Rectangle(grid.RowHeadersWidth+grid.Columns[0].Width+grid.Columns[1].Width,e.RowBounds.Top+1,grid.Columns[2].Width+grid.Columns[3].Width-3,e.RowBounds.Height-3));
            };
        }
        private void UpdateChoices()
        {
            var column = (DataGridViewComboBoxColumn)grid.Columns[3];
            column.DisplayMember="Name";column.ValueMember="Value";
            column.DataSource=new[]{new FileChoice{Value="(건너뛰기)",Name="(건너뛰기)"}}
                .Concat(files.Select(file=>new FileChoice{Value=file,Name=Path.GetFileName(file)})).ToList();
        }
        private void AutoMatch()
        {
            using(LoadingNotice.Begin(this,"이름으로 매칭 중")) {
            for (int i = 0; i < matches.Count; i++)
                SetFile(i, ImageMatching.Find(matches[i].Entry, files, deck));
            UpdateSummary();
            }
        }
        private void SetFile(int row, string file)
        {
            var cell = grid.Rows[row].Cells[2];
            if (matches[row].File != file || (file != null && cell.Value == null)) {
                Image next = null;
                if (file != null) {
                    try {
                        Image cached;
                        if(filePreviews.TryGetValue(file,out cached))next=(Image)cached.Clone();
                        else using(LoadingNotice.Begin(this,"교체 미리보기 불러오는 중"))using (var original = Image.FromFile(file)) next = ArtworkColor.Fit(original, 220, 110);
                    }
                    catch (Exception error) { MessageBox.Show(this, error.Message, "이미지를 읽을 수 없습니다"); file = null; }
                }
                var previous = cell.Value as Image; cell.Value = next;
                if (previous != null) previous.Dispose();
            }
            matches[row].File = file;
            var choice = grid.Rows[row].Cells[3];
            if (!object.Equals(choice.Value, file ?? "(건너뛰기)")) choice.Value = file ?? "(건너뛰기)";
        }
        private void UpdateSummary()
        {
            int count = Matches.Count;
            int reused = Matches.GroupBy(m => m.File, StringComparer.OrdinalIgnoreCase).Count(g => g.Count() > 1);
            summary.Text = "매칭 " + count + " / " + matches.Count + " · 파일 " + files.Count + (reused > 0 ? " · 여러 행에 연결된 파일 " + reused : "");
            apply.Enabled = count > 0;
            apply.Text=count+"개 이미지 교체";
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) foreach (DataGridViewRow row in grid.Rows) foreach (int index in new[] { 0, 2 }) {
                var image = row.Cells[index].Value as Image; if (image != null) image.Dispose();
            }
            if(disposing){foreach(var preview in filePreviews.Values)preview.Dispose();filePreviews.Clear();}
            base.Dispose(disposing);
        }
    }

    public sealed partial class ToolPane
    {
        private void ReplaceSelectedImagesBatch()
        {
            var entries = images.SelectedItems.Cast<ListViewItem>().Select(item => (ShapeEntry)item.Tag).ToList();
            if (entries.Count == 0) throw new InvalidOperationException("이미지 목록에서 교체할 그림들을 선택하세요.");
            if (entries.Any(e => e.Locked || !e.EditablePicture)) throw new InvalidOperationException("선택한 그림의 잠금을 해제한 뒤 일괄 교체하세요.");
            IList<ImageMatch> planned;
            session.DialogOpen = true;
            try {
                using (var dialog = new BatchImageDialog(entries, session.Thumbnail, deck)) {
                    if (dialog.ShowDialog(this) != DialogResult.OK) return;
                    planned = dialog.Matches;
                }
            } finally { session.DialogOpen = false; }
            bool relative = paths.SelectedIndex == 0;
            // Office must regain its enabled owner before its replacement commands run.
            BeginInvoke((MethodInvoker)delegate { Run(delegate {
                if (session.RequireDeck(true) == null) return;
                int completed = 0;
                string failure = null;
                using (LoadingNotice.Begin(this, "이미지 일괄 교체"))
                {
                using (session.BeginImageListUpdate())
                using (session.BeginImageBatch()) {
                    // Validate all distinct inputs before changing the first shape.
                    foreach (var file in planned.Select(x=>x.File).Distinct(StringComparer.OrdinalIgnoreCase)) ImageAsset.Read(file);
                    foreach (var match in planned) {
                        try { session.Connect(match.Entry.Key, match.File, relative, false); completed++; }
                        catch (Exception error) { PowerPointSession.Log(error); failure = match.Entry.Name + ": " + error.Message; break; }
                    }
                }
                RefreshAfterImageChange();
                }
                string result = "이미지 " + completed + " / " + planned.Count + "개 교체 완료";
                ShowStatus(result);
                if (failure != null) MessageBox.Show(this, result + "\n" + failure + "\n오류 이후 항목은 처리하지 않았습니다. 완료된 교체는 유지됩니다.", "일괄 교체 중단");
            }); });
        }
    }
}
