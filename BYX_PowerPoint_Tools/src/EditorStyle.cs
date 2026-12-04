using System.Drawing;
using System.Windows.Forms;
using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;

namespace Byx.PowerPointTools
{
    internal sealed class ThinProgress : Control
    {
        private int value;
        internal int Value {get{return value;}set{this.value=Math.Max(0,Math.Min(100,value));AccessibleDescription=this.value+"%";Invalidate();}}
        internal ThinProgress(){DoubleBuffered=true;AccessibleRole=AccessibleRole.ProgressBar;AccessibleName="갱신 진행률";}
        protected override void OnPaint(PaintEventArgs e){
            e.Graphics.Clear(EditorStyle.Line);
            using(var brush=new SolidBrush(EditorStyle.Accent))e.Graphics.FillRectangle(brush,0,0,Width*value/100,Height);
        }
    }
    internal sealed class NavigationTabs : Panel
    {
        private readonly TableLayoutPanel navigation = new TableLayoutPanel { Dock=DockStyle.Top, Height=40, ColumnCount=4, RowCount=1, Margin=new Padding(0) };
        private readonly Panel body = new Panel { Dock=DockStyle.Fill };
        private readonly List<Control> pages = new List<Control>();
        private readonly List<Button> buttons = new List<Button>();
        private readonly List<int> order = new List<int>();
        internal event EventHandler OrderChanged;
        internal int[] Order { get { return order.ToArray(); } }
        internal void SetOrder(IEnumerable<int> values) {
            var requested=values.ToArray();
            if(requested.Length!=pages.Count || requested.Distinct().Count()!=pages.Count || requested.Any(x=>x<0 || x>=pages.Count))return;
            order.Clear();order.AddRange(requested);
            navigation.SuspendLayout();
            for(int i=0;i<order.Count;i++)navigation.SetColumn(buttons[order[i]],i);
            navigation.ResumeLayout();
        }
        internal void SelectPosition(int position) {if(position>=0 && position<order.Count)SelectedIndex=order[position];}
        internal void MovePage(int logicalIndex,int position) {
            if(!order.Contains(logicalIndex) || position<0 || position>=order.Count)return;
            var next=new List<int>(order);next.Remove(logicalIndex);next.Insert(position,logicalIndex);SetOrder(next);
            if(OrderChanged!=null)OrderChanged(this,EventArgs.Empty);
        }
        private int selected;
        internal event EventHandler SelectedIndexChanged;
        internal event EventHandler PageActivated;
        internal NavigationTabs() {
            DoubleBuffered=true;BackColor=EditorStyle.Canvas;
            for(int i=0;i<4;i++)navigation.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,25));
            Controls.Add(body);Controls.Add(navigation);
        }
        internal int SelectedIndex {
            get {return selected;}
            set {
                if(value<0 || value>=pages.Count || selected==value)return;
                selected=value;RefreshPages();
                if(SelectedIndexChanged!=null)SelectedIndexChanged(this,EventArgs.Empty);
            }
        }
        internal void AddPage(Control page) {
            int index=pages.Count;pages.Add(page);order.Add(index);body.Controls.Add(page);
            navigation.ColumnCount=pages.Count;navigation.ColumnStyles.Clear();
            for(int i=0;i<pages.Count;i++)navigation.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100f/pages.Count));
            var button=new Button {Text=page.Text,Dock=DockStyle.Fill,Margin=new Padding(0),FlatStyle=FlatStyle.Flat,
                Cursor=Cursors.Hand,AccessibleRole=AccessibleRole.PageTab,UseVisualStyleBackColor=false};
            button.FlatAppearance.BorderSize=0;
            button.FlatAppearance.MouseOverBackColor=Color.FromArgb(235,241,255);
            button.Click+=delegate {SelectedIndex=index;if(PageActivated!=null)PageActivated(this,EventArgs.Empty);};
            button.Paint+=delegate(object sender,PaintEventArgs e) {
                if(selected==index)using(var brush=new SolidBrush(EditorStyle.Accent))e.Graphics.FillRectangle(brush,12,button.Height-3,Math.Max(0,button.Width-24),3);
            };
            button.KeyDown+=delegate(object sender,KeyEventArgs e) {
                if(e.KeyCode==Keys.Left || e.KeyCode==Keys.Right){SelectPosition((order.IndexOf(selected)+(e.KeyCode==Keys.Right?1:pages.Count-1))%pages.Count);buttons[selected].Focus();e.Handled=true;}
            };
            Point dragStart=Point.Empty;
            button.AllowDrop=true;
            button.MouseDown+=delegate(object sender,MouseEventArgs e){if(e.Button==MouseButtons.Left)dragStart=e.Location;};
            button.MouseMove+=delegate(object sender,MouseEventArgs e){
                if(e.Button==MouseButtons.Left && (Math.Abs(e.X-dragStart.X)>SystemInformation.DragSize.Width || Math.Abs(e.Y-dragStart.Y)>SystemInformation.DragSize.Height))
                    button.DoDragDrop(button,DragDropEffects.Move);
            };
            button.DragEnter+=delegate(object sender,DragEventArgs e){var source=e.Data.GetData(typeof(Button)) as Button;e.Effect=buttons.Contains(source)?DragDropEffects.Move:DragDropEffects.None;};
            button.DragDrop+=delegate(object sender,DragEventArgs e){var source=e.Data.GetData(typeof(Button)) as Button;if(buttons.Contains(source))MovePage(buttons.IndexOf(source),order.IndexOf(index));};
            buttons.Add(button);navigation.Controls.Add(button,index,0);RefreshPages();
        }
        private void RefreshPages() {
            body.SuspendLayout();
            for(int i=0;i<pages.Count;i++) {
                pages[i].Visible=i==selected;
                buttons[i].BackColor=i==selected?Color.White:EditorStyle.Canvas;
                buttons[i].ForeColor=i==selected?EditorStyle.Accent:EditorStyle.Muted;
                buttons[i].Invalidate();
            }
            pages[selected].BringToFront();body.ResumeLayout();
        }
        protected override bool ProcessCmdKey(ref Message msg,Keys keyData) {
            if(keyData==(Keys.Control|Keys.Tab) || keyData==(Keys.Control|Keys.Shift|Keys.Tab)) {
                SelectPosition((order.IndexOf(selected)+((keyData&Keys.Shift)!=0?pages.Count-1:1))%pages.Count);buttons[selected].Focus();return true;
            }
            return base.ProcessCmdKey(ref msg,keyData);
        }
    }

    internal static class EditorStyle
    {
        internal static readonly Color Ink = Color.FromArgb(35, 41, 52);
        internal static readonly Color Muted = Color.FromArgb(112, 120, 135);
        internal static readonly Color Canvas = Color.FromArgb(246, 247, 249);
        internal static readonly Color Accent = Color.FromArgb(48, 100, 230);
        internal static readonly Color Line = Color.FromArgb(225, 228, 234);
        internal static void Button(Button button, bool primary)
        {
            button.FlatStyle = FlatStyle.Flat;
            button.BackColor = primary ? Accent : Color.White;
            button.ForeColor = primary ? Color.White : Ink;
            button.FlatAppearance.BorderColor = primary ? Accent : Line;
            button.FlatAppearance.BorderSize = primary ? 0 : 1;
            button.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(37, 83, 202) : Color.FromArgb(237, 242, 255);
            button.FlatAppearance.MouseDownBackColor = primary ? Color.FromArgb(29, 67, 173) : Color.FromArgb(221, 231, 255);
            button.Cursor = Cursors.Hand;
        }
    }
}
