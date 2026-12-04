using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    public sealed partial class ToolPane
    {
        private IList<SymbolItem> filteredSymbols = new List<SymbolItem>();
        private const int SymbolPageSize = 60;
        private int symbolPage;
        private readonly Label symbolPageLabel=new Label {AutoSize=true,Padding=new Padding(4,7,4,0)};
        private readonly Button previousSymbolPage=new Button {Text="이전",AutoSize=true};
        private readonly Button nextSymbolPage=new Button {Text="다음",AutoSize=true};
        private Control PagedSymbols()
        {
            var panel=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=2,Margin=new Padding(0)};
            panel.RowStyles.Add(new RowStyle(SizeType.Percent,100));panel.RowStyles.Add(new RowStyle(SizeType.Absolute,36));
            panel.Controls.Add(symbols,0,0);
            var pager=new FlowLayoutPanel {Dock=DockStyle.Fill,WrapContents=false};
            EditorStyle.Button(previousSymbolPage,false);EditorStyle.Button(nextSymbolPage,false);
            previousSymbolPage.Click+=delegate {if(symbolPage>0){symbolPage--;RenderSymbolPage();}};
            nextSymbolPage.Click+=delegate {if((symbolPage+1)*SymbolPageSize<filteredSymbols.Count){symbolPage++;RenderSymbolPage();}};
            pager.Controls.AddRange(new Control[]{previousSymbolPage,symbolPageLabel,nextSymbolPage});panel.Controls.Add(pager,0,1);
            return panel;
        }
        private void RenderSymbolPage()
        {
            var selected=SelectedSymbol();
            symbols.BeginUpdate();
            try {
                symbols.Items.Clear();symbolThumbs.Images.Clear();
                foreach(var entry in filteredSymbols.Skip(symbolPage*SymbolPageSize).Take(SymbolPageSize)) {
                    var row=new ListViewItem(entry.Name){Tag=entry,ToolTipText=entry.Name+" · "+entry.Category+" · "+entry.Keywords};
                    symbols.Items.Add(row);row.Selected=selected!=null && selected.File==entry.File;
                }
            }finally{symbols.EndUpdate();}
            int pages=Math.Max(1,(filteredSymbols.Count+SymbolPageSize-1)/SymbolPageSize);
            symbolPageLabel.Text=(symbolPage+1)+" / "+pages+" · "+filteredSymbols.Count+"개";
            previousSymbolPage.Enabled=symbolPage>0;nextSymbolPage.Enabled=symbolPage+1<pages;
            libraryThumbnailTimer.Interval=25;UpdatePreview();
        }
        private void ShowSymbolFilters()
        {
            using(var form=new Form {Text="심볼 필터",Size=new Size(340,240),StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false,Font=Font}) {
                var style=new ComboBox {DropDownStyle=ComboBoxStyle.DropDownList,Width=280};
                var category=new ComboBox {DropDownStyle=ComboBoxStyle.DropDownList,Width=280};
                style.Items.AddRange(symbolStyle.Items.Cast<object>().ToArray());style.SelectedIndex=symbolStyle.SelectedIndex;
                Action categories=delegate {
                    string kind=new[]{"tabler","lucide","rounded","outlined"}[style.SelectedIndex];
                    category.Items.Clear();category.Items.Add("전체");
                    foreach(string name in libraryItems.Where(x=>x.Kind!="icon" || x.Style==kind).Select(x=>x.Category).Distinct().OrderBy(x=>x))category.Items.Add(name);
                    category.SelectedIndex=0;
                };
                categories();if(category.Items.Contains(symbolCategory.SelectedItem))category.SelectedItem=symbolCategory.SelectedItem;
                style.SelectedIndexChanged+=delegate{categories();};
                var panel=new FlowLayoutPanel {Dock=DockStyle.Fill,Padding=new Padding(12),FlowDirection=FlowDirection.TopDown,WrapContents=false};
                panel.Controls.Add(new Label {Text="아이콘 스타일",AutoSize=true});panel.Controls.Add(style);
                panel.Controls.Add(new Label {Text="분류",AutoSize=true});panel.Controls.Add(category);
                var actions=new FlowLayoutPanel {AutoSize=true};
                var accept=new Button {Text="적용",DialogResult=DialogResult.OK};var cancel=new Button {Text="취소",DialogResult=DialogResult.Cancel};
                actions.Controls.AddRange(new Control[]{accept,cancel});panel.Controls.Add(actions);form.Controls.Add(panel);form.AcceptButton=accept;form.CancelButton=cancel;
                if(session!=null)session.DialogOpen=true;
                try {
                    if(form.ShowDialog(this)!=DialogResult.OK)return;
                    loadingLibrary=true;try{symbolStyle.SelectedIndex=style.SelectedIndex;}finally{loadingLibrary=false;}
                    ReloadLibraryCore();symbolCategory.SelectedItem=category.SelectedItem;FilterLibrary();
                }finally{if(session!=null)session.DialogOpen=false;}
            }
        }
    }
}
