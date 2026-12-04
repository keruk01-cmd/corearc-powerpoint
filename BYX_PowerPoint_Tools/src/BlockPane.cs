using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    public sealed partial class ToolPane
    {
        private readonly ListView blocks=new BufferedListView();
        private readonly CheckBox blockAutomatic=new CheckBox{Text="편집을 마치면 연결 블록에 자동 반영",AutoSize=true,Checked=true};
        private string blockStamp;
        private Control BlockPage() {
            SetupList(blocks,false,"블록 · 연결 수","슬라이드","상태");
            blocks.DoubleClick+=delegate{Run(NavigateBlock);};
            var page=Table();
            page.RowStyles.Add(new RowStyle(SizeType.Absolute,64));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute,44));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute,34));
            page.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute,44));
            page.RowStyles.Add(new RowStyle(SizeType.Absolute,48));
            page.Controls.Add(Section("연결 블록","같은 PPT 안의 반복 개체를 함께 수정하세요."),0,0);
            page.Controls.Add(Buttons(Button("선택으로 블록 만들기",CreateSelectedBlock,true),Button("연결 복사 삽입",InsertSelectedBlock,false)),0,1);
            blockAutomatic.CheckedChanged+=delegate{if(session!=null)session.BlockAuto=blockAutomatic.Checked;};
            page.Controls.Add(blockAutomatic,0,2);page.Controls.Add(blocks,0,3);
            page.Controls.Add(Buttons(Button("목록 새로고침",RefreshBlocksNow,false),MoreButton(new[]{"슬라이드로 이동","이 블록 기준으로 충돌 해결","이름 변경…","블록 해제"},new Action[]{NavigateBlock,SyncSelectedBlock,RenameSelectedBlock,DetachSelectedBlock})),0,4);
            page.Controls.Add(LabelOf("편집 후 자동 반영 · 복사본별 위치·배율·회전 유지\n서로 다른 수정이 겹친 경우만 기준 블록을 선택하세요."),0,5);
            var menu=new ContextMenuStrip();blocks.ContextMenuStrip=menu;
            Action<string,Action> add=(name,action)=>menu.Items.Add(name,null,delegate{Run(action);});
            add("슬라이드로 이동",NavigateBlock);add("연결 복사 삽입",InsertSelectedBlock);add("이 블록 기준으로 충돌 해결",SyncSelectedBlock);add("이름 변경…",RenameSelectedBlock);add("블록 해제",DetachSelectedBlock);
            blocks.MouseDown+=delegate(object sender,MouseEventArgs e){if(e.Button==MouseButtons.Right){var row=blocks.GetItemAt(e.X,e.Y);blocks.SelectedItems.Clear();if(row!=null)row.Selected=true;}};
            menu.Opening+=delegate(object sender,System.ComponentModel.CancelEventArgs e){e.Cancel=session==null || session.Busy || blocks.SelectedItems.Count!=1;};
            return page;
        }
        private BlockEntry SelectedBlock() {
            if(blocks.SelectedItems.Count==1)return (BlockEntry)blocks.SelectedItems[0].Tag;
            string selected=session.SelectedBlockKey();
            var entry=session.ReadBlocks().FirstOrDefault(x=>x.Key==selected);
            if(entry==null)throw new InvalidOperationException("슬라이드나 블록 목록에서 기준 블록 한 개를 선택하세요.");
            return entry;
        }
        internal void RefreshBlocks() {
            if(session==null || !Visible || ActiveTab!=4)return;
            var entries=session.ReadBlocks(false);
            string stamp=deck+"|"+string.Join("\n",entries.Select(x=>x.Key+"|"+x.Name+"|"+x.Id+"|"+x.SlideNumber+"|"+session.BlockStatus(x.Id)));
            if(blockAutomatic.Checked!=session.BlockAuto)blockAutomatic.Checked=session.BlockAuto;
            if(stamp==blockStamp)return;blockStamp=stamp;
            string key=blocks.SelectedItems.Count==1?((BlockEntry)blocks.SelectedItems[0].Tag).Key:session.SelectedBlockKey();
            var counts=entries.GroupBy(x=>x.Id).ToDictionary(x=>x.Key,x=>x.Count());
            blocks.BeginUpdate();try {
                blocks.Items.Clear();foreach(var entry in entries){var row=new ListViewItem(new[]{entry.Name+" · "+counts[entry.Id],entry.SlideNumber.ToString(),session.BlockStatus(entry.Id)}){Tag=entry,ToolTipText=session.BlockStatus(entry.Id)};blocks.Items.Add(row);row.Selected=entry.Key==key;}
            }finally{blocks.EndUpdate();}
        }
        private void RefreshBlocksNow(){using(LoadingNotice.Begin(this,"블록 목록 불러오는 중")){session.ReadBlocks();blockStamp=null;RefreshBlocks();}}
        internal void CreateSelectedBlock() {
            using(LoadingNotice.Begin(this,"연결 블록 만드는 중")){session.CreateBlock(null);ShowTab(4);RefreshBlocks();}
        }
        private void NavigateBlock() {
            var entry=SelectedBlock();session.Navigate(new ShapeEntry{SlideId=entry.SlideId,ShapeId=entry.ShapeId,SlideNumber=entry.SlideNumber},true);
        }
        private void InsertSelectedBlock() {
            using(LoadingNotice.Begin(this,"연결 블록 삽입"))session.InsertBlockCopy(SelectedBlock().Key);RefreshBlocks();
        }
        private void SyncSelectedBlock() {
            using(LoadingNotice.Begin(this,"연결 블록 반영"))session.SynchronizeBlock(SelectedBlock().Key,true);RefreshBlocks();
        }
        private void RenameSelectedBlock() {
            var entry=SelectedBlock();string name=AskName(entry.Name,"블록 이름 변경","변경");
            if(name!=null){session.RenameBlock(entry.Id,name);RefreshBlocks();}
        }
        private void DetachSelectedBlock(){session.DetachBlock(SelectedBlock().Key);RefreshBlocks();}
    }
}
