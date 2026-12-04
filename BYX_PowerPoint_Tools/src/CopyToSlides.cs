using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace Byx.PowerPointTools {
    internal sealed class SlideCopyTarget {
        internal int Id;
        internal string Title;
        public override string ToString(){return Title;}
    }
    internal sealed class SlideCopyPlan {
        internal object Document;
        internal int SourceSlide;
        internal readonly List<string> Keys=new List<string>();
        internal readonly List<SlideCopyTarget> Targets=new List<SlideCopyTarget>();
    }
    internal sealed partial class PowerPointSession {
        internal SlideCopyPlan PrepareSlideCopy() {
            if(!HasShapeSelection() || HasTextSelection())throw new InvalidOperationException("복사할 개체들을 선택하세요.");
            dynamic slide=CurrentSlide(),range=SelectedRange(),doc=Window().Presentation;
            var plan=new SlideCopyPlan{Document=(object)doc,SourceSlide=(int)slide.SlideID};
            for(int i=1;i<=(int)range.Count;i++) {
                dynamic shape=range.Item(i);bool top=false;
                for(int j=1;j<=(int)slide.Shapes.Count;j++)if((int)slide.Shapes.Item(j).Id==(int)shape.Id){top=true;break;}
                if(!top)throw new InvalidOperationException("그룹 내부 개체 대신 그룹 전체를 선택하세요.");
                plan.Keys.Add(plan.SourceSlide+":"+(int)shape.Id);
            }
            for(int i=1;i<=(int)doc.Slides.Count;i++) {
                dynamic target=doc.Slides.Item(i);if((int)target.SlideID==plan.SourceSlide)continue;
                string title="";try{if((int)target.Shapes.HasTitle!=0)title=(string)target.Shapes.Title.TextFrame.TextRange.Text;}catch{}
                plan.Targets.Add(new SlideCopyTarget{Id=(int)target.SlideID,Title=i+" · "+(string.IsNullOrWhiteSpace(title)?"제목 없음":title.Replace("\r"," ").Replace("\n"," "))});
            }
            if(plan.Targets.Count==0)throw new InvalidOperationException("복사할 다른 슬라이드가 없습니다.");
            return plan;
        }
        internal int CopyToSlides(SlideCopyPlan plan,IEnumerable<int> destinations) {
            if(!object.Equals((object)Window().Presentation,plan.Document))throw new InvalidOperationException("원래 문서로 돌아온 뒤 다시 실행하세요.");
            var ids=destinations.Distinct().ToList();if(ids.Count==0)return 0;
            dynamic doc=plan.Document,sourceSlide=doc.Slides.FindBySlideID(plan.SourceSlide);
            var sourceShapes=plan.Keys.Select(k=>(object)LiveShape(k)).OrderBy(s=>(int)((dynamic)s).ZOrderPosition).ToList();
            var indexes=new List<object>();
            foreach(dynamic shape in sourceShapes) {
                int index=0;for(int j=1;j<=(int)sourceSlide.Shapes.Count;j++)if((int)sourceSlide.Shapes.Item(j).Id==(int)shape.Id){index=j;break;}
                if(index==0)throw new InvalidOperationException("원본 개체가 변경되었습니다. 다시 선택하세요.");indexes.Add(index);
            }
            var targets=new List<object>();foreach(int id in ids){if(id==plan.SourceSlide || !plan.Targets.Any(x=>x.Id==id))throw new InvalidOperationException("대상 슬라이드가 올바르지 않습니다.");targets.Add((object)doc.Slides.FindBySlideID(id));}
            var created=new List<object>();bool wasBusy=Busy;Busy=true;
            try {
                using(var clipboard=new ClipboardSnapshot()) {
                    app.StartNewUndoEntry();
                    dynamic range=sourceSlide.Shapes.Range(indexes.ToArray());
                    foreach(dynamic target in targets) {
                        dynamic pasted=CopyShapes((object)range,(object)target);
                        for(int i=1;i<=(int)pasted.Count;i++)created.Add((object)pasted.Item(i));
                        for(int i=1;i<=(int)pasted.Count;i++) {
                            dynamic original=sourceShapes[i-1],copy=pasted.Item(i);
                            copy.Left=original.Left;copy.Top=original.Top;
                        }
                    }
                }
                InvalidateLive();blockListScan=DateTime.MinValue;
                Say(ids.Count+"개 슬라이드에 "+plan.Keys.Count+"개 개체를 복사했습니다.");return created.Count;
            }catch {
                foreach(dynamic shape in created.AsEnumerable().Reverse())try{shape.Delete();}catch(Exception e){Log(e);}
                throw;
            }finally{Busy=wasBusy;}
        }
    }
    internal sealed class SlideCopyDialog : Form {
        private readonly CheckedListBox list=new CheckedListBox{Dock=DockStyle.Fill,CheckOnClick=true,BorderStyle=BorderStyle.None};
        internal IList<int> SelectedSlides{get{return list.CheckedItems.Cast<SlideCopyTarget>().Select(x=>x.Id).ToList();}}
        internal SlideCopyDialog(SlideCopyPlan plan) {
            Text="여러 슬라이드에 복사";Size=new Size(480,580);MinimumSize=new Size(420,420);StartPosition=FormStartPosition.CenterParent;
            Font=new Font("Malgun Gothic",9);BackColor=EditorStyle.Canvas;
            var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(20),RowCount=4,ColumnCount=1};
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,54));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,38));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,48));
            layout.Controls.Add(new Label{Text="선택한 "+plan.Keys.Count+"개 개체를 복사할 슬라이드\n원본 위치와 크기를 유지합니다. 블록은 연결을 유지합니다.",Dock=DockStyle.Fill},0,0);
            var selection=new FlowLayoutPanel{Dock=DockStyle.Fill};
            var all=new Button{Text="전체 선택",AutoSize=true};var none=new Button{Text="선택 해제",AutoSize=true};
            all.Click+=delegate{for(int i=0;i<list.Items.Count;i++)list.SetItemChecked(i,true);};none.Click+=delegate{for(int i=0;i<list.Items.Count;i++)list.SetItemChecked(i,false);};
            selection.Controls.Add(all);selection.Controls.Add(none);layout.Controls.Add(selection,0,1);
            list.Items.AddRange(plan.Targets.Cast<object>().ToArray());layout.Controls.Add(list,0,2);
            var footer=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft,Padding=new Padding(0,8,0,0)};
            var apply=new Button{Text="선택한 슬라이드에 복사",AutoSize=true,Enabled=false,DialogResult=DialogResult.OK};EditorStyle.Button(apply,true);
            list.ItemCheck+=delegate(object sender,ItemCheckEventArgs e){apply.Enabled=list.CheckedItems.Count+(e.NewValue==CheckState.Checked?1:-1)>0;};
            var cancel=new Button{Text="취소",AutoSize=true,DialogResult=DialogResult.Cancel};footer.Controls.Add(apply);footer.Controls.Add(cancel);CancelButton=cancel;
            layout.Controls.Add(footer,0,3);Controls.Add(layout);
        }
    }
    public sealed partial class ToolPane {
        internal void CopySelectionToSlides() {
            var plan=session.PrepareSlideCopy();IList<int> targets;
            session.DialogOpen=true;
            try{using(var dialog=new SlideCopyDialog(plan)){if(dialog.ShowDialog(this)!=DialogResult.OK)return;targets=dialog.SelectedSlides;}}
            finally{session.DialogOpen=false;}
            BeginInvoke((MethodInvoker)delegate{Run(delegate{using(LoadingNotice.Begin(this,"여러 슬라이드에 복사 중")){session.CopyToSlides(plan,targets);RefreshState(true);}});});
        }
    }
}
