using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        internal string GroupSelection() {
            bool wasBusy=Busy;Busy=true;try{return GroupSelectionCore();}finally{Busy=wasBusy;}
        }
        private string GroupSelectionCore() {
            dynamic range=SelectedRange(),slide=CurrentSlide(),doc=Window().Presentation;
            int count=(int)range.Count;if(count<2)throw new InvalidOperationException("묶을 개체를 두 개 이상 선택하세요.");
            var shapes=new List<object>();var keys=new List<string>();bool table=false;
            float left=float.MaxValue,top=float.MaxValue,right=float.MinValue,bottom=float.MinValue;int z=0;
            for(int i=1;i<=count;i++){
                dynamic shape=range.Item(i);RequireBlockSafe((object)shape,(object)slide);
                if(ContainsBlock((object)shape))throw new InvalidOperationException("기존 블록을 해제한 뒤 그룹화하세요.");
                shapes.Add((object)shape);keys.Add((int)slide.SlideID+":"+(int)shape.Id);table|=(int)shape.Type==19;
                left=Math.Min(left,(float)shape.Left);top=Math.Min(top,(float)shape.Top);right=Math.Max(right,(float)shape.Left+(float)shape.Width);bottom=Math.Max(bottom,(float)shape.Top+(float)shape.Height);z=Math.Max(z,(int)shape.ZOrderPosition);
            }
            app.StartNewUndoEntry();
            if(!table){dynamic native=range.Group();native.Select(-1);InvalidateLive();return (int)slide.SlideID+":"+(int)native.Id;}
            string snapshot=Path.Combine(Path.GetTempPath(),"corearc-editable-group-"+Guid.NewGuid().ToString("N")+".pptx");
            dynamic temp=null,copy=null;bool committed=false;
            try {
                var map=SnapshotShapes((object)range,(int)slide.SlideID,snapshot);string key;
                using(var package=new PresentationPackage(snapshot,true)){key=package.GroupShapes(keys.Select(x=>map[x]).ToList(),left,top,right-left,bottom-top);package.Save();}
                temp=app.Presentations.Open(snapshot,-1,0,0);
                dynamic source=FindShape((object)temp.Slides.FindBySlideID(int.Parse(key.Split(':')[0])).Shapes,int.Parse(key.Split(':')[1]));
                using(var clipboard=new ClipboardSnapshot()){dynamic pasted=CopyShapes((object)source,(object)slide);copy=pasted.Item(1);}
                if((int)copy.Type!=6 || (int)copy.GroupItems.Count!=count)throw new InvalidOperationException("편집 가능한 도표 그룹을 만들지 못했습니다.");
                copy.Left=left;copy.Top=top;while((int)copy.ZOrderPosition>z+1)copy.ZOrder(3);
                foreach(dynamic shape in shapes)shape.Delete();committed=true;copy.Select(-1);InvalidateLive();return (int)slide.SlideID+":"+(int)copy.Id;
            }finally{if(copy!=null && !committed)copy.Delete();if(temp!=null){temp.Close();System.Runtime.InteropServices.Marshal.ReleaseComObject((object)temp);}TryDelete(snapshot);}
        }
        internal void UngroupSelection() {
            dynamic range=SelectedRange(),slide=CurrentSlide();
            var groups=new List<object>();
            for(int i=1;i<=(int)range.Count;i++) {
                dynamic shape=range.Item(i);if((int)shape.Type!=6)continue;
                RequireBlockSafe((object)shape,(object)slide);
                if(ContainsBlock((object)shape))throw new InvalidOperationException("블록 연결을 해제한 뒤 그룹을 해제하세요.");
                groups.Add((object)shape);
            }
            if(groups.Count==0)return;
            bool wasBusy=Busy;Busy=true;
            try {
                app.StartNewUndoEntry();Window().Selection.Unselect();bool first=true;
                foreach(dynamic group in groups){dynamic items=group.Ungroup();items.Select(first?-1:0);first=false;}
                InvalidateLive();
            }finally{Busy=wasBusy;}
        }
    }
}
