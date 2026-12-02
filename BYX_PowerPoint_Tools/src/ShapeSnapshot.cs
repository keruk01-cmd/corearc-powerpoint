using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        // Serialize only the requested objects. Never save the user's presentation.
        private Dictionary<string,string> SnapshotShapes(object originals, int sourceSlide, string path) {
            return SnapshotShapeSets(new[]{originals},new[]{sourceSlide},path);
        }
        private Dictionary<string,string> SnapshotShapeSets(IList<object> originals, IList<int> sourceSlides, string path) {
            dynamic scratch=null;
            bool wasBusy=Busy;Busy=true;
            var map=new Dictionary<string,string>();
            try {
                dynamic dimensions=Window().Presentation.PageSetup;
                scratch=app.Presentations.Add(0);
                scratch.PageSetup.SlideWidth=dimensions.SlideWidth;
                scratch.PageSetup.SlideHeight=dimensions.SlideHeight;
                using(var clipboard=new ClipboardSnapshot()) {
                  for(int n=0;n<originals.Count;n++) {
                    dynamic range=originals[n],slide=scratch.Slides.Add(n+1,12);
                    dynamic pasted=CopyShapes(originals[n],(object)slide);
                    if((int)pasted.Count!=(int)range.Count)throw new InvalidOperationException("임시 개체 복사에 실패했습니다.");
                    for(int i=1;i<=(int)range.Count;i++) {
                        dynamic original=range.Item(i),copy=pasted.Item(i);
                        copy.Left=original.Left;copy.Top=original.Top;
                        MapSnapshotKeys((object)original,(object)copy,sourceSlides[n],(int)slide.SlideID,map);
                    }
                  }
                }
                scratch.SaveAs(path,24);
                return map;
            } finally {
                try {if(scratch!=null){scratch.Saved=-1;scratch.Close();Marshal.ReleaseComObject((object)scratch);}}
                finally {Busy=wasBusy;}
            }
        }
        private static void MapSnapshotKeys(object original,object copied,int originalSlide,int copiedSlide,Dictionary<string,string> map) {
            dynamic a=original,b=copied;
            map[originalSlide+":"+(int)a.Id]=copiedSlide+":"+(int)b.Id;
            if((int)a.Type==6) {
                if((int)b.Type!=6 || (int)a.GroupItems.Count!=(int)b.GroupItems.Count)throw new InvalidOperationException("임시 그룹 구조가 달라 작업을 취소합니다.");
                for(int i=1;i<=(int)a.GroupItems.Count;i++)MapSnapshotKeys((object)a.GroupItems.Item(i),(object)b.GroupItems.Item(i),originalSlide,copiedSlide,map);
            }
        }
    }
}
