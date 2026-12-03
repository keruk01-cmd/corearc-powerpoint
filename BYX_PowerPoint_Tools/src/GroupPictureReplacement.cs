using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        private readonly Dictionary<string,string> imageKeyAliases=new Dictionary<string,string>();
        internal string CurrentImageKey(string key) {string next;while(imageKeyAliases.TryGetValue(key,out next) && next!=key)key=next;return key;}
        private static void MapGroupKeys(object before,object after,int slide,Dictionary<string,string> map) {
            dynamic a=before,b=after;map[slide+":"+(int)a.Id]=slide+":"+(int)b.Id;
            if((int)a.Type==6){if((int)b.Type!=6 || (int)a.GroupItems.Count!=(int)b.GroupItems.Count)throw new InvalidOperationException("그룹 구조가 달라 교체를 취소합니다.");for(int i=1;i<=(int)a.GroupItems.Count;i++)MapGroupKeys((object)a.GroupItems.Item(i),(object)b.GroupItems.Item(i),slide,map);}
        }
        private string ReplaceGroupPicture(string key,ImageAsset asset,string reference,bool preserveFilter,bool select,ShapeEntry entry,string name) {
            dynamic window=Window(),doc=window.Presentation,slide=doc.Slides.FindBySlideID(entry.SlideId),picture=LiveShape(key),root=null;
            int rootIndex=0;
            for(int i=1;i<=(int)slide.Shapes.Count;i++){dynamic shape=slide.Shapes.Item(i);if((int)shape.Type==6 && ContainsShapeId((object)shape,entry.ShapeId)){root=shape;rootIndex=i;break;}}
            if(root==null)throw new InvalidOperationException("그룹을 찾지 못했습니다.");
            RequireBlockSafe((object)root,(object)slide);
            var frame=new PictureFrame((object)picture);
            var fit=PicturePlacement.Fill(frame.Width,frame.Height,frame.PictureWidth,frame.PictureHeight,frame.OffsetX,frame.OffsetY,asset.AspectRatio);
            string snapshot=Path.Combine(Path.GetTempPath(),"corearc-group-image-"+Guid.NewGuid().ToString("N")+".pptx");
            dynamic temp=null,copy=null;bool committed=false,wasBusy=Busy;Busy=true;
            try {
                var snapshotMap=SnapshotShapes((object)slide.Shapes.Range(new object[]{rootIndex}),entry.SlideId,snapshot);
                string snapshotKey=snapshotMap[key],snapshotRoot=snapshotMap[entry.SlideId+":"+(int)root.Id];
                using(var package=new PresentationPackage(snapshot,true)){
                    int flips=package.ImageFlip(snapshotKey);frame.FlipH=(flips&1)!=0?-1:0;frame.FlipV=(flips&2)!=0?-1:0;
                    package.SetImagePlacement(snapshotKey,reference,asset,frame.Width,frame.Height,preserveFilter?frame.PictureWidth:fit.Width,preserveFilter?frame.PictureHeight:fit.Height,preserveFilter?frame.OffsetX:fit.OffsetX,preserveFilter?frame.OffsetY:fit.OffsetY,preserveFilter,name,frame.FlipH,frame.FlipV);package.Save();
                }
                temp=app.Presentations.Open(snapshot,-1,0,0);
                dynamic sourceSlide=temp.Slides.FindBySlideID(int.Parse(snapshotRoot.Split(':')[0])),source=FindShape((object)sourceSlide.Shapes,int.Parse(snapshotRoot.Split(':')[1]));
                using(var clipboard=new ClipboardSnapshot()) {
                    dynamic pasted=CopyShapes((object)source,(object)slide);if((int)pasted.Count!=1)throw new InvalidOperationException("그룹 복사에 실패했습니다.");copy=pasted.Item(1);
                }
                copy.Left=root.Left;copy.Top=root.Top;copy.Name=root.Name;
                while((int)copy.ZOrderPosition>(int)root.ZOrderPosition+1)copy.ZOrder(3);
                var map=new Dictionary<string,string>();MapGroupKeys((object)root,(object)copy,entry.SlideId,map);
                string next=map[key];dynamic nextPicture=FindShape((object)copy.GroupItems,int.Parse(next.Split(':')[1]));
                EstablishPictureBaseline((object)nextPicture,asset.Hash);
                if(!preserveFilter)nextPicture.Tags.Delete(FilterEmbedded);
                nextPicture.Rotation=frame.Rotation;nextPicture.Left=frame.Left;nextPicture.Top=frame.Top;
                var after=new PictureFrame((object)nextPicture);
                if(Math.Abs(after.Left-frame.Left)>.15 || Math.Abs(after.Top-frame.Top)>.15 || Math.Abs(after.Width-frame.Width)>.15 || Math.Abs(after.Height-frame.Height)>.15 || Math.Abs(after.Rotation-frame.Rotation)>.15 || Math.Abs(after.PictureWidth-(preserveFilter?frame.PictureWidth:fit.Width))>.15 || Math.Abs(after.PictureHeight-(preserveFilter?frame.PictureHeight:fit.Height))>.15)throw new InvalidOperationException("그룹 그림의 배치·크롭 검증에 실패했습니다.");
                VerifyReplacementContent(next,asset);
                root.Delete();committed=true;foreach(var pair in map)imageKeyAliases[pair.Key]=pair.Value;
                if(watchedBlock!=null && map.ContainsKey(watchedBlock))watchedBlock=map[watchedBlock];
                var pending=blockPending.ToArray();blockPending.Clear();foreach(string prior in pending)blockPending.Enqueue(map.ContainsKey(prior)?map[prior]:prior);
                InvalidateLive();if(select){window.Activate();window.View.GotoSlide((int)slide.SlideIndex);nextPicture.Select(-1);}return next;
            }finally{if(copy!=null && !committed)copy.Delete();if(temp!=null){temp.Close();System.Runtime.InteropServices.Marshal.ReleaseComObject((object)temp);}TryDelete(snapshot);Busy=wasBusy;}
        }
    }
}
