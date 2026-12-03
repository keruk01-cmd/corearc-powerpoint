using System;
using System.IO;
using System.Runtime.InteropServices;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        private string ReplaceDamagedPicture(string key,ImageAsset asset,string reference,ShapeEntry entry,string name,bool select) {
            dynamic doc=Window().Presentation,slide=doc.Slides.FindBySlideID(entry.SlideId),old=LiveShape(key);
            RequireBlockSafe((object)old,(object)slide);
            float left=old.Left,top=old.Top,width=old.Width,height=old.Height,rotation=old.Rotation;
            string snapshot=Path.Combine(Path.GetTempPath(),"corearc-repair-"+Guid.NewGuid().ToString("N")+".pptx");
            dynamic temp=null,copy=null;bool committed=false;
            try {
                int index=0;for(int i=1;i<=(int)slide.Shapes.Count;i++)if((int)slide.Shapes.Item(i).Id==entry.ShapeId){index=i;break;}
                var map=SnapshotShapes((object)slide.Shapes.Range(new object[]{index}),entry.SlideId,snapshot);
                string savedKey=map[key];PicturePlacement fit;
                using(var package=new PresentationPackage(snapshot,true)) {
                    var crop=package.StoredCrop(savedKey,width,height);
                    fit=PicturePlacement.Fill(width,height,crop.Width,crop.Height,crop.OffsetX,crop.OffsetY,asset.AspectRatio);
                    int flips=package.ImageFlip(savedKey);
                    package.SetImagePlacement(savedKey,reference,asset,width,height,fit.Width,fit.Height,fit.OffsetX,fit.OffsetY,false,name,(flips&1)!=0?-1:0,(flips&2)!=0?-1:0,true);package.Save();
                }
                temp=app.Presentations.Open(snapshot,-1,0,0);
                dynamic source=FindShape((object)temp.Slides.FindBySlideID(int.Parse(savedKey.Split(':')[0])).Shapes,int.Parse(savedKey.Split(':')[1]));
                using(var clipboard=new ClipboardSnapshot()){dynamic pasted=CopyShapes((object)source,(object)slide);copy=pasted.Item(1);}
                copy.Left=left;copy.Top=top;copy.Rotation=rotation;
                while((int)copy.ZOrderPosition>(int)old.ZOrderPosition+1)copy.ZOrder(3);
                dynamic actual=copy.PictureFormat.Crop;
                if(Math.Abs((float)copy.Width-width)>.15 || Math.Abs((float)copy.Height-height)>.15 || Math.Abs((float)actual.PictureWidth-fit.Width)>.15 || Math.Abs((float)actual.PictureHeight-fit.Height)>.15 || Math.Abs((float)actual.PictureOffsetX-fit.OffsetX)>.15 || Math.Abs((float)actual.PictureOffsetY-fit.OffsetY)>.15)
                    throw new InvalidOperationException("복구한 그림의 프레임·크롭 검증에 실패했습니다. 기존 그림을 유지합니다.");
                EstablishPictureBaseline((object)copy,asset.Hash);copy.Tags.Delete(FilterEmbedded);
                string next=entry.SlideId+":"+(int)copy.Id;VerifyReplacementContent(next,asset);
                old.Delete();committed=true;imageKeyAliases[key]=next;if(select)copy.Select(-1);return next;
            }finally{if(copy!=null && !committed)copy.Delete();if(temp!=null){temp.Close();Marshal.ReleaseComObject((object)temp);}TryDelete(snapshot);}
        }
    }
}
