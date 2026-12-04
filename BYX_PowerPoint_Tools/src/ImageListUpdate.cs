using System;
using System.Collections.Generic;
using System.Linq;

namespace Byx.PowerPointTools
{
    internal sealed partial class PowerPointSession
    {
        private ImageListUpdate imageListUpdate;
        internal IDisposable BeginImageListUpdate() {
            if(imageListUpdate!=null)throw new InvalidOperationException("이미지 작업이 이미 진행 중입니다.");
            imageListUpdate=new ImageListUpdate(this);return imageListUpdate;
        }
        private void MarkImageListChange(int slideId) {if(imageListUpdate!=null)imageListUpdate.Slides.Add(slideId);}
        private sealed class ImageListUpdate : IDisposable
        {
            private PowerPointSession owner;
            private readonly IList<ShapeEntry> prior;
            private readonly string path;
            private readonly int slideCount;
            private readonly bool wasBusy;
            internal readonly HashSet<int> Slides=new HashSet<int>();
            internal ImageListUpdate(PowerPointSession value) {
                owner=value;prior=value.liveCache==null?null:value.liveCache.ToList();path=value.liveDeck;slideCount=value.liveSlideCount;
                wasBusy=value.Busy;value.Busy=true;
            }
            public void Dispose() {
                var session=owner;if(session==null)return;owner=null;
                try {
                    if(Slides.Count==0 || prior==null)return;
                    dynamic window=session.Window();
                    if(session.Deck((object)window)!=path || (int)window.Presentation.Slides.Count!=slideCount){session.InvalidateLive();return;}
                    var fresh=new List<ShapeEntry>();
                    foreach(int id in Slides) {
                        dynamic slide=window.Presentation.Slides.FindBySlideID(id);
                        if(!ScanShapes((object)slide.Shapes,id,(int)slide.SlideIndex,true,fresh)){session.InvalidateLive();return;}
                    }
                    session.liveCache=prior.Where(x=>!Slides.Contains(x.SlideId)).Concat(fresh).OrderBy(x=>x.SlideNumber).ToList();
                    session.liveDeck=path;session.liveSlideCount=slideCount;session.liveScan=DateTime.UtcNow;
                }catch(Exception error){Log(error);session.InvalidateLive();}
                finally {session.imageListUpdate=null;session.Busy=wasBusy;}
            }
        }
    }
    public sealed partial class ToolPane
    {
        private void RefreshAfterImageChange() {
            // Existing thumbnails still describe all unchanged shapes. New IDs load lazily.
            session.CloseThumbnailCache();thumbRevision=session.Revision;
            RefreshStateCore(false,false);
        }
    }
}
