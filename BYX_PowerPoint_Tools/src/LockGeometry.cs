using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        internal const string LockFrameTag="COREARC_LOCK_FRAME";
        private string lockFrameWindow;
        private object lockFrameDocument;
        private int lockFrameRevision=-1;
        private readonly Dictionary<int,float[]> lockFrames=new Dictionary<int,float[]>();
        private readonly Dictionary<object,Dictionary<string,string>> sessionLockFrames=new Dictionary<object,Dictionary<string,string>>();
        private string SessionLockFrame(object value,int slide,bool reset) {
            object document=(object)Window().Presentation;Dictionary<string,string> frames;
            if(!sessionLockFrames.TryGetValue(document,out frames)){frames=new Dictionary<string,string>();sessionLockFrames.Add(document,frames);}
            dynamic shape=value;string key=slide+":"+(int)shape.Id,saved;
            // On a new presentation instance, its current position is authoritative.
            if(reset || !frames.TryGetValue(key,out saved)) {
                saved=CaptureLockFrame(value);frames[key]=saved;
                if(ReadTag(value,LockFrameTag)!=saved)shape.Tags.Add(LockFrameTag,saved);
            }
            return saved;
        }
        private List<string> blockedKeys=new List<string>();
        private DateTime blockedAt;
        private static string CaptureLockFrame(object value) {
            dynamic shape=value;
            return string.Join("|",new[]{(float)shape.Left,(float)shape.Top,(float)shape.Width,(float)shape.Height,(float)shape.Rotation}.Select(x=>x.ToString("R",CultureInfo.InvariantCulture)));
        }
        private void ReadLockFrames(object collection) {
            dynamic shapes=collection;
            for(int i=1;i<=(int)shapes.Count;i++)try {
                dynamic shape=shapes.Item(i);
                if(!string.IsNullOrEmpty(ReadTag((object)shape,FastLockTag))) {
                    string saved=SessionLockFrame((object)shape,CurrentSlideId(),false);
                    var parts=saved.Split('|');var frame=new float[5];bool valid=parts.Length==5;
                    for(int n=0;valid && n<5;n++)valid=float.TryParse(parts[n],NumberStyles.Float,CultureInfo.InvariantCulture,out frame[n]);
                    if(valid)lockFrames[(int)shape.Id]=frame;
                }else if((int)shape.Type==6)ReadLockFrames((object)shape.GroupItems);
            }catch(System.Runtime.InteropServices.COMException){}catch(ArgumentException){}
        }
        internal void RestoreLockedGeometry() {
            if(Busy || DialogOpen || !IsNormalEditing())return;
            dynamic slide=CurrentSlide();if(slide==null)return;
            string identity=(string)Window().Presentation.FullName+"|"+(int)slide.SlideID;
            object document=(object)Window().Presentation;
            if(!object.ReferenceEquals(document,lockFrameDocument) || identity!=lockFrameWindow || lockFrameRevision!=Revision){lockFrames.Clear();ReadLockFrames((object)slide.Shapes);lockFrameWindow=identity;lockFrameDocument=document;lockFrameRevision=Revision;}
            foreach(var pair in lockFrames)try {
                dynamic shape=FindShape((object)slide.Shapes,pair.Key);if(shape==null || string.IsNullOrEmpty(ReadTag((object)shape,FastLockTag)))continue;
                var f=pair.Value;
                if(Math.Abs((float)shape.Left-f[0])<.01 && Math.Abs((float)shape.Top-f[1])<.01 && Math.Abs((float)shape.Width-f[2])<.01 && Math.Abs((float)shape.Height-f[3])<.01 && Math.Abs((float)shape.Rotation-f[4])<.01)continue;
                int aspect=(int)shape.LockAspectRatio;shape.LockAspectRatio=0;
                try{shape.Width=f[2];shape.Height=f[3];if(Math.Abs((float)shape.Rotation-f[4])>.01)shape.Rotation=f[4];shape.Left=f[0];shape.Top=f[1];}finally{shape.LockAspectRatio=aspect;}
            }catch(System.Runtime.InteropServices.COMException){}catch(ArgumentException){}
        }
        internal IList<ShapeEntry> ContextLockedEntries() {
            var keys=HasShapeSelection() || HasTextSelection()?SelectionKeys():
                (DateTime.UtcNow-blockedAt).TotalSeconds<1.5?blockedKeys:new List<string>();
            var locked=LiveEntries(false).Where(x=>x.Locked && keys.Contains(x.Key)).ToList();
            return locked;
        }
        internal bool ContextCanLock() {
            return (HasShapeSelection() || HasTextSelection()) && ContextLockedEntries().Count==0;
        }
    }
}
