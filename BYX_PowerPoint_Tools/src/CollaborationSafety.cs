using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        internal const string ContentBaselineTag="COREARC_CONTENT_BASELINE",ExternalEditTag="COREARC_EXTERNAL_EDIT",PreviousSourceTag="COREARC_PREVIOUS_SOURCE";
        private readonly Dictionary<object,string> inspectedPresentations=new Dictionary<object,string>();
        internal static string ContentDigest(byte[] bytes) {
            if(bytes==null || bytes.Length==0)return null;
            using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","");
        }
        internal static bool ContentMatches(string baseline,string current) {
            return !string.IsNullOrEmpty(baseline) && !string.IsNullOrEmpty(current) && string.Equals(baseline,current,StringComparison.OrdinalIgnoreCase);
        }
        // Fail closed: unknown content is never permission to replace an image from an old link.
        private bool ProtectExternalPicture(ShapeEntry entry,string current,object shapeValue) {
            dynamic shape=shapeValue;
            entry.ContentHash=current;
            if(!string.IsNullOrEmpty(ReadTag(shapeValue,ExternalEditTag))){entry.ExternalEdit=true;return false;}
            if(entry.Source==null && !entry.Filtered)return true;
            string baseline=ReadTag(shapeValue,ContentBaselineTag);
            if(string.IsNullOrEmpty(baseline))baseline=entry.Hash;
            if(ContentMatches(baseline,current))return true;
            entry.ExternalEdit=true;
            // Keep the current embedded bytes. Never infer a replacement from either source path.
            string previous=entry.Source??ReadTag(shapeValue,FilterSource);
            shape.Tags.Add(ExternalEditTag,"1");
            shape.Tags.Add("PPTTOOLS_NO_EXPORT","1");
            if(!string.IsNullOrEmpty(previous))shape.Tags.Add(PreviousSourceTag,previous);
            shape.Tags.Delete(ImageSource.SourceTag);shape.Tags.Delete(ImageSource.HashTag);
            foreach(string name in new[]{FilterOriginal,FilterSource,FilterSettings,FilterNoExport,FilterEmbedded})shape.Tags.Delete(name);
            if(!string.IsNullOrEmpty(current))shape.Tags.Add(ContentBaselineTag,current);
            entry.Source=null;entry.Hash=null;entry.Filtered=false;
            Say("PPT에서 바뀐 그림을 보존했습니다. 이전 원본 연결의 갱신을 차단했습니다.");
            return false;
        }
        private void InspectSavedPictures(object value,IList<ShapeEntry> entries) {
            dynamic doc=value;
            if((int)doc.Saved==0)return;
            string file=(string)doc.FullName;
            if(!IsPptx(file) || !File.Exists(file))return;
            string stamp=Stamp(file),prior;
            if(inspectedPresentations.TryGetValue(value,out prior) && stamp==prior)return;
            using(var package=new PresentationPackage(file,false)) {
                foreach(var entry in entries.Where(x=>x.Picture && (x.Source!=null || x.Filtered))) {
                    try {
                        string extension;string hash=ContentDigest(package.ImageBytes(entry.Key,out extension));
                        dynamic slide=doc.Slides.FindBySlideID(entry.SlideId);
                        object shape=FindShape((object)slide.Shapes,entry.ShapeId);
                        if(shape==null){entry.ExternalEdit=true;continue;}
                        ProtectExternalPicture(entry,hash,shape);
                    }catch(Exception error){entry.ExternalEdit=true;Log(error);}
                }
            }
            inspectedPresentations[value]=stamp;
        }
        private void ReadCurrentContentHashes(IList<ShapeEntry> entries) {
            var pictures=entries.Where(x=>x.Picture).ToList();if(pictures.Count==0)return;
            string snapshot=Path.Combine(Path.GetTempPath(),"corearc-content-"+Guid.NewGuid().ToString("N")+".pptx");
            bool temporary=true;
            try {
                dynamic doc=Window().Presentation;string saved=Deck((object)Window());Dictionary<string,string> map=null;
                if((int)doc.Saved!=0 && saved!=null && File.Exists(saved)){snapshot=saved;temporary=false;}
                else {
                    var ranges=new List<object>();var slides=new List<int>();
                    foreach(var group in pictures.GroupBy(x=>x.SlideId)) {
                        dynamic slide=doc.Slides.FindBySlideID(group.Key);var indices=new List<object>();
                        for(int i=1;i<=(int)slide.Shapes.Count;i++) {
                            dynamic shape=slide.Shapes.Item(i);
                            if(group.Any(x=>x.ShapeId==(int)shape.Id || ((int)shape.Type==6 && ContainsShapeId((object)shape,x.ShapeId))))indices.Add(i);
                        }
                        if(indices.Count==0)throw new InvalidOperationException("현재 그림을 확인하지 못해 갱신을 보류했습니다.");
                        ranges.Add((object)slide.Shapes.Range(indices.ToArray()));slides.Add(group.Key);
                    }
                    map=SnapshotShapeSets(ranges,slides,snapshot);
                }
                using(var package=new PresentationPackage(snapshot,false))foreach(var entry in pictures) {
                    string extension;entry.ContentHash=ContentDigest(package.ImageBytes(map==null?entry.Key:map[entry.Key],out extension));
                    if(string.IsNullOrEmpty(entry.ContentHash))throw new InvalidOperationException("현재 그림을 확인하지 못해 갱신을 보류했습니다.");
                }
            }finally{if(temporary)TryDelete(snapshot);}
        }
        private void VerifyReplacementContent(string key,ImageAsset asset) {
            var watch=System.Diagnostics.Stopwatch.StartNew();Say("새 그림의 포함 데이터 확인 중…");
            var parts=key.Split(':');
            var entry=new ShapeEntry{SlideId=int.Parse(parts[0]),ShapeId=int.Parse(parts[1]),Picture=true};
            ReadCurrentContentHashes(new[]{entry});
            if(!ContentMatches(asset.Hash,entry.ContentHash))throw new InvalidOperationException("새 그림의 내부 이미지 연결을 검증하지 못했습니다. 기존 그림을 보존합니다.");
            LastImageVerificationMilliseconds+=watch.ElapsedMilliseconds;
        }
        private IList<ShapeEntry> SafeRefreshEntries(IList<ShapeEntry> requested) {
            var keys=requested==null?null:new HashSet<string>(requested.Select(x=>CurrentImageKey(x.Key)));
            var entries=LiveEntries(true).Where(x=>x.Picture && (keys==null || keys.Contains(x.Key))).ToList();
            var inspect=entries.Where(x=>(x.Source!=null || x.Filtered) && x.EditablePicture && !x.Locked && !x.ExternalEdit).ToList();
            ReadCurrentContentHashes(inspect);
            foreach(var entry in inspect)ProtectExternalPicture(entry,entry.ContentHash,(object)LiveShape(entry.Key));
            return entries.Where(x=>!x.ExternalEdit).ToList();
        }
        private static void EstablishPictureBaseline(object value,string hash) {
            dynamic shape=value;shape.Tags.Add(ContentBaselineTag,hash);
            shape.Tags.Delete(ExternalEditTag);shape.Tags.Delete(PreviousSourceTag);
        }
    }
}
