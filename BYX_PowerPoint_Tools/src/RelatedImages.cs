using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Byx.PowerPointTools
{
    internal sealed class RelatedImage {
        internal ShapeEntry Entry;
        internal string OldFile,NewFile;
    }
    internal static class ImageFolderPlan
    {
        internal static IList<RelatedImage> SameImage(string deck,IEnumerable<ShapeEntry> entries,ShapeEntry anchor,string replacement,bool includeAnchor) {
            var result=new List<RelatedImage>();if(anchor==null)return result;
            string original=ImageSource.Resolve(deck,anchor.Source);
            foreach(var entry in entries.Where(x=>x.Picture && (includeAnchor || x.Key!=anchor.Key))) {
                string source=ImageSource.Resolve(deck,entry.Source);
                bool sameSource=original!=null && source!=null && string.Equals(Path.GetFullPath(original),Path.GetFullPath(source),StringComparison.OrdinalIgnoreCase);
                string anchorHash=anchor.ContentHash??anchor.Hash,entryHash=entry.ContentHash??entry.Hash;
                bool sameBytes=!string.IsNullOrEmpty(anchorHash) && string.Equals(anchorHash,entryHash,StringComparison.OrdinalIgnoreCase);
                if(entry.Key==anchor.Key || sameSource || sameBytes)result.Add(new RelatedImage{Entry=entry,OldFile=source,NewFile=Path.GetFullPath(replacement)});
            }
            return result;
        }
        internal static IList<RelatedImage> Build(string deck,IEnumerable<ShapeEntry> entries,ShapeEntry anchor,string replacement,bool includeAnchor) {
            var result=new List<RelatedImage>();
            if(anchor==null || string.IsNullOrEmpty(anchor.Source))return result;
            string original=ImageSource.Resolve(deck,anchor.Source);
            if(string.IsNullOrEmpty(original))return result;
            string oldFolder=Path.GetDirectoryName(Path.GetFullPath(original)),newFolder=Path.GetDirectoryName(Path.GetFullPath(replacement));
            foreach(var entry in entries.Where(x=>x.Picture && x.Source!=null && (includeAnchor || x.Key!=anchor.Key))) {
                string oldFile;
                try{oldFile=ImageSource.Resolve(deck,entry.Source);}catch{continue;}
                if(oldFile==null || !string.Equals(Path.GetDirectoryName(Path.GetFullPath(oldFile)),oldFolder,StringComparison.OrdinalIgnoreCase))continue;
                // Repeated uses of the chosen source follow its explicit new filename too.
                string newFile=string.Equals(oldFile,original,StringComparison.OrdinalIgnoreCase)?replacement:Path.Combine(newFolder,Path.GetFileName(oldFile));
                result.Add(new RelatedImage{Entry=entry,OldFile=oldFile,NewFile=Path.GetFullPath(newFile)});
            }
            return result;
        }
        private static string Family(string file) {
            string stem=Path.GetFileNameWithoutExtension(file).ToLowerInvariant();
            stem=Regex.Replace(stem,@"(?:[ _\-]*(?:v|ver|rev)[ _\-]*\d+|[ _\-]*(?:19|20)\d{6}|[ _\-]*\d{6})+$","");
            return Regex.Replace(stem,@"[\s_\-]+","");
        }
        internal static string[] Suggestions(string missing) {
            string folder=Path.GetDirectoryName(missing),family=Family(missing);
            if(!Directory.Exists(folder) || family.Length<3)return new string[0];
            return Directory.EnumerateFiles(folder).Where(x=>new[]{".png",".jpg",".jpeg"}.Contains(Path.GetExtension(x).ToLowerInvariant()) &&
                !string.Equals(x,missing,StringComparison.OrdinalIgnoreCase) && Family(x)==family).Take(5).Select(Path.GetFileName).ToArray();
        }
    }
    internal sealed partial class PowerPointSession
    {
        internal string RelatedImageReport="아직 같은 폴더 갱신·복구 작업을 진행하지 않았습니다.";
        private IList<ShapeEntry> ImageIdentityEntries() {
            var entries=LiveEntries(true);
            if(!entries.Any(x=>x.Picture))return entries;
            // Managed pictures already carry the SHA-256 of their embedded source.
            if(entries.Where(x=>x.Picture).All(x=>!string.IsNullOrEmpty(x.Hash)))return entries;
            string snapshot=Path.Combine(Path.GetTempPath(),"corearc-identities-"+Guid.NewGuid().ToString("N")+".pptx");
            bool temporary=true;
            try {
                dynamic doc=Window().Presentation;
                string saved=Deck((object)Window());
                Dictionary<string,string> map=null;
                if((int)doc.Saved!=0 && saved!=null && File.Exists(saved)){snapshot=saved;temporary=false;}
                else {
                    var ranges=new List<object>();var slides=new List<int>();
                    foreach(var pictures in entries.Where(x=>x.Picture).GroupBy(x=>x.SlideId)) {
                        dynamic slide=doc.Slides.FindBySlideID(pictures.Key);var names=new List<object>();
                        for(int i=1;i<=(int)slide.Shapes.Count;i++) {
                            dynamic shape=slide.Shapes.Item(i);int id=(int)shape.Id;
                            if(pictures.Any(x=>x.ShapeId==id || ((int)shape.Type==6 && ContainsShapeId((object)shape,x.ShapeId))))names.Add(i);
                        }
                        ranges.Add((object)slide.Shapes.Range(names.ToArray()));slides.Add(pictures.Key);
                    }
                    map=SnapshotShapeSets(ranges,slides,snapshot);
                }
                using(var package=new PresentationPackage(snapshot,false))
                using(var sha=System.Security.Cryptography.SHA256.Create())
                    foreach(var entry in entries.Where(x=>x.Picture)) {
                        string extension;var bytes=package.ImageBytes(map==null?entry.Key:map[entry.Key],out extension);
                        entry.ContentHash=bytes==null?"":BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","");
                    }
            }finally{if(temporary)TryDelete(snapshot);}
            return entries;
        }
        internal void ConnectWithRelated(string key,string file,bool relative) {
            string deck=RequireDeck(true);if(deck==null)return;
            var entries=ImageIdentityEntries();var anchor=entries.FirstOrDefault(x=>x.Key==key);
            var plan=ImageFolderPlan.SameImage(deck,entries,anchor,file,false);
            using(BeginImageUndo()) {
                Connect(key,file,relative);
                if(plan.Count>0)ApplyFolderPlan(plan,"선택 그림 교체 완료 · 동일 이미지",relative);
            }
        }
        internal void RefreshRelated(ShapeEntry anchor) {
            if(anchor.Source==null){RefreshImages(new[]{anchor},false);return;}
            string deck=RequireDeck(false),source=ImageSource.Resolve(deck,anchor.Source);
            var entries=ImageIdentityEntries();anchor=entries.First(x=>x.Key==anchor.Key);
            ApplyFolderPlan(ImageFolderPlan.SameImage(deck,entries,anchor,source,true),"동일 이미지 갱신");
        }
        internal void RepairImageFolder(ShapeEntry anchor,string folder) {
            string deck=RequireDeck(false),source=ImageSource.Resolve(deck,anchor.Source);
            if(source==null)throw new InvalidOperationException("원본 경로가 있는 이미지를 먼저 선택하세요.");
            ApplyFolderPlan(ImageFolderPlan.Build(deck,LiveEntries(true),anchor,Path.Combine(folder,Path.GetFileName(source)),true),"원본 폴더 복구");
        }
        private void ApplyFolderPlan(IList<RelatedImage> plan,string caption,bool defaultRelative=true) {
            using(BeginImageUndo())ApplyFolderPlanCore(plan,caption,defaultRelative);
        }
        private void ApplyFolderPlanCore(IList<RelatedImage> plan,string caption,bool defaultRelative) {
            bool wasBusy=Busy;Busy=true;int changed=0,relinked=0,unchanged=0,missing=0,skipped=0,failed=0,done=0;
            var report=new StringBuilder();report.AppendLine(caption);report.AppendLine("일반 교체는 같은 원본 경로 또는 동일 이미지 데이터만 대상으로 합니다. 폴더 복구는 동일 파일명으로 연결합니다.");
            try {
                foreach(var group in plan.GroupBy(x=>x.NewFile,StringComparer.OrdinalIgnoreCase)) {
                    string file=group.Key;
                    var eligible=group.Where(x=>x.Entry.EditablePicture && !x.Entry.Locked && !x.Entry.Filtered).ToList();
                    skipped+=group.Count()-eligible.Count;
                    foreach(var item in group.Except(eligible))report.AppendLine("보류 · "+item.Entry.Name+" · 잠금/필터/편집 제한");
                    if(eligible.Count>0)try {
                        if(!File.Exists(file)) {
                            missing+=eligible.Count;report.AppendLine("원본 없음 · "+file);
                            var suggestions=ImageFolderPlan.Suggestions(file);
                            if(suggestions.Length>0)report.AppendLine("  유사 이름 후보(자동 연결 안 함): "+string.Join(", ",suggestions));
                        } else {
                            string stamp=Stamp(file);var asset=ImageAsset.Read(file);
                            if(stamp!=Stamp(file))throw new IOException("읽는 동안 원본이 변경되어 보류했습니다.");
                            probes[file]=new SourceProbe{Stamp=stamp,Hash=asset.Hash};
                            foreach(var item in eligible)try {
                                bool relative=item.Entry.Source==null?defaultRelative:ImageSource.Decode(item.Entry.Source).StartsWith("R|",StringComparison.Ordinal);
                                string reference=ImageSource.Encode(Deck((object)Window()),file,relative);
                                if(item.Entry.Hash!=asset.Hash) {
                                    ReplaceLivePicture(item.Entry.Key,asset,reference,false,false,item.Entry);changed++;
                                    report.AppendLine("갱신 · "+item.Entry.Name+" → "+file);
                                }else if(!string.Equals(item.OldFile,item.NewFile,StringComparison.OrdinalIgnoreCase)) {
                                    dynamic shape=LiveShape(CurrentImageKey(item.Entry.Key));shape.Tags.Add(ImageSource.SourceTag,reference);relinked++;
                                    report.AppendLine("경로 복구(내용 동일) · "+item.Entry.Name+" → "+file);
                                }else unchanged++;
                            }catch(Exception error){failed++;Log(error);report.AppendLine("실패 · "+item.Entry.Name+" · "+error.Message);}
                        }
                    }catch(Exception error){failed+=eligible.Count;Log(error);report.AppendLine("실패 · "+file+" · "+error.Message);}
                    done+=group.Count();ReportRefresh(plan.Count==0?100:done*100/plan.Count,caption+" · "+done+"/"+plan.Count+" · "+Path.GetFileName(file));
                }
                if(changed+relinked>0)InvalidateLive();
                string summary=caption+" · 변경 "+changed+" · 경로 복구 "+relinked+" · 동일 "+unchanged+" · 원본 없음 "+missing+" · 보류 "+skipped+" · 실패 "+failed;
                report.AppendLine();report.AppendLine(summary);RelatedImageReport=report.ToString();Say(summary);
            }finally{Busy=wasBusy;ReportRefresh(-1,Notice);}
        }
    }
    public sealed partial class ToolPane {
        private void RepairSourceFolder() {
            var entry=SelectedImage();
            if(entry==null || entry.Source==null)throw new InvalidOperationException("복구할 원본 경로가 있는 이미지를 선택하세요.");
            using(var dialog=new System.Windows.Forms.FolderBrowserDialog{Description="같은 파일명의 원본 이미지가 있는 새 폴더를 선택하세요.",ShowNewFolderButton=false}) {
                session.DialogOpen=true;
                try{if(dialog.ShowDialog(this)!=System.Windows.Forms.DialogResult.OK)return;}finally{session.DialogOpen=false;}
                using(LoadingNotice.Begin(this,"원본 폴더 복구"))session.RepairImageFolder(entry,dialog.SelectedPath);
            }
            RefreshState(true);ShowRelatedImageReport();
        }
        private void ShowRelatedImageReport() {
            using(var form=new System.Windows.Forms.Form{Text="관련 이미지 갱신·복구 결과",Width=720,Height=420,Font=Font,StartPosition=System.Windows.Forms.FormStartPosition.CenterParent}) {
                form.Controls.Add(new System.Windows.Forms.TextBox{Text=session.RelatedImageReport,Multiline=true,ReadOnly=true,Dock=System.Windows.Forms.DockStyle.Fill,ScrollBars=System.Windows.Forms.ScrollBars.Both,WordWrap=false});
                session.DialogOpen=true;try{form.ShowDialog(this);}finally{session.DialogOpen=false;}
            }
        }
    }
}
