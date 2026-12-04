using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Windows.Forms;

namespace Byx.PowerPointTools
{
    internal sealed class BlockEntry {
        internal string Id,Name,Key,Hash;
        internal int SlideId,SlideNumber,ShapeId;
    }
    internal sealed partial class PowerPointSession
    {
        internal const string BlockIdTag="COREARC_BLOCK_ID",BlockNameTag="COREARC_BLOCK_NAME",BlockHashTag="COREARC_BLOCK_HASH";
        internal bool BlockAuto=true;
        private object blockDocument;
        private readonly Dictionary<string,string> blockSessionHashes=new Dictionary<string,string>();
        private readonly List<BlockEntry> blockListCache=new List<BlockEntry>();
        private DateTime blockListScan;
        private int blockListSlideCount;
        private string watchedBlock;
        private readonly Queue<string> blockPending=new Queue<string>();
        private readonly Dictionary<string,string> blockNotices=new Dictionary<string,string>();
        private readonly Dictionary<string,string> blockPaused=new Dictionary<string,string>();
        internal string BlockStatus(string id){string status;return blockNotices.TryGetValue(id,out status)?status:"연결됨";}
        private void EnsureBlockWindow() {
            dynamic window=Window();object identity=window==null?null:(object)window.Presentation;
            if(object.Equals(identity,blockDocument))return;
            blockDocument=identity;watchedBlock=null;blockPending.Clear();blockNotices.Clear();blockPaused.Clear();blockSessionHashes.Clear();blockPlacements.Clear();BlockAuto=true;
            blockUndoRecords.Clear();
            blockListCache.Clear();blockListScan=DateTime.MinValue;
        }
        internal IList<BlockEntry> ReadBlocks(bool force=true) {
            EnsureBlockWindow();var result=new List<BlockEntry>();dynamic window=Window();if(window==null)return result;
            dynamic slides=window.Presentation.Slides;
            int count=(int)slides.Count,current=CurrentSlideId();
            bool full=force || count!=blockListSlideCount || (DateTime.UtcNow-blockListScan).TotalSeconds>=5;
            if(!full && current==0)return blockListCache.ToList();
            var scan=new List<object>();
            if(full)for(int n=1;n<=count;n++)scan.Add((object)slides.Item(n));
            else scan.Add((object)slides.FindBySlideID(current));
            foreach(dynamic slide in scan) {
                int n=(int)slide.SlideIndex;
                for(int i=1;i<=(int)slide.Shapes.Count;i++)try {
                    dynamic shape=slide.Shapes.Item(i);string id=ReadTag((object)shape,BlockIdTag);
                    if(string.IsNullOrEmpty(id))continue;
                    result.Add(new BlockEntry{Id=id,Name=(string)shape.Name,Hash=ReadTag((object)shape,BlockHashTag),
                        SlideId=(int)slide.SlideID,SlideNumber=n,ShapeId=(int)shape.Id,Key=(int)slide.SlideID+":"+(int)shape.Id});
                }catch(System.Runtime.InteropServices.COMException){}catch(ArgumentException){}
            }
            if(full){blockListCache.Clear();blockListScan=DateTime.UtcNow;blockListSlideCount=count;}
            else blockListCache.RemoveAll(x=>x.SlideId==current);
            blockListCache.AddRange(result);
            foreach(var entry in result)if(!blockSessionHashes.ContainsKey(entry.Key)) {
                // Native duplicate/paste can render differently at its new placement.
                // Observe each instance in this session; never replay persisted hashes.
                try{ObserveBlockPlacement(entry.Key,false);blockSessionHashes[entry.Key]=BlockHash(entry.Key);}catch(Exception error){Log(error);}
            }
            return blockListCache.OrderBy(x=>x.SlideNumber).ToList();
        }
        private static bool ContainsBlock(object value) {
            dynamic shape=value;if(!string.IsNullOrEmpty(ReadTag(value,BlockIdTag)))return true;
            if((int)shape.Type==6)for(int i=1;i<=(int)shape.GroupItems.Count;i++)if(ContainsBlock((object)shape.GroupItems.Item(i)))return true;
            return false;
        }
        private static bool ContainsShapeId(object value,int id) {
            dynamic shape=value;if((int)shape.Id==id)return true;
            if((int)shape.Type==6)for(int i=1;i<=(int)shape.GroupItems.Count;i++)if(ContainsShapeId((object)shape.GroupItems.Item(i),id))return true;
            return false;
        }
        private void RequireBlockSafe(object value,object slide) {
            dynamic shape=value;
            if(ContainsLock(value) || HasAnimation(slide,(int)shape.Id))throw new InvalidOperationException("잠금·애니메이션 개체가 있어 블록 반영을 보류했습니다.");
            for(int action=1;(int)shape.Type!=6 && (int)shape.Type!=19 && (int)shape.Type!=3 && action<=2;action++)if((int)shape.ActionSettings.Item(action).Action!=0)
                throw new InvalidOperationException("동작·하이퍼링크 개체는 블록으로 반영할 수 없습니다.");
            if((int)shape.Type==6)for(int i=1;i<=(int)shape.GroupItems.Count;i++)RequireBlockSafe((object)shape.GroupItems.Item(i),slide);
        }
        internal string SelectedBlockKey() {
            if(!HasShapeSelection() && !HasTextSelection())return null;
            dynamic range=SelectedRange();if((int)range.Count!=1)return null;
            int id=(int)range.Item(1).Id;dynamic slide=CurrentSlide();
            for(int i=1;i<=(int)slide.Shapes.Count;i++)try {
                dynamic shape=slide.Shapes.Item(i);
                if(!string.IsNullOrEmpty(ReadTag((object)shape,BlockIdTag)) && ContainsShapeId((object)shape,id))return (int)slide.SlideID+":"+(int)shape.Id;
            }catch(System.Runtime.InteropServices.COMException){}catch(ArgumentException){}
            return null;
        }
        internal IList<string> SelectedBlockKeys() {
            var result=new List<string>();
            if(!HasShapeSelection() && !HasTextSelection())return result;
            dynamic range=SelectedRange(),slide=CurrentSlide();
            var selected=new List<object>();for(int i=1;i<=(int)range.Count;i++)selected.Add((object)range.Item(i));
            CollectSelectedBlocks((object)slide.Shapes,(int)slide.SlideID,selected,result);
            return result.Distinct().ToList();
        }
        private static void CollectSelectedBlocks(object collection,int slideId,IList<object> selected,List<string> result) {
            dynamic shapes=collection;
            for(int i=1;i<=(int)shapes.Count;i++) {
                dynamic shape=shapes.Item(i);
                if(!string.IsNullOrEmpty(ReadTag((object)shape,BlockIdTag)) && selected.Any(x=>ContainsShapeId((object)shape,(int)((dynamic)x).Id) || ContainsShapeId(x,(int)shape.Id)))result.Add(slideId+":"+(int)shape.Id);
                if((int)shape.Type==6)CollectSelectedBlocks((object)shape.GroupItems,slideId,selected,result);
            }
        }
        internal bool CanCreateSelectedBlock() {
            if(!HasShapeSelection() || HasTextSelection() || SelectedBlockKeys().Count>0)return false;
            dynamic range=SelectedRange(),slide=CurrentSlide();
            for(int i=1;i<=(int)range.Count;i++) {
                dynamic shape=range.Item(i);bool top=false;
                for(int j=1;j<=(int)slide.Shapes.Count;j++)if((int)slide.Shapes.Item(j).Id==(int)shape.Id){top=true;break;}
                if(!top || ContainsLock((object)shape) || ContainsBlock((object)shape))return false;
            }
            return (int)range.Count>0;
        }
        internal void DetachSelectedBlocks() {
            var keys=SelectedBlockKeys();if(keys.Count==0)throw new InvalidOperationException("해제할 블록을 선택하세요.");
            foreach(string key in keys)if(ContainsLock((object)LiveShape(key)))throw new InvalidOperationException("잠금을 먼저 해제하세요.");
            app.StartNewUndoEntry();foreach(string key in keys)DetachBlock(key);
            Say(keys.Count+"개 블록 연결을 해제했습니다.");
        }
        internal void ObserveBlockSelection() {
            if(!IsNormalEditing())return;EnsureBlockWindow();
            // Establish all siblings before the first edit, even with another pane
            // tab selected. Do not require opening the block list first.
            ReadBlocks(false);
            string next=SelectedBlockKey();
            // Adopt current pixels on first selection in this open document. Persisted
            // hashes alone must never replay edits made in another user's session.
            if(next!=null && !blockSessionHashes.ContainsKey(next))blockSessionHashes[next]=BlockHash(next);
            if(next!=watchedBlock && next!=null)blockPaused.Remove(next);
            if(watchedBlock!=null && watchedBlock!=next && !blockPending.Contains(watchedBlock))blockPending.Enqueue(watchedBlock);
            watchedBlock=next;
        }
        private string BlockHash(string key) {
            dynamic shape=LiveShape(key),dimensions=Window().Presentation.PageSetup;
            string file=Path.Combine(Path.GetTempPath(),"corearc-block-"+Guid.NewGuid().ToString("N")+".png");
            try {
                double scale=Math.Min(512.0/Math.Max(1,(double)shape.Width),512.0/Math.Max(1,(double)shape.Height));
                shape.Export(file,2,Math.Max(1,(int)((double)dimensions.SlideWidth*scale)),Math.Max(1,(int)((double)dimensions.SlideHeight*scale)),1);
                // Hash pixels, not PNG metadata which can differ between exports.
                using(var image=new Bitmap(file))using(var bitmap=new Bitmap(image.Width,image.Height,System.Drawing.Imaging.PixelFormat.Format32bppArgb)) {
                    using(var graphics=Graphics.FromImage(bitmap))graphics.DrawImageUnscaled(image,0,0);
                    var bits=bitmap.LockBits(new Rectangle(0,0,bitmap.Width,bitmap.Height),System.Drawing.Imaging.ImageLockMode.ReadOnly,System.Drawing.Imaging.PixelFormat.Format32bppArgb);
                    try {
                        var bytes=new byte[bits.Stride*bits.Height];System.Runtime.InteropServices.Marshal.Copy(bits.Scan0,bytes,0,bytes.Length);
                        using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","");
                    }finally{bitmap.UnlockBits(bits);}
                }
            }finally{TryDelete(file);}
        }
        internal string CreateBlock(string name) {
            EnsureBlockWindow();
            if(SelectedBlockKeys().Count>0)throw new InvalidOperationException("블록 안에는 새 블록을 만들 수 없습니다. 기존 블록을 먼저 해제하세요.");
            dynamic range=SelectedRange(),slide=CurrentSlide();
            int count=(int)range.Count;
            if(count<1)throw new InvalidOperationException("블록으로 만들 개체를 선택해 주세요.");
            for(int i=1;i<=count;i++) {
                object shape=(object)range.Item(i);
                bool topLevel=false;for(int j=1;j<=(int)slide.Shapes.Count;j++)if((int)slide.Shapes.Item(j).Id==(int)range.Item(i).Id){topLevel=true;break;}
                if(!topLevel)throw new InvalidOperationException("그룹 내부 개체 대신 그룹 전체 또는 그룹 밖 개체를 선택하세요.");
                if(ContainsLock(shape) || ContainsBlock(shape))throw new InvalidOperationException("잠금 또는 기존 블록을 해제한 뒤 새 블록을 만드세요.");
                RequireBlockSafe(shape,(object)slide);
            }
            dynamic group=count==1?range.Item(1):LiveShape(GroupSelection());
            string key=(int)slide.SlideID+":"+(int)group.Id;
            string title=string.IsNullOrWhiteSpace(name)?"블록 "+(ReadBlocks().Select(x=>x.Id).Distinct().Count()+1):name.Trim();
            string hash=BlockHash(key);
            group.Tags.Add(BlockIdTag,Guid.NewGuid().ToString("N"));group.Tags.Add(BlockNameTag,title);group.Tags.Add(BlockHashTag,hash);
            blockSessionHashes[key]=hash;
            StoreBlockPlacement(key,BlockPlacement.Read((object)group,null));
            group.Name=title;group.Select(-1);watchedBlock=key;InvalidateLive();Say("블록을 만들었습니다. 복사한 블록도 함께 수정됩니다.");return key;
        }
        internal void DetachBlock(string key) {
            dynamic shape=LiveShape(key);
            if(ContainsLock((object)shape))throw new InvalidOperationException("잠금을 먼저 해제하세요.");
            shape.Tags.Delete(BlockIdTag);shape.Tags.Delete(BlockNameTag);shape.Tags.Delete(BlockHashTag);
            shape.Tags.Delete(BlockPlacementTag);blockPlacements.Remove(key);blockSessionHashes.Remove(key);
            if(watchedBlock==key)watchedBlock=null;
            InvalidateLive();Say("블록 연결을 해제했습니다. 원래 개체 형식으로 남습니다.");
        }
        internal void RenameBlock(string id,string name) {
            foreach(var entry in ReadBlocks().Where(x=>x.Id==id)) {
                dynamic shape=LiveShape(entry.Key);shape.Tags.Add(BlockNameTag,name);shape.Name=name;
            }
            InvalidateLive();
        }
        internal sealed class ClipboardSnapshot : IDisposable {
            private readonly DataObject data=new DataObject();
            private bool empty;
            private bool textOnly=true;
            internal ClipboardSnapshot() {
                var current=Clipboard.GetDataObject();empty=current==null;
                if(current==null)return;
                foreach(string format in current.GetFormats(false)) {
                    object value=current.GetData(format,false);
                    if(value!=null && !(value is string))textOnly=false;
                    var stream=value as MemoryStream;var image=value as Image;
                    if(stream!=null)value=new MemoryStream(stream.ToArray());
                    else if(image!=null)value=image.Clone();
                    else if(value!=null && !(value is string) && !(value is byte[]) && !(value is string[]))
                        throw new InvalidOperationException("클립보드를 안전하게 보존할 수 없습니다. 복사 작업을 마친 뒤 다시 시도하세요.");
                    if(value!=null)data.SetData(format,false,value);
                }
            }
            public void Dispose() {
                // Office/private clipboard formats must not be force-flushed through
                // WinForms OLE serialization. OLE retains this owned snapshot and its
                // streams until another copy replaces it (or PowerPoint exits).
                if(empty)Clipboard.Clear();else Clipboard.SetDataObject(data,textOnly,10,100);
            }
        }
        private object CopyBlock(BlockEntry source,object targetSlide) {
            dynamic slide=Window().Presentation.Slides.FindBySlideID(source.SlideId);
            // Native duplication within a slide does not touch the clipboard.
            // In particular, a user's preceding Ctrl+C must not prevent sync.
            if((int)((dynamic)targetSlide).SlideID==source.SlideId)return (object)LiveShape(source.Key).Duplicate().Item(1);
            // Resolve collection index: different block copies may have the same name.
            int index=0;for(int i=1;i<=(int)slide.Shapes.Count;i++)if((int)slide.Shapes.Item(i).Id==source.ShapeId){index=i;break;}
            if(index==0)throw new InvalidOperationException("기준 블록이 삭제되었습니다.");
            dynamic range=slide.Shapes.Range(new object[]{index});
            dynamic pasted=CopyShapes((object)range,targetSlide);
            if((int)pasted.Count!=1)throw new InvalidOperationException("블록 그룹을 복사하지 못했습니다.");
            return (object)pasted.Item(1);
        }
        internal void InsertBlockCopy(string key) {
            var source=ReadBlocks().First(x=>x.Key==key);dynamic slide=CurrentSlide(),copy=null;
            using(var clipboard=(int)slide.SlideID==source.SlideId?null:new ClipboardSnapshot()) {
                copy=CopyBlock(source,(object)slide);
                copy.Left=((float)Window().Presentation.PageSetup.SlideWidth-(float)copy.Width)/2;
                copy.Top=((float)Window().Presentation.PageSetup.SlideHeight-(float)copy.Height)/2;
                string next=(int)slide.SlideID+":"+(int)copy.Id;string hash=BlockHash(next);copy.Tags.Add(BlockHashTag,hash);blockSessionHashes[next]=hash;ObserveBlockPlacement(next,false);copy.Select(-1);watchedBlock=next;
            }
            InvalidateLive();Say("연결된 블록을 현재 슬라이드에 넣었습니다.");
        }
        internal void SynchronizeBlock(string key,bool force) {
            if(Busy)return;
            var selected=HasShapeSelection()?SelectionKeys():new List<string>();
            string selectedBlock=SelectedBlockKey();int activeSlide=CurrentSlideId();
            var replacements=new Dictionary<string,string>();
            Busy=true;
            try{SynchronizeBlockCore(key,force,replacements);}finally{
                if(watchedBlock!=null && replacements.ContainsKey(watchedBlock))watchedBlock=replacements[watchedBlock];
                var pending=blockPending.ToArray();blockPending.Clear();
                foreach(string prior in pending){string next;blockPending.Enqueue(replacements.TryGetValue(prior,out next)?next:prior);}
                try {
                    if(CurrentSlideId()!=activeSlide)Window().View.GotoSlide((int)Window().Presentation.Slides.FindBySlideID(activeSlide).SlideIndex);
                    if(selectedBlock!=null && replacements.ContainsKey(selectedBlock))selected=new List<string>{replacements[selectedBlock]};
                    var now=HasShapeSelection()?SelectionKeys():new List<string>();
                    if(!selected.SequenceEqual(now)) {
                        Window().Selection.Unselect();bool first=true;
                        foreach(string prior in selected){string next;LiveShape(replacements.TryGetValue(prior,out next)?next:prior).Select(first?-1:0);first=false;}
                    }
                }catch(Exception error){Log(error);}
                Busy=false;
            }
        }
        private void SynchronizeBlockCore(string key,bool force,Dictionary<string,string> replacements) {
            var entries=ReadBlocks();var source=entries.FirstOrDefault(x=>x.Key==key);if(source==null)return;
            string beforeHash;blockSessionHashes.TryGetValue(key,out beforeHash);
            dynamic original=LiveShape(key);
            var sourcePlacement=ObserveBlockPlacement(key,false);
            RequireBlockSafe((object)original,(object)Window().Presentation.Slides.FindBySlideID(source.SlideId));
            string hash=BlockHash(key);
            var targets=entries.Where(x=>x.Id==source.Id && x.Key!=key).ToList();
            foreach(var entry in targets) {
                dynamic target=LiveShape(entry.Key),slide=Window().Presentation.Slides.FindBySlideID(entry.SlideId);
                RequireBlockSafe((object)target,(object)slide);
                ObserveBlockPlacement(entry.Key,true);
                string targetBaseline;
                if(!blockSessionHashes.TryGetValue(entry.Key,out targetBaseline))targetBaseline=entry.Hash;
                if(!force && targetBaseline!=BlockHash(entry.Key)) {
                    blockPlacements[entry.Key].ContentDirty=true;
                    throw new InvalidOperationException("서로 다른 수정 감지 · 기준 블록을 골라 모두 반영하세요.");
                }
            }
            int changed=0;
            if(targets.Count>0)app.StartNewUndoEntry();
            if(targets.Count>0)using(var clipboard=targets.Any(x=>x.SlideId!=source.SlideId)?new ClipboardSnapshot():null) {
                foreach(var entry in targets) {
                    dynamic target=LiveShape(entry.Key),slide=Window().Presentation.Slides.FindBySlideID(entry.SlideId),copy=null;
                    bool committed=false;
                    try {
                        copy=CopyBlock(source,(object)slide);
                        var targetPlacement=blockPlacements[entry.Key];
                        targetPlacement.Apply((object)copy,sourcePlacement);copy.LockAspectRatio=target.LockAspectRatio;
                        copy.Name=target.Name;copy.AlternativeText=target.AlternativeText;
                        for(int t=1;t<=(int)target.Tags.Count;t++)copy.Tags.Add((string)target.Tags.Name(t),(string)target.Tags.Value(t));
                        while((int)copy.ZOrderPosition>(int)target.ZOrderPosition+1)copy.ZOrder(3);
                        string nextKey=entry.SlideId+":"+(int)copy.Id,nextHash=BlockHash(nextKey);
                        StoreBlockPlacement(nextKey,targetPlacement);
                        copy.Tags.Add(BlockHashTag,nextHash);
                        target.Delete();committed=true;replacements[entry.Key]=entry.SlideId+":"+(int)copy.Id;changed++;
                        blockSessionHashes.Remove(entry.Key);blockSessionHashes[nextKey]=nextHash;
                        blockPlacements.Remove(entry.Key);
                    }finally{if(copy!=null && !committed)copy.Delete();}
                }
            }
            original.Tags.Add(BlockHashTag,hash);blockSessionHashes[key]=hash;blockNotices.Remove(source.Id);blockPaused.Remove(key);
            StoreBlockPlacement(key,sourcePlacement);
            RememberBlockUndo(key,beforeHash,hash,replacements,!force);
            if(changed>0)InvalidateLive();Say(changed+"개 연결 블록에 반영했습니다.");
        }
        internal void CheckBlocksAutomatically() {
            if(Busy || DialogOpen || !IsNormalEditing() || HasTextSelection())return;
            EnsureBlockWindow();if(!BlockAuto)return;
            ObserveBlockSelection();
            // Selection events may be coalesced while editing group members or
            // clearing the selection. A watch on one selected root is not a
            // change detector: also inspect the visible instances themselves.
            var candidates=new List<string>();
            while(blockPending.Count>0)candidates.Add(blockPending.Dequeue());
            if(watchedBlock!=null)candidates.Add(watchedBlock);
            candidates.AddRange(blockListCache.Where(x=>x.SlideId==CurrentSlideId()).Select(x=>x.Key));
            foreach(string key in candidates.Distinct().ToArray())
                if(blockSessionHashes.ContainsKey(key))CheckBlockAutomatically(key);
        }
        private void CheckBlockAutomatically(string key) {
            string id=null;
            try {
                dynamic shape=LiveShape(key);id=ReadTag((object)shape,BlockIdTag);
                if(string.IsNullOrEmpty(id)){if(watchedBlock==key)watchedBlock=null;return;}
                string baseline;
                ObserveBlockPlacement(key,true);
                if(!blockSessionHashes.TryGetValue(key,out baseline)){blockSessionHashes[key]=BlockHash(key);return;}
                string hash=BlockHash(key),paused;
                if(hash==baseline || (blockPaused.TryGetValue(key,out paused) && paused==hash))return;
                blockPlacements[key].ContentDirty=true;
                try{SynchronizeBlock(key,false);}catch(Exception error){blockPaused[key]=hash;blockNotices[id]=error.Message;Say(error.Message);Log(error);}
            }catch(Exception error){Log(error);if(id!=null)blockNotices[id]=error.Message;if(watchedBlock==key)watchedBlock=null;}
        }
    }
}
