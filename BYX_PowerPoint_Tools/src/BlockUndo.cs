using System;
using System.Collections.Generic;
using System.Linq;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        private sealed class BlockUndoRecord {
            internal string Source,BeforeHash,AfterHash;
            internal string[] Before,After;
            internal bool Combine,Undone;
        }
        private readonly List<BlockUndoRecord> blockUndoRecords=new List<BlockUndoRecord>();
        internal bool RunningNativeUndo {get;private set;}
        internal bool HasBlockUndo {get{EnsureBlockWindow();return blockUndoRecords.Count>0;}}
        private bool BlockKeysExist(IEnumerable<string> keys) {
            foreach(string key in keys)try{if(LiveShape(key)==null)return false;}catch{return false;}
            return true;
        }
        private bool BlockKeysAbsent(IEnumerable<string> keys) {
            foreach(string key in keys)try{if(LiveShape(key)!=null)return false;}catch{}
            return true;
        }
        private void RememberBlockUndo(string source,string before,string after,Dictionary<string,string> replacements,bool automatic) {
            if(replacements.Count==0)return;
            blockUndoRecords.RemoveAll(x=>x.Undone);
            blockUndoRecords.Add(new BlockUndoRecord{Source=source,BeforeHash=before,AfterHash=after,Before=replacements.Keys.ToArray(),After=replacements.Values.ToArray(),Combine=automatic && before!=null && before!=after});
            if(blockUndoRecords.Count>50)blockUndoRecords.RemoveAt(0);
        }
        internal bool RunningBlockUndo {get;private set;}
        internal void PerformBlockUndo(bool redo) {
            if(RunningBlockUndo)return;
            EnsureBlockWindow();bool busy=Busy;Busy=true;RunningBlockUndo=true;
            object document=blockDocument;
            var dispatcher=new System.Windows.Forms.Control();var handle=dispatcher.Handle;
            bool finished=false;
            Action finish=delegate {
                if(finished)return;finished=true;
                try {
                    // Read only: keep the native redo stack intact and adopt restored IDs.
                    blockSessionHashes.Clear();blockPlacements.Clear();blockListCache.Clear();blockListScan=DateTime.MinValue;
                    watchedBlock=null;blockPending.Clear();blockPaused.Clear();blockNotices.Clear();InvalidateLive();ReadBlocks();
                }catch(Exception error){Log(error);}
                finally{RunningNativeUndo=false;RunningBlockUndo=false;Busy=busy;dispatcher.Dispose();}
            };
            Action<bool,Action> step=(forward,next)=>{
                try {
                    if(!object.Equals(document,(object)Window().Presentation))throw new InvalidOperationException("문서가 변경되어 실행 취소를 중단했습니다.");
                    RunningNativeUndo=true;
                    try{app.CommandBars.ExecuteMso(forward?"Redo":"Undo");}finally{RunningNativeUndo=false;}
                    // Office applies Undo after this callback returns. Inspect on the
                    // next UI turn, without DoEvents or a nested editing message loop.
                    var settled=new System.Windows.Forms.Timer{Interval=80};
                    settled.Tick+=delegate {
                        settled.Stop();settled.Dispose();
                        try{next();}catch(Exception error){Log(error);Say(error.Message);finish();}
                    };
                    settled.Start();
                }catch(Exception error){Log(error);Say(error.Message);finish();}
            };
            if(!redo) {
                var possible=blockUndoRecords.Where(x=>!x.Undone && BlockKeysExist(x.After) && BlockKeysAbsent(x.Before)).Reverse().ToList();
                step(false,delegate {
                    var record=possible.FirstOrDefault(x=>BlockKeysExist(x.Before) && BlockKeysAbsent(x.After));
                    if(record==null){finish();return;}
                    if(!record.Combine || BlockHash(record.Source)==record.BeforeHash){record.Undone=true;finish();return;}
                    step(false,delegate {
                        if(BlockHash(record.Source)==record.BeforeHash){record.Undone=true;finish();return;}
                        // An unrelated edit intervened. Restore both native entries,
                        // rather than silently undoing someone else's operation.
                        step(true,delegate{step(true,delegate{finish();Say("블록 편집 사이에 다른 작업이 있어 실행 취소를 보류했습니다. 자동 반영을 끈 뒤 기본 실행 취소를 사용하세요.");});});
                    });
                });
            }else {
                var possible=blockUndoRecords.Where(x=>x.Undone && BlockKeysExist(x.Before) && BlockKeysAbsent(x.After)).ToList();
                step(true,delegate {
                    var restored=possible.FirstOrDefault(x=>BlockKeysExist(x.After) && BlockKeysAbsent(x.Before));
                    if(restored!=null){restored.Undone=false;finish();return;}
                    var record=possible.FirstOrDefault(x=>x.Combine && BlockKeysExist(x.Before) && BlockKeysAbsent(x.After) && BlockHash(x.Source)==x.AfterHash);
                    if(record==null){finish();return;}
                    step(true,delegate {
                        if(BlockKeysExist(record.After) && BlockKeysAbsent(record.Before)){record.Undone=false;finish();return;}
                        step(false,delegate{step(false,delegate{finish();Say("연결 블록의 다시 실행 범위가 달라 작업을 보류했습니다.");});});
                    });
                });
            }
        }
    }
}
