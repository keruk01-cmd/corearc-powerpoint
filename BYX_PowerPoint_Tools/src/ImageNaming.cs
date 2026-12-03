using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        private sealed class RenameLink {
            internal object Shape;
            internal string Tag,Before,After;
        }
        internal void RenameImage(string key,string name) {
            name=(name??"").Trim();
            if(name.Length==0 || name.IndexOfAny(Path.GetInvalidFileNameChars())>=0 || name.EndsWith("."))
                throw new ArgumentException("파일 이름에 사용할 수 있는 이름을 입력하세요.");
            key=CurrentImageKey(key);dynamic shape=LiveShape(key);
            if(!string.IsNullOrEmpty(ReadTag((object)shape,ImageSource.LockTag)))throw new InvalidOperationException("완전 잠금을 해제한 뒤 이름을 변경하세요.");
            string deck=Deck((object)Window());
            string source=ReadTag((object)shape,FilterSource);
            if(string.IsNullOrEmpty(source))source=ReadTag((object)shape,ImageSource.SourceTag);
            if(string.IsNullOrEmpty(source)){RenameShape(key,name);return;}
            string oldFile=ImageSource.Resolve(deck,source);
            if(string.IsNullOrEmpty(oldFile) || !File.Exists(oldFile))throw new FileNotFoundException("연결된 원본 파일을 찾을 수 없어 이름 변경을 보류했습니다.",oldFile);
            string extension=Path.GetExtension(oldFile);
            string fileName=name.EndsWith(extension,StringComparison.OrdinalIgnoreCase)?name:name+extension;
            string newFile=Path.Combine(Path.GetDirectoryName(oldFile),fileName);
            if(string.Equals(oldFile,newFile,StringComparison.OrdinalIgnoreCase)){
                if(oldFile!=newFile)throw new InvalidOperationException("대소문자만 바꾸는 파일 이름 변경은 지원하지 않습니다.");
                RenameShape(key,name);return;
            }
            if(File.Exists(newFile) || Directory.Exists(newFile))throw new IOException("같은 이름의 파일이 있어 변경하지 않았습니다.");
            var links=new List<RenameLink>();
            foreach(var entry in LiveEntries(true,false,false).Where(x=>x.Picture)) {
                dynamic target=LiveShape(entry.Key);
                foreach(string tag in new[]{ImageSource.SourceTag,FilterSource}) {
                    string before=ReadTag((object)target,tag);
                    if(string.IsNullOrEmpty(before))continue;
                    string resolved=ImageSource.Resolve(deck,before);
                    if(!string.Equals(resolved,oldFile,StringComparison.OrdinalIgnoreCase))continue;
                    links.Add(new RenameLink{Shape=(object)target,Tag=tag,Before=before,
                        After=ImageSource.Encode(deck,newFile,ImageSource.Decode(before).StartsWith("R|",StringComparison.Ordinal))});
                }
            }
            string oldName=(string)shape.Name;bool moved=false;var changed=new List<RenameLink>();
            app.StartNewUndoEntry();
            try {
                File.Move(oldFile,newFile);moved=true;
                foreach(var link in links){changed.Add(link);((dynamic)link.Shape).Tags.Add(link.Tag,link.After);}
                shape.Name=name;
            }catch(Exception failure) {
                var rollback=new List<Exception>();
                foreach(var link in changed)try{((dynamic)link.Shape).Tags.Add(link.Tag,link.Before);}catch(Exception error){rollback.Add(error);}
                try{shape.Name=oldName;}catch(Exception error){rollback.Add(error);}
                if(moved)try{File.Move(newFile,oldFile);}catch(Exception error){rollback.Add(error);}
                if(rollback.Count>0){rollback.Insert(0,failure);throw new AggregateException("이름 변경 복구가 완료되지 않았습니다. 원본 경로: "+oldFile+" / 변경 경로: "+newFile,rollback);}
                throw;
            }finally{InvalidateLive();}
            Say("원본 파일명과 현재 PPT의 연결 경로를 함께 변경했습니다. PPT를 저장하세요.");
        }
    }
}
