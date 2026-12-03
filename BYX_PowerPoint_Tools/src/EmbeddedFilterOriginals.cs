using System;
using System.IO;
using System.Xml;
using System.Xml.Linq;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        internal const string FilterEmbedded="COREARC_FILTER_EMBEDDED";
        private const string FilterArchiveNamespace="urn:corearc:powerpoint:filter-originals:v1";
        private static XElement ReadArchiveXml(string xml) {
            using(var input=new StringReader(xml))
            using(var reader=XmlReader.Create(input,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=192L*1024*1024}))
                return XDocument.Load(reader).Root;
        }
        private static ImageAsset FindEmbeddedOriginal(object presentation,string hash) {
            if(string.IsNullOrEmpty(hash))return null;
            dynamic doc=presentation,parts=doc.CustomXMLParts.SelectByNamespace(FilterArchiveNamespace);
            for(int i=1;i<=(int)parts.Count;i++) {
                XElement root=ReadArchiveXml((string)parts.Item(i).XML);
                if(root==null || root.Name!=XName.Get("original",FilterArchiveNamespace) || !string.Equals((string)root.Attribute("hash"),hash,StringComparison.OrdinalIgnoreCase))continue;
                var asset=ImageAsset.FromBytes(Convert.FromBase64String(root.Value));
                if(!ContentMatches(hash,asset.Hash))throw new InvalidDataException("PPT 내부 필터 원본의 검증에 실패했습니다. 현재 그림을 유지합니다.");
                return asset;
            }
            return null;
        }
        private static string StoreEmbeddedOriginal(object presentation,ImageAsset asset) {
            if(FindEmbeddedOriginal(presentation,asset.Hash)!=null)return asset.Hash;
            var xml=new XElement(XName.Get("original",FilterArchiveNamespace),new XAttribute("hash",asset.Hash),Convert.ToBase64String(asset.Bytes));
            dynamic doc=presentation;doc.CustomXMLParts.Add(xml.ToString(SaveOptions.DisableFormatting),Type.Missing);
            if(FindEmbeddedOriginal(presentation,asset.Hash)==null)throw new IOException("PPT 내부에 필터 원본을 저장하지 못했습니다.");
            return asset.Hash;
        }
        private static string ExtractEmbeddedOriginal(object presentation,string hash) {
            var asset=FindEmbeddedOriginal(presentation,hash);if(asset==null)return null;
            string file=Path.Combine(Path.GetTempPath(),"corearc-original-"+Guid.NewGuid().ToString("N")+"."+asset.Extension);
            File.WriteAllBytes(file,asset.Bytes);return file;
        }
        private static bool EmbedLegacyFilterOriginal(object presentation,object value,string deck) {
            dynamic shape=value;
            if(!string.IsNullOrEmpty(ReadTag(value,FilterEmbedded)))return false;
            string reference=ReadTag(value,FilterOriginal);if(string.IsNullOrEmpty(reference))return false;
            string file=ImageSource.Resolve(deck,reference);if(file==null || !File.Exists(file))return false;
            string hash=StoreEmbeddedOriginal(presentation,ReadLegacyFilterAsset(file,null));shape.Tags.Add(FilterEmbedded,hash);return true;
        }
        private static ImageAsset ReadLegacyFilterAsset(string file,string expected) {
            if(string.IsNullOrEmpty(expected))expected=Path.GetFileNameWithoutExtension(file);
            var asset=ImageAsset.Read(file);
            if(expected.Length!=64 || !ContentMatches(expected,asset.Hash))throw new InvalidDataException("이전 필터 원본이 달라졌거나 확인되지 않습니다. 현재 그림을 유지합니다.");
            return asset;
        }
    }
}
