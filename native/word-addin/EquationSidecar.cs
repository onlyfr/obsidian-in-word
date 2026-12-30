using System;
using System.Collections.Generic;
using System.Web.Script.Serialization;
using System.Xml.Linq;
using System.Linq;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private const string SidecarNamespace="urn:obsidian-in-word:sidecar:v1";
        private static Dictionary<string,object> ReadEntries(string xml)
        {
            var root=XElement.Parse(xml);
            if (root.Name!=XName.Get("sidecar",SidecarNamespace))
                throw new InvalidOperationException("Word 원본 보존 데이터의 루트가 올바르지 않습니다.");
            var json=new JavaScriptSerializer {MaxJsonLength=int.MaxValue};
            return json.Deserialize<Dictionary<string,object>>(Uri.UnescapeDataString(root.Value))
                ?? throw new InvalidOperationException("Word 원본 보존 데이터가 비어 있습니다.");
        }
        private static string EntriesXml(Dictionary<string,object> entries)
        {
            var json=new JavaScriptSerializer {MaxJsonLength=int.MaxValue};
            string encoded=System.Net.WebUtility.UrlEncode(json.Serialize(entries)).Replace("+","%20");
            return new XElement(XName.Get("sidecar",SidecarNamespace),encoded).ToString(SaveOptions.DisableFormatting);
        }
        private static void MergeEntry(Dictionary<string,object> entries,KeyValuePair<string,object> item,bool keepExisting)
        {
            if (!(item.Value is Dictionary<string,object> entry) || !(entry.TryGetValue("kind",out var kind) && kind is string)
                || !(entry.TryGetValue("html",out var html) && html is string))
                throw new InvalidOperationException("Word 원본 보존 항목이 손상되었습니다.");
            if(entries.TryGetValue(item.Key,out var stored))
            {
                var old=(Dictionary<string,object>)stored;
                foreach(var key in new[]{"kind","latex","display","inline","renderProfile"})
                {
                    old.TryGetValue(key,out var a);
                    entry.TryGetValue(key,out var b);
                    object fallback=key=="display" || key=="inline" ? (object)false : key=="renderProfile" ? "" : null;
                    if(!Equals(a??fallback,b??fallback))
                        throw new InvalidOperationException("Word 원본 식별자가 충돌합니다: "+item.Key);
                }
                if(keepExisting)return;
            }
            entries[item.Key]=entry;
        }
        // Snapshot the parts before changing the document. Add the complete replacement before deleting old parts.
        private static Action PlanSidecar(dynamic doc,string incoming)
        {
            if(string.IsNullOrEmpty(incoming))return null;
            var entries=new Dictionary<string,object>();
            var parts=new List<object>();
            foreach(dynamic part in doc.CustomXMLParts.SelectByNamespace(SidecarNamespace))
            {
                parts.Add(part);
                foreach(var item in ReadEntries((string)part.XML))MergeEntry(entries,item,false);
            }
            int previousCount=entries.Count;
            foreach(var item in ReadEntries(incoming))MergeEntry(entries,item,true);
            if(parts.Count==1 && previousCount==entries.Count)return null;
            string xml=EntriesXml(entries);
            return ()=>
            {
                doc.CustomXMLParts.Add(xml);
                foreach(dynamic part in parts)part.Delete();
            };
        }
    }
}
