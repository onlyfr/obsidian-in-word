using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace ObsidianInWord.NativePane
{
    // Word resolves HTML classes by style name. Keep the definitions in the
    // destination document so subsequent imports respect the user's edits.
    internal sealed class NoteStyles
    {
        private static readonly int[] Offsets={9,6,4,2,1,0};
        private readonly string body,code;
        private readonly float size;
        public string Css { get; }

        public NoteStyles(Dictionary<string,object> fonts)
        {
            body=(string)fonts["body"];
            code=(string)fonts["code"];
            size=Convert.ToSingle(fonts["sizePt"]);
            if(!(size>=6 && size<=36 && size*2==Math.Floor(size*2)))
                throw new ArgumentException("본문 크기가 올바르지 않습니다.");
            var css=new StringBuilder("<style>");
            foreach(var name in Names()) {
                string id=name.Replace(" ","");
                string selector=name=="Code" ? "span.Oiw"+id : "p.Oiw"+id+",li.Oiw"+id;
                css.Append(selector).Append("{mso-style-name:\"OIW ").Append(name).Append("\";}");
            }
            Css=css.Append("</style>").ToString();
        }

        private static IEnumerable<string> Names()
        {
            yield return "Body";
            for(int i=1;i<=6;i++) yield return "Heading "+i;
            yield return "Quote";
            yield return "Callout";
            yield return "Code Block";
            yield return "Code";
        }

        public void Ensure(dynamic doc)
        {
            dynamic styles=doc.Styles;
            foreach(string name in Names()) {
                string key="OIW "+name;
                int type=name=="Code" ? 2 : 1;
                dynamic existing=null;
                try { existing=styles[key]; }
                catch(COMException ex) when((ex.ErrorCode & 0xffff)==5941) { }
                if(existing!=null) {
                    if(existing.Type!=type) throw new InvalidOperationException(key+" 스타일 종류가 일치하지 않습니다.");
                    continue;
                }
                dynamic style=styles.Add(key,type);
                if(type==2) { style.Font.Name=code; continue; }
                if(name=="Body") {
                    style.BaseStyle=styles[-1];
                    if(body.Length>0) style.Font.Name=body;
                    style.Font.Size=size;
                    continue;
                }
                style.BaseStyle=styles["OIW Body"];
                style.NextParagraphStyle="OIW Body";
                if(name.StartsWith("Heading ")) {
                    int level=name[name.Length-1]-'0';
                    style.ParagraphFormat.OutlineLevel=level;
                    style.ParagraphFormat.KeepWithNext=-1;
                    style.ParagraphFormat.SpaceBefore=8;
                    style.Font.Bold=-1;
                    style.Font.Size=size+Offsets[level-1];
                } else if(name=="Code Block") style.Font.Name=code;
            }
        }
    }
}
