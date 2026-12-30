using System;
using System.Collections.Generic;
using System.Xml.Linq;
using System.Linq;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private static readonly XNamespace WordNs="http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        // Only the visible text changes. Word retains the actual list template.
        private static string ListPrefix(dynamic paragraph)
        {
            dynamic format=paragraph.ListFormat;
            int level=format.ListLevelNumber;
            if(level<1 || level>9) return null;
            string indent=new string(' ',4*(level-1));
            int type=format.ListType;
            // HTML lists can be wdListOutlineNumbering even when the
            // individual level is wdListNumberStyleBullet.
            if(type==2 || (type==4 && format.ListTemplate.ListLevels[level].NumberStyle==23))
                return indent+"- ";
            string label=(string)format.ListString;
            if((type==3 || type==4) && label!=null &&
               System.Text.RegularExpressions.Regex.IsMatch(label,@"^(?:[0-9]{1,9}\.){0,8}[0-9]{1,9}[.)]$")) return indent+label+" ";
            if(type==4 && label!=null && System.Text.RegularExpressions.Regex.IsMatch(label,@"^[a-zA-Z][.)]$"))
                return indent+label+" ";
            return null;
        }

        // Character offsets are usable only if Word text, XML and COM agree.
        // Reject fields, hidden text, tracked runs and non-BMP offsets here.
        private static bool CanMapText(XElement[] paragraphs,string text,int length)
        {
            if(paragraphs.Length==0 || text==null || text.Length!=length || text.Any(char.IsSurrogate)) return false;
            int at=0;
            foreach(var p in paragraphs) {
                foreach(var e in p.Elements()) {
                    if(e.Name==WordNs+"pPr" || e.Name==WordNs+"bookmarkStart" || e.Name==WordNs+"bookmarkEnd") continue;
                    if(e.Name!=WordNs+"r") return false;
                    foreach(var child in e.Elements()) {
                        if(child.Name==WordNs+"rPr") continue;
                        if(child.Name!=WordNs+"t") return false;
                        string run=child.Value;
                        if(run.Length>text.Length-at || string.CompareOrdinal(text,at,run,0,run.Length)!=0) return false;
                        at+=run.Length;
                    }
                }
                if(at>=text.Length || text[at++]!='\r') return false;
            }
            return at==text.Length;
        }

        // Duplicate text is safe only when every occurrence has identical plain markup.
        // Include nested runs in the collision check, but never map them as body paragraphs.
        private static Dictionary<string,string> PlainSnapshots(XElement root,bool tracking)
        {
            var result=new Dictionary<string,string>(StringComparer.Ordinal);
            foreach(var p in root.Descendants(WordNs+"p")) {
                string value=string.Concat(p.Descendants().Where(e=>e.Name==WordNs+"t" || e.Name==WordNs+"tab")
                    .Select(t=>t.Name==WordNs+"tab" ? "\t" : t.Value))+"\r";
                bool seen=result.TryGetValue(value,out var prior);
                if(seen && prior==null) continue;
                string markup=p.Parent==root && PlainParagraph(p,value,tracking,true)
                    ? "P:"+p.ToString(SaveOptions.DisableFormatting) : null;
                result[value]=seen && prior!=markup ? null : markup;
            }
            return result;
        }

        private static bool PlainParagraph(XElement p,string value,bool tracking,bool allowList=false)
        {
            // Flatten runs only for the offset check. Keep the original revision XML in the snapshot.
            if(tracking && p.Elements(WordNs+"ins").Any()) {
                p=new XElement(p);
                // numId=0 explicitly cancels numbering inherited from the style.
                p.Elements(WordNs+"pPr").Elements(WordNs+"numPr")
                    .Where(n=>(string)n.Element(WordNs+"numId")?.Attribute(WordNs+"val")=="0").Remove();
                if(p.Descendants(WordNs+"numPr").Any()) return false;
                foreach(var ins in p.Elements(WordNs+"ins").ToList()) {
                    if(ins.Elements().Any(node=>node.Name!=WordNs+"r")) return false;
                    ins.ReplaceWith(ins.Elements().ToArray());
                }
            }
            if(p.Descendants(WordNs+"tab").Any()) {
                p=new XElement(p);
                foreach(var tab in p.Descendants(WordNs+"tab").Where(t=>t.Parent.Name==WordNs+"r").ToList())
                    tab.ReplaceWith(new XElement(WordNs+"t","\t"));
            }
            var kind=ProtectedKind(p);
            return (kind==null || (allowList && kind=="목록")) && CanMapText(new[]{p},value,value.Length);
        }

        private bool MatchesParagraph(int index,dynamic target)
        {
            string xml=SelectionMarkup((string)target.WordOpenXML);
            string expected=paragraphMarkup[index];
            if(expected.StartsWith("P:",StringComparison.Ordinal)) {
                var parts=XElement.Parse(xml,LoadOptions.PreserveWhitespace).Elements(WordNs+"p").Take(2).ToArray();
                return parts.Length==1 && "P:"+parts[0].ToString(SaveOptions.DisableFormatting)==expected &&
                    (listPrefixes[index]==null || ListPrefix(target)==listPrefixes[index]);
            }
            return xml==expected && (listPrefixes[index]==null || ListPrefix(target)==listPrefixes[index]);
        }

        // Word may omit both ends of an enclosing range from selection XML.
        private static List<Tuple<int,int,string>> Boundaries(object selection) =>
            Boundaries(selection,false,out _);

        // Only block edits can preserve endpoints and restrict changes to paragraph text.
        private static List<Tuple<int,int,string>> Boundaries(object selection,bool allowText,out bool scopedText)
        {
            dynamic range=selection, doc=range.Document;
            int start=range.Start, end=range.End;
            var spans=new List<Tuple<int,int,string>>();
            void Add(dynamic scope,string kind)
            {
                if(scope.StoryType!=1) return;
                int left=scope.Start,right=scope.End;
                if(left==right && left>=start && left<end) right++;
                if(left<end && right>start && left<right)
                    spans.Add(Tuple.Create(left,right,kind));
            }
            // Range.Bookmarks includes enclosing and partially overlapping scopes.
            scopedText=false;
            dynamic bookmarks=range.Bookmarks;
            bool hidden=bookmarks.ShowHidden;
            try {
                if(!hidden) bookmarks.ShowHidden=true;
                foreach(dynamic bookmark in bookmarks)
                {
                    string name=bookmark.Name;
                    if(name=="_GoBack") continue;
                    dynamic scope=bookmark.Range;
                    if(allowText && scope.StoryType==1 &&
                       System.Text.RegularExpressions.Regex.IsMatch(name,@"^_(?:Toc|Hlk)[0-9]+$")) {
                        int left=scope.Start,right=scope.End;
                        if(left<end && right>start && right>left) {
                            scopedText=true;
                            spans.Add(Tuple.Create(left,left+1,"책갈피"));
                            spans.Add(Tuple.Create(right-1,right,"책갈피"));
                            continue;
                        }
                    }
                    Add(scope,"책갈피");
                }
            }
            finally { if(!hidden) bookmarks.ShowHidden=false; }
            bool tracking=allowText && doc.TrackRevisions;
            foreach(dynamic revision in range.Revisions) {
                dynamic scope=revision.Range;
                if(tracking && revision.Type==1 && scope.Start>=start && scope.End<=end &&
                   !((string)scope.Text ?? "").Any(char.IsControl)) {
                    scopedText=true;
                    continue;
                }
                Add(scope,"변경 추적");
            }
            foreach(dynamic comment in doc.Comments) Add(comment.Scope,"메모");
            foreach(dynamic control in doc.ContentControls) Add(control.Range,"콘텐츠 컨트롤");
            return spans.OrderBy(b=>b.Item1).ThenByDescending(b=>b.Item2).ToList();
        }

        private static void RequireUnprotected(object range)
        {
            if(Boundaries(range).Count!=0)
                throw new InvalidOperationException("Word 원본 범위 안에서는 변경할 수 없습니다. 범위를 다시 불러오세요.");
        }

        private static bool HasLayoutBreak(string text) =>
            text!=null && (text.IndexOf('\f')>=0 || text.IndexOf('\u000e')>=0);

        // Classify only document content, never style definitions or unrelated package parts.
        private static string ProtectedKind(XElement body)
        {
            XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var names=new HashSet<string>(body.Descendants().Where(e=>e.Name.Namespace==w).Select(e=>e.Name.LocalName));
            if (names.Contains("sdt")) return "콘텐츠 컨트롤";
            if (names.Overlaps(new[]{"ins","del","moveFrom","moveTo","rPrChange","pPrChange"})) return "변경 추적";
            if (names.Overlaps(new[]{"commentRangeStart","commentRangeEnd","commentReference"})) return "메모";
            if (names.Contains("footnoteReference")) return "각주";
            if (names.Contains("endnoteReference")) return "미주";
            if (names.Contains("hyperlink")) return "링크";
            // Word wraps embedded OLE objects in an EMBED field.
            if (names.Contains("object")) return "삽입 개체";
            if (names.Overlaps(new[]{"fldChar","fldSimple","instrText"})) return "필드";
            if (names.Contains("bookmarkStart") || names.Contains("bookmarkEnd")) return "책갈피";

            foreach(var data in body.Descendants(XName.Get("graphicData","http://schemas.openxmlformats.org/drawingml/2006/main")))
            {
                string uri=(string)data.Attribute("uri");
                if(uri=="http://schemas.openxmlformats.org/drawingml/2006/picture") continue;
                if(uri?.EndsWith("/chart",StringComparison.Ordinal)==true) return "차트";
                if(uri?.EndsWith("/diagram",StringComparison.Ordinal)==true) return "SmartArt";
                return "그리기 개체";
            }
            if (names.Overlaps(new[]{"pict","sym","highlight","dstrike","vanish","vertAlign"})) return "특수 서식";
            return names.Contains("numPr") ? "목록" : null;
        }

        private static string SelectionMarkup(string xml) => SelectionMarkup(xml,out _,false);
        private static string SelectionMarkup(string xml,out string kind,bool classify=true)
        {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var package = XDocument.Parse(xml,LoadOptions.PreserveWhitespace);
            var body = package.Descendants(w+"body").Single();
            kind=classify ? ProtectedKind(body) : null;
            body.DescendantsAndSelf().Attributes().Where(a => a.Name.LocalName == "paraId" || a.Name.LocalName == "textId" || a.Name.LocalName.StartsWith("rsid")).Remove();
            // Flat OPC assigns fresh glossary keys to the same placeholder on every export.
            if (body.Descendants(w+"placeholder").Any()) {
                var glossary=package.Descendants(w+"docPart").Where(part=>part.Element(w+"docPartPr")!=null)
                    .ToLookup(part=>(string)part.Element(w+"docPartPr").Element(w+"name")?.Attribute(w+"val"));
                foreach (var key in body.Descendants(w+"placeholder").Elements(w+"docPart").Attributes(w+"val")) {
                    var entry=glossary[key.Value].FirstOrDefault()?.Element(w+"docPartBody");
                    if (entry!=null) key.Value=entry.Value;
                }
            }
            // Word may change a hyperlink target while retaining its relationship ID.
            XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
            var parts = package.Descendants(pkg+"part").ToDictionary(p => (string)p.Attribute(pkg+"name"));
            parts.TryGetValue("/word/_rels/document.xml.rels",out var links);
            var targets = links?.Descendants().Where(el=>el.Attribute("Id")!=null)
                .ToDictionary(el=>(string)el.Attribute("Id"),el=>(string)el.Attribute("Target"));
            XNamespace wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
            body.Descendants().Attributes().Where(a=>a.Name==XName.Get("anchorId","http://schemas.microsoft.com/office/word/2010/wordml") || a.Name==wp14+"anchorId" || a.Name==wp14+"editId").Remove();
            // Word regenerates wp:docPr/@id when exporting legacy floating text boxes.
            // Retain drawing content, layout, names and resolved media relationships.
            XNamespace wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            body.Descendants(wp+"docPr").Attributes("id").Remove();
            // Each WordOpenXML export allocates a new OLE ObjectID. Keep the
            // relationship, payload and ProgID in the comparison.
            body.Descendants(XName.Get("OLEObject","urn:schemas-microsoft-com:office:office"))
                .Attributes("ObjectID").Remove();
            // Resolve package-local IDs: Word can renumber relationships on each export.
            XNamespace r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            // Do not duplicate base64 payloads for every occurrence of a shared picture.
            var media=new Dictionary<string,string>();
            using var digest=System.Security.Cryptography.SHA256.Create();
            foreach (var attr in body.DescendantsAndSelf().Attributes().Where(a=>a.Name.Namespace==r))
            {
                if (targets==null || !targets.TryGetValue(attr.Value,out var target)) continue;
                var uri=new Uri(new Uri("https://package.invalid/word/document.xml"),target);
                parts.TryGetValue(uri.AbsolutePath,out var part);
                var binary=part?.Element(pkg+"binaryData");
                if(binary==null) { attr.Value=target; continue; }
                if(!media.TryGetValue(uri.AbsolutePath,out var fingerprint)) {
                    fingerprint="media:"+Convert.ToBase64String(digest.ComputeHash(Convert.FromBase64String(binary.Value)));
                    media.Add(uri.AbsolutePath,fingerprint);
                }
                attr.Value=fingerprint;
            }
            return body.ToString(SaveOptions.DisableFormatting);
        }
    }
}
