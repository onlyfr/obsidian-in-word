using System;
using System.IO;
using System.Collections.Generic;
using System.Web.Script.Serialization;
using System.Xml.Linq;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ObsidianInWord.Launcher;

namespace ObsidianInWord.NativePane
{
    [ComVisible(true), Guid("B25E7D3B-3658-44AB-9502-71BBD0FBC878"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonActions { [DispId(1)] void OpenEditor(IRibbonControl control); }

    [ComVisible(true), Guid("EA0FD484-E7CD-4CBE-BA43-C3379B613B9C"), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonActions))]
    public sealed class Addin : IOfficeConnection, IRibbonExtensibility, ICustomTaskPaneConsumer, IRibbonActions
    {
        private ICTPFactory factory;
        private readonly System.Collections.Generic.List<CustomTaskPane> panes = new System.Collections.Generic.List<CustomTaskPane>();
        public void CTPFactoryAvailable(ICTPFactory value) { factory = value; }
        public string GetCustomUI(string ribbonId) => "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs><tab idMso='TabHome'><group id='OiwNative' label='Markdown'><button id='OiwNativeEditor' label='네이티브 편집기' imageMso='FileOpen' onAction='OpenEditor'/></group></tab></tabs></ribbon></customUI>";
        public void OpenEditor(IRibbonControl control)
        {
            if (factory == null) return;
            foreach (var existing in panes.ToArray())
            {
                try
                {
                    if (Equals(existing.Window,(object)control.Context)) {
                        // Word can reattach the pane after closing the last document.
                        // The original Window RCW may now point at a deleted document.
                        var editor=(EditorControl)existing.ContentControl;
                        if (editor.OwnsDocument((object)control.Context)) {
                            editor.OwnerWindow=(object)control.Context;
                            existing.Visible=true;
                            return;
                        }
                        panes.Remove(existing);
                        existing.Delete();
                        continue;
                    }
                    if (existing.Window == null) panes.Remove(existing);
                }
                catch (COMException) { panes.Remove(existing); }
            }
            var pane = factory.CreateCTP("ObsidianInWord.NativeEditorControl","Obsidian in Word",(object)control.Context);
            panes.Add(pane);
            ((EditorControl)pane.ContentControl).OwnerWindow = (object)control.Context;
            pane.Width = 380;
            pane.Visible = true;
        }
        public void OnConnection(object app,int mode,object instance,ref Array custom) {}
        public void OnStartupComplete(ref Array custom) {}
        public void OnAddInsUpdate(ref Array custom) {}
        public void OnBeginShutdown(ref Array custom) { panes.Clear(); factory=null; }
        public void OnDisconnection(int mode,ref Array custom) { panes.Clear(); factory=null; }
    }

    [ProgId("ObsidianInWord.NativeEditorControl"), ComVisible(true), Guid("76BB8C3A-746A-4C5D-A9EC-6066B73F4C8A"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed partial class EditorControl : UserControl
    {
        internal object OwnerWindow { private get; set; }
        internal bool OwnsDocument(dynamic window)
        {
            try { return OwnerWindow!=null && Equals((object)((dynamic)OwnerWindow).Document,(object)window.Document); }
            catch(COMException) { return false; }
        }
        private bool started;
        private readonly Button read = new Button {Text="선택한 문단 읽기", AutoSize=true, Enabled=false};
        private readonly Button apply = new Button {Text="수정한 셀 적용", AutoSize=true, Enabled=false};
        private readonly Button insert = new Button {Text="새로 삽입",AutoSize=true,Enabled=false};
        private string appliedXml;
        private int appliedStart,appliedEnd;
        // Only the most recent full-body read, held in the owning pane and never persisted.
        private string fullBodyPackage;
        private object fullBodyDocument;
        private string originalXml;
        private int originalStart, originalEnd;
        private int caretPosition=-1;
        private readonly Button partial = new Button {Text="한 문단만 적용",AutoSize=true,Visible=false};
        private object[] trackedParagraphs;
        private string[] paragraphMarkup;
        private string[] listPrefixes;
        private static readonly XNamespace WordNs="http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        // Only the visible text changes. Word retains the actual list template.
        private static string ListPrefix(dynamic paragraph)
        {
            dynamic format=paragraph.ListFormat;
            if(format.ListLevelNumber!=1) return null;
            int type=format.ListType;
            if(type==2) return "- ";
            string label=(string)format.ListString;
            if((type==3 || type==4) && label!=null &&
               System.Text.RegularExpressions.Regex.IsMatch(label,@"^[0-9]{1,9}[.)]$")) return label+" ";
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
        private static readonly Lazy<Dictionary<string,string>> Messages = new Lazy<Dictionary<string,string>>(() => {
            using var stream=typeof(EditorControl).Assembly.GetManifestResourceStream("Oiw.Messages");
            using var reader=new StreamReader(stream);
            return new JavaScriptSerializer().Deserialize<Dictionary<string,string>>(reader.ReadToEnd());
        });
        private bool english;
        private string Ui(string label) =>
            english && Messages.Value.TryGetValue(label,out var text) ? text : label;
        private void UpdateButtons(bool dark)
        {
            actions.BackColor=dark ? System.Drawing.Color.FromArgb(32,37,48) : System.Drawing.Color.White;
            read.Text = Ui("불러오기");
            insert.Text = Ui("새로 삽입");
            partial.Text = Ui("한 문단만 적용");
            apply.Text = Ui("적용");
            foreach (var button in new[] { read, apply, insert, partial })
            {
                button.FlatStyle = FlatStyle.Flat;
                button.FlatAppearance.BorderSize = 0;
                button.BackColor = button == read ? System.Drawing.Color.FromArgb(50,92,197)
                    : dark ? System.Drawing.Color.FromArgb(40,47,61) : System.Drawing.Color.FromArgb(245,247,251);
                button.ForeColor = button == read || dark ? System.Drawing.Color.White : System.Drawing.Color.FromArgb(32,42,59);
                button.Padding = new Padding(5,2,5,2);
                button.Margin = new Padding(2);
                button.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            }
        }
        private bool pickingFolder;
        private bool darkTheme;
        private bool textSelection=true;
        private Tuple<int,int,string>[] blocks;
        private Tuple<int,int>[] anchors;
        private string[] plainPieces;
        private string readId;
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
            foreach (var attr in body.DescendantsAndSelf().Attributes().Where(a=>a.Name.Namespace==r))
            {
                if (targets==null || !targets.TryGetValue(attr.Value,out var target)) continue;
                var uri=new Uri(new Uri("https://package.invalid/word/document.xml"),target);
                parts.TryGetValue(uri.AbsolutePath,out var part);
                attr.Value=part?.Element(pkg+"binaryData")?.Value ?? target;
            }
            return body.ToString(SaveOptions.DisableFormatting);
        }
        // Preserve the Word formatting of unchanged characters, even inside the edited paragraph.
        private static void ReplaceChangedText(dynamic target,string replacement)
        {
            string old=(string)target.Text ?? "";
            if(old==replacement)return;
            int prefix=0,suffix=0,common=Math.Min(old.Length,replacement.Length);
            while(prefix<common && old[prefix]==replacement[prefix])prefix++;
            if(prefix>0 && char.IsHighSurrogate(old[prefix-1]))prefix--;
            while(suffix<common-prefix && old[old.Length-1-suffix]==replacement[replacement.Length-1-suffix])suffix++;
            if(suffix>0 && char.IsLowSurrogate(old[old.Length-suffix]))suffix--;
            int start=target.Start,end=target.End;
            target.SetRange(start+prefix,end-suffix);
            if(((string)target.Text ?? "")!=old.Substring(prefix,old.Length-prefix-suffix))
                throw new InvalidOperationException("Word 텍스트 경계를 확인할 수 없습니다. 선택 영역을 다시 읽으세요.");
            target.Text=replacement.Substring(prefix,replacement.Length-prefix-suffix);
        }
        private readonly string unsavedKey=Guid.NewGuid().ToString("N");
        private string DraftKey(dynamic document)
        {
            if (string.IsNullOrEmpty((string)document.Path)) return "session-"+unsavedKey;
            using (var hash=System.Security.Cryptography.SHA256.Create())
                return Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes((string)document.FullName)));
        }

        private bool applying;
        private readonly FlowLayoutPanel actions=new FlowLayoutPanel {
            Dock=DockStyle.Top, AutoSize=true, AutoSizeMode=AutoSizeMode.GrowAndShrink,
            WrapContents=true, Padding=new Padding(4,2,4,2)
        };
        public EditorControl()
        {
            actions.Controls.AddRange(new Control[]{read,apply,insert,partial});
            Controls.Add(actions);
            UpdateButtons(false);
        }
        // Read at apply time, including direct paste and insertion without a prior read.
        private static object MathFont(dynamic range)
        {
            try {
                dynamic font=range.Font;
                int rgb=(int)font.Color;
                string color=rgb==-16777216 ? "#000000" : rgb>=0 && rgb<=0xffffff && rgb!=9999999 ?
                    string.Format("#{0:x2}{1:x2}{2:x2}",rgb&255,(rgb>>8)&255,(rgb>>16)&255) : null;
                return new {size=(double)font.Size,color,name=(string)font.Name};
            } catch (System.Runtime.InteropServices.COMException) { return null; }
        }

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
        private static readonly string AttachmentConfig=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ObsidianInWord","attachments.txt");
        private static string AttachmentFolder() => File.Exists(AttachmentConfig) ? File.ReadAllText(AttachmentConfig) : "";

        private static string AttachmentPath(string folder,string name)
        {
            if (string.IsNullOrWhiteSpace(folder) || string.IsNullOrEmpty(name) ||
                !System.Text.RegularExpressions.Regex.IsMatch(name,@"\.(png|jpe?g|gif|bmp|tiff?)\z",System.Text.RegularExpressions.RegexOptions.IgnoreCase)) return null;
            // Only follow explicit segments below the configured folder. Never search
            // for another file with the same basename or cross a junction/symlink.
            try {
                var path=folder;
                foreach(string segment in name.Split('/')) {
                    if(segment.Length==0 || segment.EndsWith(".",StringComparison.Ordinal) ||
                       segment.EndsWith(" ",StringComparison.Ordinal) ||
                       segment.IndexOfAny(Path.GetInvalidFileNameChars())>=0 ||
                       System.Text.RegularExpressions.Regex.IsMatch(segment,@"^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)",System.Text.RegularExpressions.RegexOptions.IgnoreCase))
                        return null;
                    path=Path.Combine(path,segment);
                    if((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0) return null;
                }
                return File.Exists(path) ? path : null;
            } catch (Exception e) when (e is IOException || e is UnauthorizedAccessException ||
                                         e is ArgumentException || e is NotSupportedException) { return null; }
        }

        private static bool InsertPicture(dynamic doc,dynamic target,string folder,RenderItem item)
        {
            var path=AttachmentPath(folder,item.file);
            if (path==null) return false;
            bool standalone=((string)target.Paragraphs[1].Range.Text).Trim(' ','\r','\a','\t')==item.marker;
            dynamic anchor=target.Duplicate;
            dynamic picture;
            try { picture=doc.InlineShapes.AddPicture(path,false,true,anchor); }
            catch (COMException) { return false; }

            dynamic pictureRange=picture.Range;
            dynamic paragraph=pictureRange.Paragraphs[1];
            dynamic remaining=paragraph.Range.Duplicate;
            remaining.Find.ClearFormatting();
            if ((bool)remaining.Find.Execute(item.marker,true,false,false,false,false,true,0))
                remaining.Text="";
            picture.AlternativeText="owb:attachment:"+item.source;
            dynamic page=pictureRange.PageSetup;
            float available=(float)page.PageWidth-(float)page.LeftMargin-(float)page.RightMargin;
            dynamic tables=pictureRange.Tables;
            if (tables.Count>0 && !(bool)tables[1].AllowAutoFit) available=Math.Min(available,(float)pictureRange.Cells[1].Width-12);
            int width=item.width.Value,height=item.height.Value;
            float requested=width>0 ? width*0.75f : (float)picture.Width;
            picture.LockAspectRatio=-1;
            picture.Width=Math.Max(1f,Math.Min(available,requested));
            if (width>0 && height>0) {
                picture.LockAspectRatio=0;
                picture.Height=Math.Min(1584f,(float)picture.Width*height/width);
            }
            string align=item.align;
            if (align!="" && standalone)
                paragraph.Alignment=align=="center" ? 1 : align=="right" ? 2 : 0;
            return true;
        }

        // Selecting the whole imported range expands headings. Collapse only after restoring selection.
        private static void CollapseNotes(dynamic window,List<dynamic> folds)
        {
            if (folds.Count==0) return;
            window.Selection.Collapse(1);
            foreach (dynamic heading in folds) heading.Paragraphs[1].CollapsedState=true;
        }

        private int InsertRich(dynamic window,dynamic range,RichReply change,List<dynamic> folds)
        {
            int missing=0;
            string folder=AttachmentFolder();
            string file=Path.Combine(Path.GetTempPath(),"oiw-"+Guid.NewGuid().ToString("N")+".html");
            try
            {
                // Word discards sizes matching its HTML heading defaults (e.g. H5 at 10pt).
                // Use a CSS baseline outside all presets so inline sizes survive import.
                var fonts=change.fonts;
                var mode=fonts.style;
                var styles=mode=="dedicated" ? new NoteStyles(fonts) : null;
                string headingBase=styles?.Css ?? (mode=="document" ? "" : "<style>h1,h2,h3,h4,h5,h6{font-size:1pt}</style>");
                File.WriteAllText(file,"<html><head><meta charset='utf-8'>"+headingBase+"</head><body>"+change.html+"</body></html>",new System.Text.UTF8Encoding(true));
                dynamic doc=window.Document;
                Action saveSidecar=PlanSidecar(doc,change.sidecar);
                int start=range.Start,stop=range.End,tail=doc.Content.End-stop;
                // InsertFile supplies its own final paragraph mark. A selection that stops
                // just before the existing mark must not gain an empty paragraph per edit.
                bool preserveTerminator=tail>0 && stop>start &&
                    (string)doc.Range(stop,stop+1).Text=="\r" &&
                    (string)doc.Range(stop-1,stop).Text!="\r" &&
                    (change.html).TrimEnd().EndsWith("</p>",StringComparison.OrdinalIgnoreCase);
                var items=change.objects;
                var equations=items.Where(EquationBatch.IsEquation).ToArray();
                string batch=null;
                if(equations.Length>=24 && !doc.TrackRevisions && range.Tables.Count==0) {
                    dynamic scratch=window.Application.Documents.Add(Visible:false);
                    try {
                        // Word omits explicit sizes equal to the scratch Normal style
                        // when exporting XML. Match the destination before importing.
                        scratch.Styles[-1].Font.Size=doc.Styles[-1].Font.Size;
                        scratch.Range(0,0).InsertFile(file);
                        dynamic imported=scratch.Range(0,scratch.Content.End-1);
                        batch=EquationBatch.Prepare((string)imported.WordOpenXML,equations);
                    } finally { scratch.Close(0); }
                }
                if(batch==null) EquationBatch.ExpandReferences(items);
                dynamic undo=window.Application.UndoRecord;
                undo.StartCustomRecord(Ui("Markdown 전체 적용"));
                try
                {
                    styles?.Ensure(doc);
                    if(batch==null) range.InsertFile(file);
                    else {
                        range.InsertXML(batch);
                        items=items.Where(item=>!EquationBatch.IsEquation(item)).ToArray();
                    }
                    // No Word edits during the forward scan. All replacements run in reverse.
                    int nextMarker=start, searchEnd=items.Length==0 ? start : (int)doc.Content.End-tail;
                    var locations=new List<Tuple<int,int,RenderItem>>();
                    foreach (var item in items)
                    {
                        dynamic search=doc.Range(nextMarker,searchEnd);
                        dynamic find=search.Find;
                        find.ClearFormatting();
                        if (!(bool)find.Execute(item.marker,true,false,false,false,false,true,0))
                            throw new InvalidOperationException("삽입할 개체 위치를 찾지 못했습니다.");
                        nextMarker=search.End;
                        locations.Add(Tuple.Create((int)search.Start,nextMarker,item));
                    }
                    // Later references are inserted first. Resolve fields once the
                    // original footnote exists and Word has assigned all numbers.
                    var noteTargets=new Dictionary<string,string>();
                    var noteFields=new List<dynamic>();
                    foreach (var location in locations.AsEnumerable().Reverse())
                    {
                        int at=location.Item1,count=location.Item2-at;
                        var item=location.Item3;
                        if (item.fold is string fold) {
                            dynamic marker=doc.Range(at,location.Item2);
                            dynamic heading=marker.Paragraphs[1];
                            marker.Delete();
                            heading.OutlineLevel=9;
                            if ((string)fold=="end") {
                                heading.Range.Font.Size=1;
                                heading.SpaceAfter=0;
                                heading.SpaceBefore=0;
                            } else {
                                heading.Range.ParagraphFormat.CollapsedByDefault=(string)fold=="-" ? -1 : 0;
                                if ((string)fold=="-") folds.Add(heading.Range.Duplicate);
                            }
                            continue;
                        }
                        if (item.noteRef is string firstNote) {
                            string key=(string)firstNote;
                            if(!noteTargets.TryGetValue(key,out var bookmark))
                                noteTargets[key]=bookmark="_Oiw"+Guid.NewGuid().ToString("N");
                            dynamic field=doc.Fields.Add(doc.Range(at,location.Item2),-1,
                                "NOTEREF "+bookmark+@" \f \h",false);
                            noteFields.Add(field);
                            continue;
                        }
                        if (item.footnote is string note) {
                            doc.Range(at,location.Item2).Delete();
                            string text=((string)note).Replace("\n\n","\r").Replace("\n","\v");
                            dynamic added=doc.Footnotes.Add(doc.Range(at,at));
                            added.Range.Text=text;
                            if(noteTargets.TryGetValue(item.marker,out var targetName))
                                doc.Bookmarks.Add(targetName,added.Reference);
                            continue;
                        }
                        if (item.file!=null) {
                            dynamic target=doc.Range(at,location.Item2);
                            if (!InsertPicture(doc,target,folder,item)) {
                                target.Text=item.source;
                                missing++;
                            }
                            continue;
                        }
                        int oldLength=doc.Content.End;
                        bool standalone=(at==0 || (string)doc.Range(at-1,at).Text=="\r") &&
                            (string)doc.Range(location.Item2,location.Item2+1).Text=="\r";
                        // InsertXML imports an entire paragraph, including its list properties.
                        dynamic equationRange=doc.Range(at,location.Item2);
                        dynamic list=equationRange.ListFormat;
                        int level=list.ListType==0 ? 0 : list.ListLevelNumber;
                        dynamic template=level==0 ? null : list.ListTemplate;
                        // A standalone equation imports its own paragraph properties.
                        // Keep the marker's alignment local to that paragraph.
                        int alignment=standalone ? equationRange.ParagraphFormat.Alignment : -1;
                        equationRange.InsertXML(item.xml);
                        if (alignment>=0 && alignment!=9999999)
                            doc.Range(at,at+1).ParagraphFormat.Alignment=alignment;
                        int end=at+doc.Content.End-oldLength+count;
                        // Word requires the paragraph mark immediately before a table.
                        if ((!standalone || level!=0) && end>at && (string)doc.Range(end-1,end).Text=="\r" &&
                            doc.Range(end,end).Tables.Count==0) doc.Range(end-1,end).Delete();
                        if (level!=0) {
                            dynamic result=doc.Range(at,at+1).ListFormat;
                            if (result.ListType==0)
                                result.ApplyListTemplateWithLevel(template,true,2,1,level);
                        }

                    }
                    foreach(dynamic field in noteFields)
                        if(!(bool)field.Update())
                            throw new InvalidOperationException("각주 상호 참조를 갱신할 수 없습니다.");
                    if (preserveTerminator) {
                        int limit=doc.Content.End-tail;
                        if (limit>start && (string)doc.Range(limit-1,limit+1).Text=="\r\r" &&
                            doc.Range(limit-1,limit).Tables.Count==0)
                            doc.Range(limit-1,limit).Delete();
                    }
                    saveSidecar?.Invoke();
                }
                finally { undo.EndCustomRecord(); }
            }
            finally { if(File.Exists(file))File.Delete(file); }
            return missing;
        }
        private void ReadSelection(CoreWebView2 core)
        {
            if (core.Source != EditorUrl) return;
            object result;
            try
            {
                dynamic window = OwnerWindow;
                dynamic doc=window.Document;
                dynamic range = window.Selection.Range.Duplicate;
                int caret=-1;
                if (range.Start==range.End && range.StoryType==1 && range.Tables.Count==0)
                {
                    caret=range.Start;
                    range=range.Paragraphs[1].Range.Duplicate;
                    if (range.InlineShapes.Count>0 || range.OMaths.Count>0 || range.Fields.Count>0)
                        throw new InvalidOperationException("개체가 있는 문단은 범위를 선택하세요.");
                    if (((string)range.Text ?? "").EndsWith("\r")) range.MoveEnd(1,-1);
                }
                int selectionStart=range.Start, selectionEnd=range.End;
                if (selectionEnd-selectionStart > 200000)
                    throw new InvalidOperationException("한 번에 200,000자까지 읽을 수 있습니다. 선택 영역을 줄이세요.");
                if (selectionStart == selectionEnd || range.StoryType != 1)
                    throw new InvalidOperationException("본문에서 일반 문단의 텍스트를 선택하세요.");
                bool wholeTable = false;
                bool blockMode=false;
                blocks=null;
                var tableEnds=new Dictionary<int,int>();
                dynamic selectedTables=range.Tables;
                if (selectedTables.Count > 0)
                {
                    if (selectedTables[1].NestingLevel>1) throw new InvalidOperationException("중첩 표는 Word에서 편집하세요. 주변 셀을 수정하려면 바깥 표 전체를 선택하세요.");
                    dynamic table=selectedTables[1].Range;
                    wholeTable=selectionStart==table.Start && selectionEnd==table.End;
                    tableEnds[table.Start]=table.End;
                    if(!wholeTable)
                    {
                        foreach(dynamic t in selectedTables) {
                            dynamic tr=t.Range;
                            int left=tr.Start,right=tr.End;
                            if(selectionStart>left || selectionEnd<right)
                                throw new InvalidOperationException("표 안을 읽으려면 표 전체를 선택하세요.");
                            tableEnds[left]=right;
                        }
                        blockMode=true;
                    }
                }
                var boundaries=Boundaries((object)range,!wholeTable,out bool scopedText);
                blockMode |= scopedText;
                if(boundaries.Count>0) { wholeTable=false; blockMode=true; }
                var shapePositions=new System.Collections.Generic.SortedSet<int>();
                if(!wholeTable)
                {
                    foreach(dynamic shape in doc.Shapes)
                    {
                        dynamic anchor=shape.Anchor;
                        int position=anchor.Start;
                        if(anchor.StoryType==1 && position>=selectionStart && position<selectionEnd)
                            shapePositions.Add(position);
                    }
                    blockMode |= shapePositions.Count>0;
                }
                string xml = range.WordOpenXML;
                if (xml.Length > 8000000) throw new InvalidOperationException("선택 영역의 데이터가 너무 큽니다.");
                string snapshot=SelectionMarkup(xml,out var selectionKind,!wholeTable);
                bool special=selectionKind!=null;
                bool hasLists=!wholeTable && range.ListParagraphs.Count>0;
                blockMode |= special || hasLists;
                trackedParagraphs=null;
                paragraphMarkup=null;
                string text=range.Text;
                // Word exposes page/section and column breaks as control characters.
                // Keep the containing paragraph intact when editing neighboring text.
                bool hasBreaks=!wholeTable && HasLayoutBreak(text);
                blockMode |= hasBreaks;
                bool mapped=false;
                object[] blockData=null;
                if(blockMode)
                {
                    var spans=new System.Collections.Generic.List<Tuple<int,int,string>>();
                    var snapshots=new List<string>();
                    var prefixes=new Dictionary<int,string>();
                    var editable=new Dictionary<int,object>();
                    // A table, wrapper or clipped run falls back to Word ranges.
                    var root=XElement.Parse(snapshot,LoadOptions.PreserveWhitespace);
                    var flat=root.Elements().All(e=>e.Name==WordNs+"p" || e.Name==WordNs+"sectPr")
                        ? root.Elements(WordNs+"p").ToArray() : Array.Empty<XElement>();
                    mapped=!hasBreaks && !hasLists && shapePositions.Count==0 && range.Fields.Count==0 &&
                        range.InlineShapes.Count==0 && range.OMaths.Count==0 && range.Tables.Count==0 &&
                        CanMapText(flat,text,selectionEnd-selectionStart);
                    bool tracking=doc.TrackRevisions;
                    var plainSnapshots=!mapped && selectionStart==0 &&
                        selectionEnd==doc.Content.End && root.Elements().Take(64).Count()==64
                        ? PlainSnapshots(root,tracking) : null;
                    int ordinal=0;
                    bool hasPictures=range.InlineShapes.Count!=0, hasMath=range.OMaths.Count!=0, hasFields=range.Fields.Count!=0;
                    int boundaryIndex=0, coveredUntil=-1;
                    // Join only when a scope crosses the break, never just for adjacency.
                    bool Preserve(int left,int right,string fallback)
                    {
                        bool join=left<coveredUntil;
                        string kind=join ? spans[spans.Count-1].Item3 : null;
                        while(boundaryIndex<boundaries.Count && boundaries[boundaryIndex].Item1<right)
                        {
                            var scope=boundaries[boundaryIndex++];
                            kind=kind ?? scope.Item3;
                            coveredUntil=Math.Max(coveredUntil,scope.Item2);
                        }
                        kind=kind ?? fallback;
                        if(kind==null) return false;
                        if(join) spans[spans.Count-1]=Tuple.Create(spans[spans.Count-1].Item1,right,kind);
                        else { spans.Add(Tuple.Create(left,right,kind)); snapshots.Add(null); }
                        return true;
                    }
                    int at=selectionStart;
                    while(at<selectionEnd)
                    {
                        if(mapped) {
                            var paragraph=flat[ordinal++];
                            int limit=selectionStart+text.IndexOf('\r',at-selectionStart)+1;
                            if(!Preserve(at,limit,null)) {
                                string protection=ProtectedKind(paragraph);
                                spans.Add(Tuple.Create(at,limit,protection));
                                snapshots.Add(protection==null ? "P:"+paragraph.ToString(SaveOptions.DisableFormatting) : null);
                            }
                            at=limit;
                            continue;
                        }
                        // Reuse the table bounds validated above instead of querying Tables at every cursor.
                        if(tableEnds.TryGetValue(at,out int tableEnd) && tableEnd>at) {
                            Preserve(at,tableEnd,"표");
                            at=tableEnd;
                            continue;
                        }
                        dynamic cursor=doc.Range(at,at);
                        dynamic para=cursor.Paragraphs[1].Range;
                        int paraEnd=para.End;
                        int end=Math.Min(selectionEnd,paraEnd);
                        if(end<=at)throw new InvalidOperationException("문단 경계를 확인할 수 없습니다.");
                        if(Preserve(at,end,null)) { at=end; continue; }
                        bool complete=at==para.Start && end==paraEnd;
                        dynamic p=complete ? para : doc.Range(at,end);
                        string paragraphText=(string)p.Text ?? "";
                        string kind=shapePositions.GetViewBetween(at,end-1).Any() ? "부동 개체 문단" : null;
                        bool hasObjects=(hasPictures && p.InlineShapes.Count>0) ||
                            (hasMath && p.OMaths.Count>0) || (hasFields && p.Fields.Count>0);
                        string markup=null;
                        if(plainSnapshots!=null && kind==null && !hasObjects && complete) {
                            if(paragraphText.Length==end-at) plainSnapshots.TryGetValue(paragraphText,out markup);
                        }
                        if(markup==null && kind==null && (special || !hasObjects))
                            markup=SelectionMarkup((string)p.WordOpenXML,out kind,true);
                        if(kind=="변경 추적" && tracking && !hasObjects && complete) {
                            var parts=XElement.Parse(markup,LoadOptions.PreserveWhitespace).Elements(WordNs+"p").ToArray();
                            if(parts.Length==1 && paragraphText.Length==end-at && PlainParagraph(parts[0],paragraphText,true))
                                kind=null;
                        }
                        if((kind==null && hasLists) || kind=="목록") {
                            if(para.ListFormat.ListType!=0) {
                                string prefix=ListPrefix(para);
                                string value=paragraphText.TrimEnd('\r');
                                if(prefix!=null && !hasObjects && at==para.Start && end>=paraEnd-1 &&
                                   !string.IsNullOrWhiteSpace(value) && !value.Any(char.IsControl)) {
                                    prefixes[spans.Count]=prefix;
                                    kind=null;
                                } else kind="목록";
                            }
                        }
                        if(kind==null && hasBreaks && HasLayoutBreak(paragraphText))
                            kind="구역·단·페이지 나누기";
                        if(kind==null && hasObjects)
                            kind="개체 문단";
                        if(kind==null) editable.Add(at,(object)p);
                        snapshots.Add(kind==null ? markup : null);
                        spans.Add(Tuple.Create(at,end,kind));at=end;
                    }
                    blocks=spans.ToArray();
                    listPrefixes=new string[blocks.Length];
                    foreach(var pair in prefixes) listPrefixes[pair.Key]=pair.Value;
                    // Keep live Word ranges for partial edits. Reuse the exact range already read.
                    trackedParagraphs=blocks.Select(b=>b.Item3!=null ? null :
                        editable.TryGetValue(b.Item1,out var cached) ? cached : (object)doc.Range(b.Item1,b.Item2)).ToArray();
                    paragraphMarkup=snapshots.ToArray();

                }
                string pictureAlt = null;
                if (!wholeTable && !blockMode && range.InlineShapes.Count == 1)
                {
                    dynamic picture = range.InlineShapes[1];
                    if (picture.Type == 3 && range.Start == picture.Range.Start && range.End == picture.Range.End)
                        pictureAlt = picture.AlternativeText ?? "";
                }

                var objects = new System.Collections.Generic.List<object>();
                var sidecars = new System.Collections.Generic.List<string>();
                if (!wholeTable && (range.InlineShapes.Count > 0 || range.OMaths.Count > 0))
                {
                    var mathIds=new HashSet<string>();
                    foreach (dynamic shape in range.InlineShapes)
                    {
                        string alt = shape.Type == 3 ? (string)shape.AlternativeText : "";
                        if(alt.StartsWith("owb:math:",StringComparison.Ordinal) && alt.Length>=17) mathIds.Add(alt.Substring(9,8));
                        dynamic imageRange=shape.Range;
                        objects.Add(new {start=(int)imageRange.Start,end=(int)imageRange.End,alt});
                    }
                    foreach (dynamic math in range.OMaths)
                    {
                        dynamic mathRange=math.Range;
                        objects.Add(new {start=(int)mathRange.Start,end=(int)mathRange.End,math=true});
                    }
                    if (mathIds.Count>0)
                    {
                        var selected=new Dictionary<string,object>();
                        foreach(dynamic part in range.Document.CustomXMLParts.SelectByNamespace(SidecarNamespace))
                            foreach(var item in ReadEntries((string)part.XML))
                                if(mathIds.Contains(item.Key))MergeEntry(selected,item,false);
                        // Reading Markdown needs identity and LaTeX, not the cached PNG bytes.
                        foreach(Dictionary<string,object> entry in selected.Values)entry.Remove("png");
                        string payload=EntriesXml(selected);
                        if(payload.Length>4000000)throw new InvalidOperationException("선택한 수식 원본 데이터가 너무 큽니다.");
                        sidecars.Add(payload);
                    }
                }
                if(blockMode)
                {
                    var descriptions=new List<object>();
                    var ordered=objects.Cast<dynamic>().OrderBy(o=>(int)o.start).ToArray();
                    int next=0;
                    for(int index=0;index<blocks.Length;index++)
                    {
                        var block=blocks[index];
                        while(next<ordered.Length && ordered[next].start<block.Item1)next++;
                        int first=next;
                        while(next<ordered.Length && ordered[next].start<block.Item2)next++;
                        if(mapped) {
                            descriptions.Add(new {kind=block.Item3,text=text.Substring(block.Item1-selectionStart,block.Item2-block.Item1),start=block.Item1});
                            continue;
                        }
                        dynamic part=trackedParagraphs[index] ?? (object)doc.Range(block.Item1,block.Item2);
                        bool preview=block.Item3=="개체 문단" && first<next && part.Fields.Count==0;
                        descriptions.Add(new {kind=block.Item3,prefix=listPrefixes[index],text=(string)part.Text,start=block.Item1,
                            xml=preview ? XDocument.Parse((string)part.WordOpenXML)
                                .Descendants(XName.Get("body","http://schemas.openxmlformats.org/wordprocessingml/2006/main"))
                                .Single().ToString(SaveOptions.DisableFormatting) : null,
                            objects=preview ? new ArraySegment<object>(ordered,first,next-first).ToArray() : null});
                    }
                    blockData=descriptions.ToArray();
                }
                anchors=blockMode ? Array.Empty<Tuple<int,int>>() : objects.Cast<dynamic>().Select(o=>Tuple.Create((int)o.start,(int)o.end)).OrderBy(o=>o.Item1).ToArray();
                plainPieces=anchors.Length==0 ? Array.Empty<string>() : Enumerable.Range(0,anchors.Length+1).Select(j=>{
                    int left=j==0 ? selectionStart : anchors[j-1].Item2;
                    int right=j==anchors.Length ? selectionEnd : anchors[j].Item1;
                    return right>=left ? (string)doc.Range(left,right).Text ?? "" : "";
                }).ToArray();
                textSelection = !wholeTable && (pictureAlt==null || pictureAlt.StartsWith("owb:math:"));
                caretPosition=caret;
                originalEnd = range.End;
                originalXml = wholeTable || textSelection ? snapshot : null;
                bool fullBody=caret<0 && selectionStart==0 && selectionEnd==doc.Content.End;
                fullBodyPackage=fullBody ? xml : null;
                fullBodyDocument=fullBody ? (object)doc : null;
                readId = Guid.NewGuid().ToString();
                originalStart = range.Start;
                UpdateButtons(darkTheme);
                partial.Enabled=true;
                partial.Visible=blocks!=null;
                apply.Enabled=true;
                appliedXml=null;
                result = new {documentName=(string)doc.Name,caretOffset=caret<0 ? -1 : caret-selectionStart,draftKey=DraftKey(doc),blockData,kind="selection", text, xml=blockMode ? null : xml, wholeTable, readId, pictureAlt, objects, sidecars, start=(int)range.Start};
            }
            catch (Exception error)
            {
                // A failed read may already have reset the block or anchor map.
                // Reject the old draft even when Word still has the same selection.
                readId=Guid.NewGuid().ToString();
                fullBodyPackage=null;
                fullBodyDocument=null;
                appliedXml=null;
                trackedParagraphs=null;
                originalXml=null;
                apply.Enabled=true;
                partial.Visible=false;
                result=new {kind="read-error", message=error.Message};
            }
            core.PostWebMessageAsJson(new System.Web.Script.Serialization.JavaScriptSerializer {MaxJsonLength=24000000}.Serialize(result));
        }
        protected override async void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (started) return;
            started = true;
            try
            {
                var folder = Path.Combine(Path.GetDirectoryName(typeof(EditorControl).Assembly.Location),"editor");
                var profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ObsidianInWord","NativeWebView2");
                var web = new WebView2 {Dock=DockStyle.Fill,CreationProperties=new CoreWebView2CreationProperties {UserDataFolder=profile}};
                Controls.Add(web);
                // WinForms docks in reverse z-order. Reserve every visible top button before filling the remainder.
                web.BringToFront();
                await web.EnsureCoreWebView2Async();
                if (IsDisposed || web.IsDisposed) return;
                var core = web.CoreWebView2;
                core.Settings.AreHostObjectsAllowed=false;
                core.Settings.IsWebMessageEnabled=true;
                core.WebMessageReceived += (_,args) => {
                    if (args.Source!=EditorUrl) return;
                    string message;
                    try { message=args.TryGetWebMessageAsString(); } catch (ArgumentException) { return; }
                    if(message.StartsWith("apply:",StringComparison.Ordinal)) return;
                    if (message=="fonts:get") {
                        using (var fonts=new System.Drawing.Text.InstalledFontCollection()) {
                            var names=fonts.Families.Select(f=>f.Name).Distinct().OrderBy(n=>n).ToArray();
                            core.PostWebMessageAsJson(new JavaScriptSerializer().Serialize(new {kind="fonts",names}));
                        }
                        return;
                    }
                    if (message=="attachments:get" || message=="attachments:pick" || message=="attachments:clear") {
                        // Return from the WebView2 callback before opening the modal Office dialog.
                        BeginInvoke(new Action(() => {
                            if (IsDisposed || web.IsDisposed) return;
                            try {
                                if (message=="attachments:pick") {
                                    if (pickingFolder) return;
                                    dynamic window=OwnerWindow;
                                    dynamic picker=window.Application.FileDialog(4); // msoFileDialogFolderPicker
                                    pickingFolder=true;
                                    try {
                                        picker.Title=Ui("첨부파일 폴더 선택");
                                        picker.ButtonName=Ui("폴더 선택");
                                        string current=AttachmentFolder();
                                        picker.InitialFileName=Directory.Exists(current) && current.Length<255
                                            ? current.TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar : "";
                                        if (picker.Show()!=-1) return;
                                        string selected=picker.SelectedItems[1];
                                        if (!Directory.Exists(selected)) throw new DirectoryNotFoundException(selected);
                                        Directory.CreateDirectory(Path.GetDirectoryName(AttachmentConfig));
                                        File.WriteAllText(AttachmentConfig,selected);
                                    } finally { pickingFolder=false; Marshal.ReleaseComObject(picker); }
                                } else if (message=="attachments:clear") File.Delete(AttachmentConfig);
                                core.PostWebMessageAsJson(new JavaScriptSerializer().Serialize(new {kind="attachment-path",path=AttachmentFolder()}));
                            } catch (Exception ex) {
                                core.PostWebMessageAsJson(new JavaScriptSerializer().Serialize(new {kind="attachment-error",message=ex.Message}));
                            }
                        }));
                        return;
                    }
                    if (message!="interface:en:dark" && message!="interface:en:light" &&
                        message!="interface:ko:dark" && message!="interface:ko:light") return;
                    english=message.StartsWith("interface:en:");
                    darkTheme=message.EndsWith(":dark");
                    UpdateButtons(darkTheme);
                };
                partial.Click += (_,args)=>ApplySelection(core,true);
                insert.Click += (_,args)=>ApplySelection(core,false,true);
                apply.Click += (_,args) => ApplySelection(core);
                core.NavigationCompleted += (_,args) => read.Enabled=apply.Enabled=insert.Enabled=args.IsSuccess;
                read.Click += (_,args) => ReadSelection(core);
                core.SetVirtualHostNameToFolderMapping("editor.oiw.invalid",folder,CoreWebView2HostResourceAccessKind.DenyCors);
                core.NavigationStarting += (_,args) => { if (!Uri.TryCreate(args.Uri,UriKind.Absolute,out var uri) || uri.GetLeftPart(UriPartial.Authority)!="https://editor.oiw.invalid") args.Cancel=true; };
                core.NewWindowRequested += (_,args) => args.Handled=true;
                core.Navigate(EditorUrl);
            }
            catch (Exception error) { if (!IsDisposed) { var label = new Label {Dock=DockStyle.Fill,Text=Ui("편집기를 열 수 없습니다. ")+error.Message}; Controls.Add(label); label.BringToFront(); } }
        }
    }
}



