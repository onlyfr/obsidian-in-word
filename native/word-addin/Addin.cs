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
    public sealed class EditorControl : UserControl
    {
        internal object OwnerWindow { private get; set; }
        internal bool OwnsDocument(dynamic window)
        {
            try { return OwnerWindow!=null && Equals((object)((dynamic)OwnerWindow).Document,(object)window.Document); }
            catch(COMException) { return false; }
        }
        private bool started;
        private readonly Button read = new Button {Text="선택한 문단 읽기", Dock=DockStyle.Top, AutoSize=true, Enabled=false};
        private readonly Button apply = new Button {Text="수정한 셀 적용", Dock=DockStyle.Top, AutoSize=true, Enabled=false};
        private readonly Button insert = new Button {Text="새로 삽입",Dock=DockStyle.Top,AutoSize=true,Enabled=false};
        private string appliedXml;
        private int appliedStart,appliedEnd;
        private string originalXml;
        private int originalStart, originalEnd;
        private int caretPosition=-1;
        private readonly Button partial = new Button {Text="한 문단만 적용",Dock=DockStyle.Top,AutoSize=true,Visible=false};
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
        private bool english;
        private void UpdateButtons(bool dark)
        {
            read.Text = english ? "Load" : "불러오기";
            insert.Text = english ? "Insert" : "새로 삽입";
            partial.Text = english ? "Apply one paragraph" : "한 문단만 적용";
            apply.Text = english ? "Apply" : "적용";
            foreach (var button in new[] { read, apply, insert, partial })
            {
                button.FlatStyle = FlatStyle.Flat;
                button.FlatAppearance.BorderSize = 0;
                button.BackColor = button == read ? System.Drawing.Color.FromArgb(50,92,197)
                    : dark ? System.Drawing.Color.FromArgb(40,47,61) : System.Drawing.Color.FromArgb(245,247,251);
                button.ForeColor = button == read || dark ? System.Drawing.Color.White : System.Drawing.Color.FromArgb(32,42,59);
                button.Padding = new Padding(4);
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
        private static List<Tuple<int,int,string>> Boundaries(object selection)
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
            dynamic bookmarks=range.Bookmarks;
            bool hidden=bookmarks.ShowHidden;
            try {
                if(!hidden) bookmarks.ShowHidden=true;
                foreach(dynamic bookmark in bookmarks)
                    if((string)bookmark.Name!="_GoBack") Add(bookmark.Range,"책갈피");
            }
            finally { if(!hidden) bookmarks.ShowHidden=false; }
            foreach(dynamic revision in range.Revisions) Add(revision.Range,"변경 추적");
            foreach(dynamic comment in doc.Comments) Add(comment.Scope,"메모");
            foreach(dynamic control in doc.ContentControls) Add(control.Range,"콘텐츠 컨트롤");
            return spans.OrderBy(b=>b.Item1).ThenByDescending(b=>b.Item2).ToList();
        }

        private static void RequireUnprotected(object range)
        {
            if(Boundaries(range).Count!=0)
                throw new InvalidOperationException("Word 원본 범위 안에서는 변경할 수 없습니다. 범위를 다시 불러오세요.");
        }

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
        public EditorControl() { Controls.Add(partial); Controls.Add(insert); Controls.Add(apply); Controls.Add(read); }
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

        private async void ApplyCell(CoreWebView2 core,bool partialOnly=false,bool insertOnly=false)
        {
            if (applying || core.Source != "https://editor.oiw.invalid/index.html") return;
            applying = true;
            // Keep the active button focusable. Disabling it transfers focus into WebView2.
            read.Enabled = false;
            var active=insertOnly ? insert : apply;
            active.Text=english ? "Working…" : "처리 중…";
            var json = new System.Web.Script.Serialization.JavaScriptSerializer {MaxJsonLength=16000000};
            try
            {
                dynamic window=OwnerWindow;
                dynamic doc=window.Document;
                dynamic range=window.Selection.Range.Duplicate;
                if (range.StoryType!=1) throw new InvalidOperationException("Word 본문에 커서를 놓으세요.");
                bool empty=(int)doc.Content.End==1 && (int)doc.Shapes.Count==0 && (int)doc.Tables.Count==0;
                bool direct=insertOnly || empty || readId==null;
                if (insertOnly) {
                    range.Collapse(0);
                    if (range.Start==doc.Content.End) range=doc.Range(range.Start-1,range.Start-1);
                }
                if (empty) range=doc.Range(0,0);
                if (direct && range.Tables.Count>0) throw new InvalidOperationException("표 밖의 본문에 커서를 놓으세요.");
                if (direct && !insertOnly && !empty && range.Start==range.End)
                    throw new InvalidOperationException("바꿀 범위를 선택하거나 새로 삽입을 누르세요.");
                int clickedStart=window.Selection.Start,clickedEnd=window.Selection.End;
                int directStart=range.Start,directEnd=range.End;
                string directXml=direct ? SelectionMarkup((string)range.WordOpenXML) : null;
                string args=(partialOnly?"true":"false")+","+(direct?"true":"false")+","+json.Serialize(MathFont(range));
                var reply = await core.ExecuteScriptAsync("window.planCellChange?.("+args+")");
                var change = json.Deserialize<System.Collections.Generic.Dictionary<string,object>>(reply);
                if(change!=null && change.ContainsKey("pending"))
                {
                    change=null;
                    var deadline=DateTime.UtcNow.AddSeconds(90);
                    bool reviewing=false;
                    while(change==null && DateTime.UtcNow<deadline)
                    {
                        await System.Threading.Tasks.Task.Delay(reviewing ? 250 : 50);
                        change=json.Deserialize<System.Collections.Generic.Dictionary<string,object>>(await core.ExecuteScriptAsync("window.nativeRichResult()"));
                        if(change!=null && change.TryGetValue("checkFiles",out var request)) {
                            var folder=AttachmentFolder();
                            var files=((System.Collections.IEnumerable)request).Cast<string>().ToArray();
                            var missing=await System.Threading.Tasks.Task.Run(()=>files.Where(name=>AttachmentPath(folder,name)==null).ToArray());
                            await core.ExecuteScriptAsync("window.nativeFilesChecked("+json.Serialize(missing)+")");
                            change=null;
                        }
                        reviewing=change!=null && change.ContainsKey("reviewing");
                        if(reviewing) {
                            deadline=DateTime.UtcNow.AddSeconds(90);
                            change=null;
                        }
                    }
                }
                if (change == null) throw new InvalidOperationException("편집기를 다시 여세요.");
                if (change.ContainsKey("error")) throw new InvalidOperationException((string)change["error"]);
                if (window.Selection.Start!=clickedStart || window.Selection.End!=clickedEnd || window.Selection.Range.StoryType!=1)
                    throw new InvalidOperationException("선택 영역이 이동했습니다. 다시 적용하세요.");
                bool ConfirmReplacement()
                {
                    string message=english ? "Replace the current Word selection with the editor contents?" : "현재 Word 선택 영역을 작업창 내용으로 덮어쓸까요?";
                    return MessageBox.Show(this,message+" ("+(range.End-range.Start)+")","Obsidian in Word",
                        MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)==DialogResult.Yes;
                }
                if (direct)
                {
                    if (!change.ContainsKey("html") || range.Start!=directStart || range.End!=directEnd ||
                        SelectionMarkup((string)range.WordOpenXML)!=directXml)
                        throw new InvalidOperationException("Word 원문이 변경되었습니다. 다시 적용하세요.");
                    if (!insertOnly && !empty && (range.InlineShapes.Count>0 || range.Fields.Count>0 || range.ShapeRange.Count>0 || ProtectedKind(XElement.Parse(directXml))!=null))
                        throw new InvalidOperationException("개체가 포함된 범위는 먼저 불러오세요.");
                    if (!insertOnly && !empty && !ConfirmReplacement()) throw new InvalidOperationException("적용을 취소했습니다.");
                    if (range.Start!=directStart || range.End!=directEnd || SelectionMarkup((string)range.WordOpenXML)!=directXml)
                        throw new InvalidOperationException("원문이 바뀌었습니다. 다시 시도하세요.");
                    RequireUnprotected((object)range);
                    int oldEnd=doc.Content.End;
                    var folds=new List<dynamic>();
                    int missing=InsertRich(window,range,change,folds);
                    originalStart=directStart;
                    originalEnd=directEnd;
                    originalXml=directXml;
                    caretPosition=-1;
                    textSelection=true;
                    partial.Visible=false;
                    readId=Guid.NewGuid().ToString();
                    appliedStart=directStart;
                    appliedEnd=directEnd+(int)doc.Content.End-oldEnd;
                    appliedXml=SelectionMarkup((string)doc.Range(appliedStart,appliedEnd).WordOpenXML);
                    window.Selection.SetRange(appliedStart,appliedEnd);
                    CollapseNotes(window,folds);
                    core.PostWebMessageAsJson(json.Serialize(new {kind="text-applied",missing,direct=true,readId}));
                    return;
                }
                range=window.Selection.Range.Duplicate;
                bool plain=change.ContainsKey("paragraphs") || change.ContainsKey("html");
                if (!partialOnly && plain && appliedXml!=null && range.Start==range.End && range.Start>=appliedStart && range.Start<=appliedEnd &&
                    appliedEnd<=doc.Content.End && SelectionMarkup((string)doc.Range(appliedStart,appliedEnd).WordOpenXML)==appliedXml)
                    range=doc.Range(appliedStart,appliedEnd);
                if (caretPosition>=0 && textSelection && range.Start==range.End)
                {
                    if (range.Start!=caretPosition || range.End!=caretPosition || range.StoryType!=1 || range.Tables.Count>0)
                        throw new InvalidOperationException("Word 커서가 이동했습니다. 문단을 다시 읽으세요.");
                    range=range.Paragraphs[1].Range.Duplicate;
                    if (((string)range.Text ?? "").EndsWith("\r")) range.MoveEnd(1,-1);
                }
                int selectedStart=range.Start;
                int selectedEnd=range.End;
                int documentEnd=window.Document.Content.End;
                void KeepSelection()
                {
                    try
                    {
                        int end=window.Document.Content.End;
                        int newEnd=Math.Min(end,selectedEnd+(end-documentEnd));
                        if (plain && !partialOnly) {
                            appliedStart=selectedStart;
                            appliedEnd=newEnd;
                            appliedXml=SelectionMarkup((string)doc.Range(selectedStart,newEnd).WordOpenXML);
                        }
                        if (caretPosition>=0 && change.TryGetValue("caret",out var value) && value is int offset && offset>=0 && offset<=newEnd-selectedStart)
                            window.Selection.SetRange(selectedStart+offset,selectedStart+offset);
                        else window.Selection.SetRange(selectedStart,Math.Max(selectedStart,newEnd));
                    }
                    catch (COMException) { /* The edit succeeded even if Word moved the selection. */ }
                }
                if (partialOnly)
                {
                    var edit=(System.Collections.Generic.Dictionary<string,object>)change["partial"];
                    int index=(int)edit["first"];
                    if ((string)change["readId"]!=readId || trackedParagraphs==null || index<0 || index>=trackedParagraphs.Length || trackedParagraphs[index]==null)
                        throw new InvalidOperationException("대상 문단을 다시 읽으세요.");
                    dynamic target=((dynamic)trackedParagraphs[index]).Duplicate;
                    if(range.StoryType!=1 || target.Start<range.Start || target.End>range.End ||
                       !MatchesParagraph(index,target))
                        throw new InvalidOperationException("Word 대상 문단이 바뀌었습니다. 다시 읽으세요.");
                    RequireUnprotected((object)target);
                    if(((string)target.Text ?? "").EndsWith("\r"))target.MoveEnd(1,-1);
                    ReplaceChangedText(target,(string)edit["text"]);
                    partial.Visible=false;
                    KeepSelection();
                    core.PostWebMessageAsJson("{\"kind\":\"text-applied\"}");
                    return;
                }
                if (textSelection)
                {
                    if ((string)change["readId"] != readId) throw new InvalidOperationException("다시 불러오세요.");
                    string current=SelectionMarkup((string)range.WordOpenXML);
                    bool matchesOriginal=range.Start==originalStart && range.End==originalEnd && current==originalXml;
                    bool matchesApplied=range.Start==appliedStart && range.End==appliedEnd && current==appliedXml;
                    if (!matchesOriginal && !matchesApplied) {
                        if (!plain || range.Start==range.End || range.Tables.Count>0 || range.InlineShapes.Count>0 ||
                            range.Fields.Count>0 || range.OMaths.Count>0 || range.ShapeRange.Count>0 || ProtectedKind(XElement.Parse(current))!=null)
                            throw new InvalidOperationException("선택 영역이나 원문이 바뀌었습니다. 다시 읽으세요.");
                        if (!ConfirmReplacement()) throw new InvalidOperationException("적용을 취소했습니다.");
                        if (SelectionMarkup((string)range.WordOpenXML)!=current) throw new InvalidOperationException("원문이 바뀌었습니다.");
                    }
                    var boundaries=Boundaries((object)range);
                    if(boundaries.Count>0 && !change.ContainsKey("blocks"))
                        throw new InvalidOperationException("Word 원본 범위를 다시 불러오세요.");
                    if (matchesApplied && change.ContainsKey("unchanged") && (bool)change["unchanged"])
                        throw new InvalidOperationException("변경한 내용이 없습니다.");
                    if(change.ContainsKey("blocks"))
                    {
                        var replacements=((System.Collections.IEnumerable)change["blocks"]).Cast<System.Collections.Generic.Dictionary<string,object>>().ToArray();
                        int previous=-1, boundaryIndex=0;
                        foreach(var item in replacements)
                        {
                            int first=(int)item["first"], last=(int)item["last"];
                            if(blocks==null || first<=previous || last<first || last>=blocks.Length ||
                               blocks.Skip(first).Take(last-first+1).Any(b=>b.Item3!=null))
                                throw new InvalidOperationException("원본 문단 경계를 확인할 수 없습니다.");
                            while(boundaryIndex<boundaries.Count && boundaries[boundaryIndex].Item2<=blocks[first].Item1) boundaryIndex++;
                            if(boundaryIndex<boundaries.Count && boundaries[boundaryIndex].Item1<blocks[last].Item2)
                                throw new InvalidOperationException("Word 원본 범위가 바뀌었습니다. 다시 불러오세요.");
                            for(int j=first;j<=last;j++) {
                                if(listPrefixes[j]==null) continue;
                                if(first!=last || item.ContainsKey("remove") || string.IsNullOrWhiteSpace((string)item["text"]) ||
                                   ((string)item["text"]).Any(char.IsControl) ||
                                   ListPrefix(doc.Range(blocks[j].Item1,blocks[j].Item2))!=listPrefixes[j])
                                    throw new InvalidOperationException("목록 번호와 항목 구성을 유지하세요.");
                            }
                            previous=last;
                        }
                        dynamic recordBlocks=window.Application.UndoRecord;
                        recordBlocks.StartCustomRecord("Word 원본 보존 편집");
                        try
                        {
                            foreach(var item in replacements.Reverse())
                            {
                                string replacement=(string)item["text"];
                                dynamic target=window.Document.Range(blocks[(int)item["first"]].Item1,blocks[(int)item["last"]].Item2);
                                if(item.ContainsKey("remove"))
                                {
                                    target.Delete();
                                    continue;
                                }
                                if(((string)target.Text ?? "").EndsWith("\r")) target.MoveEnd(1,-1);
                                ReplaceChangedText(target,replacement);
                            }
                        }
                        finally {recordBlocks.EndCustomRecord();}
                        KeepSelection();
                        core.PostWebMessageAsJson("{\"kind\":\"text-applied\"}");
                        return;
                    }
                    if(change.ContainsKey("html"))
                    {
                        var folds=new List<dynamic>();
                        int missing=InsertRich(window,range,change,folds);
                        KeepSelection();
                        CollapseNotes(window,folds);
                        core.PostWebMessageAsJson(json.Serialize(new {kind="text-applied",missing}));
                        return;
                    }
                    if (anchors.Length>0)
                    {
                        var pieces=((System.Collections.IEnumerable)change["pieces"]).Cast<string>().ToArray();
                        if (pieces.Length!=anchors.Length+1 || pieces.Any(p=>p!=null && (p.Any(char.IsControl) || p.Length>200000)))
                            throw new InvalidOperationException("개체가 있는 문단은 같은 줄의 일반 텍스트만 수정할 수 있습니다.");
                        var mixedEdits = new System.Collections.Generic.List<Tuple<int,int,string>>();
                        for(int j=0;j<pieces.Length;j++)
                        {
                            int left=j==0 ? originalStart : anchors[j-1].Item2;
                            int right=j==anchors.Length ? originalEnd : anchors[j].Item1;
                            string old=plainPieces[j];
                            if (j==anchors.Length && old.EndsWith("\r")) { old=old.Substring(0,old.Length-1);right--; }
                            if (pieces[j]!=null && old!=pieces[j]) mixedEdits.Add(Tuple.Create(left,right,pieces[j]));
                        }
                        dynamic undoObject = window.Application.UndoRecord;
                        undoObject.StartCustomRecord("개체 주변 텍스트 수정");
                        try { foreach(var edit in mixedEdits.AsEnumerable().Reverse()) ReplaceChangedText(window.Document.Range(edit.Item1,edit.Item2),edit.Item3); }
                        finally { undoObject.EndCustomRecord(); }
                        KeepSelection();
                        core.PostWebMessageAsJson("{\"kind\":\"text-applied\"}");
                        return;
                    }
                    var paragraphs = ((System.Collections.IEnumerable)change["paragraphs"]).Cast<System.Collections.IEnumerable>()
                        .Select(p => p.Cast<System.Collections.Generic.Dictionary<string,object>>().ToArray()).ToArray();
                    string text = string.Join("\r", paragraphs.Select(p => string.Concat(p.Select(r => (string)r["text"]))));
                    if (text.Length>200000) throw new InvalidOperationException("본문이 너무 깁니다.");
                    if (((string)range.Text).EndsWith("\r")) range.MoveEnd(1,-1);
                    dynamic document = range.Document;
                    int pos = range.Start;
                    dynamic record = window.Application.UndoRecord;
                    record.StartCustomRecord("Markdown 본문 적용");
                    try
                    {
                        range.Text = text;
                        if (text.Length>0) document.Range(pos,pos+text.Length).Font.Reset();
                        foreach (var paragraph in paragraphs)
                        {
                            foreach (var r in paragraph)
                            {
                                string value=(string)r["text"];
                                dynamic span=document.Range(pos,pos+value.Length);
                                span.Font.Bold=(bool)r["bold"] ? -1 : 0;
                                span.Font.Italic=(bool)r["italic"] ? -1 : 0;
                                span.Font.StrikeThrough=(bool)r["strike"] ? -1 : 0;
                                string family=(string)change[(bool)r["code"] ? "code" : "body"];
                                if (!string.IsNullOrEmpty(family)) span.Font.Name=family;
                                pos+=value.Length;
                            }
                            pos++;
                        }
                    }
                    finally { record.EndCustomRecord(); }
                    KeepSelection();
                    core.PostWebMessageAsJson("{\"kind\":\"text-applied\"}");
                    return;
                }
                if (range.StoryType != 1 || range.Start != originalStart || range.Tables.Count != 1 ||
                    range.End != range.Tables[1].Range.End || (string)change["readId"] != readId)
                    throw new InvalidOperationException("선택 영역이나 표 원본이 바뀌었습니다. 표를 다시 읽으세요.");
                if (SelectionMarkup((string)range.WordOpenXML) != originalXml) throw new InvalidOperationException("표의 내용이나 서식이 바뀌었습니다. 표를 다시 읽으세요.");
                RequireUnprotected((object)range);
                dynamic table = range.Tables[1];
                var edits = ((System.Collections.IEnumerable)change["cells"]).Cast<System.Collections.Generic.Dictionary<string,object>>().ToList();
                foreach (var edit in edits)
                {
                    dynamic target = table.Cell((int)edit["row"],(int)edit["column"]);
                    string text = (string)edit["text"];
                    if ((string)target.Range.Text != (string)edit["oldText"]+"\r\a" || text.Length > 2000 || Array.Exists(text.ToCharArray(),char.IsControl))
                        throw new InvalidOperationException("셀 원문을 확인할 수 없습니다.");
                }
                dynamic undo = window.Application.UndoRecord;
                undo.StartCustomRecord("Markdown 표 수정");
                try
                {
                    foreach (var edit in edits)
                    {
                        dynamic targetCell = table.Cell((int)edit["row"],(int)edit["column"]);
                        dynamic cell = targetCell.Range.Duplicate;
                        string text = (string)edit["text"];
                        cell.MoveEnd(1,-1);
                        if (!edit.ContainsKey("xml")) ReplaceChangedText(cell,text);
                        else if (text.Length == 0) cell.Text = "";
                        else cell.InsertXML((string)edit["xml"]);
                        // InsertXML imports a complete paragraph before the existing cell terminator.
                        dynamic content = targetCell.Range.Duplicate;
                        if ((string)content.Text == text+"\r\r\a")
                        {
                            int boundary = content.End-2;
                            content.SetRange(boundary,boundary+1);
                            content.Delete();
                        }
                        if ((string)targetCell.Range.Text != text+"\r\a") throw new InvalidOperationException("적용 후 셀 내용이 예상과 다릅니다. Word에서 실행 취소하세요.");
                    }
                }
                catch (Exception error)
                {
                    originalXml = null;
                    throw new InvalidOperationException("표 적용이 중단됐습니다. 변경된 내용은 Word 실행 취소로 복구하세요. "+error.Message);
                }
                finally { undo.EndCustomRecord(); }
                KeepSelection();
                core.PostWebMessageAsJson("{\"kind\":\"cell-applied\"}");
            }
            catch (Exception error) { core.PostWebMessageAsJson(json.Serialize(new {kind="read-error",message=error.Message})); }
            finally
            {
                applying=false;
                read.Enabled=true;
                UpdateButtons(darkTheme);
                if (originalXml==null && (apply.Focused || partial.Focused)) read.Focus();
                apply.Enabled=true;
                partial.Enabled=originalXml!=null;
            }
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
            if (string.IsNullOrEmpty(folder) || string.IsNullOrEmpty(name) || name.IndexOfAny(Path.GetInvalidFileNameChars())>=0 ||
                !System.Text.RegularExpressions.Regex.IsMatch(name,@"\.(png|jpe?g|gif|bmp|tiff?)$",System.Text.RegularExpressions.RegexOptions.IgnoreCase)) return null;
            try {
                var path=Path.Combine(folder,name);
                return File.Exists(path) && (File.GetAttributes(path)&FileAttributes.ReparsePoint)==0 ? path : null;
            } catch (IOException) { return null; }
              catch (UnauthorizedAccessException) { return null; }
        }

        private static bool InsertPicture(dynamic doc,dynamic target,string folder,Dictionary<string,object> item)
        {
            var path=AttachmentPath(folder,(string)item["file"]);
            if (path==null) return false;
            bool standalone=((string)target.Paragraphs[1].Range.Text).Trim(' ','\r','\a','\t')==(string)item["marker"];
            dynamic anchor=target.Duplicate;
            dynamic picture;
            try { picture=doc.InlineShapes.AddPicture(path,false,true,anchor); }
            catch (COMException) { return false; }

            dynamic remaining=picture.Range.Paragraphs[1].Range.Duplicate;
            remaining.Find.ClearFormatting();
            if ((bool)remaining.Find.Execute((string)item["marker"],true,false,false,false,false,true,0))
                remaining.Text="";
            picture.AlternativeText="owb:attachment:"+(string)item["source"];
            dynamic paragraph=picture.Range.Paragraphs[1];
            float available=(float)picture.Range.PageSetup.PageWidth-(float)picture.Range.PageSetup.LeftMargin-(float)picture.Range.PageSetup.RightMargin;
            if (picture.Range.Tables.Count>0 && !(bool)picture.Range.Tables[1].AllowAutoFit) available=Math.Min(available,(float)picture.Range.Cells[1].Width-12);
            int width=(int)item["width"],height=(int)item["height"];
            float requested=width>0 ? width*0.75f : (float)picture.Width;
            picture.LockAspectRatio=-1;
            picture.Width=Math.Max(1f,Math.Min(available,requested));
            if (width>0 && height>0) {
                picture.LockAspectRatio=0;
                picture.Height=Math.Min(1584f,(float)picture.Width*height/width);
            }
            string align=(string)item["align"];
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

        private static int InsertRich(dynamic window,dynamic range,System.Collections.Generic.Dictionary<string,object> change,List<dynamic> folds)
        {
            int missing=0;
            string folder=AttachmentFolder();
            string file=Path.Combine(Path.GetTempPath(),"oiw-"+Guid.NewGuid().ToString("N")+".html");
            try
            {
                // Word discards sizes matching its HTML heading defaults (e.g. H5 at 10pt).
                // Use a CSS baseline outside all presets so inline sizes survive import.
                var fonts=change.TryGetValue("fonts",out var settings) ? settings as Dictionary<string,object> : null;
                var mode=fonts?["style"] as string;
                var styles=mode=="dedicated" ? new NoteStyles(fonts) : null;
                string headingBase=styles?.Css ?? (mode=="document" ? "" : "<style>h1,h2,h3,h4,h5,h6{font-size:1pt}</style>");
                File.WriteAllText(file,"<html><head><meta charset='utf-8'>"+headingBase+"</head><body>"+(string)change["html"]+"</body></html>",new System.Text.UTF8Encoding(true));
                dynamic doc=window.Document;
                Action saveSidecar=PlanSidecar(doc,(string)change["sidecar"]);
                int start=range.Start,tail=doc.Content.End-range.End;
                // InsertFile supplies its own final paragraph mark. A selection that stops
                // just before the existing mark must not gain an empty paragraph per edit.
                bool preserveTerminator=tail>0 && range.End>start &&
                    (string)doc.Range(range.End,range.End+1).Text=="\r" &&
                    (string)doc.Range(range.End-1,range.End).Text!="\r" &&
                    ((string)change["html"]).TrimEnd().EndsWith("</p>",StringComparison.OrdinalIgnoreCase);
                var items=((System.Collections.IEnumerable)change["objects"]).Cast<Dictionary<string,object>>().ToArray();
                EquationBatch.ExpandReferences(items);
                var equations=items.Where(item=>!string.IsNullOrEmpty((string)item["xml"])).ToArray();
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
                dynamic undo=window.Application.UndoRecord;
                undo.StartCustomRecord("Markdown 전체 적용");
                try
                {
                    styles?.Ensure(doc);
                    if(batch==null) range.InsertFile(file);
                    else {
                        range.InsertXML(batch);
                        items=items.Where(item=>string.IsNullOrEmpty((string)item["xml"])).ToArray();
                    }
                    int nextMarker=start;
                    var locations=new List<Tuple<int,int,Dictionary<string,object>>>();
                    foreach (var item in items)
                    {
                        dynamic search=doc.Range(nextMarker,doc.Content.End-tail);
                        search.Find.ClearFormatting();
                        if (!(bool)search.Find.Execute((string)item["marker"],true,false,false,false,false,true,0))
                            throw new InvalidOperationException("삽입할 개체 위치를 찾지 못했습니다.");
                        locations.Add(Tuple.Create((int)search.Start,(int)search.End,item));
                        nextMarker=search.End;
                    }
                    // Later references are inserted first. Resolve fields once the
                    // original footnote exists and Word has assigned all numbers.
                    var noteTargets=new Dictionary<string,string>();
                    var noteFields=new List<dynamic>();
                    foreach (var location in locations.AsEnumerable().Reverse())
                    {
                        int at=location.Item1,oldLength=doc.Content.End,count=location.Item2-at;
                        var item=location.Item3;
                        if (item.TryGetValue("fold",out var fold)) {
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
                        if (item.TryGetValue("noteRef",out var firstNote)) {
                            string key=(string)firstNote;
                            if(!noteTargets.TryGetValue(key,out var bookmark))
                                noteTargets[key]=bookmark="_Oiw"+Guid.NewGuid().ToString("N");
                            dynamic field=doc.Fields.Add(doc.Range(at,location.Item2),-1,
                                "NOTEREF "+bookmark+@" \f \h",false);
                            noteFields.Add(field);
                            continue;
                        }
                        if (item.TryGetValue("footnote",out var note)) {
                            doc.Range(at,location.Item2).Delete();
                            string text=((string)note).Replace("\n\n","\r").Replace("\n","\v");
                            dynamic added=doc.Footnotes.Add(doc.Range(at,at));
                            added.Range.Text=text;
                            if(noteTargets.TryGetValue((string)item["marker"],out var targetName))
                                doc.Bookmarks.Add(targetName,added.Reference);
                            continue;
                        }
                        if (item.ContainsKey("file")) {
                            dynamic target=doc.Range(at,location.Item2);
                            if (!InsertPicture(doc,target,folder,item)) {
                                target.Text=(string)item["source"];
                                missing++;
                            }
                            continue;
                        }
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
                        equationRange.InsertXML((string)item["xml"]);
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
            if (core.Source != "https://editor.oiw.invalid/index.html") return;
            object result;
            try
            {
                dynamic window = OwnerWindow;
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
                if (range.Tables.Count > 0)
                {
                    if (range.Tables[1].NestingLevel>1) throw new InvalidOperationException("중첩 표는 Word에서 편집하세요. 주변 셀을 수정하려면 바깥 표 전체를 선택하세요.");
                    dynamic table=range.Tables[1].Range;
                    wholeTable=range.Start==table.Start && range.End==table.End;
                    if(!wholeTable)
                    {
                        foreach(dynamic t in range.Tables)
                            if(range.Start>t.Range.Start || range.End<t.Range.End)
                                throw new InvalidOperationException("표 안을 읽으려면 표 전체를 선택하세요.");
                        blockMode=true;
                    }
                }
                var boundaries=Boundaries((object)range);
                if(boundaries.Count>0) { wholeTable=false; blockMode=true; }
                var shapePositions=new System.Collections.Generic.SortedSet<int>();
                if(!wholeTable)
                {
                    foreach(dynamic shape in window.Document.Shapes)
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
                bool mapped=false;
                object[] blockData=null;
                if(blockMode)
                {
                    var spans=new System.Collections.Generic.List<Tuple<int,int,string>>();
                    var snapshots=new List<string>();
                    var prefixes=new Dictionary<int,string>();
                    // A table, wrapper or clipped run falls back to Word ranges.
                    var root=XElement.Parse(snapshot,LoadOptions.PreserveWhitespace);
                    var flat=root.Elements().All(e=>e.Name==WordNs+"p" || e.Name==WordNs+"sectPr")
                        ? root.Elements(WordNs+"p").ToArray() : Array.Empty<XElement>();
                    mapped=!hasLists && shapePositions.Count==0 && range.Fields.Count==0 &&
                        range.InlineShapes.Count==0 && range.OMaths.Count==0 && range.Tables.Count==0 &&
                        CanMapText(flat,text,selectionEnd-selectionStart);
                    int ordinal=0;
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
                        dynamic cursor=window.Document.Range(at,at);
                        if(cursor.Tables.Count>0 && cursor.Tables[1].Range.End>at)
                        {
                            dynamic t=cursor.Tables[1].Range;
                            if(t.Start!=at || t.End>range.End)throw new InvalidOperationException("표 안을 읽으려면 표 전체를 선택하세요.");
                            Preserve(at,(int)t.End,"표");at=t.End;continue;
                        }
                        int end=Math.Min(selectionEnd,(int)cursor.Paragraphs[1].Range.End);
                        if(end<=at)throw new InvalidOperationException("문단 경계를 확인할 수 없습니다.");
                        if(Preserve(at,end,null)) { at=end; continue; }
                        dynamic p=window.Document.Range(at,end);
                        string kind=shapePositions.GetViewBetween(at,end-1).Any() ? "부동 개체 문단" : null;
                        bool hasObjects=p.InlineShapes.Count>0 || p.OMaths.Count>0 || p.Fields.Count>0;
                        string markup=null;
                        if(kind==null && (special || !hasObjects))
                            markup=SelectionMarkup((string)p.WordOpenXML,out kind,true);
                        if((kind==null && hasLists) || kind=="목록") {
                            dynamic para=cursor.Paragraphs[1].Range;
                            if(para.ListFormat.ListType!=0) {
                                string prefix=ListPrefix(para);
                                string value=((string)p.Text ?? "").TrimEnd('\r');
                                if(prefix!=null && !hasObjects && at==para.Start && end>=para.End-1 &&
                                   !string.IsNullOrWhiteSpace(value) && !value.Any(char.IsControl)) {
                                    prefixes[spans.Count]=prefix;
                                    kind=null;
                                } else kind="목록";
                            }
                        }
                        if(kind==null && hasObjects)
                            kind="개체 문단";
                        snapshots.Add(kind==null ? markup : null);
                        spans.Add(Tuple.Create(at,end,kind));at=end;
                    }
                    blocks=spans.ToArray();
                    listPrefixes=new string[blocks.Length];
                    foreach(var pair in prefixes) listPrefixes[pair.Key]=pair.Value;
                    trackedParagraphs=blocks.Select(b=>b.Item3==null ? (object)window.Document.Range(b.Item1,b.Item2) : null).ToArray();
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
                        objects.Add(new {start=(int)shape.Range.Start,end=(int)shape.Range.End,alt});
                    }
                    foreach (dynamic math in range.OMaths)
                        objects.Add(new {start=(int)math.Range.Start,end=(int)math.Range.End,math=true});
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
                        dynamic part=window.Document.Range(block.Item1,block.Item2);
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
                plainPieces=blockMode ? Array.Empty<string>() : Enumerable.Range(0,anchors.Length+1).Select(j=>{
                    int left=j==0 ? (int)range.Start : anchors[j-1].Item2;
                    int right=j==anchors.Length ? (int)range.End : anchors[j].Item1;
                    return right>=left ? (string)window.Document.Range(left,right).Text ?? "" : "";
                }).ToArray();
                textSelection = !wholeTable && (pictureAlt==null || pictureAlt.StartsWith("owb:math:"));
                caretPosition=caret;
                originalEnd = range.End;
                originalXml = wholeTable || textSelection ? snapshot : null;
                readId = Guid.NewGuid().ToString();
                originalStart = range.Start;
                UpdateButtons(darkTheme);
                partial.Enabled=true;
                partial.Visible=blocks!=null;
                apply.Enabled=true;
                appliedXml=null;
                result = new {documentName=(string)window.Document.Name,caretOffset=caret<0 ? -1 : caret-selectionStart,draftKey=DraftKey(window.Document),blockData,kind="selection", text, xml=blockMode ? null : xml, wholeTable, readId, pictureAlt, objects, sidecars, start=(int)range.Start};
            }
            catch (Exception error)
            {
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
                    if (args.Source!="https://editor.oiw.invalid/index.html") return;
                    string message;
                    try { message=args.TryGetWebMessageAsString(); } catch (ArgumentException) { return; }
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
                                        picker.Title=english ? "Choose attachment folder" : "첨부파일 폴더 선택";
                                        picker.ButtonName=english ? "Select folder" : "폴더 선택";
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
                partial.Click += (_,args)=>ApplyCell(core,true);
                insert.Click += (_,args)=>ApplyCell(core,false,true);
                apply.Click += (_,args) => ApplyCell(core);
                core.NavigationCompleted += (_,args) => read.Enabled=apply.Enabled=insert.Enabled=args.IsSuccess;
                read.Click += (_,args) => ReadSelection(core);
                core.SetVirtualHostNameToFolderMapping("editor.oiw.invalid",folder,CoreWebView2HostResourceAccessKind.DenyCors);
                core.NavigationStarting += (_,args) => { if (!Uri.TryCreate(args.Uri,UriKind.Absolute,out var uri) || uri.GetLeftPart(UriPartial.Authority)!="https://editor.oiw.invalid") args.Cancel=true; };
                core.NewWindowRequested += (_,args) => args.Handled=true;
                core.Navigate("https://editor.oiw.invalid/index.html");
            }
            catch (Exception error) { if (!IsDisposed) { var label = new Label {Dock=DockStyle.Fill,Text="편집기를 열 수 없습니다. "+error.Message}; Controls.Add(label); label.BringToFront(); } }
        }
    }
}



