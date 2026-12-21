using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using System.Xml.Linq;
using Microsoft.Web.WebView2.Core;
using Payload = System.Collections.Generic.Dictionary<string,object>;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private async void ApplySelection(CoreWebView2 core,bool partialOnly=false,bool insertOnly=false)
        {
            if (applying || core.Source != EditorUrl) return;
            applying = true;
            // Keep the active button focusable. Disabling it transfers focus into WebView2.
            read.Enabled = false;
            var active=insertOnly ? insert : apply;
            active.Text=english ? "Working…" : "처리 중…";
            var json = new JavaScriptSerializer {MaxJsonLength=16000000};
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
                var change=await RequestPlan(core,json,partialOnly,direct,(object)MathFont(range));
                if(IsDisposed || core.Source!=EditorUrl) return;
                string kind=(string)change["kind"];
                if(kind=="error") throw new InvalidOperationException((string)change["error"]);
                if(partialOnly!=(kind=="partial")) throw InvalidPlan();
                if (window.Selection.Start!=clickedStart || window.Selection.End!=clickedEnd || window.Selection.Range.StoryType!=1)
                    throw new InvalidOperationException("선택 영역이 이동했습니다. 다시 적용하세요.");
                if(direct) {
                    if(kind!="rich") throw InvalidPlan();
                    var result=ApplyDirect(window,range,change,insertOnly,empty,directStart,directEnd,directXml);
                    core.PostWebMessageAsJson(json.Serialize(result));
                } else {
                    var result=ApplyLoaded(window,change,kind);
                    core.PostWebMessageAsJson(json.Serialize(result));
                }
            }
            catch(Exception error) {
                if(!IsDisposed && core.Source==EditorUrl)
                    core.PostWebMessageAsJson(json.Serialize(new {kind="read-error",message=error.Message}));
            }
            finally
            {
                applying=false;
                if(!IsDisposed) {
                    read.Enabled=true;
                    UpdateButtons(darkTheme);
                    if (originalXml==null && (apply.Focused || partial.Focused)) read.Focus();
                    apply.Enabled=true;
                    partial.Enabled=originalXml!=null;
                }
            }
        }

        private static InvalidOperationException InvalidPlan() =>
            new InvalidOperationException("적용 요청이 현재 선택과 일치하지 않습니다. 다시 불러오세요.");

        private bool ConfirmReplacement(dynamic range)
        {
            string message=english ? "Replace the current Word selection with the editor contents?" : "현재 Word 선택 영역을 작업창 내용으로 덮어쓸까요?";
            return MessageBox.Show(this,message+" ("+(range.End-range.Start)+")","Obsidian in Word",
                MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)==DialogResult.Yes;
        }

        private object ApplyDirect(dynamic window,dynamic range,Payload change,bool insertOnly,bool empty,
            int directStart,int directEnd,string directXml)
        {
            dynamic doc=window.Document;
            if (range.Start!=directStart || range.End!=directEnd ||
                SelectionMarkup((string)range.WordOpenXML)!=directXml)
                throw new InvalidOperationException("Word 원문이 변경되었습니다. 다시 적용하세요.");
            if (!insertOnly && !empty && (range.InlineShapes.Count>0 || range.Fields.Count>0 || range.ShapeRange.Count>0 || ProtectedKind(XElement.Parse(directXml))!=null))
                throw new InvalidOperationException("개체가 포함된 범위는 먼저 불러오세요.");
            if (!insertOnly && !empty && !ConfirmReplacement(range)) throw new InvalidOperationException("적용을 취소했습니다.");
            if (range.Start!=directStart || range.End!=directEnd || SelectionMarkup((string)range.WordOpenXML)!=directXml)
                throw new InvalidOperationException("원문이 바뀌었습니다. 다시 시도하세요.");
            RequireUnprotected((object)range);
            int oldEnd=doc.Content.End;
            var folds=new List<dynamic>();
            int missing=InsertRich(window,range,change,folds);
            originalStart=directStart;
            originalEnd=directEnd;
            originalXml=directXml;
            blocks=null;
            trackedParagraphs=null;
            anchors=Array.Empty<Tuple<int,int>>();
            plainPieces=Array.Empty<string>();
            caretPosition=-1;
            textSelection=true;
            partial.Visible=false;
            readId=Guid.NewGuid().ToString();
            appliedStart=directStart;
            appliedEnd=directEnd+(int)doc.Content.End-oldEnd;
            appliedXml=SelectionMarkup((string)doc.Range(appliedStart,appliedEnd).WordOpenXML);
            window.Selection.SetRange(appliedStart,appliedEnd);
            CollapseNotes(window,folds);
            return new {kind="text-applied",missing,direct=true,readId};
        }

        private object ApplyLoaded(dynamic window,Payload change,string kind)
        {
            if(readId==null || (string)change["readId"]!=readId) throw InvalidPlan();
            dynamic doc=window.Document;
            dynamic range=window.Selection.Range.Duplicate;
            bool plain=kind=="runs" || kind=="rich";
            if (plain && appliedXml!=null && range.Start==range.End && range.Start>=appliedStart && range.Start<=appliedEnd &&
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
            var folds=new List<dynamic>();
            int missing=0;
            if(kind=="partial") ApplyPartial(range,change);
            else if(!textSelection) {
                if(kind!="cells") throw InvalidPlan();
                ApplyCells(window,range,change);
            } else {
                var boundaries=ValidateText(range,change,kind,plain);
                switch(kind) {
                    case "blocks": ApplyBlocks(window,change,boundaries); break;
                    case "rich": missing=InsertRich(window,range,change,folds); break;
                    case "mixed" when anchors.Length>0: ApplyMixed(window,change); break;
                    case "runs" when anchors.Length==0 && blocks==null: ApplyRuns(window,range,change); break;
                    default: throw InvalidPlan();
                }
            }
            KeepSelection(window,change,plain,selectedStart,selectedEnd,documentEnd);
            if(folds.Count>0) CollapseNotes(window,folds);
            return new {kind=kind=="cells" ? "cell-applied" : "text-applied",missing};
        }

        private void KeepSelection(dynamic window,Payload change,bool plain,int selectedStart,int selectedEnd,int documentEnd)
        {
            dynamic doc=window.Document;
            try
            {
                int end=window.Document.Content.End;
                int newEnd=Math.Min(end,selectedEnd+(end-documentEnd));
                if (plain) {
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

        private List<Tuple<int,int,string>> ValidateText(dynamic range,Payload change,string kind,bool plain)
        {
            string current=SelectionMarkup((string)range.WordOpenXML);
            bool matchesOriginal=range.Start==originalStart && range.End==originalEnd && current==originalXml;
            bool matchesApplied=range.Start==appliedStart && range.End==appliedEnd && current==appliedXml;
            if (!matchesOriginal && !matchesApplied) {
                if (!plain || range.Start==range.End || range.Tables.Count>0 || range.InlineShapes.Count>0 ||
                    range.Fields.Count>0 || range.OMaths.Count>0 || range.ShapeRange.Count>0 || ProtectedKind(XElement.Parse(current))!=null)
                    throw new InvalidOperationException("선택 영역이나 원문이 바뀌었습니다. 다시 읽으세요.");
                if (!ConfirmReplacement(range)) throw new InvalidOperationException("적용을 취소했습니다.");
                if (SelectionMarkup((string)range.WordOpenXML)!=current) throw new InvalidOperationException("원문이 바뀌었습니다.");
            }
            var boundaries=Boundaries((object)range);
            if(boundaries.Count>0 && kind!="blocks")
                throw new InvalidOperationException("Word 원본 범위를 다시 불러오세요.");
            if (matchesApplied && change.ContainsKey("unchanged") && (bool)change["unchanged"])
                throw new InvalidOperationException("변경한 내용이 없습니다.");
            if(blocks!=null && kind!="blocks") throw InvalidPlan();
            return boundaries;
        }

        private void ApplyPartial(dynamic range,Payload change)
        {
            var edit=(Payload)change["partial"];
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
        }

        private void ApplyBlocks(dynamic window,Payload change,List<Tuple<int,int,string>> boundaries)
        {
            dynamic doc=window.Document;
            var replacements=((System.Collections.IEnumerable)change["blocks"]).Cast<Payload>().ToArray();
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
        }

        private void ApplyMixed(dynamic window,Payload change)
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
        }

        private void ApplyRuns(dynamic window,dynamic range,Payload change)
        {
            var paragraphs = ((System.Collections.IEnumerable)change["paragraphs"]).Cast<System.Collections.IEnumerable>()
                .Select(p => p.Cast<Payload>().ToArray()).ToArray();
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
                        dynamic font=span.Font;
                    font.Bold=(bool)r["bold"] ? -1 : 0;
                        font.Italic=(bool)r["italic"] ? -1 : 0;
                        font.StrikeThrough=(bool)r["strike"] ? -1 : 0;
                        string family=(string)change[(bool)r["code"] ? "code" : "body"];
                        if (!string.IsNullOrEmpty(family)) font.Name=family;
                        pos+=value.Length;
                    }
                    pos++;
                }
            }
            finally { record.EndCustomRecord(); }
        }

        private void ApplyCells(dynamic window,dynamic range,Payload change)
        {
            if (range.StoryType != 1 || range.Start != originalStart || range.Tables.Count != 1 ||
                range.End != range.Tables[1].Range.End || (string)change["readId"] != readId)
                throw new InvalidOperationException("선택 영역이나 표 원본이 바뀌었습니다. 표를 다시 읽으세요.");
            if (SelectionMarkup((string)range.WordOpenXML) != originalXml) throw new InvalidOperationException("표의 내용이나 서식이 바뀌었습니다. 표를 다시 읽으세요.");
            RequireUnprotected((object)range);
            dynamic table = range.Tables[1];
            var edits = ((System.Collections.IEnumerable)change["cells"]).Cast<Payload>().ToList();
            foreach (var edit in edits)
            {
                dynamic target = table.Cell((int)edit["row"],(int)edit["column"]);
                string text = (string)edit["text"];
                if ((string)target.Range.Text != (string)edit["oldText"]+"\r\a" || text.Length > 2000 || text.Any(char.IsControl))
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
        }
    }
}
