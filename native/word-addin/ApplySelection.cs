using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using System.Xml.Linq;
using Microsoft.Web.WebView2.Core;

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
            active.Text=Ui("처리 중…");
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
                string restoreId=empty && !partialOnly && fullBodyPackage!=null &&
                    SameDocument(fullBodyDocument,(object)doc) ? readId : null;
                var reply=await RequestPlan(core,json,partialOnly,direct,restoreId,(object)MathFont(range));
                if(IsDisposed || core.Source!=EditorUrl) return;
                if(reply is ErrorReply failure) throw new InvalidOperationException(failure.error);
                if(!(reply is PlanReply change)) throw InvalidPlan();
                if(partialOnly!=(change is PartialReply)) throw InvalidPlan();
                if (window.Selection.Start!=clickedStart || window.Selection.End!=clickedEnd || window.Selection.Range.StoryType!=1)
                    throw new InvalidOperationException("선택 영역이 이동했습니다. 다시 적용하세요.");
                if(change is RestoreReply restore) {
                    if(restoreId==null || restore.readId!=restoreId || readId!=restoreId) throw InvalidPlan();
                    RestoreBody(window);
                    core.PostWebMessageAsJson(json.Serialize(new {kind="restored"}));
                } else if(direct) {
                    if(!(change is RichReply rich)) throw InvalidPlan();
                    var result=ApplyDirect(window,range,rich,insertOnly,empty,directStart,directEnd,directXml);
                    core.PostWebMessageAsJson(json.Serialize(result));
                } else {
                    var result=ApplyLoaded(window,change);
                    // A successful edit supersedes the full-body snapshot.
                    fullBodyPackage=null;
                    fullBodyDocument=null;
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

        // Compare COM identity on Word's UI thread without writing IDs into the document.
        private static bool SameDocument(object first,object second)
        {
            if(first==null || second==null) return false;
            if(ReferenceEquals(first,second)) return true;
            var left=Marshal.GetIUnknownForObject(first);
            try {
                var right=Marshal.GetIUnknownForObject(second);
                try { return left==right; }
                finally { Marshal.Release(right); }
            }
            finally { Marshal.Release(left); }
        }

        private void RestoreBody(dynamic window)
        {
            dynamic doc=window.Document;
            if(fullBodyPackage==null || !SameDocument(fullBodyDocument,(object)doc)) throw InvalidPlan();
            dynamic body=doc.Content;
            if(body.End!=1 || body.Text!="\r" || doc.Shapes.Count!=0 || doc.Tables.Count!=0 ||
               doc.TrackRevisions || doc.ProtectionType!=-1 || doc.Revisions.Count!=0)
                throw new InvalidOperationException("빈 문서에만 원본을 복원할 수 있습니다. 변경 추적과 문서 보호를 확인하세요.");
            RequireUnprotected((object)body);
            // InsertXML inherits the destination layout for the first section.
            // Give it a disposable leading section so Word imports the real first
            // section (including margins and custom column widths) as an interior one.
            string package=fullBodyPackage;
            int sections=0;
            if(package.Contains(":sectPr")) {
                var xml=XDocument.Parse(package,LoadOptions.PreserveWhitespace);
                var content=xml.Descendants(WordNs+"body").Single();
                sections=content.Elements(WordNs+"p").Elements(WordNs+"pPr").Elements(WordNs+"sectPr").Count();
                if(sections>0) {
                    content.AddFirst(new XElement(WordNs+"p",
                        new XElement(WordNs+"pPr",new XElement(WordNs+"sectPr"))));
                    package=xml.ToString(SaveOptions.DisableFormatting);
                }
            }
            dynamic record=window.Application.UndoRecord;
            // Never undo somebody else's record or an edit preceding a failed InsertXML.
            if(record.CustomRecordLevel!=0) throw InvalidPlan();
            bool inserted=false;
            record.StartCustomRecord(Ui("Word 원본 복원"));
            try {
                try {
                    body.InsertXML(package);
                    inserted=true;
                    if(sections>0) {
#if TEST_RESTORE_ROLLBACK
                        sections++; // Trigger the post-insert guard in the isolated Word test build.
#endif
                        dynamic leading=doc.Range(0,1);
                        if(doc.Sections.Count!=sections+2 || leading.Text!="\f") throw InvalidPlan();
                        leading.Delete();
                        if(doc.Sections.Count!=sections+1) throw InvalidPlan();
                    }
                }
                finally { record.EndCustomRecord(); }
            }
            catch {
                if(inserted && doc.Content.End>1) {
                    if(record.CustomRecordLevel!=0 || !SameDocument((object)window.Application.ActiveDocument,(object)doc) ||
                       !doc.Undo(1) || doc.Content.End!=1)
                        throw new InvalidOperationException(Ui("원본 복원을 되돌리지 못했습니다. Word 문서를 확인하세요."));
                }
                throw;
            }
            // Word's old live ranges collapsed on deletion. Do not reuse them for partial edits.
            trackedParagraphs=null;
            partial.Visible=false;
            appliedXml=null;
            window.Selection.SetRange(0,doc.Content.End);
        }

        private static InvalidOperationException InvalidPlan() =>
            new InvalidOperationException("적용 요청이 현재 선택과 일치하지 않습니다. 다시 불러오세요.");

        private bool ConfirmReplacement(dynamic range)
        {
            string message=Ui("현재 Word 선택 영역을 작업창 내용으로 덮어쓸까요?");
            return MessageBox.Show(this,message+" ("+(range.End-range.Start)+")","Obsidian in Word",
                MessageBoxButtons.YesNo,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)==DialogResult.Yes;
        }

        private object ApplyDirect(dynamic window,dynamic range,RichReply change,bool insertOnly,bool empty,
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
            fullBodyPackage=null;
            fullBodyDocument=null;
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

        private object ApplyLoaded(dynamic window,PlanReply change)
        {
            if(readId==null || change.readId!=readId) throw InvalidPlan();
            dynamic doc=window.Document;
            dynamic range=window.Selection.Range.Duplicate;
            bool plain=change is RunsReply || change is RichReply;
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
            int documentEnd=doc.Content.End;
            var folds=new List<dynamic>();
            int missing=0;
            if(change is PartialReply one) ApplyPartial(range,one);
            else if(!textSelection) {
                if(!(change is CellsReply cells)) throw InvalidPlan();
                ApplyCells(window,range,cells);
            } else {
                var boundaries=ValidateText(range,change,plain);
                switch(change) {
                    case BlocksReply edits: ApplyBlocks(window,edits,boundaries); break;
                    case RichReply rich: missing=InsertRich(window,range,rich,folds); break;
                    case MixedReply mixed when anchors.Length>0: ApplyMixed(window,mixed); break;
                    case RunsReply runs when anchors.Length==0 && blocks==null: ApplyRuns(window,range,runs); break;
                    default: throw InvalidPlan();
                }
            }
            KeepSelection(window,change,plain,selectedStart,selectedEnd,documentEnd);
            if(folds.Count>0) CollapseNotes(window,folds);
            return new {kind=change is CellsReply ? "cell-applied" : "text-applied",missing};
        }

        private void KeepSelection(dynamic window,PlanReply change,bool plain,int selectedStart,int selectedEnd,int documentEnd)
        {
            dynamic doc=window.Document;
            try
            {
                int end=doc.Content.End;
                int newEnd=Math.Min(end,selectedEnd+(end-documentEnd));
                if (plain) {
                    appliedStart=selectedStart;
                    appliedEnd=newEnd;
                    appliedXml=SelectionMarkup((string)doc.Range(selectedStart,newEnd).WordOpenXML);
                }
                if (caretPosition>=0 && change is RunsReply runs && runs.caret is int offset && offset>=0 && offset<=newEnd-selectedStart)
                    window.Selection.SetRange(selectedStart+offset,selectedStart+offset);
                else window.Selection.SetRange(selectedStart,Math.Max(selectedStart,newEnd));
            }
            catch (COMException) { /* The edit succeeded even if Word moved the selection. */ }
        }

        private List<Tuple<int,int,string>> ValidateText(dynamic range,PlanReply change,bool plain)
        {
            string current=SelectionMarkup((string)range.WordOpenXML);
            int start=range.Start,end=range.End;
            bool matchesOriginal=start==originalStart && end==originalEnd && current==originalXml;
            bool matchesApplied=start==appliedStart && end==appliedEnd && current==appliedXml;
            if (!matchesOriginal && !matchesApplied) {
                if (!plain || start==end || range.Tables.Count>0 || range.InlineShapes.Count>0 ||
                    range.Fields.Count>0 || range.OMaths.Count>0 || range.ShapeRange.Count>0 || ProtectedKind(XElement.Parse(current))!=null)
                    throw new InvalidOperationException("선택 영역이나 원문이 바뀌었습니다. 다시 읽으세요.");
                if (!ConfirmReplacement(range)) throw new InvalidOperationException("적용을 취소했습니다.");
                if (range.Start!=start || range.End!=end || SelectionMarkup((string)range.WordOpenXML)!=current) throw new InvalidOperationException("원문이 바뀌었습니다.");
            }
            var boundaries=Boundaries((object)range,change is BlocksReply,out _);
            if(boundaries.Count>0 && !(change is BlocksReply))
                throw new InvalidOperationException("Word 원본 범위를 다시 불러오세요.");
            if (matchesApplied && (change is RunsReply runs && runs.unchanged || change is RichReply rich && rich.unchanged))
                throw new InvalidOperationException("변경한 내용이 없습니다.");
            if(blocks!=null && !(change is BlocksReply)) throw InvalidPlan();
            return boundaries;
        }

        private void ApplyPartial(dynamic range,PartialReply change)
        {
            var edit=change.partial;
            int index=edit.first;
            if (change.readId!=readId || trackedParagraphs==null || index<0 || index>=trackedParagraphs.Length || trackedParagraphs[index]==null)
                throw new InvalidOperationException("대상 문단을 다시 읽으세요.");
            dynamic target=((dynamic)trackedParagraphs[index]).Duplicate;
            if(range.StoryType!=1 || target.Start<range.Start || target.End>range.End ||
               !MatchesParagraph(index,target))
                throw new InvalidOperationException("Word 대상 문단이 바뀌었습니다. 다시 읽으세요.");
            if(Boundaries((object)target,true,out _).Count!=0)
                throw new InvalidOperationException("Word 대상 문단이 바뀌었습니다. 다시 읽으세요.");
            if(((string)target.Text ?? "").EndsWith("\r"))target.MoveEnd(1,-1);
            ReplaceChangedText(target,edit.text);
            partial.Visible=false;
        }

        private void ApplyBlocks(dynamic window,BlocksReply change,List<Tuple<int,int,string>> boundaries)
        {
            dynamic doc=window.Document;
            var replacements=change.blocks;
            int previous=-1, boundaryIndex=0;
            foreach(var item in replacements)
            {
                int first=item.first, last=item.last;
                if(blocks==null || first<=previous || last<first || last>=blocks.Length ||
                   Array.FindIndex(blocks,first,last-first+1,b=>b.Item3!=null)>=0)
                    throw new InvalidOperationException("원본 문단 경계를 확인할 수 없습니다.");
                while(boundaryIndex<boundaries.Count && boundaries[boundaryIndex].Item2<=blocks[first].Item1) boundaryIndex++;
                if(boundaryIndex<boundaries.Count && boundaries[boundaryIndex].Item1<blocks[last].Item2)
                    throw new InvalidOperationException("Word 원본 범위가 바뀌었습니다. 다시 불러오세요.");
                if((first!=last || item.remove || item.text.Contains("\r")) &&
                    doc.Range(blocks[first].Item1,blocks[last].Item2).Revisions.Count!=0)
                    throw new InvalidOperationException("변경 추적 문단은 문단 수를 유지하고 글만 수정하세요.");
                for(int j=first;j<=last;j++) {
                    if(listPrefixes[j]==null) continue;
                    if(first!=last || item.remove || string.IsNullOrWhiteSpace(item.text) ||
                       (item.text).Any(char.IsControl) ||
                       ListPrefix(doc.Range(blocks[j].Item1,blocks[j].Item2))!=listPrefixes[j])
                        throw new InvalidOperationException("목록 번호와 항목 구성을 유지하세요.");
                }
                previous=last;
            }
            dynamic recordBlocks=window.Application.UndoRecord;
            recordBlocks.StartCustomRecord(Ui("Word 원본 보존 편집"));
            try
            {
                foreach(var item in replacements.Reverse())
                {
                    string replacement=item.text;
                    dynamic target=doc.Range(blocks[item.first].Item1,blocks[item.last].Item2);
                    if(item.remove)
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

        private void ApplyMixed(dynamic window,MixedReply change)
        {
            var pieces=change.pieces;
            if (pieces.Length!=anchors.Length+1 || pieces.Any(p=>p!=null && (p.Any(char.IsControl) || p.Length>200000)))
                throw new InvalidOperationException("개체가 있는 문단은 같은 줄의 일반 텍스트만 수정할 수 있습니다.");
            dynamic doc=window.Document;
            var mixedEdits = new List<Tuple<int,int,string>>();
            for(int j=0;j<pieces.Length;j++)
            {
                int left=j==0 ? originalStart : anchors[j-1].Item2;
                int right=j==anchors.Length ? originalEnd : anchors[j].Item1;
                string old=plainPieces[j];
                if (j==anchors.Length && old.EndsWith("\r")) { old=old.Substring(0,old.Length-1);right--; }
                if (pieces[j]!=null && old!=pieces[j]) mixedEdits.Add(Tuple.Create(left,right,pieces[j]));
            }
            dynamic undoObject = window.Application.UndoRecord;
            undoObject.StartCustomRecord(Ui("개체 주변 텍스트 수정"));
            try { foreach(var edit in mixedEdits.AsEnumerable().Reverse()) ReplaceChangedText(doc.Range(edit.Item1,edit.Item2),edit.Item3); }
            finally { undoObject.EndCustomRecord(); }
        }

        private static bool SameFormat(RunEdit a,RunEdit b) =>
            a.bold==b.bold && a.italic==b.italic && a.strike==b.strike && a.code==b.code;

        private void ApplyRuns(dynamic window,dynamic range,RunsReply change)
        {
            var paragraphs = change.paragraphs;
            string text = string.Join("\r", paragraphs.Select(p => string.Concat(p.Select(r => r.text))));
            if (text.Length>200000) throw new InvalidOperationException("본문이 너무 깁니다.");
            if (((string)range.Text).EndsWith("\r")) range.MoveEnd(1,-1);
            dynamic document = range.Document;
            int pos = range.Start;
            dynamic record = window.Application.UndoRecord;
            record.StartCustomRecord(Ui("Markdown 본문 적용"));
            try
            {
                range.Text = text;
                if (text.Length>0) document.Range(pos,pos+text.Length).Font.Reset();
                foreach (var paragraph in paragraphs)
                {
                    // Adjacent runs with the same output formatting need only one Word range.
                    for(int i=0;i<paragraph.Length;)
                    {
                        var run=paragraph[i++];
                        int end=pos+run.text.Length;
                        while(i<paragraph.Length && SameFormat(run,paragraph[i]))
                            end+=paragraph[i++].text.Length;
                        if(end==pos) continue;
                        dynamic font=document.Range(pos,end).Font;
                        font.Bold=run.bold ? -1 : 0;
                        font.Italic=run.italic ? -1 : 0;
                        font.StrikeThrough=run.strike ? -1 : 0;
                        string family=run.code ? change.code : change.body;
                        if (!string.IsNullOrEmpty(family)) font.Name=family;
                        pos=end;
                    }
                    pos++;
                }
            }
            finally { record.EndCustomRecord(); }
        }

        private void ApplyCells(dynamic window,dynamic range,CellsReply change)
        {
            if (range.StoryType != 1 || range.Start != originalStart || range.Tables.Count != 1 ||
                range.End != range.Tables[1].Range.End || change.readId != readId)
                throw new InvalidOperationException("선택 영역이나 표 원본이 바뀌었습니다. 표를 다시 읽으세요.");
            if (SelectionMarkup((string)range.WordOpenXML) != originalXml) throw new InvalidOperationException("표의 내용이나 서식이 바뀌었습니다. 표를 다시 읽으세요.");
            RequireUnprotected((object)range);
            dynamic table = range.Tables[1];
            var edits = change.cells;
            foreach (var edit in edits)
            {
                dynamic target = table.Cell(edit.row,edit.column);
                string text = edit.text;
                if ((string)target.Range.Text != edit.oldText+"\r\a" || text.Length > 2000 || text.Any(char.IsControl))
                    throw new InvalidOperationException("셀 원문을 확인할 수 없습니다.");
            }
            dynamic undo = window.Application.UndoRecord;
            undo.StartCustomRecord(Ui("Markdown 표 수정"));
            try
            {
                foreach (var edit in edits)
                {
                    dynamic targetCell = table.Cell(edit.row,edit.column);
                    dynamic cell = targetCell.Range.Duplicate;
                    string text = edit.text;
                    cell.MoveEnd(1,-1);
                    if (edit.xml==null) ReplaceChangedText(cell,text);
                    else if (text.Length == 0) cell.Text = "";
                    else cell.InsertXML(edit.xml);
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
