using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Microsoft.Web.WebView2.Core;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private void ReadSelection(CoreWebView2 core)
        {
            if (core.Source != EditorUrl) return;
            string message;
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
                blocks=null;
                var tableEnds=new Dictionary<int,int>();
                bool wholeTable=ReadTable((object)range,selectionStart,selectionEnd,tableEnds);
                bool blockMode=!wholeTable && tableEnds.Count>0;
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
                // Keep the original package only in Word. Allow media-heavy block
                // selections without raising the WebView message limit.
                if (xml.Length > (blockMode ? 24000000 : 8000000)) throw new InvalidOperationException("선택 영역의 데이터가 너무 큽니다.");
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
                // Word may remove list formatting on import of list-style-type:none.
                if(!wholeTable && System.Text.RegularExpressions.Regex.IsMatch(text,@"(?:^|\r)[☐☑] "))
                    blockMode=true;
                blockMode |= hasBreaks;
                var paragraphTexts=new Dictionary<int,string>();
                var previews=new Dictionary<int,string>();
                bool mapped=blockMode && ReadBlocks((object)doc,(object)range,selectionStart,selectionEnd,
                    snapshot,text,special,hasBreaks,hasLists,shapePositions,boundaries,tableEnds,paragraphTexts,previews);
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
                var blockData=blockMode ? DescribeBlocks((object)doc,objects,mapped,text,selectionStart,paragraphTexts,previews) : null;
                ReadText((object)doc,objects,blockMode,selectionStart,selectionEnd);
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
                // Block previews already carry the text and their own object ranges.
                // Serialize inside the read guard so an oversized message invalidates the snapshot.
                var result = new {
                    tracking=(bool)doc.TrackRevisions,documentName=(string)doc.Name,
                    caretOffset=caret<0 ? -1 : caret-selectionStart,draftKey=DraftKey(doc),
                    blockData,kind="selection",text=blockMode ? null : text,xml=blockMode ? null : xml,
                    wholeTable,readId,pictureAlt,objects=blockMode ? null : objects,sidecars,start=selectionStart
                };
                var serializer=new System.Web.Script.Serialization.JavaScriptSerializer {MaxJsonLength=24000000};
                try { message=serializer.Serialize(result); }
                catch(InvalidOperationException) { throw new InvalidOperationException("선택 영역의 데이터가 너무 큽니다."); }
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
                message=new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(new {kind="read-error",message=error.Message});
            }
            core.PostWebMessageAsJson(message);
        }

        private static bool ReadTable(dynamic range,int selectionStart,int selectionEnd,Dictionary<int,int> tableEnds)
        {
            bool wholeTable = false;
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
                }
            }
            return wholeTable;
        }

        private bool ReadBlocks(dynamic doc,dynamic range,int selectionStart,int selectionEnd,
            string snapshot,string text,bool special,bool hasBreaks,bool hasLists,SortedSet<int> shapePositions,
            List<Tuple<int,int,string>> boundaries,Dictionary<int,int> tableEnds,Dictionary<int,string> paragraphTexts,Dictionary<int,string> previews)
        {
            var spans=new System.Collections.Generic.List<Tuple<int,int,string>>();
            var snapshots=new List<string>();
            var prefixes=new Dictionary<int,string>();
            var editable=new Dictionary<int,object>();
            // A table, wrapper or clipped run falls back to Word ranges.
            var root=XElement.Parse(snapshot,LoadOptions.PreserveWhitespace);
            var flat=root.Elements().All(e=>e.Name==WordNs+"p" || e.Name==WordNs+"sectPr")
                ? root.Elements(WordNs+"p").ToArray() : Array.Empty<XElement>();
            bool hasPictures=range.InlineShapes.Count!=0, hasMath=range.OMaths.Count!=0, hasFields=range.Fields.Count!=0;
            bool mapped=!hasBreaks && !hasLists && shapePositions.Count==0 && !hasFields &&
                !hasPictures && !hasMath && tableEnds.Count==0 &&
                CanMapText(flat,text,selectionEnd-selectionStart);
            bool tracking=doc.TrackRevisions;
            // Indexing all paragraphs pays off on large full reads by avoiding per-paragraph WordOpenXML calls.
            const int snapshotThreshold=64;
            var plainSnapshots=!mapped && selectionStart==0 &&
                selectionEnd==doc.Content.End && root.Elements().Take(snapshotThreshold).Count()==snapshotThreshold
                ? PlainSnapshots(root,tracking) : null;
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
                bool fields=hasFields && p.Fields.Count>0;
                bool hasObjects=fields || (hasPictures && p.InlineShapes.Count>0) ||
                    (hasMath && p.OMaths.Count>0);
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
                if(kind==null && hasObjects) {
                    kind="개체 문단";
                    // SelectionMarkup already contains the normalized body used for
                    // classification. Preview consumes only content, never media IDs.
                    if(!fields && markup!=null) previews.Add(at,markup);
                }
                if(kind==null) {
                    editable.Add(at,(object)p);
                    paragraphTexts.Add(at,paragraphText);
                }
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
            return mapped;
        }

        private object[] DescribeBlocks(dynamic doc,List<object> objects,bool mapped,string text,int selectionStart,Dictionary<int,string> paragraphTexts,Dictionary<int,string> previews)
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
                if(paragraphTexts.TryGetValue(block.Item1,out var paragraphText)) {
                    descriptions.Add(new {kind=block.Item3,prefix=listPrefixes[index],text=paragraphText,start=block.Item1});
                    continue;
                }
                if(block.Item3=="표" || block.Item3=="변경 추적" || block.Item3=="특수 서식") {
                    // These labels never display a text excerpt, even for a huge table.
                    descriptions.Add(new {kind=block.Item3,text="",start=block.Item1});
                    continue;
                }
                dynamic part=doc.Range(block.Item1,block.Item2);
                previews.TryGetValue(block.Item1,out var cached);
                bool preview=block.Item3=="개체 문단" && first<next && (cached!=null || part.Fields.Count==0);
                descriptions.Add(new {kind=block.Item3,prefix=listPrefixes[index],text=(string)part.Text,start=block.Item1,
                    xml=preview ? cached ?? XDocument.Parse((string)part.WordOpenXML)
                        .Descendants(XName.Get("body","http://schemas.openxmlformats.org/wordprocessingml/2006/main"))
                        .Single().ToString(SaveOptions.DisableFormatting) : null,
                    objects=preview ? new ArraySegment<object>(ordered,first,next-first).ToArray() : null});
            }
            return descriptions.ToArray();
        }

        private void ReadText(dynamic doc,List<object> objects,bool blockMode,int selectionStart,int selectionEnd)
        {
            anchors=blockMode ? Array.Empty<Tuple<int,int>>() : objects.Cast<dynamic>().Select(o=>Tuple.Create((int)o.start,(int)o.end)).OrderBy(o=>o.Item1).ToArray();
            plainPieces=anchors.Length==0 ? Array.Empty<string>() : Enumerable.Range(0,anchors.Length+1).Select(j=>{
                int left=j==0 ? selectionStart : anchors[j-1].Item2;
                int right=j==anchors.Length ? selectionEnd : anchors[j].Item1;
                return right>=left ? (string)doc.Range(left,right).Text ?? "" : "";
            }).ToArray();
        }
    }
}
