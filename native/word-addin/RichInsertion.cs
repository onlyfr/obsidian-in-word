using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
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

        // Selecting the whole imported range expands headings. Collapse only after restoring selection.
        private static void CollapseNotes(dynamic window,List<dynamic> folds)
        {
            if (folds.Count==0) return;
            window.Selection.Collapse(1);
            foreach (dynamic heading in folds) heading.Paragraphs[1].CollapsedState=true;
        }

        private int InsertRich(dynamic window,dynamic range,RichReply change,List<dynamic> folds,List<string> failedFiles)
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
                                failedFiles.Add(item.file);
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
    }
}
