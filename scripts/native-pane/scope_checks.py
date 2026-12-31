from pathlib import Path
import subprocess
import shutil


def run_complex_scopes(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
    doc.Content.Text="First edit\rOuter begin\rInner text\rOuter end\rTable before\rTable after\rTracked start\rTracked end\rLast edit"
    def span(a,b):
        return doc.Range(doc.Paragraphs(a).Range.Start,doc.Paragraphs(b).Range.End-1)
    doc.ContentControls.Add(0,span(2,4)).Title="Outer"
    doc.ContentControls.Add(0,span(3,3)).Title="Inner"
    doc.TrackRevisions=True
    span(7,8).InsertBefore("Revised ")
    doc.TrackRevisions=False
    pos=span(6,6).Start
    table=doc.Tables.Add(doc.Range(pos,pos),2,2)
    table.Cell(1,1).Range.InsertBefore("CellOne")
    doc.Bookmarks.Add("AcrossTable",doc.Range(span(5,5).Start,table.Range.End+11))
    original=doc.Content.Text
    table.Range.Select()
    subprocess.run([*pane,"[Word 원본 책갈피"],check=True,timeout=60)
    doc.Content.Select()
    subprocess.run([*pane,"[Word 원본 변경 추적","-Blocks"],check=True,timeout=75)
    def verify(text):
        assert doc.Content.Text==text,ascii(doc.Content.Text)
        assert sorted(x.Title for x in doc.ContentControls)==["Inner","Outer"]
        assert "CellOne" in doc.Bookmarks("AcrossTable").Range.Text
        assert doc.Revisions.Count==1 and doc.Revisions(1).Range.Text=="Revised "
    expected=original.replace("First edit","Changed first").replace("Last edit","Changed last")
    verify(expected)
    assert doc.Undo()
    verify(original)
    assert doc.Redo()
    verify(expected)
    print("PASS: nested controls, bookmark spanning table, tracked change")


def run_lists(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
    doc.Content.Text="First edit\rBullet alpha\rBullet beta\rBetween\rNumber first\rNumber second\rHidden start\rHidden middle\rHidden end\rLast edit"
    def span(a,b):
        return doc.Range(doc.Paragraphs(a).Range.Start,doc.Paragraphs(b).Range.End-1)
    span(2,3).ListFormat.ApplyBulletDefault()
    span(5,6).ListFormat.ApplyNumberDefault()
    span(2,2).Words(1).Font.Bold=True
    doc.Bookmarks.Add("_HiddenFixture",span(7,9))
    doc.Bookmarks.ShowHidden=False
    original=doc.Content.Text
    # Drop only the selected suffix, keeping the paragraph mark before the bullet.
    span(1,1).Text="KeepRemove me"
    doc.Range(4,span(3,3).End).Select()
    subprocess.run([*pane,"Remove me","-DeleteBlock"],check=True,timeout=60)
    assert doc.Content.Text==original.replace("First edit","Keep"),ascii(doc.Content.Text)
    assert doc.Paragraphs(2).Range.ListFormat.ListType==2
    assert doc.Undo() and doc.Content.Text==original.replace("First edit","KeepRemove me")
    span(1,1).Text="First edit"
    span(8,8).Select()
    subprocess.run([*pane,"[Word 원본 책갈피"],check=True,timeout=60)
    doc.Content.Select()
    subprocess.run([*pane,"Bullet alpha","-Blocks"],check=True,timeout=60)
    expected=original.replace("First edit","First edit\rAdded before").replace("Between\r","").replace("Bullet alpha","Bullet changed").replace("Number second","Number edited")
    def verify(d,text):
        assert d.Content.Text==text,ascii(d.Content.Text)
        bullet=2 if text==original else 3
        assert d.Paragraphs(bullet).Range.Words(1).Font.Bold
        assert all(d.Paragraphs(i).Range.ListFormat.ListType==2 for i in (bullet,bullet+1))
        assert d.Paragraphs(2).Range.ListFormat.ListType==(2 if text==original else 0)
        assert [d.Paragraphs(i).Range.ListFormat.ListString for i in (5,6)]==["1.","2."]
        assert d.Bookmarks("_HiddenFixture").Range.Text=="Hidden start\rHidden middle\rHidden end"
    verify(doc,expected)
    assert not doc.Bookmarks.ShowHidden
    assert doc.Undo()
    verify(doc,original)
    assert doc.Redo()
    verify(doc,expected)
    saved=fixture/"lists.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    snapshot=fixture/"check-lists.docx"
    shutil.copyfile(saved,snapshot)
    reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
    try: verify(reopened,expected)
    finally: reopened.Close(0)
    print("PASS: native bullet and numbered text, hidden bookmark, bold, undo, redo and reopen")


def run_dense(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
    prefix="outside text\r"*1100
    body="Before fixture\rRemove me\r"+"".join(f"Row {i:04} unchanged\r" for i in range(300))+"Tail fixture\r"
    doc.Content.Text=prefix+body+"other text\r"*16000
    for i in range(1000):
        doc.Bookmarks.Add(f"Outer{i}",doc.Range(i*13,i*13+5))
    start=len(prefix)
    doc.Bookmarks.Add("Inside",doc.Range(start+25,start+31))
    original=doc.Content.Text
    for _ in range(3):
        doc.Range(start,start+len(body)).Select()
        subprocess.run([*pane,"Before fixture","-DeleteBlock"],check=True,timeout=90)
        assert doc.Content.Text==original.replace("Remove me\r","")
        assert doc.Bookmarks("Inside").Range.Text=="Row 00"
        assert doc.Undo() and doc.Content.Text==original
    doc.Range(start,start+len(body)).Select()
    subprocess.run([*pane,"Before fixture","-PartialDraft"],check=True,timeout=60)
    subprocess.run([*pane,"선택한 본문을 적용했습니다.","-PartialApply"],check=True,timeout=60)
    assert doc.Content.Text==original.replace("Before fixture","Local fixture")
    assert doc.Undo() and doc.Content.Text==original
    print("PASS: dense document",len(original),"characters",doc.Bookmarks.Count,"bookmarks")


def run_embeds(word,doc,fixture):
    from zipfile import ZipFile
    from xml.etree import ElementTree as ET
    payload=fixture/"payload.docx"
    doc.Content.Text="Embedded content"
    doc.SaveAs2(str(payload),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    doc=word.Documents.Add()
    doc.Content.Text="First edit\rChart here\rEmbedded here\rLast edit"
    base=fixture/"base.docx"
    doc.SaveAs2(str(base),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    # Add a cached chart directly to the fixture so the test never starts Excel.
    source=fixture/"chart.docx"
    with ZipFile(base) as src, ZipFile(source,"w") as dst:
        for name in src.namelist():
            data=src.read(name)
            if name=="word/document.xml":
                assert b"Chart here" in data
                data=data.replace(b"<w:t>Chart here",b"""<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
                <wp:extent cx="2000000" cy="1100000"/><wp:docPr id="300" name="Fixture"/>
                <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="fixtureChart"/>
                </a:graphicData></a:graphic></wp:inline></w:drawing><w:t>Chart here""")
                data=data.replace(b"<w:t>Embedded here",b"""<w:object w:dxaOrig="720" w:dyaOrig="720">
                <v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_i1025" style="width:36pt;height:36pt" o:ole="">
                <v:imagedata r:id="preview"/></v:shape>
                <o:OLEObject Type="Embed" ProgID="Word.Document.12" ShapeID="_x0000_i1025" DrawAspect="Icon" ObjectID="_1234567890" r:id="payload"/>
                </w:object><w:t>Embedded here""")
                assert b'fixtureChart' in data and b'ProgID' in data
            elif name=="word/_rels/document.xml.rels":
                data=data.replace(b"</Relationships>",b'<Relationship Id="fixtureChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/><Relationship Id="payload" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/content.docx"/><Relationship Id="preview" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/icon.png"/></Relationships>')
            elif name=="[Content_Types].xml":
                data=data.replace(b"</Types>",b'<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/word/embeddings/content.docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/><Override PartName="/word/media/icon.png" ContentType="image/png"/></Types>')
            dst.writestr(name,data)
        from base64 import b64decode
        dst.write(payload,"word/embeddings/content.docx")
        dst.writestr("word/media/icon.png",b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="))
        dst.writestr("word/charts/chart1.xml",b"""<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea>
            <c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>17</c:v></c:pt><c:pt idx="1"><c:v>42</c:v></c:pt>
            </c:numLit></c:val></c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>""")
    doc=word.Documents.Open(str(source),AddToRecentFiles=False)
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
    old=doc.Content.Text
    doc.Content.Select()
    subprocess.run([*pane,"[Word 원본 차트","-Blocks"],check=True,timeout=75)
    expected=old.replace("First edit","Changed first").replace("Last edit","Changed last")
    assert doc.Content.Text==expected and doc.InlineShapes.Count==2
    assert doc.Undo() and doc.Content.Text==old
    assert doc.Redo() and doc.Content.Text==expected
    saved=fixture/"preserved.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    with ZipFile(saved) as dst, ZipFile(source) as src:
        def embedded(z):
            return z.read(next(n for n in z.namelist() if n.startswith("word/embeddings/")))
        assert embedded(src)==embedded(dst)
        chart=ET.fromstring(dst.read("word/charts/chart1.xml"))
        assert [v.text for v in chart.findall(".//{*}pt/{*}v")]==["17","42"]
    doc=word.Documents.Open(str(saved),ReadOnly=True,AddToRecentFiles=False)
    assert doc.Content.Text==expected and doc.InlineShapes.Count==2
    print("PASS: chart values and embedded Word payload survived edits, Undo/Redo and reopen")


def run_boundaries(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
    doc.Content.Text="First edit\rBook start\rBook middle\rBook end\rNote start\rNote middle\rNote end\rBox start\rBox middle\rBox end\rDiagram\rLast edit"
    def span(first,last):
        return doc.Range(doc.Paragraphs(first).Range.Start,doc.Paragraphs(last).Range.End-1)
    doc.Bookmarks.Add("Across",span(2,4))
    doc.Comments.Add(span(5,7),"Keep scope")
    doc.ContentControls.Add(0,span(8,10)).Title="Across box"
    span(3,3).Font.Italic=True
    for i,label in [(3,"책갈피"),(6,"메모"),(9,"콘텐츠 컨트롤")]:
        span(i,i).Select()
        subprocess.run([*pane,"[Word 원본 "+label],check=True,timeout=75)
        print("PASS: middle paragraph",i)
    pos=doc.Paragraphs(11).Range.Start
    art=doc.InlineShapes.AddSmartArt(word.SmartArtLayouts(1),doc.Range(pos,pos))
    art.SmartArt.AllNodes(1).TextFrame2.TextRange.Text="Keep diagram"
    old=doc.Content.Text
    doc.Content.Select()
    subprocess.run([*pane,"[Word 원본 SmartArt","-Blocks"],check=True,timeout=60)
    def verify(d,text):
        assert d.Content.Text==text,ascii(d.Content.Text)
        assert d.Bookmarks("Across").Range.Text=="Book start\rBook middle\rBook end"
        assert d.Paragraphs(3).Range.Characters(1).Font.Italic
        assert d.Comments(1).Scope.Text=="Note start\rNote middle\rNote end"
        assert d.Comments(1).Range.Text=="Keep scope"
        assert d.ContentControls(1).Title=="Across box"
        assert "Box middle" in d.ContentControls(1).Range.Text
        assert d.InlineShapes(1).SmartArt.AllNodes(1).TextFrame2.TextRange.Text=="Keep diagram"
    expected=old.replace("First edit","Changed first").replace("Last edit","Changed last")
    verify(doc,expected)
    assert doc.Undo()
    verify(doc,old)
    assert doc.Redo()
    verify(doc,expected)
    saved=fixture/"boundaries.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    snapshot=fixture/"reopen.docx"
    shutil.copyfile(saved,snapshot)
    reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
    try: verify(reopened,expected)
    finally: reopened.Close(0)
    print("PASS: enclosing ranges, SmartArt, edits, Undo/Redo and reopen")


def run_protected(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=40)
    doc.Content.Text="First edit\rFootnote text\rLink label\rBookmark text\rComment text\rField text\rEndnote text\rControl text\rList text\rLast edit"
    def target(text):
        r=doc.Content.Duplicate
        assert r.Find.Execute(text,MatchWildcards=False)
        return r
    doc.Range(0,5).Font.Bold=True
    doc.Bookmarks.Add("FixtureKey",target("Bookmark text"))
    doc.Hyperlinks.Add(target("Link label"),"https://example.org/fixture")
    doc.Comments.Add(target("Comment text"),"Keep comment")
    doc.ContentControls.Add(1,target("Control text")).Title="Fixture control"
    target("List text").ListFormat.ApplyBulletDefault()
    for text,notes,label in [("Footnote text",doc.Footnotes,"Foot body"),("Endnote text",doc.Endnotes,"End body")]:
        r=target(text)
        r.Collapse(0)
        note=notes.Add(r)
        note.Range.Text=label
        assert label in note.Range.Text
    r=target("Field text")
    r.Collapse(0)
    doc.Fields.Add(r,33)
    old=doc.Content.Text
    doc.Content.Select()
    subprocess.run([*pane,"[Word 원본 각주","-Blocks"],check=True,timeout=60)
    def verify(d,expected):
        assert d.Content.Text==expected,ascii(d.Content.Text)
        assert d.Bookmarks("FixtureKey").Range.Text=="Bookmark text"
        assert d.Hyperlinks(1).Address=="https://example.org/fixture"
        assert d.Comments(1).Range.Text=="Keep comment"
        assert d.ContentControls(1).Title=="Fixture control"
        assert d.Paragraphs(9).Range.ListFormat.ListType!=0
        assert "Foot body" in d.Footnotes(1).Range.Text and "End body" in d.Endnotes(1).Range.Text
        assert any(field.Type==33 for field in d.Fields)
    expected=old.replace("First edit","Changed first").replace("Last edit","Changed last")
    verify(doc,expected)
    assert doc.Undo()
    verify(doc,old)
    assert doc.Redo()
    verify(doc,expected)
    saved=fixture/"protected.docx"
    doc.SaveAs2(str(saved),FileFormat=16)
    snapshot=fixture/"check-protected.docx"
    shutil.copyfile(saved,snapshot)
    reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
    try: verify(reopened,expected)
    finally: reopened.Close(0)
    print("PASS: notes, hyperlink, bookmark, comment, field, content control and list survived edits, Undo/Redo and reopen")
