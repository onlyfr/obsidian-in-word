"""Ordered regression checks sharing one Word document and pane."""
from pathlib import Path
import json
import shutil
import subprocess
from urllib.parse import quote


def exercise(word,doc,fixture,repo,upgrade_file):
    if upgrade_file:
        doc.Content.Text="Test workspace"
        upgrade = word.Documents.Open(str(upgrade_file))
        try:
            upgrade.Content.Select()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(upgrade.ActiveWindow.Hwnd),"Upgrade fixture","-Open","-EditText"],check=True,timeout=45)
            assert upgrade.Content.Text=="revised\r" and upgrade.Range(0,7).Font.Bold==-1
        finally:
            upgrade.Close(0)
            doc.Activate()
        print("PASS: earlier native build opened in Word, upgraded in place and edited the saved document")
    doc.Content.Text = "Before normal bold end\r\rsecond line after"
    doc.Range(14,18).Font.Bold = True
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
    doc.Range(7,35).Select()
    before = (doc.Content.Text, doc.Range(14,18).Font.Bold, word.Selection.Start, word.Selection.End, doc.Saved)
    subprocess.run(["powershell.exe", "-NoProfile", "-File", str(Path(__file__).with_name("open.ps1")),
                    str(doc.ActiveWindow.Hwnd),"-ReadOnly"], check=True, timeout=45)
    assert before == (doc.Content.Text, doc.Range(14,18).Font.Bold, word.Selection.Start, word.Selection.End, doc.Saved)
    subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                    str(doc.ActiveWindow.Hwnd),"normal **bold** end","-EditText"],check=True,timeout=30)
    assert doc.Content.Text == "Before revised after\r"
    assert doc.Range(7,14).Font.Bold == -1
    assert word.Selection.Range.Text=="revised",repr(word.Selection.Range.Text)
    assert doc.Undo() and doc.Content.Text == before[0]
    doc.Content.Text="한글 😀abc 끝"
    doc.Range(5,8).Font.Bold=True
    doc.Range(5,5).Select()
    subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                    str(doc.ActiveWindow.Hwnd),"한글 😀**abc** 끝","-EditText"],check=True,timeout=30)
    assert word.Selection.Start==word.Selection.End==6 and doc.Content.Text=="한글 😀abc 수정\r"
    print("PASS: Korean and emoji caret through bold Markdown")
    doc.Content.Text="Roundtrip bold\r\rTail"
    doc.Range(10,14).Font.Bold=True
    doc.Content.Select()
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Roundtrip **bold**","-EditText"],check=True,timeout=30)
    assert doc.Content.Text=="Edited bold\r\rTail\r" and doc.Range(7,11).Font.Bold==-1,repr(doc.Content.Text)
    assert word.Selection.Range.Text==doc.Content.Text
    subprocess.run([*pane,"Edited **bold**"],check=True,timeout=30)
    assert doc.Undo() and doc.Content.Text=="Roundtrip bold\r\rTail\r"
    print("PASS: retained selection and blank paragraph through formatted Markdown round trip")
    check_tables(word,doc,fixture,repo,pane)
    check_equations(word,doc,repo)
    check_blocks(word,doc,fixture,pane)
    check_conflicts(doc,repo,pane)


def neighbors(table):
    return [(cell.Range.Text,cell.Range.Font.Bold,cell.Range.Font.Italic,cell.Range.Font.Name,
             cell.Range.Font.Size,cell.Shading.BackgroundPatternColor,cell.Width)
            for cell in (table.Cell(1,2),table.Cell(2,2))]


def check_tables(word,doc,fixture,repo,pane):
    table = doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
    table.Cell(1,1).Range.InsertBefore("Alpha")
    for row,col,text in [(1,2,"Bold"),(2,1,"Italic"),(2,2,"Plain")]:
        table.Cell(row,col).Range.InsertBefore(text)
    table.Cell(1,2).Range.Font.Bold = True
    table.Cell(2,1).Range.Font.Italic = True
    table.Cell(2,2).Shading.BackgroundPatternColor = 65535
    untouched = neighbors(table)
    for expected in ("| Alpha", "Word 표 1 · 텍스트로 복사"):
        if expected.startswith("Word"):
            table.Rows.Add()
            table.Columns.Add()
            table.Cell(1,3).Range.InsertBefore("Plain")
            table.Cell(3,3).Range.InsertBefore("Plain")
            table.Cell(3,3).Range.Font.Name="Arial"
            table.Cell(3,3).Range.Font.Color=255
            table.Cell(2,1).Merge(table.Cell(3,1))
            table.Cell(1,1).Merge(table.Cell(1,2))
        table.Range.Select()
        original = (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),expected],check=True,timeout=30)
        if expected.startswith("|"):
            assert table.Cell(1,1).Range.Text == "Bold Italic Strike Code Link\r\x07", repr(table.Cell(1,1).Range.Text)
            assert doc.Content.Text == original[0].replace("Alpha","Bold Italic Strike Code Link").replace("Italic\r\x07","Updated\r\x07")
            start = table.Cell(1,1).Range.Start
            assert doc.Range(start,start+4).Font.Bold
            assert doc.Range(start+5,start+11).Font.Italic
            assert doc.Range(start+12,start+18).Font.StrikeThrough
            assert doc.Range(start+19,start+23).Font.Name == "Consolas"
            assert table.Cell(1,1).Range.Hyperlinks.Count == 1
            table.Range.Select()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(doc.ActiveWindow.Hwnd),"**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com"],check=True,timeout=30)
            assert neighbors(table) == untouched
            assert doc.Undo()
            assert doc.Content.Text == original[0] and neighbors(table) == untouched
            assert doc.Redo()
            assert table.Cell(1,1).Range.Hyperlinks.Count == 1 and neighbors(table) == untouched
            first = doc.ActiveWindow
            second = word.Documents.Add()
            def verify_second(stage):
                text=second.Content.Text
                assert text=="Second window draft\r", (stage, len(text or ""), second.Saved)
            second.Content.Text = "Second window draft"
            second.Range(7,13).Font.Bold = True
            subprocess.run([*pane[:-1],str(second.ActiveWindow.Hwnd),"-Open","-OpenOnly"],check=True,timeout=45)
            verify_second("after opening pane")
            second.Content.Select()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(second.ActiveWindow.Hwnd),"Second **window** draft"],check=True,timeout=45)
            verify_second("after read")
            first.Activate()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(first.Hwnd),"**Bold** _Italic_ ~~Strike~~ `Code` [Link](https://example.com","-Existing"],check=True,timeout=30)
            verify_second("after window switch")
            second.Close(0)
            # Alternate accepted reads with refusals so stale status cannot pass a case.
            for case,selection,message in (
                ("caret",doc.Range(0,0),"Roundtrip **bold**"),
                ("partial cell",doc.Range(start,start+2),"표 안을 읽으려면 표 전체를 선택하세요."),
                ("whole cell",table.Cell(2,1).Range,"표 안을 읽으려면 표 전체를 선택하세요."),
                ("body and table",doc.Range(0,table.Range.End),"[Word 원본 표"),
            ):
                doc.Range(0,6).Select()
                def read_expected(status):
                    subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                                    str(first.Hwnd),status],check=True,timeout=30)
                read_expected("불러오기 완료")
                selection.Select()
                state = (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved,neighbors(table))
                read_expected(message)
                assert state == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved,neighbors(table)), case
                print("PASS: selection boundary",case)
            print("PASS: multi-cell apply preserved untouched cells and formatting")
        else:
            assert original == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
            # Add both kinds of embedded content to the already merged row.
            start=table.Cell(1,1).Range.Start
            doc.Range(start,start).InsertBefore("x")
            doc.OMaths.Add(doc.Range(start,start+1))
            picture=doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon16.png"),False,True,doc.Range(start,start))
            picture.AlternativeText="complex-table-picture"
            insert=table.Cell(2,2).Range.End-1
            nested=doc.Tables.Add(doc.Range(insert,insert),2,2)
            nested.Cell(1,1).Range.InsertBefore("Plain")
            nested.Cell(1,1).Range.Font.Bold=True
            nested.Cell(2,1).Merge(nested.Cell(2,2))
            nested.Cell(2,1).Shading.BackgroundPatternColor=65535
            nested.Range.Select()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(doc.ActiveWindow.Hwnd),"중첩 표는 Word에서 편집하세요."],check=True,timeout=30)
            def protected_cells(document=doc):
                table=document.Tables(1)
                inner=table.Tables(1)
                return (inner.NestingLevel,inner.Range.Cells.Count,inner.Cell(1,1).Range.Text,inner.Cell(1,1).Range.Font.Bold,
                        inner.Cell(2,1).Shading.BackgroundPatternColor,table.Cell(1,1).Range.Text,table.Cell(1,1).Range.Hyperlinks.Count,
                        document.OMaths.Count,document.InlineShapes.Count,document.InlineShapes(1).AlternativeText,
                        table.Cell(3,3).Range.Font.Color,table.Cell(3,3).Range.Font.Name,
                        table.Range.Cells.Count,table.Cell(2,1).Range.Text,table.Cell(2,2).Range.Text,table.Cell(2,2).Shading.BackgroundPatternColor)
            preserved=protected_cells()
            table.Range.Select()
            subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                            str(doc.ActiveWindow.Hwnd),"[1행 3열] Plain"],check=True,timeout=35)
            assert table.Cell(1,2).Range.Text=="Revised\r\x07" and table.Cell(3,3).Range.Text=="Changed\r\x07" and protected_cells()==preserved
            assert doc.Undo() and table.Cell(1,2).Range.Text=="Plain\r\x07" and table.Cell(3,3).Range.Text=="Plain\r\x07" and protected_cells()==preserved
            assert doc.Redo() and table.Cell(1,2).Range.Text=="Revised\r\x07" and table.Cell(3,3).Range.Text=="Changed\r\x07" and protected_cells()==preserved
            saved=fixture/"complex-table.docx"
            doc.SaveAs2(str(saved),FileFormat=16)
            snapshot=fixture/"complex-table-reopened.docx"
            shutil.copyfile(saved,snapshot)
            reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
            try:
                assert protected_cells(reopened)==preserved and reopened.Tables(1).Cell(1,2).Range.Text=="Revised\r\x07"
                assert reopened.Tables(1).Cell(3,3).Range.Text=="Changed\r\x07"
            finally:
                reopened.Close(0)
                doc.Activate()
            print("PASS: complex table plain cell edit, Undo/Redo and reopen preserve merged cell, equation, link, image and shading")


def check_equations(word,doc,repo):
    doc.Content.Text = "Picture fixture"
    picture = doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon16.png"),False,True,doc.Range(0,0))
    pane = ["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    for alt,expected in [("photo","일반 그림은 Word 원본으로 유지합니다."),
                         ("owb:math:01234567 x^2","$x^2$"),
                         ("owb:math:01234567:d x^2","$$"),
                         ("owb:math:01234567 x…","그림 설명에 전체 수식이 없어 원본을 유지합니다.")]:
        picture.AlternativeText = alt
        picture.Range.Select()
        state = doc.Content.Text,doc.Saved,word.Selection.Start,word.Selection.End
        subprocess.run([*pane,expected],check=True,timeout=30)
        assert doc.InlineShapes.Count == 1 and picture.AlternativeText == alt
        assert state == (doc.Content.Text,doc.Saved,word.Selection.Start,word.Selection.End)
    latex = "+".join(["x"]*100)
    payload = quote(json.dumps({"01234567":{"kind":"mathimg","html":"","latex":latex}}),safe="")
    part = doc.CustomXMLParts.Add('<sidecar xmlns="urn:obsidian-in-word:sidecar:v1">'+payload+'</sidecar>')
    picture.Range.Select()
    subprocess.run([*pane,"$"+latex+"$"],check=True,timeout=30)
    picture.AlternativeText = "owb:math:abcdef12 t"
    doc.Range(0,0).InsertBefore("Before ")
    doc.Content.Select()
    subprocess.run([*pane,"Before $t$Picture fixture"],check=True,timeout=30)
    picture.AlternativeText = "ordinary photo"
    doc.Content.Select()
    subprocess.run([*pane,"Before [그림 · Word 원본 유지]Picture fixture"],check=True,timeout=30)
    original_picture = doc.Content.Text
    subprocess.run([*pane,"Before [그림 · Word 원본 유지]Picture fixture","-Mixed"],check=True,timeout=30)
    assert doc.Content.Text == original_picture.replace("fixture","fixture changed"), (repr(original_picture),repr(doc.Content.Text))
    assert doc.InlineShapes.Count == 1 and part.XML.find(payload) >= 0 and picture.AlternativeText=="ordinary photo"
    assert doc.Undo() and doc.Content.Text == original_picture
    # Word's no-bar fraction is outside the editable LaTeX subset.
    doc.Content.Text="Before x after"
    eq=doc.OMaths.Add(doc.Range(7,8)).OMaths(1)
    frac=eq.Functions.Add(eq.Range,7).Frac  # wdOMathFunctionFrac
    frac.Type=1  # wdOMathFracNoBar
    frac.Num.Range.Text="a"
    frac.Den.Range.Text="b"
    original=doc.Content.Text
    operands=(frac.Num.Range.Text,frac.Den.Range.Text)
    def check_fraction():
        assert doc.OMaths.Count==1
        current=doc.OMaths(1).Functions(1).Frac
        assert current.Type==1 and (current.Num.Range.Text,current.Den.Range.Text)==operands
    check_fraction()
    doc.Content.Select()
    subprocess.run([*pane,"[Word 수식 · 원본 유지]","-Mixed"],check=True,timeout=30)
    assert doc.Content.Text==original.replace("after","after changed")
    check_fraction()
    assert doc.Undo() and doc.Content.Text==original
    check_fraction()
    assert doc.Redo()
    check_fraction()
    print("PASS: native no-bar fraction survived surrounding text editing and Undo/Redo")
    doc.Content.Text="Cancel fixture"
    doc.Content.Select()
    subprocess.run([*pane,"Cancel fixture","-EditText"],check=True,timeout=40)
    assert doc.OMaths.Count==1 and doc.InlineShapes.Count==0
    doc.Content.Select()
    subprocess.run([*pane,r"Before $\cancel{x}+\bcancel{y}+\xcancel{z}$ after"],check=True,timeout=30)
    assert doc.Undo() and doc.Content.Text=="Cancel fixture\r"
    assert doc.Redo() and doc.OMaths.Count==1
    print("PASS: three editable cancellation directions and Word round trip")
    doc.Content.Text="Fence fixture"
    doc.Content.Select()
    subprocess.run([*pane,"Fence fixture","-EditText"],check=True,timeout=40)
    assert "$first$" in doc.Content.Text and "$literal$" in doc.Content.Text
    assert doc.OMaths.Count==1 and doc.InlineShapes.Count==0
    assert doc.Undo() and doc.Content.Text=="Fence fixture\r"
    print("PASS: code examples remained literal while the following formula became a Word equation")
    doc.Content.Text = "Before y after"
    doc.OMaths.Add(doc.Range(7,8))
    doc.Content.Select()
    before = doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved
    subprocess.run([*pane,"Before $y$ after"],check=True,timeout=30)
    assert doc.OMaths.Count == 1 and before == (doc.Content.Text,word.Selection.Start,word.Selection.End,doc.Saved)
    subprocess.run([*pane,"Before $y$ after","-Mixed"],check=True,timeout=30)
    assert doc.Content.Text == before[0].replace("after","after changed") and doc.OMaths.Count==1
    assert doc.Undo() and doc.Content.Text==before[0] and doc.OMaths.Count==1
    doc.Content.Select()
    subprocess.run([*pane,"Before $y$ after","-Equation"],check=True,timeout=30)
    assert doc.OMaths.Count==1 and "after" in doc.Content.Text and "Before" in doc.Content.Text, repr(doc.Content.Text)
    assert doc.Undo() and doc.Content.Text==before[0]
    doc.Content.Font.Name = "Cambria Math"
    doc.Content.Select()
    subprocess.run([*pane,"Before $y$ after","-Raster"],check=True,timeout=40)
    assert doc.InlineShapes.Count==1 and doc.OMaths.Count==0 and "x^2" in doc.InlineShapes.Item(1).AlternativeText
    sidecar_parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
    assert sidecar_parts.Count==1
    from urllib.parse import unquote
    from xml.etree.ElementTree import fromstring
    entries=json.loads(unquote(fromstring(sidecar_parts.Item(1).XML).text))
    assert entries["01234567"]["latex"]==latex
    equation_entry=next(entry for entry in entries.values() if entry.get("latex")=="x^2")
    assert "Cambria%20Math" in equation_entry["renderProfile"]
    doc.Content.Select()
    subprocess.run([*pane,"$x^2$"],check=True,timeout=30)
    assert doc.Undo() and doc.Content.Text==before[0]
    # Reapply following Undo and check that only one sidecar remains.
    doc.Content.Select()
    subprocess.run([*pane,"Before $y$ after","-Raster"],check=True,timeout=40)
    assert doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1").Count==1
    parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
    part_id=parts.Item(1).Id
    doc.Content.Text = "Before y after"
    doc.OMaths.Add(doc.Range(7,8))
    doc.Content.Font.Name = "Cambria Math"
    doc.Content.Select()
    subprocess.run([*pane,"Before $y$ after","-Raster"],check=True,timeout=40)
    parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
    assert parts.Count==1 and parts.Item(1).Id==part_id
    print("PASS: stable sidecar ID, document-font picture and native Word equation")


def check_blocks(word,doc,fixture,pane):
    doc.Content.Text = "Before fixture\rShape anchor\rTail"
    shape=doc.Shapes.AddShape(1,30,30,50,50,doc.Range(15,15))
    table=doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
    table.Cell(1,1).Range.InsertBefore("Merged")
    table.Cell(1,1).Merge(table.Cell(1,2))
    doc.Content.Select()
    previous=doc.Content.Text
    subprocess.run([*pane,"[Word 원본 부동 개체 문단","-Blocks"],check=True,timeout=30)
    assert doc.Content.Text==previous.replace("Before","Added\rRevised") and doc.Shapes.Count==1 and doc.Tables.Count==1
    assert doc.Undo() and doc.Content.Text==previous
    doc.Range(0,0).InsertBefore("Keep style\r")
    doc.Range(0,4).Font.Bold=True
    doc.Range(5,10).Font.Italic=True
    doc.Content.Select()
    subprocess.run([*pane,"Keep style","-Blocks"],check=True,timeout=30)
    assert doc.Content.Text.startswith("Keep style\rNew line\rBefore fixture")
    assert doc.Range(0,4).Font.Bold==-1 and doc.Range(5,10).Font.Italic==-1
    assert doc.Undo() and doc.Content.Text.startswith("Keep style\rBefore fixture")
    doc.Range(0,11).Delete()
    # Two disjoint edits must leave the intervening formatted Word runs intact.
    doc.Range(0,0).InsertBefore("First edit\rStyled middle\rLast edit\r")
    def middle_format():
        middle=doc.Content.Duplicate
        assert middle.Find.Execute("Styled middle")
        return (doc.Range(middle.Start,middle.Start+6).Font.Bold,
                doc.Range(middle.Start+7,middle.End).Font.Italic)
    doc.Range(11,17).Font.Bold=True
    doc.Range(18,24).Font.Italic=True
    assert middle_format()==(-1,-1)
    before_disjoint=doc.Content.Text
    doc.Content.Select()
    subprocess.run([*pane,"First edit","-Blocks"],check=True,timeout=30)
    expected=before_disjoint.replace("First edit","Changed first").replace("Last edit","Changed last")
    assert doc.Content.Text==expected and middle_format()==(-1,-1)
    assert doc.Undo() and doc.Content.Text==before_disjoint and middle_format()==(-1,-1)
    assert doc.Redo() and doc.Content.Text==expected and middle_format()==(-1,-1)
    assert doc.Shapes.Count==1 and doc.Tables.Count==1
    print("PASS: disjoint edits preserve intervening formatted runs through Undo/Redo")
    # Preserve both ends of a formatted paragraph when its middle changes.
    doc.Range(0,0).InsertBefore("Prefix\tBefore Suffix\r")
    doc.Range(0,6).Font.Italic=True
    doc.Range(14,20).Font.Bold=True
    doc.Content.Select()
    subprocess.run([*pane,"Before Suffix","-PartialDraft"],check=True,timeout=30)
    doc.Content.Select()
    subprocess.run([*pane,"선택한 본문을 적용했습니다.","-PartialApply"],check=True,timeout=30)
    assert doc.Content.Text.startswith("Prefix\tLocal Suffix\r")
    assert doc.Range(0,6).Font.Italic==-1 and doc.Range(13,19).Font.Bold==-1
    assert doc.Undo() and doc.Content.Text.startswith("Prefix\tBefore Suffix\r")
    assert doc.Redo() and doc.Range(13,19).Font.Bold==-1
    print("PASS: partial replacement preserves a tab, formatted prefix and suffix")
    # Keep a small mixed selection in the middle of a much larger document.
    shape.Delete()
    doc.Content.Text = "\r".join(f"Paragraph {i:04} " + "abcdefghij " * 9 for i in range(2500))
    first = doc.Paragraphs(1200).Range.Start
    doc.Range(first, first).InsertBefore("Before fixture\rRemove me\rKept bold\r")
    end = doc.Paragraphs(1250).Range.Start
    anchor = doc.Range(end-5,end-5)
    box = doc.Shapes.AddTextbox(1,30,30,80,30,anchor)
    box.TextFrame.TextRange.Text = "Box payload"
    table = doc.Tables.Add(doc.Range(end,end),2,2)
    table.Cell(1,1).Merge(table.Cell(1,2))
    table.Cell(1,1).Range.InsertBefore("Merged fixture")
    for i in range(12):
        doc.Shapes.AddShape(1,10,10,8,8,doc.Range(120*i,120*i))
    def locate(text):
        found = doc.Content.Duplicate
        assert found.Find.Execute(text,MatchWildcards=False)
        return found.Start
    first = locate("Before fixture")
    bold_start = locate("Kept bold")
    doc.Range(bold_start,bold_start+4).Font.Bold = True
    end = table.Range.End
    original = doc.Content.Text
    def verify_large(expected, bold_at):
        assert doc.Content.Text == expected
        assert doc.Range(bold_at,bold_at+4).Font.Bold == -1
        assert doc.Shapes.Count == 13 and box.TextFrame.TextRange.Text.rstrip("\r") == "Box payload", (doc.Shapes.Count,repr(box.TextFrame.TextRange.Text))
        assert doc.Tables.Count == 1 and doc.Tables(1).Cell(1,1).Range.Text == "Merged fixture\r\x07", (doc.Tables.Count,repr(table.Cell(1,1).Range.Text))
    doc.Content.Select()
    subprocess.run([*pane,"200,000자까지"],check=True,timeout=30)
    verify_large(original,bold_start)
    for trial in range(3):
        doc.Range(first,end).Select()
        subprocess.run([*pane,"Before fixture","-DeleteBlock"],check=True,timeout=90)
        changed = original.replace("Remove me\r","")
        verify_large(changed,bold_start-len("Remove me\r"))
        assert doc.Undo()
        verify_large(original,bold_start)
        assert doc.Redo()
        verify_large(changed,bold_start-len("Remove me\r"))
        if trial == 2:
            saved = Path(fixture) / "large-edited.docx"
            doc.SaveAs2(str(saved),FileFormat=16)
            copy = saved.with_name("reopen.docx")
            shutil.copyfile(saved,copy)
            reopened = word.Documents.Open(str(copy),ReadOnly=True)
            try:
                assert reopened.Content.Text == changed and reopened.Tables.Count == 1 and reopened.Shapes.Count == 13
                assert reopened.Tables(1).Cell(1,1).Range.Text == "Merged fixture\r\x07"
                assert any(s.Type == 17 and s.TextFrame.TextRange.Text.rstrip("\r")=="Box payload" for s in reopened.Shapes)
                found = reopened.Content.Duplicate
                assert found.Find.Execute("Kept bold") and reopened.Range(found.Start,found.Start+4).Font.Bold == -1
            finally:
                reopened.Close(0)
                doc.Activate()
        assert doc.Undo()
        verify_large(original,bold_start)
    print(f"PASS: {len(original)} characters, three mixed-selection deletion/undo/redo cycles",flush=True)
    doc.Range(first,end).Select()
    subprocess.run([*pane,"Before fixture","-PartialDraft"],check=True,timeout=30)
    neighbor = doc.Range(bold_start,bold_start+4)
    neighbor.Font.Italic = True
    doc.Range(first,end).Select()
    subprocess.run([*pane,"선택한 본문을 적용했습니다.","-PartialApply"],check=True,timeout=30)
    verify_large(original.replace("Before fixture","Local fixture"),bold_start-1)
    assert doc.Range(bold_start-1,bold_start+3).Font.Italic == -1
    assert doc.Undo()
    verify_large(original,bold_start)
    assert doc.Range(bold_start,bold_start+4).Font.Italic == -1
    for item in list(doc.Shapes):
        item.Delete()


def check_conflicts(doc,repo,pane):
    doc.Content.Text="Twin pictures"
    doc.Content.Font.Reset()  # This fixture exercises plain text around two pictures.
    first_picture=doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon16.png"),False,True,doc.Range(0,0))
    second_picture=doc.InlineShapes.AddPicture(str(repo / "scripts/native-pane/fixtures/icon32.png"),False,True,doc.Range(1,1))
    first_picture.AlternativeText="First";second_picture.AlternativeText="Second"
    doc.Content.Select()
    old=doc.Content.Text
    subprocess.run([*pane,"<!-- Word 개체 2 -->","-Mixed"],check=True,timeout=30)
    assert doc.Content.Text==old[:-1]+" changed\r" and doc.InlineShapes.Count==2
    assert first_picture.AlternativeText=="First" and second_picture.AlternativeText=="Second"
    assert doc.Undo() and doc.Content.Text==old
    # Read the same editable table, then change Word after the editor draft is prepared.
    doc.Content.Text = "Conflict fixture"
    table = doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
    table.Cell(1,1).Range.InsertBefore("Alpha")
    table.Cell(2,1).Range.InsertBefore("Original")
    insert=table.Cell(2,2).Range.Start
    nested=doc.Tables.Add(doc.Range(insert,insert),1,1)
    nested.Cell(1,1).Range.InsertBefore("Plain")
    table.Cell(1,1).Range.InsertBefore("Plain")
    table.Range.Select()
    pane = ["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"[1행 1열] PlainAlpha","-DraftOnly"],check=True,timeout=30)
    nested.Cell(1,1).Range.InsertBefore("External ")
    table.Range.Select()
    external = doc.Content.Text,neighbors(table)
    subprocess.run([*pane,"표의 내용이나 서식이 바뀌었습니다.","-ApplyOnly"],check=True,timeout=30)
    assert (doc.Content.Text,neighbors(table)) == external
    print("PASS: stale multi-cell draft refused before first write")
    # Begin the partial-conflict cases with a clean draft in the same pane.
    doc.Content.Text="Before fixture\rAnchor body"
    doc.Shapes.AddShape(1,30,30,50,50,doc.Range(15,15))
    previous=doc.Content.Text
    for conflict in (False,True):
        doc.Content.Select()
        subprocess.run([*pane,"[Word 원본 부동 개체 문단","-PartialDraft"],check=True,timeout=30)
        if conflict: doc.Range(0,6).Text="Remote"
        else: doc.Range(15,15).InsertAfter("Other ")
        doc.Content.Select()
        external=doc.Content.Text
        result="Word 대상 문단이 바뀌었습니다." if conflict else "선택한 본문을 적용했습니다."
        subprocess.run([*pane,result,"-PartialApply"],check=True,timeout=30)
        assert doc.Content.Text==(external if conflict else external.replace("Before","Local"))
        if not conflict:
            assert doc.Undo() and doc.Content.Text==external
            assert doc.Undo() and doc.Content.Text==previous
