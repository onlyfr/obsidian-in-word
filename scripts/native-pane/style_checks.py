from pathlib import Path
import subprocess
import shutil
import os
import win32process


def run_styles(word,doc,fixture):
    style=os.getenv("OIW_STYLE","dedicated")
    if style=="document":
        doc.Styles(-1).Font.Size=15
        doc.Styles(-1).Font.Name="Verdana"
        doc.Styles(-2).Font.Size=26
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=60)
    def locate_style(text):
        target=doc.Content.Duplicate
        assert target.Find.Execute(text,MatchWildcards=False)
        return target
    print(ascii(doc.Content.Text),locate_style("InlineCode").Font.Name,locate_style("BlockCode").Font.Name)
    assert locate_style("InlineCode").Font.Name=="Courier New"
    assert locate_style("BlockCode").Font.Name=="Courier New"
    assert locate_style("Text").Font.Name==("Verdana" if style=="document" else "Arial")
    if style=="document":
        assert locate_style("Text").Font.Size==15
        assert locate_style("TitleOne").Font.Size==26
        assert locate_style("TitleOne").Paragraphs(1).Style.NameLocal==doc.Styles(-2).NameLocal
        assert doc.Undo() and doc.Redo() and locate_style("Text").Font.Size==15
        print("PASS: Document Normal and Heading 1, code and Undo/Redo")
        raise SystemExit(0)
    assert "FirstLine\vSecondLine\rNextParagraph" in doc.Content.Text
    def verify_notes(d):
        base=float(os.getenv("OIW_SIZE","11"))
        sizes=[]
        for label in ("Text","TitleOne","TitleTwo","TitleThree","TitleFour","TitleFive","TitleSix","InlineCode","BlockCode","ParentOne"):
            r=d.Content
            assert r.Find.Execute(label)
            if label.startswith("Title"):
                assert r.ParagraphFormat.OutlineLevel==len(sizes)
            sizes.append(r.Font.Size)
        if style=="dedicated":
            for label,name in [("Text","Body"),("TitleOne","Heading 1"),("InlineCode","Code"),("BlockCode","Code Block"),("Confirmed","Callout")]:
                r=d.Content
                assert r.Find.Execute(label)
                assert r.Style.NameLocal=="OIW "+name,(label,r.Style.NameLocal)
        print("Body, headings, code, list",sizes)
        assert sizes==[base+i for i in (0,9,6,4,2,1,0,0,0,0)]
        assert d.Footnotes.Count==1
        assert "Example note\vNext line\rAnother paragraph" in d.Footnotes(1).Range.Text,ascii(d.Footnotes(1).Range.Text)
        refs=[f for f in d.Fields if "NOTEREF" in f.Code.Text]
        assert len(refs)==2 and all(f.Result.Text=="1" for f in refs),ascii(d.Content.Text)
        assert "Next line" not in d.Content.Text and "NOTE" not in d.Content.Text
    verify_notes(doc)
    assert "Details" in doc.Content.Text and doc.Hyperlinks.Count==1
    assert doc.Hyperlinks(1).Address.replace("open/?","open?")=="obsidian://open?file=Lesson"
    for name,number,level in [("ParentOne","3.",1),("NestedOne","1.",2),("NestedTwo","2.",2),("ParentTwo","4.",1)]:
        fmt=locate_style(name).ListFormat
        assert (fmt.ListString,fmt.ListLevelNumber)==(number,level)
    assert "☐ Pending" in doc.Content.Text and "☑ Finished" in doc.Content.Text
    assert locate_style("Bright").Shading.BackgroundPatternColor==0x8ff8ff
    assert locate_style("Bold").Font.Bold==-1
    doc.Paragraphs(1).Range.Select()
    subprocess.run([*pane,"`InlineCode`"],check=True,timeout=30)
    locate_style("FirstLine").Paragraphs(1).Range.Select()
    subprocess.run([*pane,"SecondLine"],check=True,timeout=30)
    assert locate_style("Check").Font.Color!=locate_style("Warning").Font.Color
    assert "Confirmed" in doc.Content.Text and "Careful" in doc.Content.Text and "[!" not in doc.Content.Text
    assert doc.Undo() and doc.Content.Text=="\r"
    assert doc.Footnotes.Count==0 and doc.Redo()
    verify_notes(doc)
    saved=fixture/"notes.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    snapshot=fixture/"check-notes.docx"
    shutil.copyfile(saved,snapshot)
    reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
    try:
        reopened.Fields.Update()
        verify_notes(reopened)
        if style=="dedicated":
            reopened.Styles("OIW Body").Font.Size=18
            for text in ("Text","InlineCode","BlockCode","ParentOne","Confirmed"):
                r=reopened.Content
                assert r.Find.Execute(text)
                assert r.Font.Size==18,(text,r.Font.Size)
    finally: reopened.Close(0)
    print("PASS: line breaks, native footnotes, links, nested numbering, fonts and callouts")


def run_actions(word,doc,fixture,pid):
    import time
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=45)
    assert "ActionCheck" in doc.Content.Text and doc.Undo() and doc.Content.Text=="\r"
    for flag,count in [("-ApplyOnly",1),("-Revise",1),("-InsertOnly",2)]:
        expected="ActionCheck" if flag=="-ApplyOnly" else "RevisedCheck"
        subprocess.run([*pane,"선택한 본문을 적용했습니다.",flag,*(["-ApplyOnly"] if flag=="-Revise" else [])],check=True,timeout=30)
        for attempt in range(40):
            if doc.Content.Text.count(expected)==count: break
            time.sleep(.1)
        assert doc.Content.Text.count(expected)==count,repr(doc.Content.Text)
        if flag=="-ApplyOnly":
            doc.Styles("OIW Body").Font.Size=17
        assert doc.Range(0,1).Font.Size==17
        if flag=="-InsertOnly":
            second=doc.Content.Text.rindex(expected)
            assert doc.Range(second,second+1).Font.Size==17
    assert doc.Undo() and doc.Content.Text.count(expected)==1
    import win32gui,win32con
    doc.Content.Text="External change"
    doc.Range(0,15).Select()
    for choice in (win32con.IDNO,win32con.IDYES):
        process=subprocess.Popen([*pane,"적용을 취소했습니다." if choice==win32con.IDNO else "선택한 본문을 적용했습니다.","-ApplyOnly"])
        for attempt in range(100):
            dialog=win32gui.FindWindow("#32770","Obsidian in Word")
            if dialog and win32process.GetWindowThreadProcessId(dialog)[1]==pid: break
            time.sleep(.1)
        else: raise AssertionError("Overwrite dialog missing")
        win32gui.PostMessage(dialog,win32con.WM_COMMAND,choice,0)
        assert process.wait(timeout=20)==0
        assert ("External change" if choice==win32con.IDNO else "RevisedCheck") in doc.Content.Text
    print("PASS: Undo, reapply, edit again, insert, overwrite cancel and confirm")


def run_notes(word,doc,fixture,images):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=125)
    assert "OWBNATIVE" not in doc.Content.Text,ascii(doc.Content.Text)
    assert doc.InlineShapes.Count==2 and doc.Tables(1).Cell(2,1).Range.InlineShapes.Count==1
    assert doc.OMaths.Count==1 and doc.Range(0,5).Font.Underline
    assert doc.Range(6,10).Font.Color==0xdb5b24
    assert doc.Range(11,15).Shading.BackgroundPatternColor==0xffffb1
    assert "Mark\vTail" in doc.Content.Text
    assert abs(doc.InlineShapes(1).Width-60)<1 and abs(doc.InlineShapes(2).Width-30)<1
    assert doc.InlineShapes(1).Range.Paragraphs(1).Alignment==1
    assert doc.Paragraphs(3).Alignment==0 and "AfterPicture" in doc.Paragraphs(3).Range.Text
    doc.Paragraphs(1).Range.Select()
    for expected in ["<u>Under</u>",'color="#245BDB"', "background:#B1FFFF","Tail"]:
        subprocess.run([*pane,expected],check=True,timeout=30)
    doc.InlineShapes(1).Range.Select()
    subprocess.run([*pane,"![[sample.png|2024 회로도|center|80]]"],check=True,timeout=30)
    assert doc.Undo() and doc.Content.Text=="\r"
    assert doc.Redo() and doc.InlineShapes.Count==2
    saved=fixture/"embedded.docx"
    doc.SaveAs2(str(saved),FileFormat=16)
    (images/"sample.png").unlink()
    snapshot=fixture/"check-embedded.docx"
    shutil.copyfile(saved,snapshot)
    reopened=word.Documents.Open(str(snapshot),ReadOnly=True,AddToRecentFiles=False)
    try:
        assert reopened.InlineShapes.Count==2 and reopened.Tables(1).Cell(2,1).Range.InlineShapes.Count==1
        assert "1번 그림 $x$" in reopened.InlineShapes(2).AlternativeText
        assert reopened.InlineShapes(1).AlternativeText.endswith("![[sample.png|2024 회로도|center|80]]")
    finally: reopened.Close(0)
    print("PASS: embedded table and centered images, dimensions, native math, note styles, Undo/Redo")
