from pathlib import Path
import subprocess


def run_preflight(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Review jump passed","-Open","-ApplyOnly"],check=True,timeout=45)
    assert doc.Content.Text=="\r"
    subprocess.run([*pane,"이미지 1개","-ApplyOnly"],check=True,timeout=45)
    assert "absent-image-oiw.png" in doc.Content.Text and "$broken" in doc.Content.Text
    assert doc.Undo() and doc.Content.Text=="\r"
    print("PASS: preflight warnings, jump, unchanged Word, apply anyway and Undo")


def run_repeat_style(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
    doc.Content.Text="Cycle0 Format end"
    r=doc.Range(7,13)
    r.Font.Bold=True
    r.Font.Italic=True
    r.Shading.BackgroundPatternColor=0x8ff8ff
    for trial in range(3):
        doc.Range(0,17).Select()
        selected=doc.ActiveWindow.Selection.Range
        assert (selected.Start,selected.End,selected.StoryType)==(0,17,1)
        subprocess.run([*pane,"Cycle"+str(trial),"-EditText"],check=True,timeout=55)
        r=doc.Range(7,13)
        print(trial,ascii(doc.Content.Text),r.Font.Bold,r.Font.Italic,r.Shading.BackgroundPatternColor)
        assert doc.Content.Text=="Cycle"+str(trial+1)+" Format end\r"
        assert r.Font.Bold==-1 and r.Font.Italic==-1 and r.Shading.BackgroundPatternColor==0x8ff8ff
        assert doc.Range(14,17).Font.Bold==0
    print("PASS: three formatted Word read/edit/apply cycles")


def run_note_formats(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=90)
    def locate(text):
        r=doc.Content.Duplicate
        assert r.Find.Execute(text,MatchWildcards=False)
        return r
    assert "Secret" not in doc.Content.Text and "HiddenTitle" not in doc.Content.Text and "OWBNATIVE" not in doc.Content.Text
    assert doc.Footnotes.Count==1 and "Foot text" in doc.Footnotes(1).Range.Text
    from urllib.parse import unquote
    assert unquote(doc.Hyperlinks(1).Address).endswith("file=강의#개요")
    assert "#code %%literal%%" in doc.Content.Text
    assert "GapA\r\xa0\rGapB" in doc.Content.Text
    assert locate("#연구/노트").Font.Color==0xa85f31
    assert locate("Nested").ListFormat.ListLevelNumber==2
    assert doc.InlineShapes.Count==1 and locate("Photo").ListFormat.ListLevelNumber==2
    assert locate("Final").ListFormat.ListType==0
    assert locate("Final").Font.Italic==0 and locate("Final").Font.Bold==0
    assert locate("Closed").ParagraphFormat.CollapsedByDefault==-1
    assert locate("Open").ParagraphFormat.CollapsedByDefault==0
    assert locate("Outside").Paragraphs(1).Previous().OutlineLevel==9
    assert doc.Paragraphs(2).Borders(-3).LineStyle!=0
    assert locate("Closed").Paragraphs(1).CollapsedState
    assert not locate("Open").Paragraphs(1).CollapsedState
    assert locate("Strong").Shading.BackgroundPatternColor==locate("Tail").Shading.BackgroundPatternColor==0x8ff8ff
    assert locate("Strong").Font.Bold==-1 and locate("Strong").Font.Italic==-1
    assert locate("Closed").Paragraphs(1).OutlineLevel==9
    assert locate("Open").Paragraphs(1).OutlineLevel==9
    assert doc.Undo() and doc.Content.Text=="\r" and doc.Redo()
    assert doc.Footnotes.Count==1 and "Outside" in doc.Content.Text
    assert locate("Closed").ParagraphFormat.CollapsedByDefault==-1
    print("PASS: note formats")


def run_bullets(word,doc,fixture,mode):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=90)
    def verify_bullets():
        rows=[(p.Range.Text.rstrip("\r"),p.Range.ListFormat.ListString,p.Range.ListFormat.ListLevelNumber) for p in doc.Paragraphs if p.Range.Text!="\r"]
        print(mode,ascii(rows))
        assert len(rows)==19 and rows[-1][0]=="Final"
        assert all(not rows[i][1] for i in (0,5,18))
        assert all(rows[i][1]==rows[1][1] and rows[i][1] and rows[i][2]==1 for i in (1,2,4,6,8,9,10,11,13,14))
        assert rows[7][1:]==rows[3][1:] and rows[7][2]==2
        assert [row[1] for row in rows[15:18]]==["3.","4.","5."]
        assert "OWBNATIVE" not in doc.Content.Text
        assert (doc.InlineShapes.Count if mode=="images" else doc.OMaths.Count)==7
    verify_bullets()
    assert doc.Undo() and doc.Content.Text=="\r" and doc.Redo()
    verify_bullets()
    old=doc.Content.Text
    doc.Content.Select()
    subprocess.run([*pane,"Nested","-Blocks"],check=True,timeout=60)
    expected=old.replace("☐ Nested","☑ Edited").replace("☐ Task","☑ Task")
    assert "☑ Edited" in expected and doc.Content.Text==expected,ascii(doc.Content.Text)
    assert doc.Undo() and doc.Content.Text==old and doc.Redo() and doc.Content.Text==expected
    verify_bullets()
    print("PASS: native task levels, bullet and numbered lists with equations",mode)
