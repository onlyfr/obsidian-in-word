from pathlib import Path
import subprocess
import os


def run_many_math(word,doc,fixture,mode,count,interval):
    import time
    fallbacks=(count+interval-1)//interval if interval else 0
    normal=doc.Styles(-1)
    if os.getenv("OIW_CUSTOM_NORMAL"):
        normal.Font.Size=15
        normal.Font.Spacing=-0.75
    def metrics(f):
        return f.Name,f.Size,f.Spacing,f.Scaling,f.Kerning
    expected=metrics(normal.Font)
    assert doc.Content.End==1 and not doc.Shapes.Count and not doc.Tables.Count
    started=time.monotonic()
    try:
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),"Long input ready","-Open","-LongInput"],check=True,timeout=260)
    except subprocess.CalledProcessError:
        print("Word body end, shapes, tables after interruption:",doc.Content.End,doc.Shapes.Count,doc.Tables.Count)
        raise
    print(mode,count,"seconds incl. pane",round(time.monotonic()-started,2))
    def verify(d):
        from hard_math import verify_math
        text=d.Content.Text
        print("counts",d.OMaths.Count,d.InlineShapes.Count,d.Paragraphs.Count)
        assert text.count("Line ")==count and "EndMarker" in text and "OWBNATIVE" not in text
        assert "\vNext +" in text,ascii(text[-180:])
        assert d.OMaths.Count==(0 if mode=="images" else count+4-fallbacks)
        assert d.InlineShapes.Count==(count+4 if mode=="images" else fallbacks)+(count+29)//30+1
        verify_math(d,count,mode,interval,bool(os.getenv("OIW_REPEAT")),bool(os.getenv("OIW_FILL_LIMIT")))
        assert d.Tables.Count==1 and "cell" in d.Tables(1).Cell(2,2).Range.Text
        assert d.Footnotes.Count==1 and "Details" in d.Footnotes(1).Range.Text
        assert "$" not in text and "![[" not in text
        assert d.InlineShapes(d.InlineShapes.Count-(count+29)//30).AlternativeText=="owb:attachment:![[sketch.excalidraw|90]]"
        assert d.InlineShapes(d.InlineShapes.Count).AlternativeText.endswith("![[sample.png|center|80]]")
        assert d.Paragraphs(2).Range.ParagraphFormat.Alignment!=1
        assert d.Paragraphs(count+(count+39)//40).Range.ParagraphFormat.Alignment!=1
        assert d.Paragraphs(count+(count+39)//40+1).Range.ParagraphFormat.Alignment==1
        assert d.Paragraphs(2).Range.ListFormat.ListType!=0
        assert d.Paragraphs(3).Range.ListFormat.ListType==0
        assert d.Paragraphs(2).Range.Words(3).Font.Bold
        if mode=="images":
            if os.getenv("OIW_REPEAT"):
                import re
                ids=re.findall(r'<wp:docPr id="(\d+)"',d.Content.WordOpenXML)
                assert len(set(ids))==len(ids)==d.InlineShapes.Count
                assert d.InlineShapes(1).AlternativeText==d.InlineShapes(count).AlternativeText
            assert d.InlineShapes(1).AlternativeText.startswith("owb:math:")
            assert d.InlineShapes(1).AlternativeText==d.Tables(1).Cell(2,1).Range.InlineShapes(1).AlternativeText
            assert d.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1").Count==1
        assert metrics(d.Styles(-1).Font)==expected
        assert d.Paragraphs(1).Style.NameLocal=="OIW Heading 2"
        assert d.Paragraphs(1).Range.Characters(1).Font.Size==17
        for label in ("한글 문장 123 text","Callout","Line 1 "):
            r=d.Content
            assert r.Find.Execute(label)
            assert r.Style.NameLocal==("OIW Callout" if label=="Callout" else "OIW Body"),(label,r.Style.NameLocal)
            assert metrics(r.Font)==(expected[0],11,*expected[2:]),(label,metrics(r.Font),expected)
    verify(doc)
    assert doc.Undo() and doc.Content.Text=="\r",ascii(doc.Content.Text[:60])
    assert doc.Redo()
    verify(doc)
    saved=fixture/"many.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    doc=word.Documents.Open(str(saved),AddToRecentFiles=False)
    verify(doc)
    if mode=="images":
        doc.InlineShapes(1).Range.Select()
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),"$x_{0}^2$","-Open"],check=True,timeout=60)
    r=doc.Content
    assert r.Find.Execute("한글 문장 123 text")
    widths=[]
    for spacing in (0,-0.5,-1,-0.25):
        r.Font.Spacing=spacing
        doc.Repaginate()
        assert r.Font.Spacing==spacing
        widths.append(round(doc.Range(r.End,r.End).Information(5)-doc.Range(r.Start,r.Start).Information(5),2))
    print("Normal size/spacing/scaling/kerning",expected[1:],"widths",widths)
    assert widths[0]>widths[3]>widths[1]>widths[2]>0
    assert metrics(doc.Styles(-1).Font)==expected
    print("PASS: many equations, lists, Undo, Redo, reopen")


def run_long(word,doc,fixture):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    assert doc.Content.End==1 and not doc.Shapes.Count and not doc.Tables.Count
    subprocess.run([*pane,"Limit input ready","-Open","-LongInput"],check=True,timeout=60)
    assert doc.Content.Text=="\r"
    subprocess.run([*pane,"Long input ready","-LongInput"],check=True,timeout=130)
    text=doc.Content.Text
    assert "Start" in text and "EndMarker" in text and "# literal $z$" in text
    start="# Start\n\n$x^2$\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\n~~~txt\n# literal $z$\n~~~\n\n"
    end="\n\n# Last\n\n$y^2$\n\nEndMarker"
    expected=(("## Section\n\n"+"한글 word "*120+"end\n\n")*210)[:200000-len(start)-len(end)]
    def verify_long(document):
        content=document.Content.Text
        assert content==text and document.Tables.Count==1 and document.OMaths.Count==2
        assert document.Tables(1).Cell(2,2).Range.Text.rstrip("\r\x07")=="2"
        from xml.etree import ElementTree as ET
        xml=ET.fromstring(document.Content.WordOpenXML).find(".//{*}body")
        powers=[(eq.findtext(".//{*}e//{*}t"),eq.findtext(".//{*}sup//{*}t"))
                for eq in xml.findall(".//{*}oMath")]
        assert powers==[("x","2"),("y","2")],powers
        body=content[content.index("Section"):content.rindex("Last")]
        wanted=expected.replace("## ","").replace("\n\n","\r").strip()
        actual=body.strip()
        if actual!=wanted:
            i=next((n for n,(a,b) in enumerate(zip(actual,wanted)) if a!=b),min(len(actual),len(wanted)))
            raise AssertionError((i,len(actual),len(wanted),ascii(actual[i:i+32]),ascii(wanted[i:i+32])))
    verify_long(doc)
    assert doc.Undo() and doc.Content.Text=="\r"
    assert doc.Redo() and doc.Content.Text==text
    saved=fixture/"long.docx"
    doc.SaveAs2(str(saved), FileFormat=16, AddToRecentFiles=False)
    doc.Close(0)
    doc=word.Documents.Open(str(saved), ReadOnly=True, AddToRecentFiles=False)
    verify_long(doc)
    print("PASS: 200001 refused, 200000 Markdown to blank Word, headings, code, table, math, Undo/Redo and reopen")
