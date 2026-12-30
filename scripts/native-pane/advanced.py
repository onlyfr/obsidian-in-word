"""Real Word checks for selection-local edits, equations and list templates."""
from pathlib import Path
import shutil
import subprocess
from time import monotonic


def exercise(word,doc,fixture,upgrade,compound):
    def pane(*args):
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=105)

    if upgrade:
        pane("Long input ready","-Open","-LongInput")
        assert doc.InlineShapes.Count==4
        original=doc.Content.Text
        doc.Content.Select()
        pane("수식을 재변환했습니다.")
        def verify(d):
            assert d.InlineShapes.Count==1 and d.InlineShapes(1).AlternativeText.endswith(r" \boxed{b}")
            assert d.OMaths.Count==3,ascii(d.Content.Text)
            assert d.Content.Text.startswith("Start ") and " end" in d.Content.Text and "Tail" in d.Content.Text
            xml=d.Content.WordOpenXML
            from xml.etree import ElementTree as ET
            body=ET.fromstring(xml).find(".//{*}body")
            divider=body.find(".//{*}d")
            assert "".join(n.text or "" for n in body.findall(".//{*}sSub/{*}sub//{*}t"))=="p"
            assert body.find(".//{*}sSub") is not None and body.find(".//{*}sSup") is not None
            assert len(divider.findall("./{*}e"))==2 and len(divider.findall(".//{*}mr"))==4
            sep=divider.find("./{*}dPr/{*}sepChr")
            # Word omits the default vertical separator on save.
            assert sep is None or "|" in sep.attrib.values()
            assert "".join(n.text or "" for n in divider.findall(".//{*}t"))=="1001ab"
        def undone():
            assert doc.Content.Text==original and doc.InlineShapes.Count==4 and doc.OMaths.Count==0
    elif compound:
        # Set document-scoped picture compression and revision markers in the
        # fixture only. Do not modify the user's Word options or clipboard.
        from zipfile import ZipFile
        doc.Content.Text="Before outside\r"*1100+"First edit\r"+"".join(
            f"Annotation {i}\rControl {i}\rImage {i}\r" for i in range(12)
        )+"Anchor left\rTable A\rBetween\rTable B\rAnchor right\rDeleted words stay\rOriginHere\rSeparator\rDestinationHere\rLast edit\r"+"After outside\r"*800
        seed=fixture/"seed.docx"
        doc.SaveAs2(str(seed),FileFormat=16,AddToRecentFiles=False)
        doc.Close(0)
        source=fixture/"scopes.docx"
        with ZipFile(seed) as z, ZipFile(source,"w") as out:
            for name in z.namelist():
                data=z.read(name)
                if name=="word/settings.xml":
                    if b"doNotAutoCompressPictures" not in data:
                        data=data.replace(b"<w:compat>",b"<w:doNotAutoCompressPictures/><w:compat>")
                if name=="word/document.xml":
                    import re
                    for text,kind,index,tag in [("OriginHere","moveFrom",70,"t"),("DestinationHere","moveTo",72,"t")]:
                        attrs='w:author="Fixture" w:date="2026-01-01T00:00:00Z"'
                        markup=(f'<w:{kind}RangeStart w:id="{index}" w:name="move1" {attrs}/>'
                                f'<w:{kind} w:id="{index+1}" {attrs}><w:r><w:{tag}>Moved words here</w:{tag}></w:r></w:{kind}>'
                                f'<w:{kind}RangeEnd w:id="{index}"/>')
                        data,count=re.subn(rb'<w:r\b[^>]*><w:t>'+text.encode()+rb'</w:t></w:r>',markup.encode(),data)
                        assert count==1
                out.writestr(name,data)
        doc=word.Documents.Open(str(source),AddToRecentFiles=False)
        print("Initial revisions",[(r.Type,ascii(r.Range.Text)) for r in doc.Revisions])
        pane("-Open","-OpenOnly")
        verify,undone=complex_edit(doc,fixture,pane)
    else:
        pane("-Open","-OpenOnly")
        doc.Content.Text="Level one\rLevel two\rAnother child\rNext root\r☐ Pending\r☑ Complete\rTail"
        template=doc.ListTemplates.Add(True)
        for i,number in [(1,"%1."),(2,"%1.%2.")]:
            level=template.ListLevels(i)
            level.NumberStyle=0
            level.NumberFormat=number
            level.StartAt=4 if i==1 else 1
            level.NumberPosition=18*i
            level.TextPosition=18*(i+1)
        doc.Range(0,doc.Paragraphs(4).Range.End-1).ListFormat.ApplyListTemplateWithLevel(template,False,2,1,1)
        for i in [2,3]:
            doc.Paragraphs(i).Range.ListFormat.ListLevelNumber=2
        def labels(d):
            return [(p.Range.ListFormat.ListString,p.Range.ListFormat.ListLevelNumber,p.LeftIndent)
                    for p in list(d.Paragraphs)[:4]]
        before=labels(doc)
        print("List template",before)
        assert [s[0] for s in before]==["4.","4.1.","4.2.","5."]
        original=doc.Content.Text
        doc.Content.Select()
        pane("Level two","-Blocks")
        def verify(d):
            assert labels(d)==before,labels(d)
            assert d.Paragraphs(7).Range.ListFormat.ListType==0
            assert d.Content.Text==original.replace("Tail","New paragraph\rTail").replace("Level two","Edited two").replace("☐ Pending","☑ Pending").replace("☑ Complete","☐ Complete"),ascii(d.Content.Text)
        def undone():
            assert labels(doc)==before and doc.Content.Text==original

    print("Checking apply")
    verify(doc)
    assert doc.Undo()
    print("Checking undo")
    undone()
    assert doc.Redo()
    print("Checking redo")
    verify(doc)
    saved=fixture/"advanced.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    copy=fixture/"verify.docx"
    shutil.copyfile(saved,copy)
    reopened=word.Documents.Open(str(copy),ReadOnly=True,AddToRecentFiles=False)
    print("Checking reopen")
    try: verify(reopened)
    finally: reopened.Close(0)
    print("PASS: apply, undo, redo, save and reopen")


def complex_edit(doc,fixture,pane):
    from PIL import Image
    from hashlib import sha256
    import base64
    from xml.etree import ElementTree as ET
    def find(text):
        r=doc.Content
        assert r.Find.Execute(text,MatchCase=True,MatchWholeWord=True,Wrap=0)
        return r
    for name in ["Table B","Table A"]:
        at=find(name).Start
        t=doc.Tables.Add(doc.Range(at,at),2,2)
        t.Cell(1,1).Range.InsertBefore("Inside "+name)
    doc.Bookmarks.Add("TwoTables",doc.Range(find("Anchor left").Start,find("Anchor right").End))
    doc.TrackRevisions=True
    find("Deleted words").Delete()
    doc.TrackRevisions=False
    import random
    pixels=random.Random(0).randbytes(2560*1440)
    for i in range(12):
        doc.Comments.Add(find(f"Annotation {i}"),f"Note {i}")
        doc.ContentControls.Add(0,find(f"Control {i}")).Title=f"Scope {i}"
        img=fixture/f"picture{i}.png"
        if i<2:
            Image.frombytes("L",(2560,1440),pixels if i==0 else pixels[::-1]).save(img)
        else:
            Image.new("RGB",(2560,1440),(50+i,150,200)).save(img)
        at=find(f"Image {i}").Start
        doc.InlineShapes.AddPicture(str(img),False,True,doc.Range(at,at)).Width=90
    # Snapshot the media Word stores on first save and compare on every edit.
    doc.SaveAs2(str(fixture/"compound-source.docx"),FileFormat=16,AddToRecentFiles=False)
    def fingerprint(d):
        body=ET.fromstring(d.Content.WordOpenXML)
        return ([(c.Scope.Text,c.Range.Text) for c in d.Comments],
                [(c.Title,c.Range.Text) for c in d.ContentControls],
                [(r.Type,r.Range.Text) for r in d.Revisions],
                [t.Range.Text for t in d.Tables],d.Bookmarks("TwoTables").Range.Text,
                sorted(sha256(base64.b64decode(part.find("{*}binaryData").text)).hexdigest()
                       for part in body.findall("{*}part") if "/word/media/" in part.get("{http://schemas.microsoft.com/office/2006/xmlPackage}name","")),
                d.InlineShapes.Count)
    original=doc.Content.Text
    before=fingerprint(doc)
    print("Compound media parts",len(before[5]),"revisions",ascii(before[2]))
    assert {2,14,15} <= {r[0] for r in before[2]}
    assert len(before[0])==len(before[1])==len(before[5])==before[-1]==12 and before[2] and len(before[3])==2
    doc.Range(find("First edit").Start,find("Last edit").End).Select()
    size=len(doc.ActiveWindow.Selection.Range.WordOpenXML)
    print("Selection XML",size)
    assert size>8000000
    start=monotonic()
    pane("First edit","-Blocks")
    print("Compound read+apply seconds",round(monotonic()-start,2))
    def check(d,text):
        assert d.Content.Text==text
        after=fingerprint(d)
        if before[5]!=after[5]:
            print("Media changes",len(set(before[5])-set(after[5])))
        assert before==after,[i for i,(a,b) in enumerate(zip(before,after)) if a!=b]
    return lambda d:check(d,original.replace("First edit","Changed first").replace("Last edit","Changed last")),lambda:check(doc,original)
