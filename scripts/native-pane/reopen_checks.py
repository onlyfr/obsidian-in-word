"""Validate picture identity and mixed edits across two Word restarts."""
from pathlib import Path
import subprocess
from word_session import owned_word


def exercise(repo,fixture):
    # One saved fixture covers repeated formula identity, the linked image bytes and an opaque table.
    from hashlib import sha256
    from zipfile import ZipFile
    from xml.etree import ElementTree as ET
    import posixpath
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),""]
    with owned_word() as (word,_,_pid):
        doc=word.Documents.Add()
        pane=[*pane[:-1],str(doc.ActiveWindow.Hwnd)]
        doc.Content.Text="Before mixed\rPictures here\rShape anchor\rTail"
        pic_at=doc.Paragraphs(2).Range.Start
        for i,(icon,alt) in enumerate([(16,"owb:math:feedabcd x"),(32,"ordinary"),(80,"owb:math:feedabcd x")]):
            pic=doc.InlineShapes.AddPicture(str(repo/f"scripts/native-pane/fixtures/icon{icon}.png"),False,True,doc.Range(pic_at+i,pic_at+i))
            pic.AlternativeText=alt
        box=doc.Shapes.AddTextbox(1,30,30,80,30,doc.Paragraphs(3).Range)
        box.TextFrame.TextRange.Text="Mixed box"
        table=doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2)
        table.Cell(1,1).Merge(table.Cell(1,2))
        table.Cell(1,1).Range.InsertBefore("Merged cell")
        def image_links(path):
            with ZipFile(path) as archive:
                root=ET.fromstring(archive.read("word/document.xml"))
                rels={r.get("Id"):r.get("Target") for r in ET.fromstring(archive.read("word/_rels/document.xml.rels"))}
                result=[]
                for drawing in root.findall(".//{*}inline"):
                    blip=drawing.find(".//{*}blip")
                    if blip is None: continue
                    rid=blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                    target=posixpath.normpath(posixpath.join("word",rels[rid]))
                    result.append((drawing.find("{*}docPr").get("descr"),sha256(archive.read(target)).hexdigest()))
                return result
        before_file=Path(fixture)/"mixed-original.docx"
        doc.SaveAs2(str(before_file),FileFormat=16)
        links=image_links(before_file)
        assert [alt for alt,_ in links]==["owb:math:feedabcd x","ordinary","owb:math:feedabcd x"]
        assert len(set(digest for _,digest in links))==3
        subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
        doc.Paragraphs(2).Range.Select()
        subprocess.run([*pane,"$x$<!-- Word 개체 3 -->"],check=True,timeout=30)
        doc.Content.Select()
        baseline=doc.Content.Text
        subprocess.run([*pane,"$x$<!-- Word 개체 3 -->","-Blocks"],check=True,timeout=30)
        edited=baseline.replace("Before","Added\rRevised")
        assert doc.Content.Text==edited
        assert doc.Undo() and doc.Content.Text==baseline
        assert doc.Redo() and doc.Content.Text==edited
        after_file=Path(fixture)/"mixed-edited.docx"
        doc.SaveAs2(str(after_file),FileFormat=16)
        assert image_links(after_file)==links
    with owned_word() as (word,_,_pid):
        doc=word.Documents.Open(str(after_file))
        doc.Activate()
        doc.ActiveWindow.View.Type=3
        pane=[*pane[:-1],str(doc.ActiveWindow.Hwnd)]
        assert doc.Content.Text==edited and doc.Shapes.Count==1 and doc.Tables.Count==1
        assert doc.Shapes(1).TextFrame.TextRange.Text.rstrip("\r")=="Mixed box"
        assert doc.Tables(1).Cell(1,1).Range.Text=="Merged cell\r\x07"
        # Opening the pane after a Word restart can collapse the selection.
        subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
        doc.InlineShapes(1).Range.Paragraphs(1).Range.Select()
        assert word.Selection.InlineShapes.Count==3
        subprocess.run([*pane,"$x$<!-- Word 개체 3 -->"],check=True,timeout=45)
        # Read a different unique range after reopening to exclude a stale WebView result.
        doc.Paragraphs(1).Range.Select()
        subprocess.run([*pane,"Added","-EditText"],check=True,timeout=30)
        assert doc.Content.Text==edited.replace("Added","revised",1)
        assert doc.Undo() and doc.Content.Text==edited
        print("PASS: repeated equation sources, image relationships and opaque objects after edit, Undo/Redo and reopen")
        assert b"obsidianinword.exe" not in subprocess.check_output(["tasklist","/fi","imagename eq ObsidianInWord.exe"]).lower()
