from pathlib import Path
import subprocess
import os
import json


def run_omml_syntax(word,doc,fixture):
    def pane(*args):
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=60)
    def verify(changed):
        assert doc.InlineShapes.Count==0 and doc.OMaths.Count==9,ascii(doc.Content.Text)
        from xml.etree.ElementTree import fromstring
        xml=fromstring(doc.Content.WordOpenXML)
        maths=xml.findall(".//{*}body//{*}oMath")
        def value(eq):
            return "".join(t.text or "" for t in eq.findall(".//{*}t"))
        assert [value(eq) for eq in maths]==(["z∉A","Mi","|w|","nCk"] if changed else ["x∉A","Li","|y|","nCr"])+["⌜P⌝⊢Q","A⊨B","A⊊B⊔C","x↛y⇏z","a=!b"],[ascii(value(eq)) for eq in maths]
        assert "script" in maths[1].find(".//{*}scr").attrib.values()
        assert maths[3].find(".//{*}sPre") is not None
    pane("Long input ready","-Open","-LongInput")
    verify(False)
    doc.Paragraphs(1).Range.Select()
    pane(r"Test $x\notin A$ and $\mathcal{L}_i$ and $|y|$ and ${}_n^{}{C_r}$ and $\ulcorner P\urcorner\vdash Q$ and $A\vDash B$ and $A\subsetneq B\sqcup C$ and $x\nrightarrow y\nRightarrow z$ and $a\overset{!}{=}b$ end","-Equation")
    verify(True)
    assert doc.Undo()
    verify(False)
    assert doc.Redo()
    verify(True)
    saved=fixture/"syntax.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    doc=word.Documents.Open(str(saved),AddToRecentFiles=False)
    verify(True)
    pane("-Open","-OpenOnly")
    doc.Paragraphs(1).Range.Select()
    pane(r"Test $z\notin A$ and $\mathcal{M}_i$ and $|w|$ and ${}_n^{}{C_k}$ and $\ulcorner P\urcorner\vdash Q$ and $A\vDash B$ and $A\subsetneq B\sqcup C$ and $x\nrightarrow y\nRightarrow z$ and $a\overset{!}{=}b$ end")
    print("PASS: editable negation, script, bars and prescripts, Undo/Redo, reopen")


def run_hybrid_edit(word,doc,fixture):
    def pane(*args):
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=60)
    long=r"\boxed{"+r"\,x"*41+"+a}"
    # Retry only reads rejected while Word finishes processing a pane click.
    def verify(*args):
        import time
        import pywintypes
        deadline=time.monotonic()+3
        while True:
            try:
                return inspect_equations(*args)
            except pywintypes.com_error as error:
                if error.hresult not in (-2147418111,-2147417846) or time.monotonic()>=deadline:
                    raise
                time.sleep(.1)

    def inspect_equations(left,right,mid):
        pictures=[(obj.Range.Start,obj.AlternativeText) for obj in doc.InlineShapes]
        equations=[(eq.Range.Start,eq.Range.Text) for eq in doc.OMaths]
        objects=sorted(pictures+equations)
        assert len(objects)==2,(pictures,equations)
        assert len(pictures)==sum(x.startswith(r"\boxed") for x in [left,right])
        for (_,actual),expected in zip(objects,[left,right]):
            if expected.startswith(r"\boxed"):
                assert actual.startswith("owb:math:")
                if len(expected)>120:
                    from urllib.parse import unquote
                    from xml.etree.ElementTree import fromstring
                    assert actual.endswith("…")
                    key=actual.split(":",2)[2].split(" ")[0]
                    parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
                    entries=json.loads(unquote(fromstring(parts.Item(1).XML).text))
                    assert entries[key]["latex"]==expected and "png" not in entries[key]
                else:
                    assert actual.endswith(" "+expected),actual
            elif expected.startswith(r"\frac"):
                assert "<m:f>" in doc.OMaths(1).Range.WordOpenXML
            else:
                import unicodedata
                assert unicodedata.normalize("NFKC",actual)==expected,ascii(actual)
        assert doc.Range(0,objects[0][0]).Text=="Start ", (ascii(doc.Range(0,objects[0][0]).Text),objects[0][0],doc.Content.End,doc.OMaths.Count,doc.InlineShapes.Count)
        first_end=doc.OMaths(1).Range.End if not left.startswith("\\") else doc.InlineShapes(1).Range.End
        assert doc.Range(first_end,objects[1][0]).Text==" "+mid+" ",ascii(doc.Content.Text)
        assert doc.Content.Text.rstrip("\r").endswith(" end"),ascii(doc.Content.Text)
        return pictures
    def markdown(left,right,mid):
        return "Start $"+left+"$ "+mid+" $"+right+"$ end"
    def select():
        doc.Paragraphs(1).Range.Select()
    pane("Long input ready","-Open","-LongInput")
    if os.getenv("OIW_EDIT_DUPLICATES"):
        verify("y","y","middle")
        select()
        pane("Start $y$","-Equation")
        verify("z","y","middle")
        assert "Word 개체" not in doc.Content.Text
        assert doc.Undo()
        verify("y","y","middle")
        assert doc.Redo()
        verify("z","y","middle")
        print("PASS: edit one repeated equation without exposing internal labels")
        raise SystemExit(0)
    state=("y",r"\boxed{a}","middle")
    for flag,after in [
        ("-Mixed",("y",r"\boxed{a}","edited")),
        ("-Equation",("z",r"\boxed{a}","edited")),
        ("-EditText",("z",r"\boxed{b}","edited")),
        ("-Blocks",(r"\boxed{c}",r"\boxed{b}","edited")),
        ("-DeleteBlock",(r"\boxed{c}","w","edited")),
        ("-Equation",(long,r"\frac{a}{b}","edited"))]:
        print("Testing",flag,flush=True)
        old=verify(*state)
        select()
        pane(markdown(*state),flag)
        new=verify(*after)
        if state[1]==after[1] and old and len(new)==1:
            assert old[0][1]==new[0][1]
        assert doc.Undo()
        verify(*state)
        assert doc.Redo()
        verify(*after)
        state=after
    # A second window must not discard the first pane or receive its changes.
    first=doc.ActiveWindow
    other=word.Documents.Add()
    try:
        other.Content.Text="Another document"
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(other.ActiveWindow.Hwnd),"-Open","-OpenOnly"],check=True,timeout=45)
        first.Activate()
        pane(markdown(*state),"-Existing")
        verify(*state)
        assert other.Content.Text=="Another document\r"
    finally:
        other.Close(0)
    saved=fixture/"hybrid-edit.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    doc=word.Documents.Open(str(saved),AddToRecentFiles=False)
    verify(*state)
    pane("-Open","-OpenOnly")
    select()
    pane(markdown(*state),"-Raster")
    verify(long.replace("+a}","+b}"),state[1],state[2])
    assert doc.Undo()
    verify(*state)
    assert doc.Redo()
    verify(long.replace("+a}","+b}"),state[1],state[2])
    print("PASS: hybrid text, native and fallback edits, type switches, Undo/Redo, reopen")


def run_mixed_math_font(word,doc,fixture):
    from urllib.parse import unquote
    from xml.etree.ElementTree import fromstring
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"-Open","-OpenOnly"],check=True,timeout=45)
    doc.Content.Text="Before y after"
    doc.OMaths.Add(doc.Range(7,8))
    doc.Content.Font.Name="Cambria Math"
    doc.Content.Font.Size=17
    doc.Range(0,3).Font.Size=22
    doc.Range(0,3).Font.Color=255
    doc.Content.Select()
    assert doc.Content.Font.Size==9999999 and doc.Content.Font.Color==9999999
    before=doc.Content.Text
    subprocess.run([*pane,"$y$","-Raster"],check=True,timeout=60)
    assert doc.InlineShapes.Count==1 and doc.OMaths.Count==0
    parts=doc.CustomXMLParts.SelectByNamespace("urn:obsidian-in-word:sidecar:v1")
    entries=json.loads(unquote(fromstring(parts.Item(1).XML).text))
    entry=next(e for e in entries.values() if e.get("latex")=="x^2")
    assert entry["renderProfile"]=="pt=11;rgb=000000;native1=Cambria%20Math",entry.get("renderProfile")
    assert doc.Undo() and doc.Content.Text==before and doc.Redo()
    print("PASS: mixed size and color, retained document font, Undo/Redo")


def run_alignment(word,doc,fixture,mode):
    pane=["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),str(doc.ActiveWindow.Hwnd)]
    subprocess.run([*pane,"Long input ready","-Open","-LongInput"],check=True,timeout=90)
    def check_alignment():
        rows=[(p.Range.Text.rstrip("\r"),p.Alignment) for p in doc.Paragraphs if p.Range.Text!="\r"]
        print(mode,ascii(rows))
        assert [text for text,_ in rows[:1]]==["Intro\vBefore"]
        assert [rows[i][0] for i in (2,3,6)]==["After\vTail","Left","Right"]
        assert rows[7][0].startswith("Inline ") and rows[7][0].endswith(" end")
        assert doc.Range(6,12).Font.Bold==-1 and doc.Paragraphs(3).Range.Font.Bold==0
        assert all(rows[i][1]==0 for i in (0,2,3,6,7))
        if mode=="images":
            assert doc.InlineShapes.Count==4 and all(rows[i][1]==1 for i in (1,4,5))
        else:
            assert doc.OMaths.Count==4 and all(doc.OMaths(i).Type==0 for i in (1,2,3))
    check_alignment()
    assert doc.Undo() and doc.Content.Text=="\r" and doc.Redo()
    check_alignment()
    print("PASS: isolated display equations and unchanged adjacent text",mode)
