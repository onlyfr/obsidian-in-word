"""Test-only Word automation, without an interactive ribbon or keyboard."""
import shutil
import subprocess
import time


def build(repo, folder, dll):
    output = folder / "hidden"
    subprocess.run(["dotnet","build",str(repo/"native/word-addin/NativePane.csproj"),
                    "-c","Release","--no-restore","-p:DefineConstants=TEST_HIDDEN",
                    "-o",str(output),"-v:q"],check=True)
    shutil.copyfile(output / dll.name,dll)
    with (dll.parent/"editor/fixture-edit.mjs").open("a",encoding="utf8") as script:
        script.write("""
new MutationObserver(()=>chrome.webview.postMessage("fixture:"+status.textContent))
  .observe(status,{childList:true,subtree:true,characterData:true});
chrome.webview.postMessage("fixture:ready");
""")


def actions(word,doc):
    addin = word.COMAddIns.Item("ObsidianInWord.NativePane").Object
    window = doc.ActiveWindow

    def click(expected,*flags):
        assert not word.Visible and not window.Visible
        action = "apply" if "-ApplyOnly" in flags else "read"
        if expected == "-Open":
            action, expected = "open", "ready"
        if expected == "close":
            addin.Fixture("close",window)
            return
        start = time.monotonic()
        state = addin.Fixture(action,window)
        while expected not in state:
            if state.startswith("failed") or time.monotonic()-start > (18 if action=="open" else 100) or "실패" in state or "시험 mismatch" in state:
                raise RuntimeError((expected,state[:800]))
            time.sleep(0.1)
            state = addin.Fixture("status",window)
        assert not word.Visible and not window.Visible
        print("Hidden Word", expected, round(time.monotonic()-start,2),"s")
    return click


def check_selection(word,folder):
    # A separate blank document exercises both the run and rich-write paths.
    from xml.etree import ElementTree as ET
    from unicodedata import normalize
    doc=word.Documents.Add(Visible=False)
    click=actions(word,doc)
    click("-Open")
    for literal in ["    Plain &copy;   ", "    Rich &copy; &#36; <https://example.com>  "]:
        doc.Content.Text=literal
        doc.Range(0,doc.Content.End-1).Select()
        click("시험 literal")
        click("선택한 본문을 적용했습니다.","-ApplyOnly")
        actual=doc.Content.Text.rstrip("\r")
        assert actual==literal.replace("Plain","PlainX").replace("Rich","RichX"),ascii(actual)
        assert doc.Hyperlinks.Count==0
        print("PASS literal",ascii(actual))
    doc.Content.Text="MatrixProbe"
    doc.Range(0,doc.Content.End-1).Select()
    click("시험 matrix input")
    click("선택한 본문을 적용했습니다.","-ApplyOnly")

    def alignment(d,last):
        assert d.OMaths.Count==2,ascii(d.Content.Text)
        assert normalize("NFKC",d.OMaths(2).Range.Text)==last
        xml=ET.fromstring(d.Content.WordOpenXML)
        spec=[next(iter(e.attrib.values())) for e in xml.findall(".//{*}body//{*}mcJc")]
        assert d.OMaths(1).Range.Font.Color == 0x123456, d.OMaths(1).Range.Font.Color
        assert spec[0]=="left" and spec[-1]=="right",spec
        return spec

    doc.OMaths(1).Range.Font.Color = 0x123456
    previous=alignment(doc,"z")
    doc.Range(0,doc.Paragraphs(1).Range.End-1).Select()
    click("시험 matrix revised")
    click("선택한 본문을 적용했습니다.","-ApplyOnly")
    assert alignment(doc,"u")==previous
    assert doc.Undo() and alignment(doc,"z")==previous
    assert doc.Redo() and alignment(doc,"u")==previous
    click("close")
    path=folder/"matrix.docx"
    doc.SaveAs2(str(path),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    reopened=word.Documents.Open(str(path),ReadOnly=True,Visible=False,AddToRecentFiles=False)
    assert alignment(reopened,"u")==previous
    reopened.Close(0)
    print("PASS matrix alignment, adjacent equation, undo, redo and reopen")
