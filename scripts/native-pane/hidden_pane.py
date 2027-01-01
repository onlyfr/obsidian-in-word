"""Test-only Word automation, without an interactive ribbon or keyboard."""
import json
import shutil
import subprocess
import time
from pathlib import Path


def build(repo, folder, dll, rollback=False):
    defines="TEST_HIDDEN"+("%3BTEST_RESTORE_ROLLBACK" if rollback else "")
    output = folder / "hidden"
    subprocess.run(["dotnet","build",str(repo/"native/word-addin/NativePane.csproj"),
                    "-c","Release","--no-restore","-p:DefineConstants="+defines,
                    "-o",str(output),"-v:q"],check=True)
    shutil.copyfile(output / dll.name,dll)
    editor=dll.parent/"editor"
    shutil.copyfile(Path(__file__).with_name("hidden-driver.mjs"),editor/"hidden-driver.mjs")
    html=editor/"index.html"
    html.write_text(html.read_text("utf8").replace("</body>",'<script type="module" src="hidden-driver.mjs"></script></body>'),"utf8")


EDITS={"-Blocks":"보존 편집","-Mixed":"혼합 수정","-Raster":"그림 출력",
       "-Equation":"수식 수정","-EditText":"본문 수정","-DeleteBlock":"문단 삭제",
       "-PartialDraft":"부분 수정","-Revise":"연속 수정"}
APPLIED="선택한 본문을 적용했습니다."


def actions(word,doc):
    addin = word.COMAddIns.Item("ObsidianInWord.NativePane").Object
    window = doc.ActiveWindow

    def ensure_hidden():
        if word.Visible or window.Visible:
            raise RuntimeError("Background Word test unexpectedly became visible")

    def click(expected,*flags,timeout=100):
        ensure_hidden()
        start=time.monotonic()

        def wait(action,wanted="",content=False):
            state=addin.Fixture(action,window)
            while True:
                if state.startswith("failed"):
                    raise RuntimeError(state[:300])
                if state.startswith("["):
                    message,text,*controls=json.loads(state)
                    if wanted in message or (content and (wanted in text or any(wanted in c for c in controls if c))):
                        if message.startswith("Native plugin PASS"):
                            print(message)
                        return text
                    if message.startswith(("Native plugin FAIL","시험 mismatch","Unexpected warnings","Report mismatch","적용 실패","불러오기 실패")):
                        raise RuntimeError((wanted[:90],message[:200]))
                if time.monotonic()-start>timeout:
                    raise TimeoutError((action,wanted[:90],state[:180]))
                time.sleep(.06)
                state=addin.Fixture("status",window)

        if expected=="close":
            addin.Fixture("close",window)
            return
        if expected in ("-Open","-PluginTest") or "-Open" in flags:
            wait("open","Native plugin PASS" if expected=="-PluginTest" else "")
            if expected in ("-Open","-PluginTest"):
                ensure_hidden()
                print("Hidden Word",expected,"ready")
                return
        if "-LongInput" in flags:
            wait("status",expected)
            missing=int(flags[flags.index("-MissingImages")+1]) if "-MissingImages" in flags else 0
            target="Long input ready" if expected=="Limit input ready" else (
                f"적용 완료 · 이미지 {missing}개는 원문으로 유지했습니다." if missing else APPLIED)
            wait("apply",target)
        elif "-Existing" in flags:
            wait("inspect",expected,True)
        elif any(f in flags for f in ("-ApplyOnly","-InsertOnly","-PartialApply")):
            if "-Revise" in flags:
                wait("edit:연속 수정","edited")
            action="insert" if "-InsertOnly" in flags else "partial" if "-PartialApply" in flags else "apply"
            wait(action,expected)
        else:
            if expected=="-ReadOnly":
                text=wait("read","불러오기 완료")
                assert all(part in text for part in ("normal **bold** end","<!-- word:blank -->","second line"))
            else:
                wait("read",expected,True)
            table=expected in ("| Alpha","[1행 3열] Plain","[1행 1열] PlainAlpha")
            label="표 수정" if table else next((EDITS[f] for f in flags if f in EDITS),None)
            if label:
                wait("edit:"+label,"edited")
                if "-DraftOnly" not in flags and "-PartialDraft" not in flags:
                    wait("apply","수정한 셀을 적용했습니다." if table else APPLIED)
        ensure_hidden()
        print("Hidden Word",expected[:45],round(time.monotonic()-start,2),"s")
    return click


def check_selection(word,folder):
    # A separate blank document exercises both the run and rich-write paths.
    from unicodedata import normalize
    from xml.etree import ElementTree as ET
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
