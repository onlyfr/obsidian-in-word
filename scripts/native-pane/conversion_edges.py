"""Desktop Word regression tests for Markdown and TeX that previously lost structure."""
from pathlib import Path
import base64
import json
import subprocess
from xml.etree import ElementTree as ET


def prepare(editor):
    png=Path(__file__).with_name("fixtures")/"icon32.png"
    url="data:image/png;base64,"+base64.b64encode(png.read_bytes()).decode()
    source="\n".join([
        "<!-- word:style class=a3 name=Quote -->",
        r"Before $\big( a \big( b \big) c \big)$ after",
        r"![part $\nosuchcmd$](%s) end $x$" % url,
        "",r"Unpaired $\big) a \big($ tail",
    ])
    script=r"""
    const view=document.querySelector(".cm-content").cmTile.root.view;
    document.querySelector("#math-output").value="hybrid";
    view.dispatch({changes:{from:0,insert:SOURCE}});
    const timer=setInterval(()=>{
      const dialog=document.querySelector("#note-review[open]");
      if(!dialog) return;
      clearInterval(timer);
      const rows=dialog.querySelectorAll(".review-list button");
      if(rows.length!==1 || !rows[0].textContent.includes("3행")) { dialog.close(); return; }
      dialog.querySelector("footer button:last-child").click();
    },50);
    const button=document.createElement("button");
    button.textContent="시험 연속 수정";
    button.onclick=()=>view.dispatch({changes:{from:0,to:view.state.doc.length,insert:"    - Child only\n\n    - [ ] Next"}});
    document.body.prepend(button);
    document.querySelector("#status").textContent="Long input ready";
    """
    (editor/"fixture-edit.mjs").write_text(script.replace("SOURCE",json.dumps(source)),encoding="utf8")


def exercise(word,doc,fixture):
    def pane(*args):
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=110)

    def verify(d):
        text=d.Content.Text
        assert "word:style" not in text and "OWBNATIVE" not in text,ascii(text)
        assert r"$\nosuchcmd$" in text and "Before" in text and "tail" in text,ascii(text)
        body=ET.fromstring(d.Content.WordOpenXML).find(".//{*}body")
        eqs=body.findall(".//{*}oMath")
        assert len(eqs)==2,ascii(text)
        outer=eqs[0].find("./{*}d")
        inner=outer.find("./{*}e/{*}d")
        assert inner is not None and "".join(t.text or "" for t in inner.findall(".//{*}t"))=="b"
        assert any("owb:math:" in pic.AlternativeText and r"\big) a \big(" in pic.AlternativeText for pic in d.InlineShapes)

    pane("Long input ready","-Open","-LongInput")
    verify(doc)
    assert doc.Undo() and doc.Content.End==1 and doc.Redo()
    verify(doc)
    end=doc.Content.End-1
    doc.Range(end,end).Select()
    pane("선택한 본문을 적용했습니다.","-Revise","-InsertOnly")
    def lists(d):
        rows=[p.Range for p in d.Paragraphs if "Child only" in p.Range.Text or "Next" in p.Range.Text]
        assert len(rows)==2 and all(p.ListFormat.ListString for p in rows),ascii(d.Content.Text)
        assert "☐ Next" in d.Content.Text
    lists(doc)
    assert doc.Undo() and "Child only" not in doc.Content.Text and doc.Redo()
    lists(doc)
    saved=fixture/"edges.docx"
    doc.SaveAs2(str(saved),FileFormat=16,AddToRecentFiles=False)
    doc.Close(0)
    reopened=word.Documents.Open(str(saved),ReadOnly=True,AddToRecentFiles=False)
    verify(reopened)
    lists(reopened)
    print("PASS: nested OMML, unmatched image, alt TeX, style omission, subtree insert, undo/redo and reopen")
