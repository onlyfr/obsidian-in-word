"""Exercise selection switching and repeated writes through real Word pane messages."""
from pathlib import Path
import subprocess
from unicodedata import normalize


def prepare(editor):
    (editor/"fixture-edit.mjs").write_text(r"""
    const view=document.querySelector(".cm-content").cmTile.root.view;
    const set=text=>view.dispatch({changes:{from:0,to:view.state.doc.length,insert:text}});
    const key=key=>view.contentDOM.dispatchEvent(new KeyboardEvent("keydown",{key,ctrlKey:true,bubbles:true,cancelable:true}));
    const status=document.querySelector("#status");
    const button=document.createElement("button");
    button.textContent="시험 연속 수정";
    document.body.prepend(button);
    let step=0;
    button.onclick=()=>{
      status.textContent="Step "+step;
      set(["Before $x$2$z$ after","Before $xyz$2$z$ after","Before $x$2$z$ updated",
        "| A | B |\n|---|---|\n| a | b | lost |"][step++]);
    };
    const watch=setInterval(()=>{
      const cancel=document.querySelector("#inline-confirm-no");
      if(cancel) cancel.click();
      if(status.textContent.includes("불러오기 완료") && view.state.doc.toString()==="Alpha") {
        key("z");
        if(view.state.doc.toString()!=="Alpha") {clearInterval(watch);status.textContent="History failed";return;}
        set("RevisedAlpha");
        status.textContent="Ready to cancel";
      }
      const review=document.querySelector("#note-review[open]");
      if(review && review.querySelectorAll("footer button").length===1) {
        review.querySelector(".review-list button").click();
        if(view.state.doc.sliceString(view.state.selection.main.from,view.state.selection.main.to).includes("lost"))
          clearInterval(watch);
      }
    },50);
    document.querySelector("#math-output").value="hybrid";
    """,encoding="utf8")


def exercise(word,doc,fixture):
    def pane(*args):
        subprocess.run(["powershell.exe","-NoProfile","-File",str(Path(__file__).with_name("open.ps1")),
                        str(doc.ActiveWindow.Hwnd),*args],check=True,timeout=65)
    doc.Content.Text="Alpha\rBeta"
    doc.Range(6,10).Select()
    pane("Beta","-Open")
    doc.Range(0,5).Select()
    pane("Ready to cancel")
    doc.Range(6,10).Select()
    pane("불러오기 취소")
    doc.Range(0,5).Select()
    success="선택한 본문을 적용했습니다."
    pane(success,"-ApplyOnly")
    assert doc.Content.Text=="RevisedAlpha\rBeta\r",ascii(doc.Content.Text)
    print("PASS: undo isolation, cancel loading Beta, apply Alpha")
    doc.Content.Delete()
    pane(success,"-Revise","-ApplyOnly")
    def verify(first,last):
        assert doc.OMaths.Count==2,ascii(doc.Content.Text)
        a,b=doc.OMaths(1).Range,doc.OMaths(2).Range
        assert normalize("NFKC",a.Text)==first and normalize("NFKC",b.Text)=="z" and doc.Range(a.End,b.Start).Text=="2",ascii(doc.Content.Text)
        assert doc.Content.Text.rstrip().endswith(last),ascii(doc.Content.Text)
    verify("x","after")
    doc.Range(0,doc.Paragraphs(1).Range.End-1).Select()
    pane("Before $x$2$z$ after")
    pane(success,"-Revise","-ApplyOnly")
    verify("xyz","after")
    pane(success,"-Revise","-ApplyOnly")
    verify("x","updated")
    assert doc.Undo()
    verify("xyz","after")
    assert doc.Redo()
    verify("x","updated")
    print("PASS: repeated mixed math regeneration and adjacent number, undo and redo")
    before=doc.Content.Text
    pane("내용이 누락될 수 있어 적용을 중단했습니다.","-Revise","-ApplyOnly")
    assert doc.Content.Text==before and doc.Tables.Count==0
    verify("x","updated")
    print("PASS: ragged table blocked before writing")
