const view=document.querySelector(".cm-content").cmTile.root.view;
document.getElementById("math-output").value=test.images?"images":"hybrid";
// Do not seed the editor again after reopening the saved DOCX. A stale
// draft could otherwise satisfy the UI check without reading the selection.
if(test.document) document.getElementById("math-appearance-source").value="document";
if(!localStorage.getItem(test.key)){
  localStorage.setItem(test.key,"1");
  view.dispatch({changes:{from:0,insert:test.source}});
  let checked=false;
  const timer=setInterval(()=>{
    const dialog=document.querySelector("#note-review[open]");
    if(!dialog) return;
    const rows=dialog.querySelectorAll(".review-list button");
    if(rows.length!==test.warnings || !rows[0].textContent.includes("6행")) {
      clearInterval(timer);
      dialog.close();
      setTimeout(()=>document.getElementById("status").textContent="Unexpected warnings "+rows.length+" "+rows[0]?.textContent,300);
    } else if(!checked) {
      checked=true;
      rows[0].click();
      const cancelled=setInterval(()=>{
        if(document.getElementById("status").textContent!=="적용을 취소했습니다.") return;
        clearInterval(cancelled);
        const sel=view.state.selection.main;
        if(view.state.sliceDoc(sel.from,sel.to)==="$\\unknownOiw{a_b}$")
          document.getElementById("status").textContent="Quantum warning verified";
      },400);
    } else {
      clearInterval(timer);
      dialog.querySelector("footer button:last-child").click();
      const report=setInterval(()=>{
        const button=document.querySelector("#conversion-report");
        if(button.hidden) return;
        clearInterval(report);
        button.click();
        const result=document.querySelector("#note-review");
        const first=result?.querySelector(".review-list button");
        const expected=test.images ? "Word 수식 0개 · 그림 수식 300개" : "Word 수식 276개 · 그림 수식 24개";
        if(!result?.textContent.includes(expected+" · TeX 유지 14개") || !first?.textContent.includes("6행")) {
          document.querySelector("#status").textContent="Report mismatch "+result?.querySelector("p")?.textContent;
          return;
        }
        first.click();
        const closed=setInterval(()=>{
          if(result.isConnected) return;
          clearInterval(closed);
          const sel=view.state.selection.main;
          if(view.state.sliceDoc(sel.from,sel.to)==="$\\unknownOiw{a_b}$")
            document.querySelector("#status").textContent="Report jump passed";
        },150);
      },50);
    }
  },50);
} else localStorage.removeItem(test.key);

const edit=document.createElement("button");
edit.textContent="시험 수식 수정";
edit.onclick=()=>{
  const old=view.state.doc.toString();
  const changed=old.replace("\\tag{1}","\\tag{7}").replace("\\psi","\\phi");
  view.dispatch({changes:{from:0,to:old.length,insert:changed},userEvent:"input.type"});
};
document.body.prepend(edit);
