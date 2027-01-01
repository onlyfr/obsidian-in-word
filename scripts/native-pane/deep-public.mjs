// Compare the complete editor buffer, including protected labels and offscreen rows.
const eligible = new Set([...candidates, "ProbeAnchor"]);
const status = document.getElementById("status");
let expected, reads = 0;
new MutationObserver(() => {
  if (!status.textContent.startsWith("불러오기 완료")) return;
  const view = document.querySelector(".cm-content").cmTile.root.view;
  const md = view.state.doc.toString();
  const replace=(insert,label)=>{
    view.dispatch({changes:{from:0,to:md.length,insert}});
    status.textContent="시험 "+label;
  };
  if (md.includes("Plain") && md.length<180) return replace(md.replace("Plain","PlainX"),"literal");
  if (md.includes("Rich") && md.length<180) return replace(md.replace("Rich","RichX"),"literal");
  if (md==="MatrixProbe") return replace("Matrix $\\begin{array}{lr} x & 1 \\\\ 12 & y \\end{array}$ and $z$","matrix input");
  if (md.startsWith("Matrix ") && md.length<250) {
    if(!md.includes("{lr}") || !md.includes("$z$")) {status.textContent="시험 mismatch "+md;return;}
    return replace(md.replace("$z$","$u$"),"matrix revised");
  }
  if (++reads === 1) {
    const submitted = md.split("\n\n").map(line =>
      eligible.has(line) && !line.startsWith("[Word 원본 ") ? line+" OIWedit" : line
    ).join("\n\n");
    if (!submitted.includes("ProbeAnchor OIWedit") || !submitted.includes("ProbeMath $y$")) {
      status.textContent = "시험 missing probes "+md.slice(-200);
      return;
    }
    expected = submitted.replace("ProbeAnchor OIWedit","ProbeAnchor OIWedit WordChanged")
      .replace("ProbeMath $y$", "ProbeMath $z$");
    view.dispatch({changes:{from:0,to:md.length,insert:submitted}});
    status.textContent = "시험 deep ready";
    return;
  }
  if (md !== expected) {
    const i = [...md].findIndex((ch,n)=>ch!==expected[n]);
    status.textContent = "시험 mismatch "+i+" "+md.slice(-200);
    return;
  }
  status.textContent = reads === 2 ? "시험 deep reread" : "시험 deep stable";
}).observe(status,{childList:true,subtree:true,characterData:true});
