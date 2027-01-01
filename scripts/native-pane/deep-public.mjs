// Compare the complete editor buffer, including protected labels and offscreen rows.
const eligible = new Set([...candidates, "ProbeAnchor"]);
const status = document.getElementById("status");
let expected, reads = 0;
new MutationObserver(() => {
  if (!status.textContent.startsWith("불러오기 완료")) return;
  const view = document.querySelector(".cm-content").cmTile.root.view;
  const md = view.state.doc.toString();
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
