// Read the full CodeMirror document, including text outside the visible viewport.
const status = document.getElementById("status");
let previous, reads = 0;
new MutationObserver(() => {
  if (!status.textContent.startsWith("불러오기 완료")) return;
  const md = document.querySelector(".cm-content").cmTile.root.view.state.doc.toString();
  const edited = ++reads >= 3;
  const checks = {
    tables: (md.match(/\[Word 원본 표 \d+\]/g) ?? []).length === 2 && !md.includes("INNER"),
    paragraph: md.includes("Intro") && md.includes("Finish") && md.includes("LongStart"),
    long: edited ? Array.from({length:8}, (_, i) => "Block" + i + "가나다 abc ".repeat(3000) + "LongEnd").every(text => md.includes(text)) : !md.includes("LongEnd"),
    math: md.includes(edited ? "$z$" : "$y$"),
    stable: reads % 2 || previous === md,
    controls: !/[\x00-\x08\x0b-\x1f]/.test(md),
  };
  previous = md;
  const errors = Object.keys(checks).filter(k => !checks[k]);
  status.textContent = "시험 " + reads + " " + (errors.join(",") || "PASS");
}).observe(status, {childList:true, subtree:true, characterData:true});
