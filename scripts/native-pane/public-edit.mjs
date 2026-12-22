// The runner prepends unique paragraph candidates from the pinned input.
const status = document.getElementById("status");
const eligible = new Set(candidates);
let submitted;
new MutationObserver(() => {
  if (!status.textContent.startsWith("불러오기 완료")) return;
  const view = document.querySelector(".cm-content").cmTile.root.view;
  const md = view.state.doc.toString();
  if (submitted) {
    const expected = submitted.split("\n\n").map((line, i) =>
      tracked && line.endsWith(" [OIW_EDIT]") ? "[Word 원본 변경 추적 " + (i+1) + "]" : line
    ).join("\n\n");
    status.textContent = md === expected ? "시험 public verified" : "시험 public mismatch";
    return;
  }
  submitted = md.split("\n\n").map(line =>
    eligible.has(line) && !line.startsWith("[Word 원본 ") ? line + " [OIW_EDIT]" : line
  ).join("\n\n");
  if (submitted === md) {
    status.textContent = md.includes("[Word 원본 책갈피 ") ? "시험 public protected" : "시험 public no candidates";
    return;
  }
  view.dispatch({changes: {from:0, to:view.state.doc.length, insert:submitted}});
  status.textContent = "시험 public ready";
}).observe(status, {childList:true, subtree:true, characterData:true});
