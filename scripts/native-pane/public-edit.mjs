// The runner prepends unique paragraph candidates from the pinned input.
const status = document.getElementById("status");
const eligible = new Set(candidates);
let submitted;
new MutationObserver(() => {
  if (!status.textContent.startsWith("불러오기 완료")) return;
  const view = document.querySelector(".cm-content").cmTile.root.view;
  const md = view.state.doc.toString();
  if (submitted) {
    if (md !== submitted) {
      const previous = submitted.split("\n\n"), lines = md.split("\n\n");
      const i = previous.findIndex((line, n) => line !== lines[n]);
      status.textContent = "시험 mismatch " + i + " " + (lines[i]?.match(/^\[Word 원본 [^\]]+\]/)?.[0] ?? "text");
      return;
    }
    if (tracked && !md.includes(" [OIW_EDIT] [again]")) {
      submitted = md.replace(" [OIW_EDIT]", " [OIW_EDIT] [again]");
      view.dispatch({changes: {from:0, to:view.state.doc.length, insert:submitted}});
    }
    status.textContent = "시험 public verified";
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
