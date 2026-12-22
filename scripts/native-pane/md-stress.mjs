// Only loaded by the disposable desktop fixture.
const status = document.getElementById("status");
let submitted;
new MutationObserver(() => {
  if (!status.textContent.startsWith("불러오기 완료")) return;
  const view = document.querySelector(".cm-content").cmTile.root.view;
  const md = view.state.doc.toString();
  const lines = md.split("\n\n");
  const ordinary = lines.filter(line => !line.startsWith("[Word 원본 "));
  if (submitted) {
    // Block numbers change after insertions and deletions.
    status.textContent = JSON.stringify(ordinary) === submitted ? "시험 MD verified" : "시험 MD mismatch";
    return;
  }
  let count = 0;
  const draft = lines.flatMap(line => {
    if (line === "BeforeTable") return [line, "New before"];
    if (line === "Outer") return ["New after", line];
    if (line === "RemoveGap") return [];
    const match = /^([ABCD])(\d{3}) /.exec(line);
    if (!match) return [line];
    count++;
    const [, group, digits] = match;
    const odd = Number(digits) % 2;
    if (group === "B" && !odd) return [];
    const text = "Updated " + group + digits + " " + "수정 abc ".repeat(30);
    return group === "A" && odd ? [text, "Added " + Number(digits)] : [text];
  });
  if (count !== 800 || !md.includes("$z$") || !md.includes("$y$") || !md.includes("Word 원본 표")) {
    status.textContent = "시험 MD input " + count;
    return;
  }
  submitted = JSON.stringify(draft.filter(line => !line.startsWith("[Word 원본 ")));
  view.dispatch({changes: {from:0, to:view.state.doc.length, insert:draft.join("\n\n")}});
  status.textContent = "시험 MD ready";
}).observe(status, {childList:true, subtree:true, characterData:true});
