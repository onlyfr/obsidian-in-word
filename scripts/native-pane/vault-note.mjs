const view = document.querySelector(".cm-content").cmTile.root.view;
const status = document.getElementById("status");
document.getElementById("math-output").value = "hybrid";
view.dispatch({changes:{from:0, to:view.state.doc.length, insert:source}});
const timer = setInterval(() => {
  const dialog = document.querySelector("#note-review[open]");
  if (dialog) dialog.querySelector("footer button:last-child").click();
}, 150);
window.chrome.webview.addEventListener("message", e => {
  if (e.data.kind === "text-applied") {
    clearInterval(timer);
  }
});
status.textContent="Long input ready";
