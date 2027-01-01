// Loaded only in the isolated test copy. Read the whole CM buffer, not the viewport.
const status=document.querySelector("#status");
const post=value=>chrome.webview.postMessage("fixture:"+value);
const view=()=>document.querySelector(".cm-content")?.cmTile?.root.view;
function snapshot(){
  const message=status.textContent;
  const text=message.startsWith("불러오기 완료") ? view()?.state.doc.toString() : "";
  const controls=message.startsWith("불러오기 완료") ? document.querySelector("#table-copies")?.textContent : "";
  post(JSON.stringify([message,text,controls]));
}
new MutationObserver(snapshot).observe(status,{subtree:true,childList:true,characterData:true});
chrome.webview.addEventListener("message",e=>{
  if(typeof e.data!=="string") return;
  if(e.data==="inspect") return post(JSON.stringify(["existing",view().state.doc.toString()]));
  if(!e.data.startsWith("edit:")) return;
  const label=e.data.slice(5);
  const button=[...document.querySelectorAll("button")].find(b=>b.textContent==="시험 "+label);
  if(!button) return post("failed missing fixture control "+label);
  button.click();
  queueMicrotask(()=>post(JSON.stringify(["edited",""])));
});
// Match open.ps1 only for the generic editing fixture. Other scenarios exercise cancellation.
if([...document.querySelectorAll("button")].some(b=>b.textContent==="시험 본문 수정")){
  new MutationObserver(()=>{
    const yes=document.querySelector("#inline-confirm-yes");
    if(yes?.textContent==="바꿔서 불러오기") yes.click();
  }).observe(document.body,{childList:true,subtree:true,attributes:true,attributeFilter:["open"]});
}
const timer=setInterval(()=>{
  if(view()){
    clearInterval(timer);
    snapshot();
  }
},50);
