import {initFormatting} from "./formatting";
import {openSearchPanel,search,searchKeymap} from "@codemirror/search";
import { StateEffect, type Text } from "@codemirror/state";
import { EditorView, keymap } from "@codemirror/view";
import { undo, redo } from "@codemirror/commands";
import type { MathSpan } from "../convert/equations";

export function initEditorTools(view:EditorView, openSettings:()=>void) {
  const formatting=initFormatting(view);
  function find(replace=false) {
    openSearchPanel(view);
    if (replace) view.dom.querySelector<HTMLInputElement>(".cm-search input[name=replace]")?.focus();
    return true;
  }
  view.dispatch({effects:StateEffect.appendConfig.of([
    search({top:true}),keymap.of([{key:"Mod-h",run:()=>find(true)},...searchKeymap])
  ])});
  const preview=document.getElementById("live-equation")!;
  const enabled=document.getElementById("preview-enabled") as HTMLInputElement;
  const key="oiw:live-equation";
  try { enabled.checked=localStorage.getItem(key)!=="off"; } catch { /* session only */ }
  let scanned:Text|undefined;
  let spans:MathSpan[]=[];
  let timer:number|undefined;
  let revision=0;
  let shown:MathSpan|undefined;
  async function update(token:number) {
    const {doc,selection}=view.state;
    if (doc!==scanned) {
      const source=doc.toString();
      if (source.includes("$")) {
        const {findMath}=await import("../convert/equations");
        if (token!==revision) return;
        spans=findMath(source);
      } else spans=[];
      scanned=doc;
    }
    // Spans are ordered and disjoint. Cursor moves reuse the last document scan.
    const head=selection.main.head;
    let low=0,high=spans.length;
    while (low<high) {
      const mid=(low+high)>>>1;
      if (spans[mid].end<head) low=mid+1;
      else high=mid;
    }
    const span=spans[low]?.start<=head ? spans[low] : undefined;
    if (!span?.latex || span.latex.length>8000) {
      preview.hidden=true;
      shown=undefined;
      return;
    }
    if (shown?.latex===span.latex && shown.display===span.display) return;
    const {mathRenderer}=await import("../plugins/math");
    await mathRenderer.load();
    if (token!==revision) return;
    preview.replaceChildren(mathRenderer.render(span.latex,span.display));
    preview.hidden=false;
    shown=span;
  }
  function schedule() {
    clearTimeout(timer);
    const token=++revision;
    if (!enabled.checked) { preview.hidden=true; shown=undefined; return; }
    timer=window.setTimeout(()=>update(token).catch(()=>{
      if (token===revision) { preview.hidden=true; shown=undefined; }
    }),view.state.doc===scanned ? 0 : 100);
  }
  enabled.onchange=()=>{
    try { localStorage.setItem(key,enabled.checked?"on":"off"); } catch { /* session only */ }
    schedule();
  };
  view.dispatch({effects:StateEffect.appendConfig.of(EditorView.updateListener.of(change=>{
    if (change.docChanged || change.selectionSet) schedule();
  }))});

  const dialog=document.getElementById("command-dialog") as HTMLDialogElement;
  const input=document.getElementById("command-filter") as HTMLInputElement;
  const results=document.getElementById("command-results")!;
  const plugins=document.getElementById("plugin-commands") as HTMLSelectElement;
  const run=document.getElementById("plugin-run") as HTMLButtonElement;
  let index=0;
  function render() {
    const en=document.documentElement.lang==="en";
    const actions=[
      {name:en?"Find":"찾기",run:()=>find()},
      {name:en?"Replace":"바꾸기",run:()=>find(true)},
      {name:en?"Undo":"실행 취소",run:()=>undo(view)},
      {name:en?"Redo":"다시 실행",run:()=>redo(view)},
      {name:en?"Settings":"설정",run:openSettings},
      {name:en?"Toggle equation preview":"수식 미리보기 전환",run:()=>enabled.click()},
      ...formatting(),
      ...Array.from(plugins.options,option=>({name:option.textContent+" · "+option.value.split(":")[0],run:()=>{
        plugins.value=option.value;
        if (plugins.value && !run.disabled) run.click();
      }}))
    ].filter(action=>action.name.toLowerCase().includes(input.value.trim().toLowerCase()));
    results.replaceChildren();
    index=0;
    for (const action of actions) {
      const button=document.createElement("button");
      button.textContent=action.name;
      button.onclick=()=>{dialog.close();view.focus();action.run();};
      results.append(button);
    }
    if (!actions.length) results.textContent=en?"No commands found":"일치하는 명령이 없습니다.";
    results.firstElementChild?.classList.add("current");
  }
  function open() {
    input.value="";
    render();
    dialog.showModal();
    input.focus();
  }
  document.getElementById("open-commands")!.onclick=open;
  document.getElementById("close-commands")!.onclick=()=>dialog.close();
  view.dom.addEventListener("keydown",event=>{
    if (event.ctrlKey && !event.altKey && !event.shiftKey && event.key.toLowerCase()==="p" && !event.isComposing) {
      event.preventDefault();
      event.stopPropagation();
      open();
    }
  },true);
  input.oninput=render;
  input.onkeydown=event=>{
    const buttons=results.querySelectorAll("button");
    if (event.isComposing || !buttons.length) return;
    if (event.key==="Enter") { event.preventDefault(); buttons[index].click(); return; }
    if (event.key!=="ArrowDown" && event.key!=="ArrowUp") return;
    event.preventDefault();
    buttons[index].classList.remove("current");
    index=(index+(event.key==="ArrowDown"?1:-1)+buttons.length)%buttons.length;
    buttons[index].classList.add("current");
    buttons[index].scrollIntoView({block:"nearest"});
  };
}
