import {StateEffect,type Text} from "@codemirror/state";
import {EditorView} from "@codemirror/view";
import {askConfirm} from "./confirm";

export function trackDrafts(view:EditorView, synced:()=>Text, status:(message:string)=>void) {
  let key="";
  let baseline="";
  let storage:Storage;
  let restoring=false;
  let timer:number|undefined;
  let saved:string|null=null;
  const english=()=>document.documentElement.lang==="en";
  function save() {
    clearTimeout(timer);
    if (!key || restoring) return;
    try {
      const current=storage.getItem(key);
      if (current!==saved) return; // Another window has a newer draft.
      if (view.state.doc.eq(synced())) {
        if (saved!==null) storage.removeItem(key);
        saved=null;
        return;
      }
      const {anchor,head}=view.state.selection.main;
      const value=JSON.stringify({baseline,text:view.state.doc.toString(),anchor,head});
      if (value===saved) return;
      storage.setItem(key,value);
      saved=value;
    } catch {
      status(english()?"Could not save draft.":"초안을 저장하지 못했습니다.");
    }
  }
  view.dispatch({effects:StateEffect.appendConfig.of(EditorView.updateListener.of(update=>{
    if (!update.docChanged) return;
    clearTimeout(timer);
    timer=window.setTimeout(save,350);
  }))});
  window.addEventListener("pagehide",save);
  document.addEventListener("visibilitychange",()=>{if (document.hidden) save();});
  async function bind(id:string,start:number,source:string) {
    clearTimeout(timer);
    key="";
    baseline=source;
    saved=null;
    if (!id) return;
    try {
      storage=id.startsWith("session-") ? sessionStorage : localStorage;
      const digest=await crypto.subtle.digest("SHA-256",new TextEncoder().encode(source));
      key="oiw:draft:"+id+":"+start+":"+Array.from(new Uint8Array(digest),value=>value.toString(16).padStart(2,"0")).join("");
      saved=storage.getItem(key);
      if (!saved) return;
      const draft=JSON.parse(saved);
      if (draft.baseline!==source || typeof draft.text!=="string") {
        key="";
        status(english()?"Source changed. Draft kept separately.":"원문이 달라 기존 초안을 보존했습니다.");
        return;
      }
      const original=view.state.doc;
      restoring=true;
      const restore=await askConfirm(document.body,
        english()?"Restore your saved draft for this selection?":"이 선택 영역의 저장된 초안을 복원할까요?",
        english()?"Restore":"복원",english()?"Discard":"초안 삭제");
      restoring=false;
      if (view.state.doc!==original) return;
      if (!restore) { save(); return; }
      const clip=(pos:number)=>Number.isInteger(pos)?Math.min(draft.text.length,Math.max(0,pos)):0;
      view.dispatch({changes:{from:0,to:original.length,insert:draft.text},
        selection:{anchor:clip(draft.anchor),head:clip(draft.head)},scrollIntoView:true});
    } catch {
      restoring=false;
      key="";
      status(english()?"Could not load draft.":"초안을 읽지 못했습니다.");
    }
  }
  return {save,bind};
}
