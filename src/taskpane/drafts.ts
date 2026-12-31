import {ui} from "./interface";
import {StateEffect,type Text} from "@codemirror/state";
import {EditorView} from "@codemirror/view";
import {askConfirm} from "./confirm";

export function trackDrafts(view:EditorView, synced:()=>Text, status:(message:string)=>void) {
  // Before the first Word read there is no document range to bind to.
  let key="oiw:draft:session-new-"+crypto.randomUUID();
  let binding=0;
  let baseline="";
  let name="";
  let storage:Storage=sessionStorage;
  let restoring=false;
  let blocked=false;
  let timer:number|undefined;
  let saved:string|null=null;
  function save():boolean {
    clearTimeout(timer);
    if (blocked) return false;
    if (!key) return true;
    if (restoring) return false;
    try {
      const current=storage.getItem(key);
      if (current!==saved) {
        status(ui("다른 창의 초안이 변경돼 저장을 멈췄습니다. 현재 편집 내용을 복사하세요."));
        return false;
      }
      if (view.state.doc.eq(synced())) {
        if (saved!==null) storage.removeItem(key);
        saved=null;
        return true;
      }
      const {anchor,head}=view.state.selection.main;
      const value=JSON.stringify({name,baseline,text:view.state.doc.toString(),anchor,head});
      if (value===saved) return true;
      storage.setItem(key,value);
      saved=value;
      return true;
    } catch {
      status(ui("초안을 저장하지 못했습니다."));
      return false;
    }
  }
  view.dispatch({effects:StateEffect.appendConfig.of(EditorView.updateListener.of(update=>{
    if (!update.docChanged) return;
    clearTimeout(timer);
    timer=window.setTimeout(save,350);
  }))});
  window.addEventListener("pagehide",save);
  document.addEventListener("visibilitychange",()=>{if (document.hidden) save();});
  async function bind(id:string,start:number,source:string,documentName="",afterApply=false) {
    // Edits made while Word was writing belong to the new baseline only.
    if(afterApply && key && saved!==null) {
      try {
        if(storage.getItem(key)===saved) storage.removeItem(key);
      } catch { status(ui("초안을 저장하지 못했습니다.")); }
    }
    const version=++binding;
    blocked=false;
    name=documentName;
    clearTimeout(timer);
    key="";
    baseline=source;
    saved=null;
    if (!id) return;
    try {
      storage=id.startsWith("session-") ? sessionStorage : localStorage;
      const original=view.state.doc;
      const digest=await crypto.subtle.digest("SHA-256",new TextEncoder().encode(source));
      if(version!==binding) return;
      key="oiw:draft:"+id+":"+start+":"+Array.from(new Uint8Array(digest),value=>value.toString(16).padStart(2,"0")).join("");
      saved=storage.getItem(key);
      if (!saved) {
        if(afterApply && !view.state.doc.eq(synced())) save();
        return;
      }
      // Applying must never prompt to replace the just-submitted buffer.
      if(afterApply) {
        key="oiw:draft:session-new-"+crypto.randomUUID();
        storage=sessionStorage;
        saved=null;
        save();
        return;
      }
      const draft=JSON.parse(saved);
      if (original!==view.state.doc || draft.baseline!==source || typeof draft.text!=="string") {
        blocked=true;
        key="";
        status(ui("원문이 달라 기존 초안을 보존했습니다."));
        return;
      }
      restoring=true;
      const restore=await askConfirm(document.body,
        ui("이 선택 영역의 저장된 초안을 복원할까요?"),
        ui("복원"),ui("초안 삭제"));
      restoring=false;
      if (view.state.doc!==original || storage.getItem(key)!==saved) {
        blocked=true;
        key="";
        status(ui("다른 창의 초안이 변경돼 저장을 멈췄습니다. 현재 편집 내용을 복사하세요."));
        return;
      }
      if (!restore) { save(); return; }
      const clip=(pos:number)=>Number.isInteger(pos)?Math.min(draft.text.length,Math.max(0,pos)):0;
      view.dispatch({changes:{from:0,to:original.length,insert:draft.text},
        selection:{anchor:clip(draft.anchor),head:clip(draft.head)},scrollIntoView:true});
    } catch {
      if(version!==binding) return;
      restoring=false;
      blocked=true;
      key="";
      status(ui("초안을 읽지 못했습니다."));
    }
  }
  const open=document.getElementById("open-drafts")!;
  const dialog=document.getElementById("draft-dialog") as HTMLDialogElement;
  open.hidden=false;
  open.onclick=()=>{
    save();
    const list=document.getElementById("draft-list")!;
    list.replaceChildren();
    for (const store of [localStorage,sessionStorage]) {
      for (const id of Object.keys(store).filter(k=>k.startsWith("oiw:draft:"))) {
        const raw=store.getItem(id);
        if (!raw) continue;
        let draft;
        try { draft=JSON.parse(raw); } catch { continue; }
        if (typeof draft?.text!=="string" || typeof draft.baseline!=="string") continue;
        const row=document.createElement("details");
        const title=document.createElement("summary");
        title.textContent=(draft.name || (ui("문서")))+" · "+draft.text.slice(0,40);
        row.append(title);
        for (const [label,text] of [[ui("원문"),draft.baseline],[ui("초안"),draft.text]]) {
          const field=document.createElement("textarea");
          field.readOnly=true;
          field.value=text;
          field.setAttribute("aria-label",label);
          row.append(label,field);
        }
        const copy=document.createElement("button"),remove=document.createElement("button");
        copy.textContent=ui("초안 복사");
        copy.onclick=async()=>{
          try { await navigator.clipboard.writeText(draft.text); copy.textContent=ui("복사 완료"); }
          catch { row.querySelectorAll("textarea")[1].select(); }
        };
        remove.textContent=ui("삭제");
        remove.onclick=async()=>{
          if (!await askConfirm(dialog,ui("이 초안을 삭제할까요?"))) return;
          if (store.getItem(id)!==raw) { open.click(); return; }
          store.removeItem(id);
          if (id===key) saved=null;
          row.remove();
        };
        row.append(copy,remove);
        list.append(row);
      }
    }
    if (!list.childElementCount) list.textContent=ui("저장된 초안이 없습니다.");
    if (!dialog.open) dialog.showModal();
  };
  return {save,bind};

}
