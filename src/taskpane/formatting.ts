import {EditorSelection,EditorState,StateEffect} from "@codemirror/state";
import {EditorView,keymap} from "@codemirror/view";
import {isolateHistory} from "@codemirror/commands";

const tools:[string,string,string,string|null,string?][]=[
  ["B","굵게","Bold","**"],
  ["I","기울임","Italic","*"],
  ["U","밑줄","Underline","<u>","</u>"],
  ["S","취소선","Strikethrough","~~"],
  ["ƒ𝑥","인라인 수식","Inline equation","$"],
  ["","번호 각주 삽입","Insert numbered footnote",null],
  ["","인라인 각주","Inline footnote","^[","]"],
  ["","주석","Comment","%%"],
  ["","접힌 노트","Collapsed note","> [!note]-\n> ",""],
  ["","내부 링크","Internal link","[[","]]"],
  ["","인라인 코드","Inline code","`"],
  ["","형광펜","Highlight","=="],
  ["","독립 수식","Display equation","$$\n","\n$$"],
  ["","코드 블록","Code block","```\n","\n```"],
  ["","제목 1","Heading 1","# ",""],
  ["","제목 2","Heading 2","## ",""],
  ["","제목 3","Heading 3","### ",""],
  ["","글머리 목록","Bullet list","- ",""],
  ["","할 일 목록","Task list","- [ ] ",""],
  ["","번호 목록","Numbered list","1. ",""],
  ["","인용","Quote","> ",""],
  ["","노트","Note","> [!note]\n> ",""],
  ["","체크","Check","> [!check]\n> ",""],
  ["","경고","Warning","> [!warning]\n> ",""],
];

export function formatSelection(state:EditorState,left:string,right=left) {
  if (!right) {
    const lines=new Set<number>();
    for (const range of state.selection.ranges) {
      const last=state.doc.lineAt(Math.max(range.from,range.to-1)).number;
      for(let i=state.doc.lineAt(range.from).number;i<=last;i++) lines.add(i);
    }
    const selected=Array.from(lines,n=>state.doc.line(n));
    if (left.includes("\n") && selected.every(line=>line.text.startsWith("> "))) {
      const previous=selected[0].number-1;
      if (previous>0 && state.doc.line(previous).text===left.split("\n")[0])
        return {changes:selected.map((line,i)=>({from:i ? line.from : state.doc.line(previous).from,to:line.from+2,insert:""}))};
    }
    const list=left==="- " || left==="1. " || left==="- [ ] ";
    const task=left==="- [ ] ";
    const numbered=left==="1. ";
    const rows=selected.map(line=>{
      const match=list ? /^([ \t]*)(?:(\d{1,9}[.)]|[-+*]) (\[[ xX]\] )?)?/.exec(line.text) : null;
      const indent=match?.[1]??"", marker=match?.[2]??"", box=match?.[3]??"";
      return {line,indent,marker,box,from:line.from+indent.length};
    });
    const entries=rows.filter(r=>r.line.text.trim() || rows.length===1);
    if(task && entries.every(r=>r.box)) {
      const done=entries.every(r=>r.box[1]!==" ");
      return {changes:entries.map(r=>{
        const from=r.from+r.marker.length+2;
        return {from,to:from+1,insert:done?" ":"x"};
      })};
    }
    const remove=list ? !task && entries.every(r=>r.marker && /^\d/.test(r.marker)===numbered)
      : selected.every((line,i)=>line.text.startsWith(i && left.includes("\n") ? "> " : left));
    const levels:{depth:number;number:number;width:number}[]=[];
    const changes=state.changes(rows.map(({line,indent,marker,box,from},i)=>{
      if (list) {
        if (!line.text.trim() && rows.length>1) return {from,insert:""};
        const depth=indent.replaceAll("\t","    ").length;
        while (levels.length && levels.at(-1)!.depth>depth) levels.pop();
        const previous=levels.at(-1)?.depth===depth ? levels.pop() : undefined;
        const number=(previous?.number??0)+1;
        const insert=remove ? "" : numbered ? number+". " : task && box ? marker+" " : task ? left : "- ";
        // A numbered parent needs at least three columns before a nested item.
        const padding=numbered && !remove ? Math.max(0,(levels.at(-1)?.width??0)-depth) : 0;
        levels.push({depth,number,width:depth+padding+insert.length});
        return {from,to:from+(marker ? marker.length+1 : 0),insert:" ".repeat(padding)+insert};
      }
      const prefix=i && left.includes("\n") ? "> " : left;
      const old=remove ? prefix : left.startsWith("#") ? /^#{1,6} /.exec(line.text)?.[0] ?? "" : "";
      return {from,to:from+old.length,insert:remove?"":prefix};
    }));
    const selection=EditorSelection.create(state.selection.ranges.map(range=>{
      const from=changes.mapPos(range.from,1),to=changes.mapPos(range.to,1);
      return range.anchor>range.head ? EditorSelection.range(to,from) : EditorSelection.range(from,to);
    }),state.selection.mainIndex);
    return {changes,selection};
  }
  return state.changeByRange(range=>{
    const {from,to}=range;
    const text=state.sliceDoc(from,to);
    const outside=from>=left.length && to+right.length<=state.doc.length &&
      state.sliceDoc(from-left.length,from)===left && state.sliceDoc(to,to+right.length)===right &&
      !(left==="*" && state.sliceDoc(Math.max(0,from-2),from)==="**" && state.sliceDoc(Math.max(0,from-3),from)!=="***");
    const inside=text.length>=left.length+right.length && text.startsWith(left) && text.endsWith(right) &&
      !(left==="*" && text.startsWith("**") && !text.startsWith("***"));
    const start=outside ? from-left.length : from;
    const value=inside && !outside ? text.slice(left.length,text.length-right.length) : text;
    const position=start+(outside || inside ? 0 : left.length);
    const end=position+value.length;
    return {changes:{from:start,to:outside ? to+right.length : to,insert:outside || inside ? value : left+text+right},
      range:range.anchor>range.head ? EditorSelection.range(end,position) : EditorSelection.range(position,end)};
  });
}

export function numberedFootnote(state:EditorState) {
  const source=state.doc.toString();
  const used=new Set(Array.from(source.matchAll(/\[\^(\d+)\]/g),m=>m[1]));
  let id=1;
  const markers=state.selection.ranges.map(({to})=>{
    while(used.has(String(id))) id++;
    return {from:to,insert:"[^"+(id++)+"]"};
  });
  const gap=source.endsWith("\n\n") ? "" : source.endsWith("\n") ? "\n" : "\n\n";
  const definitions=markers.map(m=>m.insert+": ");
  const changes=state.changes([...markers,{from:source.length,insert:gap+definitions.join("\n")}]);
  let pos=changes.newLength;
  const cursors=definitions.reverse().map(text=>{
    const cursor=EditorSelection.cursor(pos);
    pos-=text.length+1;
    return cursor;
  });
  return {changes,selection:EditorSelection.create(cursors.reverse(),state.selection.mainIndex)};
}

export function initFormatting(view:EditorView) {
  const bar=document.getElementById("format-tools")!;
  const enabled=document.getElementById("toolbar-enabled") as HTMLInputElement;
  const actions=()=>tools.map(([icon,ko,en,left,right])=>({
    icon,name:document.documentElement.lang==="en"?en:ko,
    run:()=>{
      if(view.composing || view.state.readOnly) return false;
      const edit=left===null ? numberedFootnote(view.state) : formatSelection(view.state,left,right);
      view.dispatch({...edit,annotations:isolateHistory.of("full"),scrollIntoView:true});
      view.focus();
      return true;
    }
  }));
  function render() {
    const en=document.documentElement.lang==="en";
    bar.setAttribute("aria-label",en?"Formatting":"서식");
    const more=document.createElement("select");
    more.setAttribute("aria-label",en?"More formatting":"서식 더보기");
    more.add(new Option("•••",""));
    const items=actions();
    bar.replaceChildren();
    items.forEach(({icon,name,run},index)=>{
      if (!icon) { more.add(new Option(name,String(index))); return; }
      const button=document.createElement("button");
      button.type="button";
      button.textContent=icon;
      button.title=name;
      button.setAttribute("aria-label",name);
      button.onmousedown=event=>event.preventDefault();
      button.onclick=run;
      bar.append(button);
    });
    more.onchange=()=>{
      if (!more.value) return;
      const selected=items[Number(more.value)];
      more.selectedIndex=0;
      selected.run();
    };
    bar.append(more);
  }
  try { enabled.checked=localStorage.getItem("oiw:toolbar")!=="off"; } catch { /* session only */ }
  bar.hidden=!enabled.checked;
  enabled.onchange=()=>{
    bar.hidden=!enabled.checked;
    try { localStorage.setItem("oiw:toolbar",enabled.checked?"on":"off"); } catch { /* session only */ }
  };
  render();
  document.getElementById("ui-language")!.addEventListener("change",render);
  view.dispatch({effects:StateEffect.appendConfig.of(keymap.of(["Mod-b","Mod-i","Mod-u"].map((key,i)=>({key,run:()=>actions()[i].run()}))))});
  return actions;
}
