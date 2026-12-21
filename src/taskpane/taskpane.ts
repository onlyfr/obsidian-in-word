import {askConfirm} from "./confirm";
import {trackDrafts} from "./drafts";
import {initEditorTools} from "./editor-tools";
import {initInterface} from "./interface";
import {nativeMathAppearance,type WordMathFont} from "../convert/math-appearance";
import {wordObjectLabels} from "./object-labels";
import { Compartment, EditorState } from "@codemirror/state";
import { EditorView, keymap, lineNumbers } from "@codemirror/view";
import { defaultKeymap, history, historyKeymap } from "@codemirror/commands";
import { loadMathOutput, saveMathOutput,loadMathAppearance,saveMathAppearance,loadMathAppearanceSource,saveMathAppearanceSource,loadEditorPreferences,saveEditorPreferences,type EditorPreferences } from "./preferences";
import {appearanceSource,normalizeMathAppearance} from '../convert/math-appearance';
import {initSettingsDialog} from "./settings-dialog";
import {bindBodyControls} from "./body-binding";
import type { MathOutputMode } from "../convert/mathimg";
declare const __APP_BUILD__:string;
document.getElementById('app-build')!.textContent='앱 빌드 '+(typeof __APP_BUILD__==='string'?__APP_BUILD__:'local');

// Heavy parts are separate chunks loaded after the first paint: the markdown language support (pulls in the
// HTML/JS/CSS parsers), the converters + Word glue (`./word`) and the plugin subsystem (`./plugins-ui`).
const nativeEditor = import.meta.env.MODE === "word-native";
const loadWord = () => import("./word");

const status = document.getElementById("status")!;
const setStatus = (msg: string) => (status.textContent = msg);
const settings=initSettingsDialog();
initInterface();
const mathOutput = document.getElementById("math-output") as HTMLSelectElement;
mathOutput.value = loadMathOutput();
const mathSize=document.getElementById('math-image-size') as HTMLInputElement;
const mathColor=document.getElementById('math-image-color') as HTMLInputElement;
const mathSource=document.getElementById('math-appearance-source') as HTMLSelectElement;
mathSource.value=loadMathAppearanceSource();
let mathAppearance=loadMathAppearance();
mathSize.value=String(mathAppearance.sizePt);mathColor.value=mathAppearance.color;
const updateMathControls=()=>{
  mathSource.disabled=busy || mathOutput.value!=='images';
  mathSize.disabled=mathColor.disabled=mathSource.disabled || mathSource.value!=='manual';
};
mathSource.onchange=()=>{saveMathAppearanceSource(appearanceSource(mathSource.value));updateMathControls();};
mathOutput.onchange = () => {saveMathOutput(mathOutput.value === "images" ? "images" : "hybrid");updateMathControls();};
const saveMathStyle=()=>{
  mathAppearance=normalizeMathAppearance({sizePt:Number(mathSize.value),color:mathColor.value});
  mathSize.value=String(mathAppearance.sizePt);mathColor.value=mathAppearance.color;saveMathAppearance(mathAppearance);
};
mathSize.onchange=mathColor.onchange=saveMathStyle;

// Extensions registered by loaded Obsidian community plugins are swapped into this compartment.
const pluginExtensions = new Compartment();
const markdownLanguage = new Compartment();
const editorOptions=new Compartment();
let preferences=loadEditorPreferences();
const appearance=(options:EditorPreferences)=>[
  ...(options.lineNumbers?[lineNumbers()]:[]),
  ...(options.wrap?[EditorView.lineWrapping]:[]),
  EditorView.theme({"&":{fontSize:`${options.fontSize}px`}}),
];
const extensions = [
  EditorState.allowMultipleSelections.of(true),
  wordObjectLabels,
  editorOptions.of(appearance(preferences)),
  history(),
  keymap.of([...defaultKeymap, ...historyKeymap]),
  markdownLanguage.of([]),
  pluginExtensions.of([]),
];

const view = new EditorView({
  state: EditorState.create({ doc: "", extensions }),
  parent: document.getElementById("editor")!,
});
initEditorTools(view,()=>settings.open("options"));
const numbers=document.getElementById("editor-line-numbers") as HTMLInputElement;
const wrap=document.getElementById("editor-wrap") as HTMLInputElement;
const fontSize=document.getElementById("editor-font-size") as HTMLSelectElement;
numbers.checked=preferences.lineNumbers;wrap.checked=preferences.wrap;fontSize.value=String(preferences.fontSize);
const updateEditorOptions=()=>{
  const size=Number(fontSize.value);
  preferences={lineNumbers:numbers.checked,wrap:wrap.checked,fontSize:([12,14,16,18,20].includes(size)?size:14) as EditorPreferences["fontSize"]};
  saveEditorPreferences(preferences);view.dispatch({effects:editorOptions.reconfigure(appearance(preferences))});
};
numbers.onchange=wrap.onchange=fontSize.onchange=updateEditorOptions;

// Keep immutable editor snapshots. Comparing them on load avoids serializing the draft on every keystroke.
let syncedDoc = view.state.doc;
const setDoc = (text: string) => {
  const next = view.state.toText(text);
  if (!view.state.doc.eq(next))
    view.dispatch({changes:{from:0,to:view.state.doc.length,insert:next}});
  syncedDoc = view.state.doc;
};

// After the first paint: markdown language support, then the plugin subsystem, then warm up the converters so the
// first click on 불러오기/적용 does not wait for the network. Failures are non-fatal and only reported.
const afterPaint = () => {
  import("@codemirror/lang-markdown")
    .then((m) => view.dispatch({ effects: markdownLanguage.reconfigure(m.markdown()) }))
    .catch((e) => setStatus(`마크다운 언어 지원을 불러오지 못했습니다: ${(e as Error).message}`));
  import("./plugins-ui")
    .then((m) => m.initPlugins(view, pluginExtensions, setStatus,()=>settings.open("plugins"),{exclusive:withPaneLock,preferencesChanged:refreshPreferences,
      preferencesSnapshot:()=>({editor:{...preferences},mathAppearance:{...mathAppearance},mathOutput:mathOutput.value==='images'?'images':'hybrid',mathSource:appearanceSource(mathSource.value)})}))
    .catch((e) => {
      const message=`플러그인 초기화 실패: ${(e as Error).message}`;
      document.getElementById("plugin-loading")!.textContent=message;setStatus(message);
    });
  if (!nativeEditor) loadWord().catch(() => {
    /* retried on the first click; the error is shown there */
  });
};
setTimeout(afterPaint, 0);

let busy = false;
updateMathControls();
function refreshPreferences(){
  preferences=loadEditorPreferences();mathAppearance=loadMathAppearance();
  numbers.checked=preferences.lineNumbers;wrap.checked=preferences.wrap;fontSize.value=String(preferences.fontSize);
  mathOutput.value=loadMathOutput();mathSource.value=loadMathAppearanceSource();mathSize.value=String(mathAppearance.sizePt);mathColor.value=mathAppearance.color;
  view.dispatch({effects:editorOptions.reconfigure(appearance(preferences))});updateMathControls();
}
async function withPaneLock<T>(action:()=>Promise<T>):Promise<T>{
  if(busy)throw new Error('다른 작업이 진행 중입니다. 완료 후 이관하세요.');
  busy=true;
  const controls=[document.getElementById('load'),document.getElementById('apply'),document.getElementById('partial'),mathOutput,mathSource,mathSize,mathColor,numbers,wrap,fontSize] as (HTMLButtonElement|HTMLSelectElement|HTMLInputElement)[];
  controls.forEach(control=>control.disabled=true);
  try{return await action();}
  finally{busy=false;controls.forEach(control=>control.disabled=false);updateMathControls();}
}
async function run(label: string, fn: () => Promise<string[] | false | void>) {
  if (busy) return;
  try {
    await withPaneLock(async()=>{
    setStatus(`${label}…`);
    const notes = (await fn()) ?? [];
    if (notes === false) { setStatus(`${label} 취소 · 작업창 편집을 유지했습니다.`); return; }
    setStatus([`${label} 완료`, ...notes].join(" · "));
    });
  } catch (e) {
    setStatus(`${label} 실패: ${(e as Error).message}`);
  }
}

function showTableCopies(copies: {index:number; markdown:string}[] = [], editableCells=false, nestedCells=0) {
  const area = document.getElementById("table-copies")!;
  area.replaceChildren(...copies.map(copy => {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = `Word 표 ${copy.index} · 텍스트로 복사`;
    button.title = "셀 텍스트를 Markdown 표로 복사합니다. 원본 표는 Word에 유지됩니다.";
    button.onclick = async () => {
      try {
        await navigator.clipboard.writeText(copy.markdown);
        setStatus(`표 ${copy.index}의 셀 텍스트를 복사했습니다.`);
      } catch { setStatus("클립보드에 복사할 수 없습니다. 클립보드 권한을 확인하세요."); }
    };
    return button;
  }));
  if (editableCells || nestedCells) {
    const hint=document.createElement("p");
    hint.textContent=editableCells ? "셀 주소 뒤의 텍스트를 수정하세요. 여러 셀을 함께 적용하고 Word에서 한 번에 실행 취소할 수 있습니다." : "";
    if (nestedCells) hint.textContent+=(editableCells ? " " : "")+`중첩 표가 든 셀 ${nestedCells}개는 Word에서 편집하세요.`;
    area.prepend(hint);
  }
}

if (nativeEditor) {
  document.body.insertBefore(status,document.querySelector("header"));
  status.classList.add("native-status");
  document.getElementById("attachments")!.hidden=false;
  const bridge=(window as any).chrome.webview;
  const bodyFont=document.getElementById("body-font") as HTMLSelectElement;
  const codeFont=document.getElementById("code-font") as HTMLSelectElement;
  const bodySize=document.getElementById("body-size") as HTMLSelectElement;
  const styleMode=document.getElementById("word-style") as HTMLSelectElement;
  const customSize=document.getElementById("body-custom") as HTMLInputElement;
  const showFormatOptions=()=>{
    const useDocument=styleMode.value==="document";
    bodyFont.closest("label")!.hidden=bodySize.closest("label")!.hidden=useDocument;
    customSize.closest("label")!.hidden=useDocument || bodySize.value!=="custom";
    document.getElementById("document-help")!.hidden=!useDocument;
    document.getElementById("dedicated-help")!.hidden=styleMode.value!=="dedicated";
  };
  for(const control of [styleMode,bodySize,customSize]) {
    const key="oiw:"+control.id;
    try {
      const saved=localStorage.getItem(key);
      if(saved && control instanceof HTMLSelectElement && Array.from(control.options).some(o=>o.value===saved))
        control.value=saved;
      if(saved && control===customSize) {
        customSize.value=saved;
        if(!customSize.validity.valid) customSize.value="11";
      }
    } catch { /* session only */ }
    control.onchange=()=>{
      showFormatOptions();
      if(!control.reportValidity()) return;
      try {localStorage.setItem(key,control.value);} catch { /* session only */ }
    };
  }
  showFormatOptions();
  const wordFonts=()=>({body:bodyFont.value,code:codeFont.value || "Consolas"});
  const pickFolder=document.getElementById("pick-folder")!;
  const clearFolder=document.getElementById("clear-folder")!;
  const folderError=document.getElementById("folder-error")!;
  pickFolder.onclick=()=>{
    folderError.hidden=true;
    bridge.postMessage("attachments:pick");
  };
  clearFolder.onclick=async()=>{
    const en=document.documentElement.lang==="en";
    if (await askConfirm(document.getElementById("attachments")!,
      en?"Disconnect this folder? Files will stay on disk.":"폴더 연결을 해제할까요? 파일은 그대로 유지됩니다.",
      en?"Disconnect":"연결 해제",en?"Cancel":"취소")) bridge.postMessage("attachments:clear");
  };
  const drafts=trackDrafts(view,()=>syncedDoc,setStatus);
  for (const id of ["load","partial","apply"]) document.getElementById(id)!.hidden = true;
  setStatus("빈 문서에는 바로 적용하고, 기존 본문은 불러오거나 새로 삽입하세요.");
  let originalSelection: {readId:string;markdown:string} | undefined;
  const nativeWindow = window as unknown as Window & {planCellChange?:(partial?:boolean,direct?:boolean,font?:WordMathFont|null)=>unknown; chrome:{webview:EventTarget}};
  let planBlocks:typeof import("../body/native-port").nativeBlockChanges | undefined;
  let mapCaret:typeof import("../body/caret-map").sourceCaret|undefined;
  let planText: typeof import("../body/native-port").nativeTextEdit | undefined;
  let mixed: ((md:string)=>(string|null)[]) | undefined;
  let richResult:unknown;
  let resumeReview:((missing:string[])=>void)|undefined;
  let generation=0;
  let onlyMath=false;
  let preservedMath:string[]=[];
  const uniqueObjects=(text:string,items:string[])=>items.every(item=>{
    const at=text.indexOf(item);
    return at>=0 && text.indexOf(item,at+item.length)<0;
  });
  let blocks: {kind:string|null;text:string;prefix?:string|null}[] | undefined;
  let planPlain: ReturnType<typeof import("../body/native-port").readNativeTable>["planPlain"];
  let initial=true;
  let directDraft=false;
  let submitted = view.state.doc;
  nativeWindow.planCellChange = (partial=false,direct=false,wordFont) => {
    try {
      const insert=direct || (initial && !partial);
      if (busy || (!insert && (!originalSelection || (!planCell && !directDraft)))) throw new Error("적용할 본문이나 일반 표 전체를 다시 읽으세요.");
      submitted = view.state.doc;
      if (insert && !submitted.length) throw new Error(document.documentElement.lang==="en"
        ? "No changes. Edit the text in the pane before applying."
        : "변경한 내용이 없습니다. 작업창에서 내용을 수정한 뒤 적용하세요.");
      setStatus(document.documentElement.lang==="en" ? "Applying to Word…" : "Word에 적용 중…");
      if(submitted.length>200_000) throw new Error("마크다운은 최대 200,000자까지 적용할 수 있습니다.");
      const source=submitted.toString();
      const original=originalSelection ?? {readId:"",markdown:""};
      if (!insert && !directDraft && !planText && source===original.markdown)
        throw new Error("변경한 내용이 없습니다.");
      if(partial) {
        if(!blocks)throw new Error("일반 문단을 포함하는 영역을 다시 읽으세요.");
        const edits=planBlocks!(blocks,original.markdown,source);
        if(edits.length!==1 || edits[0].remove || edits[0].first!==edits[0].last || /[\r\n]/.test(edits[0].text))
          throw new Error("일반 문단 하나의 텍스트만 수정하세요.");
        return {partial:edits[0],readId:original.readId};
      }
      if(blocks && !insert) {
        return {blocks:planBlocks!(blocks,original.markdown,source),readId:original.readId};
      }
      if (insert && /<!-- word:|\[Word 원본|Word 원본 유지/.test(source)) throw new Error("원본 개체 표식을 포함한 내용은 새로 삽입할 수 없습니다.");
      const inlineOnly=source.split("\n\n").every(line=>line==="<!-- word:blank -->" ||
        !/%%|^---[ \t]*$|==|[\n$#>\[\]|]|^[-*+] |^\d+\. |^~~~|^```/.test(line));
      if (insert || directDraft || (onlyMath && (!mixed || !uniqueObjects(source,preservedMath))) || (planText && (!inlineOnly || source.length>4000 && !source.includes("<!-- word:blank -->")))) {
        const token=++generation;
        const readId=original.readId;
        richResult=null;
        resumeReview=undefined;
        const draft=submitted;
        const mode=mathOutput.value==="images" ? "images" : "hybrid";
        const style=styleMode.value;
        const custom=style!=="document" && bodySize.value==="custom";
        if(custom && !customSize.validity.valid)
          throw new Error(document.documentElement.lang==="en"?"Enter a body size from 6 to 36 pt in half-point steps.":"본문 크기를 6~36pt 사이에서 0.5pt 단위로 입력하세요.");
        const fonts={...wordFonts(),style,sizePt:custom ? customSize.valueAsNumber : Number(bodySize.value)};
        if(style==="document") {fonts.body="";fonts.sizePt=11;}
        const appearance=mode==="images" ? nativeMathAppearance(appearanceSource(mathSource.value),mathAppearance,wordFont,fonts) : mathAppearance;
        const unchanged=draft.eq(syncedDoc);
        const current=()=>token===generation && draft===view.state.doc;
        const cancelled=()=>({error:document.documentElement.lang==="en"?"Apply cancelled.":"적용을 취소했습니다."});
        const render=async()=>{
          const [renderer,checker]=await Promise.all([import("../body/native-rich"),import("./preflight")]);
          if (!current()) return cancelled();
          const review=checker.prepareReview(source,view);
          let missing:string[]=[];
          if (review.files.length) {
            missing=await new Promise<string[]>(resolve=>{
              resumeReview=resolve;
              richResult={checkFiles:review.files};
            });
          }
          if (!current()) return cancelled();
          richResult={reviewing:true};
          if (!await review.show(missing) || !current()) return cancelled();
          richResult=null;
          const en=document.documentElement.lang==="en";
          if(review.scan.equations.length>=24)
            setStatus(en?"Preparing "+review.scan.equations.length+" equations…":"수식 "+review.scan.equations.length+"개 준비 중…");
          const output=await renderer.renderNativeRich(source,mode,appearance,fonts,review.scan);
          if(current() && review.scan.equations.length>=24)
            setStatus(en?"Inserting text and equations into Word…":"Word에 본문과 수식 삽입 중…");
          return current() ? {...output,fonts,readId,unchanged} : cancelled();
        };
        render().then(result=>{if(token===generation)richResult=result;})
          .catch(e=>{if(token===generation)richResult={error:String(e)};});
        return {pending:true};
      }
      if (mixed) return {pieces:mixed(source),readId:original.readId};
      if (planText) {
        const paragraphs=planText(source);
        let caret:number|undefined;
        if (mapCaret && paragraphs.length===1 && view.state.selection.main.empty) {
          try { caret=mapCaret(source,paragraphs[0].map(run=>run.text).join(""),view.state.selection.main.head,true); }
          catch { /* Keep the full range for ambiguous markup. */ }
        }
        return {paragraphs,caret,...wordFonts(),unchanged:submitted.eq(syncedDoc),readId:original.readId};
      }
      if (planPlain) return {cells:planPlain(source),readId:original.readId};
      const cells=planCell!(original.markdown,source);
      const font=wordFonts().code.replaceAll("&","&amp;").replaceAll('"',"&quot;").replaceAll("<","&lt;");
      for (const cell of cells) cell.xml=cell.xml.replaceAll('="Consolas"',()=>`="${font}"`);
      return {cells,readId:original.readId};
    } catch (error) { return {error:(error as Error).message}; }
  };
  Object.assign(window,{
    nativeRichResult:()=>{
      if (richResult && submitted!==view.state.doc && !resumeReview && !document.getElementById("note-review"))
        return {error:document.documentElement.lang==="en"?"Draft changed. Apply again.":"편집 내용이 변경되었습니다. 다시 적용하세요."};
      return richResult;
    },
    nativeFilesChecked:(missing:string[])=>{
      const resume=resumeReview;
      resumeReview=undefined;
      richResult=null;
      resume?.(missing);
    }
  });
  let planCell: typeof import("../body/native-port").nativeCellChange | undefined;
  nativeWindow.chrome.webview.addEventListener("message", async event => {
    const data = (event as MessageEvent).data;
    if (data?.kind==="fonts") {
      document.getElementById("code-fonts")!.hidden=false;
      for (const select of [bodyFont,codeFont]) {
        const key="oiw:"+select.id;
        const names=new Set<string>(["Consolas",...data.names]);
        select.replaceChildren(...Array.from(names,name=>new Option(name,name)));
        if (select===bodyFont) {
          select.prepend(new Option("문서 기본값",""));
          select.value="";
        }
        try {
          const keys=select===codeFont ? [key,"oiw:inline-font","oiw:block-font"] : [key];
          const saved=keys.map(id=>localStorage.getItem(id)).find(name=>name && names.has(name));
          if (saved) select.value=saved;
        } catch { /* session only */ }
        select.onchange=()=>{try {localStorage.setItem(key,select.value);} catch { /* session only */ }};
      }
      return;
    }
    if (data?.kind==="attachment-error") {
      folderError.textContent=data.message;
      folderError.hidden=false;
      return;
    }
    if (data?.kind==="attachment-path") {
      const path=String(data.path || "");
      const details=document.getElementById("folder-details") as HTMLDetailsElement;
      details.open=false;
      details.hidden=clearFolder.hidden=!path;
      folderError.hidden=true;
      document.getElementById("folder-name")!.textContent=path.split(/[\\/]/).filter(Boolean).pop() || "첨부파일 폴더";
      document.getElementById("folder-description")!.textContent=path ? "이 폴더에서 이미지를 찾습니다." : "Obsidian 이미지가 저장된 폴더를 선택하세요.";
      document.getElementById("attachment-path")!.textContent=path;
      pickFolder.textContent=path ? "폴더 변경" : "폴더 선택";
      return;
    }
    if (data?.kind === "text-applied") { initial=false;
      if (data.direct) {
        directDraft=true;
        originalSelection={readId:data.readId,markdown:submitted.toString()};
        blocks=undefined;
        showTableCopies();
      }
      syncedDoc=submitted; drafts.save(); setStatus(data.missing ? (document.documentElement.lang==="en" ? "Images kept as text: "+data.missing : "적용 완료 · 이미지 "+data.missing+"개는 원문으로 유지했습니다.") : "선택한 본문을 적용했습니다."); return; }
    if (data?.kind === "cell-applied") { syncedDoc = submitted; drafts.save(); setStatus("수정한 셀을 적용했습니다."); return; }
    if (data?.kind === "read-error") { setStatus(data.message); return; }
    if (data?.kind !== "selection" || busy) return;
    await run("불러오기", async () => {
      const draft = view.state.doc;
      if (!draft.eq(syncedDoc)) {
        if (!await askConfirm(document.body,"편집한 내용을 선택한 문단으로 바꿀까요?","바꿔서 불러오기","편집 계속")) return false;
      }
      const {protectedPreview,readNativeSelection,readNativeTable,readNativeObjects,nativeCellChange,nativeTextEdit,nativeMixedEdit,nativeBlockChanges} = await import("../body/native-port");
      const fonts=wordFonts();
      const codeFace=fonts.body===fonts.code ? "" : fonts.code;
      const table = data.wholeTable ? readNativeTable(data.xml,codeFace) : undefined;
      const preserved:string[]=[];
      const newBlocks=data.blockData as typeof blocks;
      const markdown = newBlocks?.map((block,index)=>{
        if (!block.kind) return (block.prefix??"")+(block.text??"").replace(/\r$/,"");
        const label=protectedPreview(block.kind,index,block.text??"");
        const preview=data.blockData[index];
        if (!preview.xml) return label;
        try {
          const source=readNativeObjects({...preview,sidecars:data.sidecars},undefined,codeFace);
          // A protected block must stay one token for nativeBlockChanges, including display math.
          return "[Word 원본 "+block.kind+" "+(index+1)+"] "+source.replace(/\r?\n/g," ");
        } catch {
          // Unsupported Word objects remain editable in Word at the original location.
          return label;
        }
      }).join("\n\n") ?? table?.markdown ?? (data.objects?.length ? readNativeObjects(data,preserved,codeFace) : readNativeSelection(data.xml,data.text,codeFace));
      const mapping=data.caretOffset>=0 ? (await import("../body/caret-map")).sourceCaret : undefined;
      if (!view.state.doc.eq(draft)) return false;
      mapCaret=mapping;
      initial=false;
      directDraft=false;
      blocks=newBlocks;
      preservedMath=preserved;
      generation++;
      const unique=uniqueObjects(markdown,preserved);
      onlyMath=!!data.objects?.length && data.objects.every((o:{math?:boolean;alt?:string})=>o.math || o.alt?.startsWith("owb:math:"))
        && unique && preserved.every(v=>v.startsWith("$"));
      planBlocks=nativeBlockChanges;
      planPlain = table?.planPlain;
      planCell = nativeCellChange;
      planText = !newBlocks && !table && !data.objects?.length ? nativeTextEdit : undefined;
      mixed = undefined;
      if (preserved.length && unique) {
        const before = nativeMixedEdit(markdown,preserved);
        mixed = md => nativeMixedEdit(md,preserved).map((part,i)=>{
          if(part===before[i]) return null;
          if (/[\\*`_~$<>\[\]\r\n]/.test(part+before[i])) throw new Error("개체 주변의 일반 텍스트만 수정할 수 있습니다.");
          return part;
        });
      }
      originalSelection = blocks || onlyMath || mixed || planText || (table && (planPlain || !table.copies.length)) ? {readId:data.readId,markdown} : undefined;
      drafts.save();
      setDoc(originalSelection?.markdown ?? markdown);
      if (mapping && planText) {
        try { view.dispatch({selection:{anchor:mapping(markdown,data.text,data.caretOffset)},scrollIntoView:true}); }
        catch { /* Fall back to the full paragraph on apply. */ mapCaret=undefined; }
      }
      await drafts.bind(data.draftKey,data.start,markdown,data.documentName);
      showTableCopies(table?.copies,!!planPlain,table?.nestedCells);
      if(newBlocks) {
        const count=newBlocks.filter(block=>block.kind).length;
        if(newBlocks.some(block=>block.prefix)) return [document.documentElement.lang==="en"
          ? "Edit list text only. Keep numbering, bullets and Word markers unchanged."
          : "목록의 글만 수정하세요. 번호·글머리표·Word 원본 표식은 유지하세요."];
        return [document.documentElement.lang==="en"
          ? `${count} Word originals protected. Edit plain paragraphs only.`
          : `Word 원본 ${count}개 보존 · 표식은 그대로 두고 일반 문단의 글만 수정하세요.`];
      }
    });
  });
  bridge.postMessage("attachments:get");
  bridge.postMessage("fonts:get");
} else Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) {
    setStatus("Word에서만 동작합니다.");
    return;
  }
  bindBodyControls(document.getElementById('body-controls')!);
  document.getElementById("load")!.onclick = () =>
    run("불러오기", async () => {
      const draft = view.state.doc;
      if (!draft.eq(syncedDoc)) {
        const agreed = await askConfirm(document.body, "아직 Word에 적용하지 않은 편집이 있습니다. 선택 영역을 불러와 작업창 내용을 바꿀까요?", "불러오기", "편집 계속");
        if (!agreed || !view.state.doc.eq(draft)) return false;
      }
      const { readSelectionAsMarkdown } = await loadWord();
      const { markdown, notes, copies } = await readSelectionAsMarkdown(() => view.state.doc.eq(draft));
      if (!view.state.doc.eq(draft)) return false;
      setDoc(markdown);
      showTableCopies(copies);
      return notes;
    });
  document.getElementById("partial")!.onclick = () =>
    run("부분 적용", async () => {
      const { applyParagraphEdit } = await loadWord();
      const submitted = view.state.doc;
      await applyParagraphEdit(submitted.toString());
      syncedDoc = submitted;
      if (!view.state.doc.eq(submitted)) return ["이후 작업창에서 편집한 내용은 다음 적용에 반영됩니다."];
    });
  document.getElementById("apply")!.onclick = () =>
    run("적용", async () => {
      const { replaceSelectionWithMarkdown } = await loadWord();
      const submitted = view.state.doc;
      const { missing, notes } = await replaceSelectionWithMarkdown(submitted.toString(), (msg) =>
        askConfirm(document.body, msg, "바꾸기", "취소"),
        { mathOutput: mathOutput.value as MathOutputMode,mathAppearance,mathAppearanceSource:appearanceSource(mathSource.value) },
      );
      if (missing.length) throw new Error(`복원할 수 없는 Word 객체: ${missing.join(", ")}`);
      syncedDoc = submitted;
      if (!view.state.doc.eq(submitted)) return [...new Set(notes), "이후 작업창에서 편집한 내용은 다음 적용에 반영됩니다."];
      return [...new Set(notes)];
    });
  // Office.onReady usually fires after the lazy chunks have started: do not hide a load failure reported by then.
  if (!status.textContent) setStatus("Word에서 영역을 선택하고 '선택 영역 → 마크다운' 을 누르세요.");
});
