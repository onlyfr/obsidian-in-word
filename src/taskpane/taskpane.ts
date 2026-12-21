import {bindApply,type ApplyContext,type ApplyPlan,type Bridge,type SelectionState} from "./apply-protocol";
import {initWordFonts} from "./word-fonts";
import {askConfirm} from "./confirm";
import {trackDrafts} from "./drafts";
import {initEditorTools} from "./editor-tools";
import {initInterface} from "./interface";
import {nativeMathAppearance} from "../convert/math-appearance";
import {wordObjectLabels} from "./object-labels";
import { Compartment, EditorState } from "@codemirror/state";
import { EditorView, keymap, lineNumbers } from "@codemirror/view";
import { defaultKeymap, history, historyKeymap } from "@codemirror/commands";
import { loadMathOutput, saveMathOutput,loadMathAppearance,saveMathAppearance,loadMathAppearanceSource,saveMathAppearanceSource,loadEditorPreferences,saveEditorPreferences,type EditorPreferences } from "./preferences";
import {appearanceSource,normalizeMathAppearance} from '../convert/math-appearance';
import {initSettingsDialog} from "./settings-dialog";
declare const __APP_BUILD__:string;
document.getElementById('app-build')!.textContent='앱 빌드 '+(typeof __APP_BUILD__==='string'?__APP_BUILD__:'local');

// Heavy parts are separate chunks loaded after the first paint: the markdown language support (pulls in the
// HTML/JS/CSS parsers), the native converters and the plugin subsystem (`./plugins-ui`).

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

// Start optional editor features after paint. Load converters on demand.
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
  const controls=[mathOutput,mathSource,mathSize,mathColor,numbers,wrap,fontSize] as (HTMLButtonElement|HTMLSelectElement|HTMLInputElement)[];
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

// Large run-by-run COM writes cost more than a bulk import. Explicit blank
// paragraph markers still need the run path to preserve their exact count.
function useInlineRuns(source:string) {
  const maxRunCharacters=4000;
  if(source.length>maxRunCharacters && !source.includes("<!-- word:blank -->")) return false;
  return source.split("\n\n").every(line=>line==="<!-- word:blank -->" ||
        !/%%|^---[ \t]*$|==|[\n$#>\[\]|]|^[-*+] |^\d+\. |^~~~|^```/.test(line));
}

{
  document.body.insertBefore(status,document.querySelector("header"));
  status.classList.add("native-status");
  document.getElementById("attachments")!.hidden=false;
  const bridge=(window as unknown as {chrome:{webview:Bridge}}).chrome.webview;
  const {wordFonts,populateFonts,renderFonts}=initWordFonts();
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
  setStatus("빈 문서에는 바로 적용하고, 기존 본문은 불러오거나 새로 삽입하세요.");
  let selection:SelectionState={mode:"empty",readId:"",markdown:""};
  let submitted=view.state.doc;
  bindApply(bridge,request=>withPaneLock(()=>planChange(request)));
  async function planChange({direct,partial,wordFont,signal,checkFiles,review}:ApplyContext):Promise<ApplyPlan> {
    const current=selection;
    const {readId,markdown}=current;
    const en=document.documentElement.lang==="en";
    if(!direct && (current.mode==="empty" || current.mode==="locked"))
      throw new Error(en?"Reload the selection before applying.":"적용할 본문이나 일반 표 전체를 다시 읽으세요.");
    submitted=view.state.doc;
    const draft=submitted;
    if(draft.length>200_000) throw new Error(en?"Markdown is limited to 200,000 characters.":"마크다운은 최대 200,000자까지 적용할 수 있습니다.");
    let source=draft.toString();
    if(direct && !source || !direct && current.mode!=="direct" && current.mode!=="text" && source===markdown)
      throw new Error(en?"No changes. Edit the text before applying.":"변경한 내용이 없습니다.");
    setStatus(en?"Applying to Word…":"Word에 적용 중…");
    if(partial && (direct || current.mode!=="blocks"))
      throw new Error("일반 문단을 포함하는 영역을 다시 읽으세요.");
    if(direct && /<!-- word:|\[Word 원본|Word 원본 유지/.test(source))
      throw new Error("원본 개체 표식을 포함한 내용은 새로 삽입할 수 없습니다.");
    const unchanged=draft.eq(syncedDoc);
    if(!direct) switch(current.mode) {
      case "blocks": {
        const edits=current.plan(current.blocks,markdown,source);
        if(!partial) return {kind:"blocks",blocks:edits,readId};
        if(edits.length!==1 || edits[0].remove || edits[0].first!==edits[0].last || /[\r\n]/.test(edits[0].text))
          throw new Error("일반 문단 하나의 텍스트만 수정하세요.");
        return {kind:"partial",partial:edits[0],readId};
      }
      case "objects": {
        const pieces=current.pieces(source);
        if(pieces) return {kind:"mixed",pieces,readId};
        break;
      }
      case "table": {
        if(current.plain) return {kind:"cells",cells:current.plain(source),readId};
        const cells=current.plan(markdown,source);
        const font=wordFonts().code.replaceAll("&","&amp;").replaceAll('"',"&quot;").replaceAll("<","&lt;");
        for(const cell of cells) cell.xml=cell.xml.replaceAll('="Consolas"',()=>'="'+font+'"');
        return {kind:"cells",cells,readId};
      }
      case "text": {
        if(!useInlineRuns(source)) break;
        const paragraphs=current.plan(source);
        let caret:number|undefined;
        if(current.map && paragraphs.length===1 && view.state.selection.main.empty) {
          try { caret=current.map(source,paragraphs[0].map(run=>run.text).join(""),view.state.selection.main.head,true); }
          catch { /* Ambiguous markup keeps the full range. */ }
        }
        return {kind:"runs",paragraphs,caret,...wordFonts(),unchanged,readId};
      }
      case "direct": break;
      default: throw new Error("다시 불러오세요.");
    }
    if(current.mode==="objects") source=current.clean(source);
    const mode=mathOutput.value==="images" ? "images" : "hybrid";
    const fonts=renderFonts();
    const appearance=mode==="images" ? nativeMathAppearance(appearanceSource(mathSource.value),mathAppearance,wordFont,fonts) : mathAppearance;
    function validate() {
      signal.throwIfAborted();
      if(current!==selection || draft!==view.state.doc)
        throw new Error(en?"Draft changed. Apply again.":"편집 내용이 변경되었습니다. 다시 적용하세요.");
    }
    const [renderer,checker]=await Promise.all([import("../body/native-rich"),import("./preflight")]);
    validate();
    const note=checker.prepareReview(source,view);
    const missing=note.files.length ? await checkFiles(note.files) : [];
    validate();
    review(true);
    try {
      if(!await note.show(missing)) throw new Error(en?"Apply cancelled.":"적용을 취소했습니다.");
    } finally { review(false); }
    validate();
    const count=note.scan.equations.length;
    if(count>=24) setStatus(en?"Preparing "+count+" equations…":"수식 "+count+"개 준비 중…");
    const output=await renderer.renderNativeRich(source,mode,appearance,fonts,note.scan);
    validate();
    if(count>=24) setStatus(en?"Inserting text and equations into Word…":"Word에 본문과 수식 삽입 중…");
    return {kind:"rich",...output,fonts,readId,unchanged};
  }
  bridge.addEventListener("message", async event => {
    const data = (event as MessageEvent).data;
    if (data?.kind==="fonts") {
      populateFonts(data.names);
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
    if (data?.kind === "text-applied") {
      if (data.direct) {
        selection={mode:"direct",readId:data.readId,markdown:submitted.toString()};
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
      const {previewReader,protectedPreview,readNativeSelection,readNativeTable,readNativeObjects,nativeCellChange,nativeTextEdit,stripEquationLabels,splitNativeObjects,nativeBlockChanges} = await import("../body/native-port");
      const fonts=wordFonts();
      const codeFace=fonts.body===fonts.code ? "" : fonts.code;
      const table = data.wholeTable ? readNativeTable(data.xml,codeFace) : undefined;
      const preserved:string[]=[];
      const newBlocks=data.blockData as Parameters<typeof nativeBlockChanges>[0]|undefined;
      const readPreview=previewReader(data.sidecars,codeFace);
      const markdown = newBlocks?.map((block,index)=>{
        if (!block.kind) return (block.prefix??"")+(block.text??"").replace(/\r$/,"");
        const label=protectedPreview(block.kind,index,block.text??"");
        const preview=data.blockData[index];
        if (!preview.xml) return label;
        try {
          const source=readPreview(preview);
          // A protected block must stay one token for nativeBlockChanges, including display math.
          return "[Word 원본 "+block.kind+" "+(index+1)+"] "+source.replace(/\r?\n/g," ");
        } catch {
          // Unsupported Word objects remain editable in Word at the original location.
          return label;
        }
      }).join("\n\n") ?? table?.markdown ?? (data.objects?.length ? readNativeObjects(data,preserved,codeFace) : readNativeSelection(data.xml,data.text,codeFace));
      const mapping=data.caretOffset>=0 ? (await import("../body/caret-map")).sourceCaret : undefined;
      if (!view.state.doc.eq(draft)) return false;
      const base={readId:data.readId as string,markdown};
      const before=splitNativeObjects(markdown,preserved);
      const onlyMath=!!data.objects?.length && data.objects.every((o:{math?:boolean;alt?:string})=>o.math || o.alt?.startsWith("owb:math:"))
        && !!before && preserved.every(v=>v.startsWith("$"));
      if(newBlocks) selection={...base,mode:"blocks",blocks:newBlocks,plan:nativeBlockChanges};
      else if(table) selection=table.planPlain || !table.copies.length
        ? {...base,mode:"table",plan:nativeCellChange,plain:table.planPlain} : {...base,mode:"locked"};
      else if(!data.objects?.length) selection={...base,mode:"text",map:mapping,plan:nativeTextEdit};
      else if(preserved.length && before) selection={
        ...base,mode:"objects",clean:text=>onlyMath ? stripEquationLabels(text,preserved) : text,
        pieces:md=>{
          const parts=splitNativeObjects(md,preserved);
          if(!parts && !onlyMath) throw new Error("원본 개체를 고유하게 식별할 수 없습니다. 개체 표기와 순서를 유지하세요.");
          return parts?.map((part,i)=>{
            if(part===before[i]) return null;
            if (/[\\*`_~$<>\[\]\r\n]/.test(part+before[i])) throw new Error("개체 주변의 일반 텍스트만 수정할 수 있습니다.");
            return part;
          });
        }
      };
      else selection={...base,mode:onlyMath?"direct":"locked"};
      drafts.save();
      setDoc(markdown);
      if (mapping && selection.mode==="text") {
        try { view.dispatch({selection:{anchor:mapping(markdown,data.text,data.caretOffset)},scrollIntoView:true}); }
        catch { /* Fall back to the full paragraph on apply. */ selection.map=undefined; }
      }
      await drafts.bind(data.draftKey,data.start,markdown,data.documentName);
      showTableCopies(table?.copies,!!table?.planPlain,table?.nestedCells);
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
}
