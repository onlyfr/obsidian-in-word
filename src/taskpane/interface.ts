import messages from "./messages.json";
export type MessageKey=keyof typeof messages;
export const ui=(key:MessageKey)=>document.documentElement.lang==="en" ? messages[key] : key;
const english:Record<string,string>=messages;

export function formatMessage(key:MessageKey,...values:(string|number)[]) {
  return ui(key).replace(/\{(\d+)\}/g,(token,index)=>String(values[Number(index)]??token));
}

const prefixes=Object.keys(messages).filter(key=>key.endsWith(" "));
export function translateLabel(label:string):string|undefined {
  if(label.startsWith("불러오기 완료 · ")) {
    const detail=label.slice("불러오기 완료 · ".length);
    return english["불러오기 완료"]+" "+(translateLabel(detail)??detail);
  }
  for(const prefix of prefixes) {
    if(!label.startsWith(prefix))continue;
    const detail=label.slice(prefix.length);
    return english[prefix]+(Object.hasOwn(english,detail) ? english[detail] : detail);
  }
  const suffix=" 스타일 종류가 일치하지 않습니다.";
  if(label.endsWith(suffix))return label.slice(0,-suffix.length)+english[suffix];
  if (Object.prototype.hasOwnProperty.call(english,label)) return english[label];
  const result=label
    .replace(/^적용 완료 · 이미지 (\d+)개는 원문으로 유지했습니다\.$/,"Applied. Images kept as text: $1")
    .replace(/^Word 원본 (\d+)개 보존 · 표식은 그대로 두고 일반 문단의 글만 수정하세요\.$/,"$1 Word originals protected. Edit plain paragraphs only.")
    .replace(/^앱 빌드 /,"Build ")
    .replace(/^공식 목록 (\d+)개\. 이름·설명·제작자로 검색하세요\.$/,"$1 plugins. Search by name, description or author.")
    .replace(/^(\d+)개 · /,"$1 results · ")
    .replace(/^✓ 로드됨 \(확장 (\d+), 명령 (\d+)\)$/,"✓ Loaded ($1 extensions, $2 commands)")
    .replace(/^Word 표 (\d+) · 텍스트로 복사$/,"Word table $1 · Copy text")
    .replace(/^표 (\d+)의 셀 텍스트를 복사했습니다\.$/,"Copied text from table $1.")
    .replace(/ 정식 릴리스를 내려받는 중…$/," · Downloading release…")
    .replace(/^수식 (\d+)개 준비 중…$/,"Preparing $1 equations…")
    .replace(/ 다운로드 완료\. 설치 목록에서 ‘켜기’로 적용하세요\.$/," downloaded. Select Enable to start.");
  return result===label ? undefined : result;
}

export function initInterface() {
  const language=document.querySelector<HTMLSelectElement>("#ui-language")!;
  const theme=document.querySelector<HTMLSelectElement>("#ui-theme")!;
  const root=document.documentElement;
  const originals=new WeakMap<Text,string>();
  const attrs=new WeakMap<Element,Map<string,string>>();
  const key="oiw:interface";
  try {
    const options=JSON.parse(localStorage.getItem(key) ?? "{}");
    language.value=options.language==="en" ? "en" : "ko";
    theme.value=options.theme==="dark" ? "dark" : "light";
  } catch { /* Use the defaults from the form. */ }

  const translate=(node:Text)=>{
    const original=originals.get(node) ?? node.data;
    const label=original.trim();
    const translated=translateLabel(label);
    if (!translated) return;
    originals.set(node,original);
    const next=language.value==="en" ? original.replace(label,translated) : original;
    if (node.data!==next) node.data=next;
  };
  const scan=(element:Element)=>{
    if (element.closest("#editor,#plugin-settings,textarea,script,style,.community-result strong,.community-result p,#plugin-commands")) return;
    for (const attr of ["title","aria-label","placeholder"]) {
      const value=element.getAttribute(attr);
      if (!value) continue;
      const saved=attrs.get(element) ?? new Map<string,string>();
      const label=saved.get(attr) ?? value;
      if (!Object.prototype.hasOwnProperty.call(english,label)) continue;
      saved.set(attr,label);
      attrs.set(element,saved);
      element.setAttribute(attr,language.value==="en" ? english[label] : label);
    }
    for (const child of element.childNodes) {
      if (child instanceof Text) translate(child);
      else if (child instanceof Element) scan(child);
    }
  };
  const apply=()=>{
    root.lang=language.value;
    root.dataset.theme=theme.value;
    document.body.classList.toggle("theme-dark",theme.value==="dark");
    document.body.classList.toggle("theme-light",theme.value==="light");
    scan(document.body);
    const webview=(window as Window & {chrome?:{webview?:{postMessage:(value:string)=>void}}}).chrome?.webview;
    if (document.querySelector('meta[name="oiw-native-pane"]')) webview?.postMessage?.("interface:"+language.value+":"+theme.value);
  };
  apply();
  const observer=new MutationObserver(records=>{
    for (const record of records) for (const node of record.addedNodes) {
      if (node instanceof Element) scan(node);
      else if (node instanceof Text && !node.parentElement?.closest("#plugin-settings,textarea,#plugin-commands")) translate(node);
    }
  });
  for (const child of document.body.children) if (!["editor","live-equation"].includes(child.id) && child.tagName!=="SCRIPT")
    observer.observe(child,{childList:true,subtree:true});
  language.onchange=theme.onchange=()=>{
    apply();
    try { localStorage.setItem(key,JSON.stringify({language:language.value,theme:theme.value})); }
    catch { document.getElementById("status")!.textContent=ui("현재 작업창에서만 설정이 적용됩니다."); }
  };
}
