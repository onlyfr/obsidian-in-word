/** Per-pane controls. Read a snapshot before asynchronous preflight starts. */
export function initWordFonts() {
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
  const wordFonts=()=>({body:styleMode.value==="document" ? "" : bodyFont.value,code:codeFont.value || "Consolas"});
  function populateFonts(installed:string[]) {
    const names=new Set(["Consolas",...installed]);
    document.getElementById("code-fonts")!.hidden=false;
    for (const select of [bodyFont,codeFont]) {
      const key="oiw:"+select.id;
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
  }
  function renderFonts() {
    const style=styleMode.value;
    const custom=style!=="document" && bodySize.value==="custom";
    if(custom && !customSize.validity.valid)
      throw new Error(document.documentElement.lang==="en"?"Enter a body size from 6 to 36 pt in half-point steps.":"본문 크기를 6~36pt 사이에서 0.5pt 단위로 입력하세요.");
    const sizePt=style==="document" ? 11 : custom ? customSize.valueAsNumber : Number(bodySize.value);
    return {...wordFonts(),style,sizePt};
  }
  return {wordFonts,populateFonts,renderFonts};
}
