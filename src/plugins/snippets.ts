export function snippetSettings(source:string): {snippets:string; items?:{trigger:string}[]} {
  const parsed=JSON.parse(source.replace(/^\uFEFF/,""));
  const snippets=Array.isArray(parsed) ? parsed : parsed?.snippets;
  if (typeof snippets==="string" && snippets.trim()) {
    let list;
    try { list=JSON.parse(snippets); }
    catch { return {snippets}; }
    if (!Array.isArray(list)) throw new Error("스니펫 목록 형식을 확인하세요.");
    return snippetSettings(snippets);
  }
  if (!Array.isArray(snippets) || !snippets.length) throw new Error("스니펫 배열 또는 LaTeX Suite data.json을 선택하세요.");
  const seen=new Set<string>();
  snippets.forEach((item,index)=>{
    if (!item || typeof item.trigger!=="string" || !item.trigger || typeof item.replacement!=="string" ||
        typeof item.options!=="string") throw new Error(`${index+1}번째 스니펫의 trigger, replacement, options를 확인하세요.`);
    const key=JSON.stringify([item.trigger,item.options,item.priority,item.replacement]);
    if (seen.has(key)) throw new Error(`${index+1}번째 스니펫이 앞 항목과 중복됩니다.`);
    seen.add(key);
    if (item.options.includes("r")) {
      try { new RegExp(item.trigger); }
      catch { throw new Error(`${index+1}번째 스니펫의 정규식을 확인하세요.`); }
    }
  });
  return {snippets:JSON.stringify(snippets,null,2),items:snippets as {trigger:string}[]};
}

// Insert only at a literal list opening. Never evaluate the existing plugin source to inspect it.
export function appendSnippets(source:string, items:{trigger:string}[]) {
  const opening=/^(?:\s|\/\/[^\n]*\n|\/\*[\s\S]*?\*\/)*(?:export\s+default\s*)?\[/.exec(source);
  if (!opening) throw new Error("현재 목록에 자동 추가할 수 없습니다. 스니펫 설정에서 직접 편집하세요.");
  const body=source.slice(opening[0].length);
  const addition=JSON.stringify(items,null,2).slice(1,-1);
  if (body.includes(addition)) throw new Error("이미 추가한 스니펫 목록입니다.");
  if (source.trim().startsWith("[")) {
    let existing;
    try { existing=JSON.parse(source); } catch { /* JavaScript list with comments or functions */ }
    if (Array.isArray(existing)) return snippetSettings(JSON.stringify([...items,...existing])).snippets;
  }
  return opening[0]+addition+",\n"+body;
}
