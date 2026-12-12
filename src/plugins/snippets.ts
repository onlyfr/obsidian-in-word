export function snippetSettings(source:string) {
  const parsed=JSON.parse(source.replace(/^\uFEFF/,""));
  const snippets=Array.isArray(parsed) ? parsed : parsed?.snippets;
  if (typeof snippets==="string" && snippets.trim()) return {snippets};
  if (!Array.isArray(snippets) || !snippets.length) throw new Error("스니펫 배열 또는 LaTeX Suite data.json을 선택하세요.");
  snippets.forEach((item,index)=>{
    if (!item || typeof item.trigger!=="string" || !item.trigger || typeof item.replacement!=="string" ||
        typeof item.options!=="string") throw new Error(`${index+1}번째 스니펫의 trigger, replacement, options를 확인하세요.`);
    if (item.options.includes("r")) new RegExp(item.trigger);
  });
  return {snippets:JSON.stringify(snippets,null,2)};
}
