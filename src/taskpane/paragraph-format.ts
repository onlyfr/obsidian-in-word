const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const paragraphProperties = new Set(["pStyle","jc","spacing","ind","tabs","pBdr","shd","numPr","bidi","keepLines","keepNext","pageBreakBefore"]);
const runProperties = new Set(["rStyle","rFonts","b","bCs","i","iCs","u","strike","dstrike","color","highlight","sz","szCs","vertAlign","caps","smallCaps","vanish","shd","spacing"]);

function property(el: Element): unknown {
  const attributes = Array.from(el.attributes).filter(a => a.namespaceURI === w)
    .map(a => [a.localName,a.value]).sort(([a],[b]) => a.localeCompare(b));
  return [el.localName,attributes,Array.from(el.children,property)];
}

function properties(el: Element, container: string, allowed: Set<string>): string {
  const props = Array.from(el.children).find(child => child.namespaceURI === w && child.localName === container);
  return JSON.stringify(Array.from(props?.children ?? []).filter(p => p.namespaceURI === w && allowed.has(p.localName))
    .sort((a,b) => a.localName.localeCompare(b.localName)).map(property));
}

/** Read direct formatting from one selection package, ignoring Word's revision IDs and equivalent run splits. */
export function paragraphFormats(xml: string, texts: string[]): (string | undefined)[] {
  const doc = new DOMParser().parseFromString(xml,"application/xml");
  const body = doc.getElementsByTagNameNS(w,"body")[0];
  const rows = Array.from(body?.getElementsByTagNameNS(w,"p") ?? []).map(p => {
    let text = "", previous: string | undefined;
    const spans: [number,string][] = [];
    for (const run of Array.from(p.getElementsByTagNameNS(w,"r"))) {
      const value = Array.from(run.children).filter(el => el.namespaceURI === w && el.localName === "t")
        .map(el => el.textContent).join("");
      if (!value) continue;
      const style = properties(run,"rPr",runProperties);
      if (style !== previous) spans.push([text.length,style]);
      previous = style;
      text += value;
    }
    return {text, format:JSON.stringify([properties(p,"pPr",paragraphProperties),spans])};
  });
  // A selection beginning inside a paragraph may export only part of its text.
  // Avoid attaching its formatting to another paragraph with the same content.
  return texts.map((text,i) => rows[i]?.text === text ? rows[i].format : undefined);
}
