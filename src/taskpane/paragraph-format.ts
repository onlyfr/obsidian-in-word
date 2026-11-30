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
  if (!props) return "[]";
  return JSON.stringify(Array.from(props.children).filter(p => p.namespaceURI === w && allowed.has(p.localName))
    .sort((a,b) => a.localName.localeCompare(b.localName)).map(property));
}

/** Read direct formatting from one selection package, ignoring Word's revision IDs and equivalent run splits. */
export function paragraphFormats(xml: string, texts: string[], selectedText?: string): (string | undefined)[] {
  const doc = new DOMParser().parseFromString(xml,"application/xml");
  const body = doc.getElementsByTagNameNS(w,"body")[0];
  const formats: (string | undefined)[] = Array(texts.length).fill(undefined);
  if (!body) return formats;
  // Word exposes text-box contents as a separate story, even when the XML
  // embeds them inside an ordinary body paragraph. Table cells stay in order.
  const walk = doc.createTreeWalker(body,NodeFilter.SHOW_ELEMENT,{
    acceptNode(node) {
      const el = node as Element;
      if (el.namespaceURI !== w) return NodeFilter.FILTER_SKIP;
      if (el.localName === "txbxContent") return NodeFilter.FILTER_REJECT;
      return el.localName === "p" || el.localName === "r" ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
    },
  });
  const selectedLines = selectedText?.split("\r");
  if (selectedLines?.length === texts.length + 1 && selectedLines.at(-1) === "") selectedLines.pop();
  let element = walk.nextNode() as Element | null;
  for (let i = 0; i < texts.length && element; i++) {
    const p = element;
    if (p.localName !== "p") break;
    let text = "", previous: string | undefined;
    const spans: [number,string][] = [];
    while ((element = walk.nextNode() as Element | null) && element.localName === "r") {
      const run = element;
      const value = Array.from(run.children).filter(el => el.namespaceURI === w && el.localName === "t")
        .map(el => el.textContent).join("");
      if (!value) continue;
      const style = properties(run,"rPr",runProperties);
      if (style !== previous) spans.push([text.length,style]);
      previous = style;
      text += value;
    }
    const full = text === texts[i];
    const clipped = !full && text.length > 0 && selectedLines?.length === texts.length &&
      selectedLines[i] === text && (texts.length === 1 ? texts[i].includes(text) :
        (i === 0 && texts[i].endsWith(text)) || (i === texts.length-1 && texts[i].startsWith(text)));
    if (full || clipped)
      formats[i] = JSON.stringify([properties(p,"pPr",paragraphProperties),spans,clipped ? text : null]);
  }
  return formats;
}
