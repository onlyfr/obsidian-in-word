import {markdownToHtml} from "../convert/obsidian";
import {findMath,wrapPackage} from "../convert/equations";
import {latexToOmml} from "../convert/math";
import {MemorySidecar,sidecarToXml} from "../convert/sidecar";
import {resolveMathImages,mathRasterizerFor,mathImagePackageParts,type MathOutputMode} from "../convert/mathimg";
import {mathAppearanceKey,normalizeMathAppearance,type MathAppearance} from "../convert/math-appearance";

export async function renderNativeRich(source:string,mode:MathOutputMode,appearance:MathAppearance) {
  if (source.length>200_000) throw new Error("마크다운은 최대 200,000자까지 적용할 수 있습니다.");
  const sidecar=new MemorySidecar();
  const objects:{marker:string;xml:string}[]=[];
  let prefix="OWBNATIVEMATH";
  while(source.includes(prefix)) prefix+="X";
  let start=0,markdown="";
  const style=normalizeMathAppearance(mode==="images" ? appearance : undefined);
  const equations=findMath(source).map((span,i)=>{
    const omml=mode==="images" ? "" : latexToOmml(span.latex,span.display) || "";
    return {...span,omml,img:!omml,marker:prefix+i+"END"};
  });
  const images=await resolveMathImages(equations.filter(e=>e.img),sidecar,
    ()=>mathRasterizerFor(style),Date.now,mathAppearanceKey(style));
  let imageIndex=0;
  for(const span of equations) {
    const {marker,omml}=span;
    let xml:string;
    if(omml) xml=wrapPackage("<w:p>"+omml+"</w:p>");
    else {
      const result=images[imageIndex++];
      if(result.kind!=="image") throw new Error("수식 그림 생성 실패: "+result.reason);
      const image=mathImagePackageParts(result.id,result.entry,objects.length+1,span.display);
      xml=wrapPackage(image.body,image.rels,image.parts);
    }
    markdown+=source.slice(start,span.start)+marker;
    start=span.end;objects.push({marker,xml});
  }
  const html=renderNoteHtml(markdown+source.slice(start),objects,prefix);
  return {html,objects,sidecar:Array.from(sidecar.entries()).length ? sidecarToXml(sidecar) : ""};
}

// Parse only escaped text from Markdown. Never pass arbitrary note HTML to Word.
export function renderNoteHtml(source:string,objects:{marker:string;xml:string}[],prefix:string) {
  const html=markdownToHtml(source);
  if (!html.includes("![[") && !html.includes("&lt;")) return html;
  const doc=new DOMParser().parseFromString("<body>"+html,"text/html");
  const walker=doc.createTreeWalker(doc.body,NodeFilter.SHOW_TEXT);
  const nodes:Text[]=[];
  while (walker.nextNode()) nodes.push(walker.currentNode as Text);
  const token=/!\[\[([^\]\r\n]+)\]\]|<br\s*\/?>|<u>|<font\s+color=["'](#[\da-f]{6})["']>|<mark\s+style=["']background(?:-color)?\s*:\s*(#[\da-f]{6})\s*;?["']>|<\/(u|font|mark)>/gi;
  for (const node of nodes) {
    if (node.parentElement?.closest("pre,code,style,a")) continue;
    const fragment=doc.createDocumentFragment();
    let pos=0;
    for (const m of node.data.matchAll(token)) {
      fragment.append(node.data.slice(pos,m.index));
      pos=m.index!+m[0].length;
      if (m[1]) {
        const [file,...args]=m[1].replace(/\\\|/g,"|").split("|");
        const align=args.find(a=>/^(left|center|right)$/i.test(a))?.toLowerCase() ?? "";
        const size=args.find(a=>/^\d{1,5}(?:x\d{1,5})?$/.test(a))?.split("x").map(Number);
        if (!/\.(png|jpe?g|gif|bmp|tiff?)$/i.test(file) || args.some(a=>! /^(left|center|right|\d{1,5}(?:x\d{1,5})?)$/i.test(a))) {
          fragment.append(m[0]); continue;
        }
        const marker=prefix+"IMG"+objects.length+"END";
        const image={marker,xml:"",file,align,width:size?.[0]??0,height:size?.[1]??0,source:m[0]};
        objects.push(image);
        fragment.append(marker);
      } else if (/^<br/i.test(m[0])) fragment.append(doc.createElement("br"));
      else {
        const tag=m[4]?.toLowerCase() ?? (m[2]?"font":m[3]?"mark":"u");
        const element=doc.createElement("span");
        element.dataset.noteTag=tag;
        if (m[4]) element.dataset.close="1";
        else if (m[2] || m[3]) element.dataset.color=m[2] || m[3];
        element.textContent=m[0];
        fragment.append(element);
      }
    }
    if (pos) {fragment.append(node.data.slice(pos));node.replaceWith(fragment);}
  }
  for (const end of doc.querySelectorAll<HTMLElement>("[data-close]")) {
    let start=end.previousElementSibling as HTMLElement|null;
    while (start && !start.dataset.noteTag) start=start.previousElementSibling as HTMLElement|null;
    if (!start || start.dataset.close || start.dataset.noteTag!==end.dataset.noteTag) continue;
    const span=doc.createElement("span");
    const tag=start.dataset.noteTag;
    span.setAttribute("style",tag==="u"?"text-decoration:underline":(tag==="font"?"color:":"background-color:")+start.dataset.color);
    while (start.nextSibling && start.nextSibling!==end) span.append(start.nextSibling);
    start.replaceWith(span);
    end.remove();
  }
  for (const leftover of doc.querySelectorAll("[data-note-tag]")) leftover.replaceWith(leftover.textContent??"");
  // Word replacements follow document order, even with images preceding math.
  const indices=new Map(Array.from(doc.body.textContent!.matchAll(new RegExp(prefix+"(?:IMG)?[0-9]+END","g")),m=>[m[0],m.index!]));
  objects.sort((a,b)=>indices.get(a.marker)!-indices.get(b.marker)!);
  return doc.body.innerHTML;
}
