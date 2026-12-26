import type {RenderItem} from "../taskpane/apply.generated";
import type {checkNote,Issue} from "./preflight";
import {frontMatterLength,parseAttachment} from "./note-syntax";
import {markdownToHtml,noteCodeRanges} from "../convert/obsidian";
import {findMath,wrapPackage} from "../convert/equations";
import {latexToOmml} from "../convert/math";
import {MemorySidecar,sidecarToXml} from "../convert/sidecar";
import {resolveMathImages,mathRasterizerFor,mathImagePackageParts,type MathOutputMode} from "../convert/mathimg";
import {mathAppearanceKey,normalizeMathAppearance,type MathAppearance} from "../convert/math-appearance";

export async function renderNativeRich(source:string,mode:MathOutputMode,appearance:MathAppearance,fonts=defaultFonts,scan?:ReturnType<typeof checkNote>["scan"]) {
  if (source.length>200_000) throw new Error("마크다운은 최대 200,000자까지 적용할 수 있습니다.");
  source=source.replace(/\r\n?/g,"\n");
  if (scan?.source!==source) scan=undefined;
  const offset=scan?.offset??frontMatterLength(source);
  source=source.slice(offset);
  const omitted:{at:number;length:number}[]=[];
  if (source.includes("%%") || source.includes("<!-- word:style ")) {
    const comments:{start:number;end:number}[]=scan?.comments??[];
    if(!scan) findMath(source,comments,noteCodeRanges(source));
    if(comments.length) scan=undefined; // Omitting a comment changes subsequent offsets.
    let pos=0,visible="";
    for (const {start,end} of comments) {
      const ownLine=(start===0 || source[start-1]==="\n") && (end===source.length || source[end]==="\n");
      visible+=source.slice(pos,start);
      pos=end+(ownLine?1:0);
      omitted.push({at:visible.length,length:pos-start});
    }
    source=visible+source.slice(pos);
  }
  if (!source.trim()) throw new Error("출력할 본문이 없습니다. 주석과 문서 속성은 Word에 표시되지 않습니다.");
  const sidecar=new MemorySidecar();
  const objects:RenderItem[]=[];
  let prefix="OWBNATIVEMATH";
  while(source.includes(prefix)) prefix+="X";
  let start=0,markdown="";
  const style=normalizeMathAppearance(mode==="images" ? appearance : undefined);
  const spans=scan?.equations??(source.includes("$") ? findMath(source,undefined,noteCodeRanges(source)) : []);
  const marked=spans.map((span,i)=>{
    const marker=prefix+i+"END";
    markdown+=source.slice(start,span.start)+marker;
    start=span.end;
    return {...span,marker};
  });
  markdown+=source.slice(start);
  // Image alt text is an attribute, never an editable Word range. Identify
  // these markers before deduplicating so a later body equation stays independent.
  const alt=new Set<string>();
  const display=new Set(marked.filter(eq=>eq.display).map(eq=>eq.marker));
  let html=renderNoteHtml(markdown,objects,prefix,fonts,display,alt);
  const compact=spans.length>=24;
  const first=new Map<string,{omml:string;marker:string}>();
  const equations=marked.map(span=>{
    const {marker}=span;
    if(alt.has(marker)) return {...span,omml:"",equationRef:undefined};
    const key=(span.display?"D":"I")+span.latex;
    const previous=first.get(key);
    const omml=previous?.omml ?? (mode==="images" ? "" : latexToOmml(span.latex,span.display) || "");
    if(!previous) first.set(key,{omml,marker});
    return {...span,omml,equationRef:compact ? previous?.marker : undefined};
  });
  // Repeated references don't need a rasterizer result or another image package.
  const images=await resolveMathImages(equations.filter(e=>!e.omml && !e.equationRef && !alt.has(e.marker)),sidecar,
    ()=>mathRasterizerFor(style),Date.now,mathAppearanceKey(style));
  const literals=new Map<string,string>();
  const warnings:Issue[]=[];
  let imageIndex=0,skip=0,removed=offset;
  function keepSource(span:typeof equations[number]){
    // Insert text after Markdown parsing so pipes and markup cannot change the document.
    literals.set(span.marker,source.slice(span.start,span.end));
    while(skip<omitted.length && omitted[skip].at<=span.start) removed+=omitted[skip++].length;
    warnings.push({kind:alt.has(span.marker)?"alt":"literal",from:removed+span.start,to:removed+span.end});
  }
  for(const span of equations) {
    const {marker,omml,equationRef}=span;
    if(alt.has(marker) || (equationRef && literals.has(equationRef))) {
      keepSource(span);
    } else if(equationRef) {
      const repeated={marker,xml:"",equationRef};
      objects.push(repeated);
    } else if(omml) {
      objects.push({marker,xml:wrapPackage("<w:p>"+omml+"</w:p>")});
    } else {
      const result=images[imageIndex++];
      if(result.kind!=="image") { keepSource(span); continue; }
      const image=mathImagePackageParts(result.id,result.entry,objects.length+1,span.display);
      objects.push({marker,xml:wrapPackage(image.body,image.rels,image.parts)});
    }
  }
  if(literals.size){
    const doc=new DOMParser().parseFromString(html,"text/html");
    const pattern=new RegExp(prefix+"[0-9]+END","g");
    if(alt.size) for(const image of doc.querySelectorAll<HTMLImageElement>("img[alt]")) {
      const raw:string[]=[];
      image.alt=image.alt.replace(pattern,marker=>{
        const tex=literals.get(marker);
        if(!tex) return marker;
        raw.push(marker);
        return tex;
      });
      if(raw.length) image.after(" "+raw.join(" "));
    }
    const walker=doc.createTreeWalker(doc.body,NodeFilter.SHOW_TEXT);
    const texts:Text[]=[];
    while(walker.nextNode()) if(walker.currentNode.textContent?.includes(prefix)) texts.push(walker.currentNode as Text);
    for(const text of texts){
      let pos=0;
      const parts=doc.createDocumentFragment();
      for(const match of text.data.matchAll(pattern)){
        const raw=literals.get(match[0]);
        if(!raw) continue;
        const literal=doc.createElement("span");
        literal.setAttribute("style","background:#ffff00;mso-highlight:yellow");
        for(const line of raw.split("\n")){
          if(literal.hasChildNodes()) literal.append(doc.createElement("br"));
          literal.append(line);
        }
        parts.append(text.data.slice(pos,match.index),literal);
        pos=match.index!+match[0].length;
        literals.delete(match[0]);
      }
      if(pos) {
        parts.append(text.data.slice(pos));
        text.replaceWith(parts);
      }
    }
    if(literals.size) throw new Error("변환할 개체 위치를 찾지 못했습니다.");
    html=doc.body.innerHTML;
  }
  // Footnotes and attachments are collected before math. Restore document order.
  if (objects.some(item=>"footnote" in item || "file" in item || "fold" in item)) {
    const indices=new Map(Array.from(html.matchAll(new RegExp(prefix+"(?:IMG|NOTE|FOLD)?[0-9]+END","g")),m=>[m[0],m.index!]));
    if (objects.some(item=>!indices.has(item.marker))) throw new Error("변환할 개체 위치를 찾지 못했습니다.");
    objects.sort((a,b)=>indices.get(a.marker)!-indices.get(b.marker)!);
  }
  // Word embeds the PNG in the media part. Reopening needs the source and
  // rendering profile only, never a second copy of the image in custom XML.
  for(const [,entry] of sidecar.entries()) delete entry.png;
  const nativeCount=equations.filter(eq=>eq.omml).length;
  const stats={nativeCount,imageCount:equations.length-nativeCount-warnings.length,
    attachments:objects.filter(o=>o.file).length};
  return {html,objects,warnings,stats,sidecar:images.some(image=>image.kind==="image") ? sidecarToXml(sidecar) : ""};
}

const defaultFonts:{body:string;code:string;sizePt?:number;style?:string}={body:"",code:"Consolas"};
const callouts=[
  ["note","✎","#275DB0","#EAF2FF"],
  ["abstract summary tldr","≡","#126881","#E3F6FA"],
  ["info","ⓘ","#2267AB","#E8F5FF"],
  ["todo","☐","#2454AA","#E9F0FF"],
  ["tip hint important","✦","#08736C","#E2F7F3"],
  ["success check done","✓","#187344","#E5F6EC"],
  ["question help faq","?","#865D05","#FFF6D9"],
  ["warning caution attention","⚠","#A44E08","#FFF1DF"],
  ["failure fail missing","✕","#AB303B","#FDECEE"],
  ["danger error","!","#B31D2A","#FFE7E7"],
  ["bug","◆","#A52B59","#FCEAF2"],
  ["example","◇","#6843AB","#F1EBFF"],
  ["quote cite","❝","#515A6A","#EEF1F5"],
];

// Word alignment belongs to a paragraph, even when the lines were separated by <br>.
// Split after Markdown parsing so list nesting, table cells and inline styles survive.
function isolateDisplayObjects(doc:Document,prefix:string,display:Set<string>,aligned:Map<string,string>) {
  const pattern=new RegExp(prefix+"(?:IMG)?[0-9]+END","g");
  const walker=doc.createTreeWalker(doc.body,NodeFilter.SHOW_TEXT);
  const matches:Text[]=[];
  while(walker.nextNode()) {
    const text=walker.currentNode as Text;
    if(text.data.includes(prefix)) matches.push(text);
  }
  for(const text of matches) {
    let rest=text,offset=0;
    for(const match of text.data.matchAll(pattern)) {
      const align=aligned.get(match[0]);
      if(!display.has(match[0]) && !align) continue;
      if(align && (text.data.trim()!==match[0] || text.parentElement?.closest("li,td,th"))) continue;
      const marker=rest.splitText(match.index!-offset);
      rest=marker.splitText(match[0].length);
      offset=match.index!+match[0].length;
      const parent=marker.parentElement?.closest("p,li,td,th,blockquote,h1,h2,h3,h4,h5,h6");
      if(!parent) continue;
      const range=doc.createRange();
      range.setStart(parent,0);
      range.setEndBefore(marker);
      const before=range.extractContents();
      marker.remove();
      const paragraph=doc.createElement("p");
      paragraph.textContent=match[0];
      paragraph.style.textAlign=align??"center";
      // Consume just the breaks directly bordering the equation.
      if (before.lastChild instanceof Text && !before.lastChild.data.trim()) before.lastChild.remove();
      if (!rest.data) {
        let empty:Node=rest;
        while (empty.parentNode && empty.parentNode!==parent && empty.parentNode.childNodes.length===1)
          empty=empty.parentNode;
        empty.parentNode?.removeChild(empty);
      }
      if(before.lastChild?.nodeName==="BR") before.lastChild.remove();
      if(parent.firstChild?.nodeName==="BR") parent.firstChild.remove();
      if(parent.matches("p,h1,h2,h3,h4,h5,h6")) {
        if(before.textContent?.trim() || before.querySelector("br,img")) {
          const leading=parent.cloneNode(false);
          leading.appendChild(before);
          parent.before(leading);
        }
        parent.before(paragraph);
        if(!parent.firstChild || (parent.firstChild instanceof Text && !parent.firstChild.nextSibling && !parent.firstChild.data.trim())) parent.remove();
      } else {
        parent.prepend(before,paragraph);
      }
    }
  }
}

// Parse only escaped text from Markdown. Never pass arbitrary note HTML to Word.
export function renderNoteHtml(source:string,objects:RenderItem[],prefix:string,fonts=defaultFonts,display=new Set<string>(),alt=new Set<string>()) {
  const named=new Map<string,string>();
  const html=markdownToHtml(source,undefined,true,(text,id)=>{
    if (text.includes(prefix)) throw new Error("각주 안의 수식은 본문으로 옮겨 주세요.");
    const marker=prefix+"NOTE"+objects.length+"END";
    const first=id && named.get(id);
    if(id && !first) named.set(id,marker);
    const note=first ? {marker,xml:"",noteRef:first} : {marker,xml:"",footnote:text};
    objects.push(note);
    return marker;
  });
  const dedicated=fonts.style==="dedicated", useDocument=fonts.style==="document";
  const pt=fonts.sizePt ?? 11;
  const size=pt>=6 && pt<=36 && Number.isInteger(pt*2) ? pt : 11;
  if (!display.size && !fonts.body && !html.includes("<code") && !html.includes("<blockquote") && !html.includes("![[") && !html.includes("&lt;")) {
    // Avoid a DOM round trip for long notes containing only normal paragraphs.
    if(!/<(?!p class="MsoNormal">|\/p>|br>)/.test(html))
      return useDocument ? html : dedicated ? html.replaceAll('<p class="MsoNormal">','<p class="OiwBody">') :
        html.replaceAll('<p class="MsoNormal">','<p class="MsoNormal" style="font-size: '+size+'pt;">');
  }
  const doc=new DOMParser().parseFromString("<body>"+html,"text/html");
  if(html.includes("<img ")) {
    const markers=new RegExp(prefix+"[0-9]+END","g");
    for(const image of doc.querySelectorAll<HTMLImageElement>("img[alt]"))
      for(const match of image.alt.matchAll(markers)) alt.add(match[0]);
  }
  for (const code of doc.querySelectorAll("code")) {
    const pre=code.closest("pre");
    if(dedicated && !code.closest("table")) continue;
    code.style.fontFamily=JSON.stringify(fonts.code);
    // Word gives <code> its own 12pt web default even inside a sized paragraph.
    if(!useDocument) code.style.fontSize=size+"pt";
    if (pre) pre.style.fontFamily=code.style.fontFamily;
  }
  for (const quote of doc.querySelectorAll("blockquote")) {
    const first=quote.firstElementChild;
    const text=first?.firstChild;
    if (!first || first.tagName!=="P" || !(text instanceof Text)) continue;
    const match=/^\[!([\w-]+)\][+-]?[ \t]*/i.exec(text.data);
    if (!match) continue;
    const fold=/^\[![\w-]+\]([+-])/.exec(text.data)?.[1];
    const type=match[1].toLowerCase();
    const [,icon,color,background]=callouts.find(([types])=>types.split(" ").includes(type)) ?? callouts[0];
    text.deleteData(0,match[0].length);
    const title=doc.createElement("strong");
    title.style.color=color;
    title.textContent=icon+" "+type[0].toUpperCase()+type.slice(1);
    if (text.length || (text.nextSibling && text.nextElementSibling?.tagName!=="BR")) title.append(" · ");
    first.prepend(title);
    if (fold && quote.parentElement===doc.body && (first.querySelector("br") || first.nextElementSibling)) {
      const br=first.querySelector("br");
      const head=doc.createElement("p");
      const range=doc.createRange();
      range.setStart(first,0);
      if(br) range.setEndBefore(br); else range.setEnd(first,first.childNodes.length);
      head.append(range.extractContents());
      if(br) br.remove(); else first.remove();
      const flag=(kind:string)=>{
        const marker=prefix+"FOLD"+objects.length+"END";
        const item={marker,xml:"",fold:kind};
        objects.push(item);
        return marker;
      };
      head.prepend(flag(fold));
      head.style.color=color;
      if(dedicated) head.className="OiwCallout";
      quote.before(head);
      const stop=doc.createElement("p");
      stop.textContent=flag("end");
      quote.after(stop);
    }
    for (const paragraph of quote.children) {
      if (paragraph.tagName==="BLOCKQUOTE") continue;
      paragraph.setAttribute("style",`border-left:3pt solid ${color};background:${background};padding:6pt 10pt;margin:0 0 4pt`);
    }
  }
  const aligned=new Map<string,string>();
  const finish=()=>{
    if(aligned.size) doc.body.normalize();
    if(display.size || aligned.size) isolateDisplayObjects(doc,prefix,display,aligned);
    // Word imports unclassified paragraphs as Normal (Web). Include paragraphs
    // created by splitting display objects and folding callouts, but keep named styles.
    for (const p of doc.querySelectorAll("p:not([class])")) p.className="MsoNormal";
    if(dedicated) {
      // Word assigns its built-in HTML styles to pre, code and h1–h6 even with a class.
      for(const code of doc.querySelectorAll("code")) {
        if(code.closest("table")) continue;
        const pre=code.closest("pre");
        const target=doc.createElement(pre?"p":"span");
        target.className=pre?"OiwCodeBlock":"OiwCode";
        if(pre) {
          const lines=(code.textContent ?? "").replace(/\n$/,"").split("\n");
          for(const [i,line] of lines.entries()) {
            if(i) target.append(doc.createElement("br"));
            target.append(line.replace(/\t/g,"    ").replace(/^ +| {2,}/g,m=>"\u00a0".repeat(m.length)));
          }
        } else target.append(...code.childNodes);
        (pre ?? code).replaceWith(target);
      }
    }
    const offsets=[9,6,4,2,1,0];
    for(const block of doc.querySelectorAll<HTMLElement>("p,li,td,th,pre,h1,h2,h3,h4,h5,h6")) {
      const heading=block.tagName.startsWith("H");
      if(useDocument) continue;
      if(dedicated && !block.closest("table")) {
        if(heading) {
          const p=doc.createElement("p");
          p.className="OiwHeading"+block.tagName[1];
          p.append(...block.childNodes);
          block.replaceWith(p);
        } else if(block.className==="MsoNormal" || block.className==="MsoListParagraph") {
          block.className=block.closest("blockquote") ? (block.style.borderLeft ? "OiwCallout" : "OiwQuote") : "OiwBody";
        }
        continue;
      }
      const offset=heading ? offsets[Number(block.tagName[1])-1] : 0;
      // Preserve the compact rule separator and the dedicated code face.
      if(!block.style.fontSize) block.style.fontSize=(size+offset)+"pt";
      if(fonts.body && block.tagName!=="PRE") block.style.fontFamily=JSON.stringify(fonts.body);
    }
    return doc.body.innerHTML;
  };
  // Most notes only need fonts and callouts. Skip token processing and object sorting in that case.
  if (!html.includes("![[") && !html.includes("&lt;")) return finish();
  const walker=doc.createTreeWalker(doc.body,NodeFilter.SHOW_TEXT);
  const nodes:Text[]=[];
  while (walker.nextNode()) {
    const node=walker.currentNode as Text;
    if (node.data.includes("<") || node.data.includes("![[")) nodes.push(node);
  }
  const token=/!\[\[([^\]\r\n]+)\]\]|<br\s*\/?>|<u>|<font\s+color=["'](#[\da-f]{6})["']>|<mark\s+style=["']background(?:-color)?\s*:\s*(#[\da-f]{6})\s*;?["']>|<\/(u|font|mark)>/gi;
  for (const node of nodes) {
    if (node.parentElement?.closest("pre,code,style,a")) continue;
    const fragment=doc.createDocumentFragment();
    let pos=0;
    for (const m of node.data.matchAll(token)) {
      fragment.append(node.data.slice(pos,m.index));
      pos=m.index!+m[0].length;
      if (m[1]) {
        const attachment=parseAttachment(m[1]);
        if(!attachment) { fragment.append(m[0]); continue; }
        const {file,align,size}=attachment;
        const marker=prefix+"IMG"+objects.length+"END";
        const image={marker,xml:"",file,align,width:size?.[0]??0,height:size?.[1]??0,source:m[0]};
        if(align) aligned.set(marker,align);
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
  return finish();
}
