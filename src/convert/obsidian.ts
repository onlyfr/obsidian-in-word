import MarkdownIt from "markdown-it";
import TurndownService from "turndown";
import {
  EQ_ATTR,
  hasFloating,
  PLACEHOLDER_SPLIT_RE,
  isFloatingImg,
  parseStyleMarker,
  findFloatingInDoc,
  parseStyleNames,
  protectOpaque,
  tokensToPlaceholders,
  type FloatBlock,
  type FloatReport,
} from "./blocks";
import { MemorySidecar, type Sidecar } from "./sidecar";
import {parseMathImgAlt,normalizedMathSource} from './math-marker';
import {
  EQ_TOKEN_RE,
  captureMath,
  tokenizeMath,
  type ImgCapture,
  type MathResolved,
} from "./equations";
import { analyzeHtmlTable, buildTableOoxml, findTableBlocks, modelToLines, sameModel, tableId, tableMarker, tableTextCopy, type TableModel } from "./tables";

const md = new MarkdownIt({ html: false, linkify: false, breaks: false });

/**
 * Obsidian callout `> [!type] Title` -> blockquote whose first paragraph is a bold marker
 * (`**[!type] Title**`) that htmlToMarkdown can turn back into the callout header.
 */
export function preprocessCallouts(src: string): string {
  return src.replace(/^> \[!(\w+)\][ \t]*(.*)$/gm, (_m, type: string, title: string) => {
    const header = `[!${type.toLowerCase()}] ${title.trim()}`.trim();
    return `> **${header}**\n>`;
  });
}


interface StyleEnv extends Record<string,unknown> {
  nativeNotes?: boolean;
  overflow?:(line:number)=>void;
  notes?: Map<string,string>;
  addFootnote?:(text:string,id?:string)=>string;
  styles?: Map<string, string>;
  images?: {sidecar:Sidecar;missing:string[]};
}

// Native Word treats one Enter as a manual break. Keep the legacy renderer unchanged.
md.renderer.rules.softbreak=(_tokens,_i,_options,env)=>env?.nativeNotes ? "<br>" : "\n";
md.renderer.rules.hardbreak=(_tokens,_i,options,env)=>env?.nativeNotes ? "<br>" : options.xhtmlOut ? "<br />\n" : "<br>\n";

md.inline.ruler.before("link","inline_note",(state,silent)=>{
  const env=state.env as StyleEnv;
  const {pos,src}=state;
  if (!env.addFootnote || !src.startsWith("^[",pos) || state.linkLevel) return false;
  const match=/^\^\[((?:[^\[\]\\\n]|\\.)+)\]/.exec(src.slice(pos));
  if (!match || pos+match[0].length>state.posMax || !match[1].trim()) return false;
  if (!silent) state.push("inline_note","",0).content=match[1].replace(/\\([\[\]\\])/g,"$1");
  state.pos+=match[0].length;
  return true;
});
md.inline.ruler.before("emphasis","note_tag",(state,silent)=>{
  const {src,pos}=state;
  if (!state.env.nativeNotes || src[pos]!=="#" || state.linkLevel || (pos && !/\s/.test(src[pos-1]))) return false;
  const match=/^#[\p{L}\p{M}\p{N}_/-]+/u.exec(src.slice(pos));
  if (!match || !/[\p{L}_]/u.test(match[0])) return false;
  if (!silent) state.push("note_tag","",0).content=match[0];
  state.pos+=match[0].length;
  return true;
});
md.renderer.rules.note_tag=(tokens,i)=>'<span style="color:#315FA8;background-color:#EAF2FF">'+md.utils.escapeHtml(tokens[i].content)+'</span>';
md.core.ruler.after("block","native_spacing",state=>{
  if (!state.env.nativeNotes) return;
  const overflow=(state.env as StyleEnv).overflow;
  if(overflow && state.src.includes("|")) {
    // markdown-it silently truncates excess cells. Use its actual row maps so
    // fences and ordinary lines with vertical bars cannot trigger a warning.
    const lines=state.src.split("\n");
    let columns=0;
    for(const token of state.tokens) {
      if(token.type==="table_open") columns=0;
      if(token.type==="th_open") columns++;
      if(token.type!=="tr_open" || !token.map || !columns) continue;
      const line=token.map[0];
      const row=lines[line].replace(/^\s*(?:>\s*)+/,"").trim();
      const cells=row.split(/(?<!\\)\|/);
      if(cells[0]==="") cells.shift();
      if(cells.at(-1)==="") cells.pop();
      if(cells.length>columns) overflow(line);
    }
  }
  const tokens=[];
  let end=0;
  for(const token of state.tokens) {
    if(token.level===0 && token.map && token.nesting!==-1) {
      const count=token.map[0]-end-(end?1:0);
      if(count>0) {
        const gap=new state.Token("note_gap","",0);
        gap.content=String(count);
        tokens.push(gap);
      }
      end=token.map[1];
    }
    tokens.push(token);
  }
  state.tokens=tokens;
});
md.renderer.rules.note_gap=(tokens,i)=>'<p class="MsoNormal">&nbsp;</p>\n'.repeat(Number(tokens[i].content));
md.renderer.rules.hr=(_tokens,_i,options,env)=>env?.nativeNotes
  ? '<p class="MsoNormal" style="border-bottom:solid #8191A5 1pt;font-size:1pt;margin:6pt 0">&nbsp;</p>\n'
  : options.xhtmlOut ? "<hr />\n" : "<hr>\n";

md.block.ruler.before("paragraph","native_empty_paragraph",(state,line,_end,silent)=>{
  if(!state.env.nativeNotes || state.parentType!=="root") return false;
  const raw=state.src.slice(state.bMarks[line],state.eMarks[line]);
  if(raw!=="<!-- word:blank -->") return false;
  if(silent) return true;
  const token=state.push("note_gap","",0);
  token.content="1";
  token.map=[line,line+1];
  state.line=line+1;
  return true;
});

md.block.ruler.before("reference","note_definition",(state,line,end,silent)=>{
  const env=state.env as StyleEnv;
  if (!env.addFootnote || state.parentType!=="root" || state.sCount[line]>=4) return false;
  const raw=state.src.slice(state.bMarks[line]+state.tShift[line],state.eMarks[line]);
  const match=/^\[\^([^\s\[\]]+)\]:(?:[ \t]+(.*))?$/.exec(raw);
  if (!match) return false;
  const parts:string[]=[];
  if (match[2]?.trim()) parts.push(match[2]);
  let next=line+1;
  for(let i=next;i<end;i++) {
    if(state.isEmpty(i)) continue;
    if(state.sCount[i]<4) break;
    if(parts.length && i>next) parts.push("");
    parts.push(state.getLines(i,i+1,4,false));
    next=i+1;
  }
  if(!parts.length) return false;
  if(silent) return true;
  const notes=env.notes??=new Map();
  if (!env.scanOnly && notes.has(match[1])) throw new Error("중복된 각주 이름입니다: "+match[1]);
  notes.set(match[1],parts.join("\n"));
  const token=state.push("note_definition","",0);
  token.content=state.src.slice(state.bMarks[line],state.eMarks[next-1]);
  token.map=[line,next];
  token.meta={id:match[1]};
  state.line=next;
  return true;
},{alt:["paragraph"]});
md.renderer.rules.note_definition=(tokens,i)=>tokens[i].hidden?'':'<p class="MsoNormal">'+md.utils.escapeHtml(tokens[i].content).replace(/\n/g,"<br>")+"</p>\n";

md.inline.ruler.before("link","note_reference",(state,silent)=>{
  const {src,pos}=state;
  const env=state.env as StyleEnv;
  if (!env.nativeNotes || src[pos]!=="[" || src[pos-1]==="!" || state.linkLevel) return false;
  const match=/^\[\[([^\[\]\n|]+)(?:\|([^\[\]\n]+))?\]\]|^\[\^([^\s\[\]]+)\]/.exec(src.slice(pos));
  if (!match || pos+match[0].length>state.posMax) return false;
  if (match[3] && !env.notes?.has(match[3])) return false;
  if (match[1] && (!match[1].trim() || match[1].includes("OWBNATIVEMATH"))) return false;
  if (!silent) {
    if (match[3]) {
      const token=state.push("note_reference","",0);
      token.content=match[3];
    } else {
      const target=match[1].trim();
      const token=state.push("link_open","a",1);
      token.attrSet("href","obsidian://open?file="+encodeURIComponent(target));
      state.push("text","",0).content=match[2]?.trim() || target;
      state.push("link_close","a",-1);
    }
  }
  state.pos+=match[0].length;
  return true;
});
md.core.ruler.after("inline","note_references",state=>{
  const env=state.env as StyleEnv;
  if (!env.addFootnote) return;
  const used=new Set<string>();
  for(const block of state.tokens) for(const token of block.children??[]) {
    if(token.type==="inline_note") {
      token.type="text";
      token.content=env.addFootnote(token.content);
      continue;
    }
    if(token.type!=="note_reference") continue;
    used.add(token.content);
    token.type="text";
    token.content=env.addFootnote(env.notes!.get(token.content)!,token.content);
  }
  for(const block of state.tokens) if(block.type==="note_definition") block.hidden=used.has(block.meta!.id as string);
});

// Keep escaped markers and code literal. Pair only at the same nesting depth.
md.inline.ruler.before("emphasis","note_highlight",(state,silent)=>{
  const {src,pos}=state;
  if (!state.env.nativeNotes || !src.startsWith("==",pos) || src[pos-1]==="=" || src[pos+2]==="=") return false;
  if (!silent) {
    const token=state.push("note_highlight","",0);
    token.content="==";
    token.meta={open:!!src[pos+2] && !/\s/.test(src[pos+2]),close:pos>0 && !/\s/.test(src[pos-1])};
  }
  state.pos+=2;
  return true;
});
md.renderer.rules.note_highlight=()=>"==";
md.core.ruler.after("inline","note_formats",state=>{
  if (!state.env.nativeNotes) return;
  state.tokens.forEach((block,i)=>{
    if (block.type!=="inline" || !block.children) return;
    const first=block.children[0];
    if (state.tokens[i-2]?.type==="list_item_open" && first?.type==="text" && /^\[[ xX]\](?:\s|$)/.test(first.content)) {
      first.content=(first.content[1]===" "?"☐":"☑")+first.content.slice(3);
      state.tokens[i-2].attrSet("style","list-style-type:none");
    }
    const pending=new Map<number,typeof first>();
    for (const token of block.children) {
      if (token.type==="softbreak" || token.type==="hardbreak") pending.clear();
      if (token.nesting===-1) pending.delete(token.level+1);
      if (token.type!=="note_highlight") continue;
      const start=pending.get(token.level);
      if (start && token.meta?.close) {
        start.type="span_open";start.tag="span";start.nesting=1;
        start.attrSet("style","background-color:#fff88f");
        token.type="span_close";token.tag="span";token.nesting=-1;
        pending.delete(token.level);
      } else if (token.meta?.open) pending.set(token.level,token);
    }
  });
});

// Inline references keep ordinary images from swallowing math and text in their surrounding paragraph/list.
md.inline.ruler.before('image','word_inline_image',(state,silent)=>{
  const match=/^<!-- word:img id=([0-9a-f]{8}) -->/.exec(state.src.slice(state.pos));
  if(!match)return false;
  if(!silent){const token=state.push('word_inline_image','',0);token.meta={id:match[1]};}
  state.pos+=match[0].length;return true;
});
md.renderer.rules.word_inline_image=(tokens,index,_options,env)=>{
  const id=tokens[index].meta!.id as string,images=(env as StyleEnv).images,entry=images?.sidecar.get(id);
  if(!images)return md.utils.escapeHtml(`<!-- word:img id=${id} -->`);
  if(entry?.kind==='image' && entry.inline===true && !entry.unavailable)return entry.html;
  images?.missing.push(id);return `[missing Word image ${id}]`;
};

// `<!-- word:style class=a3 name=... -->` on its own line applies a Word paragraph style to the next paragraph.
md.block.ruler.before("paragraph", "word_style", (state, startLine, _endLine, silent) => {
  const pos = state.bMarks[startLine] + state.tShift[startLine];
  if(state.env?.nativeNotes) return false; // Native notes never import CSS from a comment.
  const marker=parseStyleMarker(state.src.slice(pos,state.eMarks[startLine]));
  if(!marker) return false;
  if (silent) return true;
  const token = state.push("word_style", "", 0);
  token.meta = marker;
  token.map = [startLine, startLine + 1];
  state.line = startLine + 1;
  return true;
});

// List items get an explicit class: insertHtml otherwise makes them "Normal (Web)", and setting a style through
// Office.js afterwards would strip the list formatting. `<li class=MsoListParagraph>` keeps a real list.
const DEFAULT_LIST_CLASS = "MsoListParagraph";

md.core.ruler.after("block", "word_style_apply", (state) => {
  const env = state.env as StyleEnv;
  let pending = null as { cls: string; name: string } | null;
  let listCls: string | null = null;
  let listLevel = -1;
  state.tokens = state.tokens.filter((t) => {
    if (t.type === "word_style") {
      pending = t.meta as { cls: string; name: string };
      return false;
    }
    if ((t.type === "bullet_list_open" || t.type === "ordered_list_open") && listCls === null) {
      listCls = pending?.cls ?? DEFAULT_LIST_CLASS;
      listLevel = t.level;
      pending = null;
    }
    if (t.type === "list_item_open" && listCls) t.attrSet("class", listCls);
    if ((t.type === "bullet_list_close" || t.type === "ordered_list_close") && t.level === listLevel) {
      listCls = null;
      listLevel = -1;
    }
    if (t.type === "paragraph_open" && t.level === 0 && !t.hidden) {
      // Without an explicit class, insertHtml would use "Normal (Web)"; MsoNormal maps to Word's Normal.
      t.attrSet("class", pending?.cls ?? "MsoNormal");
      if (pending) (env.styles ??= new Map()).set(pending.cls, pending.name);
      pending = null;
    }
    return true;
  });
});

const escapeCss = (v: string) => v.replace(/["\\\n]/g, "");

// A standalone subtree copied from Word can have no parent in the selection.
// Rebase only a list-only input. Never dedent a mixed document or fenced example.
function standaloneList(source:string) {
  if(!/^[ \t\n]/.test(source)) return source;
  let base=Infinity;
  const lines=source.split("\n");
  for(const line of lines) {
    if(!line.trim()) continue;
    const match=/^([ \t]+)(?:[-+*]|(?:\d{1,9}\.){0,8}\d{1,9}[.)])[ \t]+\S/.exec(line);
    if(!match) return source;
    base=Math.min(base,match[1].replaceAll("\t","    ").length);
  }
  if(base<4 || !Number.isFinite(base)) return source;
  return lines.map(line=>line.replace(/^[ \t]+/,indent=>indent.replaceAll("\t","    ").slice(base))).join("\n");
}

/** Counts of source blocks, before Word paginates the document. Only needed for a warning. */
export function noteBlockCounts(source:string) {
  const tokens:ReturnType<typeof md.parse>=[];
  md.block.parse(standaloneList(source),md,{},tokens);
  let paragraphs=0,tables=0;
  for(const token of tokens) {
    if(token.type==="table_open") tables++;
    if(token.type==="paragraph_open" || token.type==="heading_open") paragraphs++;
  }
  return {paragraphs,tables};
}

// Let the Markdown block parser account for list indentation and quote prefixes.
export function noteCodeRanges(source:string) {
  const ranges:{start:number;end:number}[]=[];
  const inlineEnds:number[]=[];
  if (!/(?:\x60|~{3}|^(?: {4}|\t))/m.test(source)) return {ranges,inlineEnds};
  const starts=[0];
  for(let pos=source.indexOf("\n");pos>=0;pos=source.indexOf("\n",pos+1)) starts.push(pos+1);
  const tokens:ReturnType<typeof md.parse>=[];
  md.block.parse(standaloneList(source),md,{addFootnote:()=>"",scanOnly:true},tokens);
  for (const token of tokens) {
    if(token.type==="inline" && token.map) inlineEnds.push(starts[token.map[1]]??source.length);
    if ((token.type==="fence" || token.type==="code_block") && token.map)
      ranges.push({start:starts[token.map[0]],end:starts[token.map[1]]??source.length});
  }
  return {ranges,inlineEnds};
}

/** Obsidian-flavored markdown -> HTML suitable for Word's insertHtml. */
export function markdownToHtml(src: string,images?:StyleEnv['images'],nativeNotes=false,addFootnote?:StyleEnv["addFootnote"],overflow?:StyleEnv["overflow"]): string {
  const env: Record<PropertyKey,unknown> = {images,nativeNotes,addFootnote,overflow};
  const body = md.render(nativeNotes ? standaloneList(src) : preprocessCallouts(src), env);
  const used = (env as StyleEnv).styles;
  if (!used?.size) return body;
  // Without a real name (name === class) a style block would just create a junk style called e.g. "MsoQuote".
  const css = [...used]
    .filter(([cls, name]) => name !== cls)
    .map(([cls, name]) => `p.${cls}{mso-style-name:"${escapeCss(name)}";}`)
    .join("");
  return css ? `<style>${css}</style>${body}` : body;
}

const td = new TurndownService({ headingStyle: "atx", bulletListMarker: "-", codeBlockStyle: "fenced" });
td.addRule("nativeNoteStyle", {
  filter: node => node.nodeName==="OIW-NOTE" && (node.hasAttribute("data-note") || node.hasAttribute("data-note-break")),
  replacement: (content,node)=>{
    const span=node as HTMLElement;
    if (span.hasAttribute("data-note-break")) return "\n";
    const kind=span.dataset.note,color=span.dataset.color;
    if (kind==="u") return `<u>${content}</u>`;
    if (!color || !/^[0-9a-f]{6}$/i.test(color)) return content;
    if (kind==="font") return `<font color="#${color}">${content}</font>`;
    return kind==="mark" ? `<mark style="background:#${color}">${content}</mark>` : content;
  }
});
td.addRule("wordStrike", {filter: node => node.nodeName === "S" || node.nodeName === "STRIKE", replacement: content => content ? `~~${content}~~` : ""});
// Escape literal tildes as text, before semantic strike delimiters are added by replacement rules.
const escapeText = td.escape.bind(td);
td.escape = text => escapeText(text).replace(/~/g, "\\~").replace(/<!-- word:/g,'\\<!-- word:');

/** Strip Word-specific noise from getHtml() output and keep only the body. */
/**
 * A "top and bottom" wrapped picture is rendered by Word as a layout-table hack *inside* the paragraph
 * (`<table cellpadding=0 cellspacing=0><tr><td width=N height=0></td></tr><tr><td></td><td><img></td></tr></table>
 * <br clear=ALL>`), which an HTML parser hoists out of the `<p>` and which has no floating marker of its own.
 * Rewrite it to the `position:absolute` form used for other floating pictures.
 */
const TOP_BOTTOM_HACK_RE =
  /<table\s+cellpadding=0\s+cellspacing=0>\s*<tr>\s*<td\s+width=\d+\s+height=0>\s*<\/td>\s*<\/tr>\s*<tr>\s*<td>\s*<\/td>\s*<td>\s*(<img\b[^>]*>)\s*<\/td>\s*<\/tr>\s*<\/table>\s*<br\s+clear=ALL>/gi;

export function cleanWordHtml(html: string): string {
  const body = (/<body[^>]*>([\s\S]*)<\/body>/i.exec(html)?.[1] ?? html).replace(
    TOP_BOTTOM_HACK_RE,
    '<span style="position:absolute">$1</span>',
  );
  return body
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(/<\/?o:p>/gi, "")
    .replace(/<\/?(?:span|font)\b[^>]*>/gi, (tag) => (/<span[^>]*mso-/i.test(tag) ? "" : tag));
}

/**
 * HTML from Word's getHtml -> Obsidian-flavored markdown.
 * Word-only objects (tables, images, tracked changes, ...) become `<!-- word:obj ... -->`
 * placeholders; their original HTML is stored in `sidecar`.
 */
export function htmlToMarkdown(
  html: string,
  sidecar: Sidecar = new MemorySidecar(),
  /** class -> real Word style name (e.g. from Office.js), overriding names parsed from the HTML. */
  styleNameHints: Map<string, string> = new Map(),
  /** Base64 data of the selection's inline pictures, in document order. */
  images?: string[],
  /** OOXML for the floating blocks reported by findFloatingBlocks (same order). */
  floatOoxml?: (string | undefined)[],
  /** Out: floating-object statistics. */
  report?: FloatReport,
  /** Image-like objects of the selection's OOXML (see scanOoxml), used to turn equation images into LaTeX. */
  imgCaptures?: ImgCapture[],
  /** Out: equation statistics. */
  mathReport?: MathReport,
  /** Raw OOXML (and its gz form) of the selection's top-level tables, in order (see scanTables). */
  tableCaps?: TableCapture[],
  /** Out: table statistics. */
  tableReport?: TableReport,
  /** Number of empty top-level paragraphs at the end of the selection according to Office.js (see markBlankParagraphs). */
  officeTrailingBlanks?: number,
): string {
  const styleNames = new Map([...parseStyleNames(html), ...styleNameHints]);
  const tokens: MathToken[] = [];
  const eqPackages: { pkg: string; count: number }[] = [];
  const tableBlocks: string[] = [];
  const pics = { total: 0, math: new Set<number>() };
  const cleaned = markBlankParagraphs(
    convertSimpleTables(
      replaceEquationImages(cleanWordHtml(html), imgCaptures, sidecar, tokens, eqPackages, mathReport, pics),
      tableCaps,
      sidecar,
      tableBlocks,
      tableReport,mathReport,pics,
    ),
    officeTrailingBlanks,
  );
  const raw0 = tokensToPlaceholders(
    td.turndown(
      protectOpaque(
        cleaned,
        sidecar,
        styleNames,
        // Office.js lists our math pictures among the inline pictures; they became $latex$ above, so drop their bytes.
        images && pics.math.size && images.length === pics.total ? images.filter((_, k) => !pics.math.has(k)) : images,
        floatOoxml,
        report,
        eqPackages,
        true,
      ),
    ),
  );
  // Literal dollar signs must not read as math; then put the equations in as $latex$ / $$ blocks.
  const raw = raw0;
  const out = raw
    .replace(/(```[\s\S]*?```|`[^`\n]*`|\$)/g, (m) => (m === "$" ? "\\$" : m))
    .replace(/^OWBEQ(\d+)END[ \t]*$/gm, (m, n: string) => {
      const t = tokens[Number(n)];
      return t?.display ? `$$\n${t.latex}\n$$` : m;
    })
    .replace(EQ_TOKEN_RE, (_m, n: string) => {
      const t = tokens[Number(n)];
      return t.display ? `$$${t.latex}$$` : `$${t.latex}$`;
    });
  return out
    .replace(/^OWBTBL(\d+)END[ 	]*$/gm, (_m, n: string) => tableBlocks[Number(n)])
    // runs of empty paragraphs become one marker line (see markBlankParagraphs)
    .replace(BLANK_RUN_RE, (m) => blankMarker(m.split(BLANK_TOKEN).length - 1))
    .replace(/^(\s*)-   /gm, "$1- ") // turndown pads list items to 4 columns
    .replace(/^(\s*)(\d+\.) {2,}/gm, "$1$2 ")
    .replace(/\\\[\\\[(.+?)\\\]\\\]/g, "[[$1]]") // turndown escapes the brackets of plain-text [[wikilinks]]
    .replace(/(<!-- word:style [^>]*-->)\n\n(?=\S)/g, "$1\n") // keep a style marker next to its paragraph
    .replace(/^> \*\*\\\[!(\w+)\\\]\s*(.*?)\*\*\n>[ \t]*\n/gm, (_m, type: string, title: string) =>
      `> [!${type}]${title ? " " + title : ""}\n`,
    )
    .trimEnd();
}

/**
 * Empty paragraphs (spacing) have no markdown form of their own: a blank line is only a separator. They are written as
 * `<!-- word:blank -->` lines (a run of n as `<!-- word:blank n=3 -->`) and become empty paragraphs again on apply.
 */
export const BLANK_TOKEN = "OWBBLANKEND";
export const BLANK_MARKER_RE = /^<!-- word:blank(?: n=(\d+))? -->[ \t]*$/gm;
const BLANK_RUN_RE = new RegExp(`^${BLANK_TOKEN}(?:\\n+${BLANK_TOKEN})*[ \\t]*$`, "gm");
/** Longest run of empty paragraphs one marker can stand for. */
export const MAX_BLANK_RUN = 50;
export const blankMarker = (n: number) => (n === 1 ? "<!-- word:blank -->" : `<!-- word:blank n=${n} -->`);

/** Top-level plain paragraphs with no content at all (getHtml: `<p class=MsoNormal><span>&nbsp;</span></p>`) -> token. */
function markBlankParagraphs(html: string, officeTrailingBlanks?: number): string {
  const doc = new DOMParser().parseFromString(`<body>${html}</body>`, "text/html");
  let found = false;
  const walk = (parent: Element): void => {
    for (const el of Array.from(parent.children)) {
      if (el.tagName === "DIV" && /^WordSection/i.test(el.className)) {
        walk(el);
        continue;
      }
      if (el.tagName !== "P" || !/^(?:MsoNormal)?$/.test(el.className.trim())) continue;
      if (el.querySelector(":not(span)")) continue; // pictures, line breaks, links, bookmarks ...: not just spacing
      if ((el.textContent ?? "").replace(/[\s ]/g, "") !== "") continue;
      const p = doc.createElement("p");
      p.textContent = BLANK_TOKEN;
      el.replaceWith(p);
      found = true;
    }
  };
  walk(doc.body);
  if (found && officeTrailingBlanks !== undefined) {
    // When the selection includes its last paragraph mark, getHtml appends one empty paragraph that does not exist
    // (measured in Word: 3 empty paragraphs at the end of a document come out as 4). Office.js knows the real number.
    let last: Element = doc.body;
    while (last.lastElementChild?.tagName === "DIV" && /^WordSection/i.test(last.lastElementChild.className)) last = last.lastElementChild;
    let run = 0;
    for (let e = last.lastElementChild; e && e.tagName === "P" && e.textContent === BLANK_TOKEN; e = e.previousElementSibling) run++;
    if (run === officeTrailingBlanks + 1) last.lastElementChild!.remove();
  }
  return found ? doc.body.innerHTML : html;
}

/** Markdown `<!-- word:blank n=3 -->` lines -> that many token paragraphs (the caller clears them after insertHtml). */
export function expandBlankMarkers(src: string): string {
  return src.replace(BLANK_MARKER_RE, (_m, n?: string) => {
    const k = Math.min(Math.max(Number(n ?? 1) || 1, 1), MAX_BLANK_RUN);
    return `\n\n${Array(k).fill(BLANK_TOKEN).join("\n\n")}\n\n`;
  });
}

export interface TableCapture {
  /** Raw top-level `<w:tbl>` markup. */
  raw: string;
  /** gz-encoded `raw` (stored in the sidecar). */
  gz: string;
  /** `<Relationship>` markup for the hyperlinks `raw` refers to (see tableRels). */
  rels?: string;
  /** Whole table package with its own media/styles for a math-containing opaque table. */
  pkg?:string;
  mathCount?:number;
}

export interface TableReport {
  total: number;
  /** Shown as markdown tables. */
  simple: number;
  /** Kept as opaque `kind=table` placeholders (merged cells, nested tables, ...). */
  opaque: number;
  /** HTML and OOXML tables could not be paired; all stay opaque. */
  unpaired: number;
  /** Why tables stayed opaque (reason -> count). */
  reasons: Record<string, number>;
  copies?: {index:number; markdown:string}[];
}

/** Inline markdown of one table cell (same rules as paragraphs, escaped for a pipe table). */
function cellMarkdown(inlineHtml: string): string {
  return td
    .turndown(`<div>${inlineHtml}</div>`)
    .replace(/\\\[\\\[(.+?)\\\]\\\]/g, "[[$1]]") // turndown escapes the brackets of plain-text [[wikilinks]]
    .replace(/(`[^`\n]*`|\$)/g, (m) => (m === "$" ? "\\$" : m)); // literal dollars must not read as math
}

/**
 * Replace simple top-level tables (see analyzeHtmlTable) by `OWBTBLnEND` paragraphs; the markdown block (marker +
 * pipe table) is put back after turndown. The original table OOXML goes into the sidecar under the marker's id.
 */
function convertSimpleTables(
  html: string,
  caps: TableCapture[] | undefined,
  sidecar: Sidecar,
  blocks: string[],
  report?: TableReport,
  mathReport?:MathReport,
  pics?:{total:number;math:Set<number>},
): string {
  if (!caps || !caps.length) {
    if (report) {
      const n = (html.match(/<table/gi) ?? []).length;
      report.total += n;
    }
    return html;
  }
  const doc = new DOMParser().parseFromString(`<body>${html}</body>`, "text/html");
  // Every table that is not nested in another one pairs with a top-level table of the OOXML (document order); only
  // the ones that are direct children of the body/section are converted (a table inside a list item or quote stays).
  const tops = Array.from(doc.body.querySelectorAll("table")).filter((t) => !t.parentElement?.closest("table"));
  const direct = (t: Element) => {
    let p = t.parentElement;
    while (p && p !== doc.body && p.tagName === "DIV" && /^WordSection/i.test(p.className)) p = p.parentElement;
    return p === doc.body;
  };
  if (report) report.total += tops.length;
  if (tops.length !== caps.length) {
    if (report) report.unpaired += tops.length;
    return html;
  }
  const note = (reason: string, el: Element, index: number) => {
    if (!report) return;
    report.opaque++;
    if (report.copies) {
      const rows = Array.from((el as HTMLTableElement).rows,row => Array.from(row.cells,cell => {
        const clone = cell.cloneNode(true) as Element;
        clone.querySelectorAll("p,br,td").forEach(node => node.append(" "));
        return clone.textContent ?? "";
      }));
      report.copies.push({index,markdown:tableTextCopy(rows)});
    }
    report.reasons[reason] = (report.reasons[reason] ?? 0) + 1;
  };
  tops.forEach((el, i) => {
    const cap=caps[i];
    if(cap.pkg && !hasFloating(el)){
      const id=tableId(cap.raw);
      sidecar.set(id,{kind:'table',html:'<table></table>',ooxml:cap.pkg,count:cap.mathCount??0});
      for(const img of el.querySelectorAll('[data-owb-picture-ord]'))pics?.math.add(Number(img.getAttribute('data-owb-picture-ord')));
      if(mathReport){mathReport.unpaired=Math.max(0,mathReport.unpaired-(cap.mathCount??0));mathReport.preserved=(mathReport.preserved??0)+(cap.mathCount??0);}
      const p=doc.createElement('p');p.textContent=`OWBOBJ${id}KtableEND`;el.replaceWith(p);
      return note('math/object original preserved',el,i+1);
    }
    if (!direct(el)) return note("inside a list or quote",el,i+1);
    if (hasFloating(el)) return note("floating object",el,i+1);
    const a = analyzeHtmlTable(el, cellMarkdown);
    if (!a.simple) return note(a.reason,el,i+1);
    const id = tableId(caps[i].raw);
    const lines = modelToLines(a.model);
    sidecar.set(id, { kind: "table", html: "", ooxml: caps[i].gz, md: lines.join("\n"), rels: caps[i].rels });
    blocks.push(`${tableMarker(id)}\n${lines.join("\n")}`);
    const p = doc.createElement("p");
    p.textContent = `OWBTBL${blocks.length - 1}END`;
    el.replaceWith(p);
    if (report) report.simple++;
  });
  return doc.body.innerHTML;
}

export interface MathReport {
  /** Equations in the selection (from OOXML). */
  total: number;
  /** Shown as LaTeX. */
  latex: number;
  /** Kept as opaque `kind=equation` paragraphs (no LaTeX form). */
  opaque: number;
  /** Equations that could not be paired with an HTML image (counts did not match); apply will refuse. */
  unpaired: number;
  /** LaTeX-as-picture pairs (`owb:math:` alt marker) shown as LaTeX again; not part of `total`. */
  images?: number;
  /** Math kept inside a lossless opaque table/object package. */
  preserved?:number;
}

interface MathToken {
  latex: string;
  display: boolean;
}

/**
 * getHtml turns each equation into a bare `<img>`. Pair the non-floating images with the OOXML captures by order:
 * equations with a LaTeX form become `OWBEQnEND` text tokens, the others mark their paragraph as an opaque block.
 */
function replaceEquationImages(
  html: string,
  caps: ImgCapture[] | undefined,
  sidecar: Sidecar,
  tokens: MathToken[],
  eqPackages: { pkg: string; count: number }[],
  report?: MathReport,
  /** Out: number of non-equation pictures in the OOXML, and the (ordinal) positions of those that became math. */
  pics?: { total: number; math: Set<number> },
): string {
  if (pics && caps) pics.total = caps.filter((c) => c.kind !== "eq").length;
  const eqCount = caps?.filter((c) => c.kind === "eq").length ?? 0;
  const miCount = caps?.filter((c) => c.kind === "mathimg").length ?? 0;
  if (report) report.total += eqCount;
  if (!caps || (!(eqCount + miCount) && !html.includes('owb:math:'))) return html;
  const doc = new DOMParser().parseFromString(`<body>${html}</body>`, "text/html");
  const imgs = Array.from(doc.body.querySelectorAll("img")).filter((i) => !isFloatingImg(i));
  if (imgs.length !== caps.length) {
    if (report) report.unpaired += eqCount + miCount;
    return html;
  }
  if(imgs.some((img,index)=>{
    const marker=parseMathImgAlt(img.getAttribute('alt')??''),cap=caps[index];
    return marker && (cap.kind!=='mathimg' || cap.id!==marker.id || cap.display!==marker.display || (marker.latex!==undefined && cap.kind==='mathimg' && cap.latex!==undefined && normalizedMathSource(marker.latex)!==normalizedMathSource(cap.latex)));
  })){
    if(report)report.unpaired+=Math.max(1,eqCount+miCount);
    imgs.forEach(img=>img.setAttribute('data-owb-unavailable','1'));
    return doc.body.innerHTML;
  }
  const perPara = new Map<string, number>();
  for (const c of caps) if (c.kind === "eq") perPara.set(c.paraXml, (perPara.get(c.paraXml) ?? 0) + 1);
  const pkgIndex = new Map<string, number>();
  let ord = -1;
  imgs.forEach((img, i) => {
    const cap = caps[i];
    if (cap.kind !== "eq") ord++;
    if(cap.kind!=='eq')img.setAttribute('data-owb-picture-ord',String(ord));
    if (cap.kind === "pic") return;
    let outer:Element=img;
    while(outer.parentElement && outer.parentElement!==doc.body && !/^WordSection/i.test(outer.parentElement.className))outer=outer.parentElement;
    if(hasFloating(outer)){
      outer.setAttribute('data-owb-preserved-math',String(Number(outer.getAttribute('data-owb-preserved-math')??0)+1));
      if(report)report.preserved=(report.preserved??0)+1;
      return;
    }
    if (img.closest("table")) {
      // Equations inside tables cannot be restored separately from the (opaque) table: leave them, apply will refuse.
      if (report) report.unpaired++;
      return;
    }
    const span = img.parentElement;
    const target = span && span.tagName === "SPAN" && span.children.length === 1 && !(span.textContent ?? "").trim() ? span : img;
    if (cap.kind === "mathimg") {
      // LaTeX shown as a picture: the source comes from the sidecar pair (or, failing that, an untruncated alt text).
      const e = sidecar.get(cap.id);
      if(e && (e.kind!=='mathimg' || (cap.latex!==undefined && normalizedMathSource(e.latex??'')!==cap.latex) || !!e.display!==cap.display)){
        if(report)report.unpaired++;
        return; // Conflicting source/identity is never guessed.
      }
      const latex = e?.kind === "mathimg" && e.latex ? e.latex : cap.latex;
      const display = e?.kind === "mathimg" ? !!e.display : cap.display;
      if (!latex || /(?<!\\)\$/.test(latex) || (!display && latex.includes("\n"))) {
        if (report) report.unpaired++; // no usable source: stays a plain picture, apply refuses rather than lose it
        return;
      }
      tokens.push({ latex, display });
      target.replaceWith(doc.createTextNode(`OWBEQ${tokens.length - 1}END`));
      pics?.math.add(ord);
      if (report) report.images = (report.images ?? 0) + 1;
      return;
    }
    const res = captureMath(cap, sidecar);
    if (res) {
      tokens.push({ latex: res.latex, display: cap.display });
      target.replaceWith(doc.createTextNode(`OWBEQ${tokens.length - 1}END`));
      if (report) report.latex++;
      return;
    }
    const block = img.closest("p, li, h1, h2, h3, h4, h5, h6, div, td, th") ?? img;
    if (!pkgIndex.has(cap.paraXml)) {
      pkgIndex.set(cap.paraXml, eqPackages.length);
      eqPackages.push({ pkg: cap.paraPkg ?? "", count: perPara.get(cap.paraXml) ?? 1 });
      if (report) report.opaque += perPara.get(cap.paraXml) ?? 1;
    }
    block.setAttribute(EQ_ATTR, String(pkgIndex.get(cap.paraXml)));
    target.remove();
  });
  return doc.body.innerHTML;
}

/** Blocks of `html` (getHtml output) that contain floating pictures/shapes/text boxes, in document order. */
export function findFloatingBlocks(html: string): FloatBlock[] {
  const doc = new DOMParser().parseFromString(`<body>${cleanWordHtml(html)}</body>`, "text/html");
  return findFloatingInDoc(doc);
}

const norm = (s: string) => s.replace(/\s+/g, " ").trim();

/**
 * Map paragraph class -> Word style name by matching the paragraphs of getHtml output with the
 * style names Office.js reports for the same paragraphs (matched by text).
 */
export function styleHintsFromParagraphs(html: string, paras: { text: string; style: string }[]): Map<string, string> {
  const doc = new DOMParser().parseFromString(html, "text/html");
  const byText = new Map(paras.map((p) => [norm(p.text), p.style]));
  const hints = new Map<string, string>();
  for (const p of Array.from(doc.querySelectorAll("p[class]"))) {
    const style = byText.get(norm(p.textContent ?? ""));
    if (style && p.className && !hints.has(p.className)) hints.set(p.className.trim(), style);
  }
  return hints;
}

export interface RenderResult {
  html: string;
  /** Paragraphs that carry an explicit Word style; set via Office.js after insertHtml (which may ignore classes). */
  styled: { text: string; style: string }[];
  /** Placeholder ids that were not found in the sidecar (object deleted or document mismatch). */
  missing: string[];
  /**
   * Blocks restored losslessly from OOXML, in document order. `html` holds a marker paragraph with exactly this
   * text at the right position; the caller replaces that paragraph with `insertOoxml(ooxml)` after insertHtml.
   */
  floats: { marker: string; ooxml: string; table?:boolean }[];
  /** Floating objects whose lossless OOXML was not captured: restoring them would silently drop the object. */
  lost: string[];
  /**
   * Equations written as `$...$` / `$$...$$`. `html` contains each `marker` as plain text (display ones alone in their
   * paragraph); the caller replaces it with `insertOoxml(equationPackage(omml))`. Entries with `img` have no OMML: the
   * caller makes a picture of the LaTeX (mathimg.ts) or, when that fails, writes the `$...$` source instead.
   */
  equations: MathResolved[];
  /** Equations inside opaque `kind=equation` paragraphs that are restored from the sidecar. */
  opaqueEquations: number;
  /**
   * Markdown tables. `html` contains each `marker` as plain text alone in its paragraph; the caller replaces that
   * paragraph with `insertOoxml(wrapPackage(ooxml))` (the original table if it was not edited).
   */
  tables: { marker: string; ooxml: string; rels?: string; edited: boolean }[];
  /** Tables that cannot be applied without losing text (ragged rows, broken markers): the apply refuses. */
  badTables: string[];
  /** Normalizations the user should hear about (e.g. short rows padded). */
  tableNotes: string[];
  /** Top-level Word tables that stay opaque (`kind=table`, or floating blocks that are tables). */
  opaqueTables: number;
}

function collectStyled(chunk: string, out: { text: string; style: string }[]): void {
  const doc = new DOMParser().parseFromString(chunk, "text/html");
  const names = new Map<string, string>();
  for (const m of chunk.matchAll(/p\.([\w-]+)\{mso-style-name:"([^"]*)";\}/g)) names.set(m[1], m[2]);
  for (const p of Array.from(doc.body.querySelectorAll("p[class]"))) {
    const style = names.get(p.className);
    if (style && style !== p.className) out.push({ text: p.textContent ?? "", style });
  }
}

/** Markdown (with placeholders) -> HTML for Word, restoring Word-only objects from the sidecar. */
/**
 * Replace the markdown tables of `src` (with their marker lines) by `OWBTBLnEND` paragraphs and work out the OOXML
 * of each: the stored original when the table text is unchanged, otherwise a rebuild (see buildTableOoxml).
 */
function extractTables(
  src: string,
  sidecar: Sidecar,
  sources: Map<string, { raw: string; rels?: string }>,
  tables: RenderResult["tables"],
  bad: string[],
  notes: string[],
): string {
  const blocks = findTableBlocks(src);
  if (!blocks.length) return src;
  let out = "";
  let pos = 0;
  for (const b of blocks) {
    out += src.slice(pos, b.start);
    pos = b.end;
    if (b.error === "orphan" || b.error === "separator") {
      bad.push(`표 표지(<!-- word:table … -->) 아래에 올바른 표가 없습니다 (머리글/구분선 줄을 확인하세요)`);
      continue;
    }
    if (b.error?.startsWith("ragged")) {
      bad.push(`표의 ${b.error.split(":")[1]}번째 줄에 머리글보다 칸이 많아 글자가 사라질 수 있습니다`);
      out += src.slice(b.start, b.end);
      continue;
    }
    const entry = b.id ? sidecar.get(b.id) : undefined;
    const original = entry?.kind === "table" ? sources.get(b.id!) : undefined;
    const raw = original?.raw;
    const origModel: TableModel | undefined = entry?.md ? findTableBlocks(entry.md)[0]?.model : undefined;
    if (b.id && !raw) notes.push("원본 표를 찾지 못해 새 표로 만들었습니다 (서식 없음)");
    const unchanged = !!raw && !!origModel && sameModel(origModel, b.model);
    if (b.padded) notes.push(`표의 짧은 행 ${b.padded}개를 빈 칸으로 채웠습니다`);
    const ooxml = unchanged ? raw! : buildTableOoxml(raw ?? null, b.model, origModel).xml;
    const rels = original?.rels;
    const marker = `OWBTBL${tables.length}END`;
    tables.push({ marker, ooxml, rels, edited: !unchanged });
    out += `\n\n${marker}\n\n`;
  }
  return out + src.slice(pos);
}

/** Markdown (with placeholders) -> HTML for Word, restoring Word-only objects from the sidecar. */
export function renderWithSidecar(
  src: string,
  sidecar: Sidecar,
  /** Un-gz'd original OOXML of `kind=table` sidecar entries, by id (the caller decompresses them). */
  tableSources: Map<string, { raw: string; rels?: string }> = new Map(),
): RenderResult {
  const parts = src.split(PLACEHOLDER_SPLIT_RE); // [text, id, kind, text, id, kind, ...]
  const missing: string[] = [];
  const styled: RenderResult["styled"] = [];
  const floats: RenderResult["floats"] = [];
  const lost: string[] = [];
  const equations: MathResolved[] = [];
  const usedMath = new Map<string, number>();
  let opaqueEquations = 0;
  let opaqueTables = 0;
  const tables: RenderResult["tables"] = [];
  const badTables: string[] = [];
  const tableNotes: string[] = [];
  let html = "";
  for (let i = 0; i < parts.length; i += 3) {
    const noTables = extractTables(expandBlankMarkers(parts[i]), sidecar, tableSources, tables, badTables, tableNotes);
    const chunk = markdownToHtml(tokenizeMath(noTables, sidecar, usedMath, equations.length, equations),{sidecar,missing});
    html += chunk;
    collectStyled(chunk, styled);
    const id = parts[i + 1];
    if (id === undefined) continue;
    const entry = sidecar.get(id);
    if(entry?.unavailable)lost.push(id);
    if (entry?.kind === "equation") opaqueEquations += entry.count ?? 1;
    else if(entry?.ooxml && entry.count)opaqueEquations+=entry.count;
    if (entry?.kind === "table" || (entry?.kind === "float" && entry.html.startsWith("<table"))) opaqueTables++;
    if (entry?.ooxml) {
      const marker = `OWBFLOAT${floats.length}X${id}`;
      floats.push({ marker, ooxml: entry.ooxml,...(entry.kind==='table' || (entry.kind==='float' && entry.html.startsWith('<table'))?{table:true}:{}) });
      html += `<p class="MsoNormal">${marker}</p>`;
    } else if (entry) {
      if (entry.kind === "float" || entry.kind === "equation") lost.push(id);
      html += entry.html;
    } else {
      missing.push(id);
      html += `<p>[missing Word object ${id}]</p>`;
    }
  }
  return { html, missing, styled, floats, lost, equations, opaqueEquations, tables, badTables, tableNotes, opaqueTables };
}
