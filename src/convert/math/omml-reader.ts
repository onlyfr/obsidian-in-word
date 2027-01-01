import {
  OMML_NS, W_NS, INT_LIKE, FUNC_NAMES, LIMIT_FUNCS, ACCENT_ALIASES,
  DELIM_TO_LATEX, BB_REV, SYMBOL_REV, NARY_REV, ACCENT_REV
} from "./symbols";

// ---------------------------------------------------------------------------------------------------------------
// OMML -> LaTeX

class Unsupported extends Error {}
const unsupported = (what: string): never => {
  throw new Unsupported(what);
};

interface Piece {
  s: string;
  /** Can take a script (`^`/`_`) directly without wrapping braces. */
  atomic: boolean;
}

const kids = (el: Element) => Array.from(el.children);
const child = (el: Element | undefined, name: string) => (el ? kids(el).find((c) => c.localName === name) : undefined);
const valOf = (el: Element | undefined): string | undefined =>
  el ? (el.getAttributeNS(OMML_NS, "val") ?? el.getAttribute("m:val") ?? undefined) : undefined;
const flag = (el: Element | undefined) => {
  if (!el) return false;
  const v = valOf(el);
  return v === undefined || !/^(0|off|false)$/i.test(v);
};

const SINGLE_TOKEN = /^(?:[A-Za-z0-9]|\\[A-Za-z]+|\\.)$/;

function cat(parts: string[]): string {
  let out = "";
  for (const p of parts) {
    if (!p) continue;
    if (/\\[A-Za-z]+$/.test(out) && /[A-Za-z0-9]/.test(p[0])) out += " ";
    out += p;
  }
  return out;
}

/** Wrap in braces unless `s` is a single token. */
const arg = (s: string) => (SINGLE_TOKEN.test(s) ? s : `{${s}}`);
const group = (s: string) => `{${s}}`;

let rawAmp = false;

function escapeChar(c: string): string {
  switch (c) {
    case "{": return "\\{";
    case "}": return "\\}";
    case "\\": return "\\backslash ";
    case "#": case "%": case "&": case "_": case "$": return rawAmp && c === "&" ? "&" : "\\" + c;
    case "^": return "\\hat{}";
    case "~": return "\\sim ";
    case "∌": return "\\not\\ni";
    case "\u2212": return "-";
    case "\u2016": return "\\|";
    case " ":
    case "\u00a0": return "\\ ";
    case "\u2009": return "\\,";
    case "\u2005": return "\\;";
    case "\u2003": return "\\quad ";
    case "\u2032": return "'";
  }
  const sym = SYMBOL_REV.get(c);
  if (sym) return "\\" + sym;
  const nary = NARY_REV.get(c);
  if (nary) return "\\" + nary;
  if (BB_REV[c]) return `\\mathbb{${BB_REV[c]}}`;
  return c;
}

function runToLatex(r: Element): Piece {
  const rPr = child(r, "rPr");
  const nor = flag(child(rPr, "nor"));
  const sty = valOf(child(rPr, "sty"));
  const scr = valOf(child(rPr, "scr"));
  if (scr && scr !== "roman" && scr !== "script") unsupported("script " + scr);
  let text = "";
  for (const c of kids(r)) {
    if (c.localName === "t") text += c.textContent ?? "";
    else if (c.localName !== "rPr") unsupported("run child " + c.localName);
  }
  if (!text) return { s: "", atomic: false };
  if (scr === "script") {
    if (nor || (sty && sty!=="p") || !/^[A-Z]+$/.test(text)) unsupported("script variant");
    return { s: "\\mathcal{"+text+"}", atomic:true };
  }
  if (nor) {
    if (/[\\^~]/.test(text)) unsupported("text with special chars");
    const esc = text.replace(/[{}$%&#_]/g, (c) => "\\" + c);
    return { s: `\\text{${esc}}`, atomic: true };
  }
  const chars = Array.from(text);
  let body = cat(chars.map(escapeChar));
  if (sty === "p" || sty === "b" || sty === "bi") {
    // Letters/digits only: wrap in \mathrm / \mathbf / \boldsymbol.
    const plain = chars.every((c) => /[A-Za-z0-9]/.test(c));
    if (plain) {
      const cmd = sty === "p" ? "mathrm" : sty === "b" ? "mathbf" : "boldsymbol";
      return { s: `\\${cmd}{${text}}`, atomic: true };
    }
    if (sty !== "p") unsupported("bold non-alphanumeric");
  }
  return { s: body, atomic: SINGLE_TOKEN.test(body) };
}

function seqToLatex(el: Element | undefined): Piece {
  if (!el) return { s: "", atomic: false };
  const parts: Piece[] = [];
  for (const c of kids(el)) {
    const n = c.localName;
    if (n.endsWith("Pr") || n === "argPr") continue;
    if (n === "bookmarkStart" || n === "bookmarkEnd" || n === "proofErr") continue;
    parts.push(nodeToLatex(c));
  }
  const nonEmpty = parts.filter((p) => p.s);
  const s = cat(nonEmpty.map((p) => p.s));
  return { s, atomic: nonEmpty.length === 1 && nonEmpty[0].atomic };
}

const sub = (el: Element, name: string) => seqToLatex(child(el, name));

function delimChar(pr: Element | undefined, name: string, dflt: string): string {
  const e = child(pr, name);
  const v = valOf(e);
  if (e === undefined) return dflt;
  return v ?? dflt;
}
function delimLatex(ch: string): string {
  const d = DELIM_TO_LATEX[ch];
  if (d === undefined) return unsupported("delimiter " + ch);
  return d;
}

// Word groups consecutive columns with identical alignment under m:count.
function matrixSpec(m: Element): string {
  const columns=child(child(m,"mPr"),"mcs");
  const row=child(m,"mr");
  const n=row ? kids(row).filter(c=>c.localName==="e").length : 0;
  if(!columns) return "c".repeat(n);
  let spec="";
  for(const column of kids(columns).filter(c=>c.localName==="mc")) {
    const pr=child(column,"mcPr");
    const count=Number(valOf(child(pr,"count"))??"1");
    const align=valOf(child(pr,"mcJc"))??"center";
    if(!Number.isInteger(count) || count<1 || count>n-spec.length || !["left","center","right"].includes(align))
      return unsupported("matrix columns");
    spec+=align[0].repeat(count);
  }
  return spec.padEnd(n,"c");
}

function matrixBody(m: Element): string {
  const rows = kids(m)
    .filter((r) => r.localName === "mr")
    .map((r) => cat([kids(r).filter((e) => e.localName === "e").map((e) => seqToLatex(e).s).join(" & ")]));
  return rows.join(" \\\\ ");
}

function eqArrBody(m: Element): string {
  rawAmp = true;
  try {
    return kids(m)
      .filter((e) => e.localName === "e")
      .map((e) => seqToLatex(e).s)
      .join(" \\\\ ");
  } finally {
    rawAmp = false;
  }
}

function delimToLatex(el: Element): Piece {
  const pr = child(el, "dPr");
  const beg = delimChar(pr, "begChr", "(");
  const end = delimChar(pr, "endChr", ")");
  const sepE = child(pr, "sepChr");
  const sep = sepE ? (valOf(sepE) ?? "|") : "|";
  const es = kids(el).filter((c) => c.localName === "e");
  const only = es.length === 1 ? kids(es[0]).filter((c) => !c.localName.endsWith("Pr")) : [];
  if (only.length === 1) {
    const o = only[0];
    if (o.localName === "m") {
      const env = ({ "()": "pmatrix", "[]": "bmatrix", "{}": "Bmatrix", "||": "vmatrix", "\u2016\u2016": "Vmatrix" } as Record<string, string>)[beg + end];
      if (env && !/[lr]/.test(matrixSpec(o))) return { s: `\\begin{${env}} ${matrixBody(o)} \\end{${env}}`, atomic: true };
    }
    if (o.localName === "f" && valOf(child(child(o, "fPr"), "type")) === "noBar" && beg === "(" && end === ")")
      return { s: `\\binom${group(sub(o, "num").s)}${group(sub(o, "den").s)}`, atomic: true };
    if (o.localName === "eqArr" && beg === "{" && end === "")
      return { s: `\\begin{cases} ${eqArrBody(o)} \\end{cases}`, atomic: true };
  }
  // A stretchable divider between two equally tall matrices is an augmented array.
  if(!beg && !end && sep==="|" && es.length===2) {
    const matrices=es.map(e=>kids(e).filter(n=>!n.localName.endsWith("Pr")));
    if(matrices.every(parts=>parts.length===1 && parts[0].localName==="m")) {
      const sides=matrices.map(([m])=>kids(m).filter(row=>row.localName==="mr")
        .map(row=>kids(row).filter(c=>c.localName==="e").map(c=>seqToLatex(c).s)));
      if(sides[0].length && sides[0].length===sides[1].length &&
         sides.every(rows=>rows[0].length && rows.every(r=>r.length===rows[0].length))) {
        const spec=matrices.map(([m])=>matrixSpec(m)).join("|");
        const rows=sides[0].map((left,i)=>left.concat(sides[1][i]).join(" & "));
        return {s:"\\begin{array}{"+spec+"} "+rows.join(" \\\\ ")+" \\end{array}",atomic:true};
      }
    }
  }
  const sepL = delimLatex(sep);
  const inner = es.map((e) => seqToLatex(e).s).join(` \\middle${sepL} `);
  return { s: `\\left${delimLatex(beg)} ${inner} \\right${delimLatex(end)}`, atomic: true };
}

function nodeToLatex(el: Element): Piece {
  switch (el.localName) {
    case "r":
      return runToLatex(el);
    case "f": {
      const type = valOf(child(child(el, "fPr"), "type")) ?? "bar";
      if (type !== "bar") unsupported("fraction " + type);
      return { s: `\\frac${group(sub(el, "num").s)}${group(sub(el, "den").s)}`, atomic: true };
    }
    case "sSup":
    case "sSub":
    case "sSubSup": {
      const b = sub(el, "e");
      const base = b.s==="\u200b" ? "" : b.atomic ? b.s : group(b.s);
      const sup = el.localName === "sSub" ? undefined : sub(el, "sup");
      const lo = el.localName === "sSup" ? undefined : sub(el, "sub");
      if (sup && sup.s === "'" && !lo) return { s: base + "'", atomic: false };
      return { s: base + (lo ? "_" + arg(lo.s) : "") + (sup ? "^" + arg(sup.s) : ""), atomic: false };
    }
    case "sPre":
      return { s: `{}_${arg(sub(el, "sub").s)}^${arg(sub(el, "sup").s)}${group(sub(el, "e").s)}`, atomic: false };
    case "nary": {
      const pr = child(el, "naryPr");
      const chr = child(pr, "chr") ? (valOf(child(pr, "chr")) ?? "∫") : "∫";
      const name = NARY_REV.get(chr) ?? unsupported("nary " + chr);
      const natural = INT_LIKE.has(chr) ? "subSup" : "undOvr";
      const loc = valOf(child(pr, "limLoc")) ?? natural;
      const lim = loc !== natural ? (loc === "undOvr" ? "\\limits" : "\\nolimits") : "";
      const lo = flag(child(pr, "subHide")) ? "" : sub(el, "sub").s;
      const hi = flag(child(pr, "supHide")) ? "" : sub(el, "sup").s;
      return {
        s: `\\${name}${lim}${lo ? "_" + arg(lo) : ""}${hi ? "^" + arg(hi) : ""}${group(sub(el, "e").s)}`,
        atomic: false,
      };
    }
    case "rad": {
      const hide = flag(child(child(el, "radPr"), "degHide"));
      const deg = hide ? "" : sub(el, "deg").s;
      return { s: `\\sqrt${deg ? `[${deg}]` : ""}${group(sub(el, "e").s)}`, atomic: true };
    }
    case "d":
      return delimToLatex(el);
    case "m": {
      const spec=matrixSpec(el);
      const array=/[lr]/.test(spec);
      const env=array?"array":"matrix";
      return {s:"\\begin{"+env+"}"+(array?"{"+spec+"}":"")+" "+matrixBody(el)+" \\end{"+env+"}",atomic:true};
    }
    case "eqArr":
      return { s: `\\begin{aligned} ${eqArrBody(el)} \\end{aligned}`, atomic: true };
    case "acc": {
      const raw = valOf(child(child(el, "accPr"), "chr")) ?? "̂";
      const chr = ACCENT_ALIASES[raw] ?? raw;
      const name = ACCENT_REV.get(chr) ?? unsupported("accent " + raw);
      return { s: `\\${name}${group(sub(el, "e").s)}`, atomic: true };
    }
    case "borderBox": {
      const props = child(el, "borderBoxPr");
      const hidden = ["hideTop", "hideBot", "hideLeft", "hideRight"];
      const rising = flag(child(props, "strikeBLTR"));
      const falling = flag(child(props, "strikeTLBR"));
      if (!hidden.every(name => flag(child(props, name))) || (!rising && !falling) ||
          flag(child(props, "strikeH")) || flag(child(props, "strikeV"))) return unsupported("border box");
      const command = rising && falling ? "xcancel" : rising ? "cancel" : "bcancel";
      return { s: "\\" + command + group(sub(el, "e").s), atomic: true };
    }
    case "bar": {
      const pos = valOf(child(child(el, "barPr"), "pos")) ?? "bot";
      return { s: `\\${pos === "top" ? "overline" : "underline"}${group(sub(el, "e").s)}`, atomic: true };
    }
    case "groupChr": {
      const chr = valOf(child(child(el, "groupChrPr"), "chr")) ?? "⏟";
      const name = chr === "⏞" ? "overbrace" : chr === "⏟" ? "underbrace" : unsupported("groupChr " + chr);
      return { s: `\\${name}${group(sub(el, "e").s)}`, atomic: true };
    }
    case "func": {
      const fn = child(el, "fName");
      const head = funcHead(fn) ?? `\\operatorname${group(seqToLatex(fn).s)}`;
      const e = sub(el, "e");
      if (!e.s) return { s: head, atomic: false };
      return { s: head + (e.atomic ? " " + e.s : group(e.s)), atomic: false };
    }
    case "limLow":
    case "limUpp": {
      const e = sub(el, "e");
      const lim = sub(el, "lim");
      const upper = el.localName === "limUpp";
      const nm = limitFuncName(child(el, "e"));
      if (nm && !upper) return { s: `\\${nm}_${arg(lim.s)}`, atomic: false };
      return { s: `\\${upper ? "overset" : "underset"}${group(lim.s)}${group(e.s)}`, atomic: false };
    }
    default:
      return unsupported("element " + el.localName);
  }
}

/** Function-name part of a `m:func`: `\\sin`, `\\sin^2`, `\\operatorname{rank}`, `\\lim_{x \\to 0}`; null if not a plain name. */
function funcHead(fn: Element | undefined): string | null {
  if (!fn) return null;
  const items = kids(fn).filter((c) => !c.localName.endsWith("Pr"));
  if (items.length !== 1) return null;
  const only = items[0];
  const name = (r: Element | undefined): string | null => {
    if (!r || r.localName !== "r") return null;
    const t = kids(r).filter((c) => c.localName === "t").map((c) => c.textContent ?? "").join("");
    return /^[A-Za-z]+$/.test(t) ? t : null;
  };
  const head = (t: string) => (FUNC_NAMES.has(t) ? `\\${t}` : `\\operatorname{${t}}`);
  const direct = name(only);
  if (direct) return head(direct);
  const inner = (x: Element) => {
    const e = child(x, "e");
    const ek = e ? kids(e).filter((c) => !c.localName.endsWith("Pr")) : [];
    return ek.length === 1 ? name(ek[0]) : null;
  };
  if (/^(sSup|sSub|sSubSup)$/.test(only.localName)) {
    const nm = inner(only);
    if (!nm) return null;
    const sup = only.localName === "sSub" ? undefined : sub(only, "sup");
    const lo = only.localName === "sSup" ? undefined : sub(only, "sub");
    return head(nm) + (lo ? "_" + arg(lo.s) : "") + (sup ? "^" + arg(sup.s) : "");
  }
  if (only.localName === "limLow") {
    const nm = inner(only);
    if (nm && LIMIT_FUNCS.has(nm)) return head(nm) + "_" + arg(sub(only, "lim").s);
  }
  return null;
}

function limitFuncName(e: Element | undefined): string | null {
  if (!e) return null;
  const items = kids(e).filter((c) => !c.localName.endsWith("Pr"));
  if (items.length !== 1 || items[0].localName !== "r") return null;
  const t = kids(items[0]).filter((c) => c.localName === "t").map((c) => c.textContent ?? "").join("");
  return LIMIT_FUNCS.has(t) ? t : null;
}

export interface MathLatex {
  latex: string;
  display: boolean;
}

function parseXml(omml: string): Element | null {
  const doc = new DOMParser().parseFromString(
    `<root xmlns:m="${OMML_NS}" xmlns:w="${W_NS}">${omml}</root>`,
    "application/xml",
  );
  if (doc.getElementsByTagName("parsererror").length) return null;
  return doc.documentElement;
}

/** OMML (`<m:oMath>` or `<m:oMathPara>` markup) -> LaTeX, or null if outside the supported subset. */
export function ommlToLatex(omml: string): MathLatex | null {
  const root = parseXml(omml);
  const top = root && kids(root)[0];
  if (!top) return null;
  try {
    if (top.localName === "oMathPara") {
      const maths = kids(top).filter((c) => c.localName === "oMath");
      if (maths.length !== 1) return null;
      return { latex: seqToLatex(maths[0]).s.trim(), display: true };
    }
    if (top.localName === "oMath") return { latex: seqToLatex(top).s.trim(), display: false };
  } catch (e) {
    if (e instanceof Unsupported) return null;
    throw e;
  }
  return null;
}

/** Remove everything that does not affect the structure/content (formatting-only properties), for comparisons. */
export function ommlSignature(omml: string): string | null {
  const root = parseXml(omml);
  if (!root) return null;
  const walk = (el: Element): string => {
    const n = el.localName;
    if (n === "ctrlPr" || n === "rPr" && el.namespaceURI === W_NS) return "";
    const attrs = Array.from(el.attributes)
      .filter((a) => !a.name.startsWith("xmlns"))
      .map((a) => `${a.localName}=${a.value}`)
      .sort()
      .join(",");
    const body = kids(el).map(walk).join("");
    return `<${n}${attrs ? " " + attrs : ""}>${n === "t" ? el.textContent : ""}${body}</${n}>`;
  };
  return kids(root).map(walk).join("");
}
