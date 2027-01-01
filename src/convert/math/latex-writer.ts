import {
  SYMBOLS, NEGATED, BARS, NARY, INT_LIKE, FUNC_NAMES,
  LIMIT_FUNCS, ACCENTS, SPACES, DELIMS, SIZED_PAIRS, BB
} from "./symbols";

// ---------------------------------------------------------------------------------------------------------------
// LaTeX -> OMML

type MNode =
  | { k: "ch"; c: string; sty?: "p" | "b" | "bi" | "nor" | "cal" }
  | { k: "x"; xml: string; nary?: boolean; func?: boolean };

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const RFONT = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
const CTRL = `<m:ctrlPr>${RFONT}</m:ctrlPr>`;

function runXml(text: string, sty?: string): string {
  const pr = sty === "cal" ? '<m:rPr><m:scr m:val="script"/><m:sty m:val="p"/></m:rPr>' :
    sty === "nor" ? "<m:rPr><m:nor/></m:rPr>" : sty ? `<m:rPr><m:sty m:val="${sty}"/></m:rPr>` : "";
  const sp = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : "";
  return `<m:r>${pr}${RFONT}<m:t${sp}>${esc(text)}</m:t></m:r>`;
}

function emit(nodes: MNode[]): string {
  let out = "";
  for (let i = 0; i < nodes.length; ) {
    const n = nodes[i];
    if (n.k === "x") {
      out += n.xml;
      i++;
      continue;
    }
    let text = n.c;
    let j = i + 1;
    while (j < nodes.length) {
      const m = nodes[j];
      if (m.k !== "ch" || m.sty !== n.sty) break;
      text += m.c;
      j++;
    }
    out += runXml(text, n.sty);
    i = j;
  }
  return out;
}

const wrapE = (tag: string, nodes: MNode[]) => `<m:${tag}>${emit(nodes)}</m:${tag}>`;
const xnode = (xml: string, extra: Partial<Extract<MNode, { k: "x" }>> = {}): MNode => ({ k: "x", xml, ...extra });

class LatexError extends Error {}
const fail = (msg: string): never => {
  throw new LatexError(msg);
};

class Parser {
  i = 0;
  private sizedDepth=0;
  constructor(private readonly s: string) {}

  private ws() {
    while (this.i < this.s.length && /\s/.test(this.s[this.i])) this.i++;
  }
  private peekCmd(): string | null {
    const m = /^\\([A-Za-z]+|.)/s.exec(this.s.slice(this.i));
    return m ? m[1] : null;
  }
  private atEnd() {
    return this.i >= this.s.length;
  }

  /** Sequence until `}` / `]` (when `bracket`) / `&` / `\\` / `\right` / `\middle` / `\end` / end of input. */
  seq(bracket = false, stop?: string, expected?:string): MNode[] {
    const out: MNode[] = [];
    for (;;) {
      this.ws();
      if (this.atEnd()) return out;
      const c = this.s[this.i];
      if (c === "}" || c === "&" || (bracket && c === "]")) return out;
      if (c === "\\") {
        const cmd = this.peekCmd();
        if (stop && cmd === stop) {
          if (!expected) return out; // Explicit bigl/bigr can delimit half-open intervals.
          const start=this.i;
          this.i+=stop.length+1;
          const next=this.readDelim();
          this.i=start;
          if(next===expected) return out;
          // Another opening delimiter starts a nested term. A mismatched
          // closing delimiter will fail the opening check in command().
        }
        if (cmd==="notag" || cmd==="nonumber") { this.i+=cmd.length+1; continue; }
        if (cmd === "\\" || cmd === "right" || cmd === "middle" || cmd === "end") return out;
      }
      if (!out.length && (c === "_" || c === "^")) out.push(...this.preScripts(true));
      else out.push(...this.term());
    }
  }

  /** One atom plus its trailing scripts. */
  term(): MNode[] {
    this.ws();
    let atom = this.atom();
    for (;;) {
      this.ws();
      const c = this.s[this.i];
      if (c === "'") {
        this.i++;
        atom = this.script(atom, undefined, [{ k: "ch", c: "′" }]);
      } else if (c === "^" || c === "_") {
        this.i++;
        const first = this.operand();
        this.ws();
        const c2 = this.s[this.i];
        let lo: MNode[] | undefined;
        let hi: MNode[] | undefined;
        if (c === "^") hi = first;
        else lo = first;
        if ((c === "^" && c2 === "_") || (c === "_" && c2 === "^")) {
          this.i++;
          const second = this.operand();
          if (c === "^") lo = second;
          else hi = second;
        }
        atom = this.script(atom, lo, hi);
      } else break;
    }
    return atom;
  }

  /** A script/argument: a `{group}` or a single atom. */
  operand(): MNode[] {
    this.ws();
    if (this.atEnd()) return fail("missing operand");
    if (this.s[this.i] === "{") return this.braced();
    if (this.s[this.i] === "\\") {
      const cmd = this.peekCmd();
      if (cmd && ["frac", "sqrt", "left", "begin"].includes(cmd)) return this.atom();
    }
    return this.atom();
  }

  braced(): MNode[] {
    if (this.s[this.i] !== "{") fail("expected {");
    this.i++;
    const inner = this.seq();
    this.ws();
    if (this.s[this.i] !== "}") fail("unbalanced {");
    this.i++;
    return inner;
  }

  /** Apply scripts to `base`, converting n-ary operators / limit functions / pre-scripts as needed. */
  private script(base: MNode[], lo?: MNode[], hi?: MNode[]): MNode[] {
    const last = base[base.length - 1];
    if (base.length === 1 && last.k === "x" && last.nary) {
      return [xnode(last.xml.replace("<!--SUB-->", lo ? emit(lo) : "").replace("<!--SUP-->", hi ? emit(hi) : ""), { nary: true })];
    }
    const sp = (tag: string, parts: string) => xnode(`<m:${tag}><m:${tag}Pr>${CTRL}</m:${tag}Pr>${parts}</m:${tag}>`);
    const e = wrapE("e", base);
    if (lo && hi) return [sp("sSubSup", `${e}${wrapE("sub", lo)}${wrapE("sup", hi)}`)];
    if (hi) return [sp("sSup", `${e}${wrapE("sup", hi)}`)];
    return [sp("sSub", `${e}${wrapE("sub", lo!)}`)];
  }

  /** Operand of a function/n-ary operator: next group or term; empty before a closing token or relation. */
  private tail(): MNode[] {
    this.ws();
    const c = this.s[this.i];
    if (this.atEnd() || /[}&\]=+\-,)<>]/.test(c ?? "")) return [];
    if (c === "\\") {
      const cmd = this.peekCmd();
      if (cmd === "\\" || cmd === "right" || cmd === "middle" || cmd === "end") return [];
    }
    if (c === "{") {
      const g = this.braced();
      return g;
    }
    return this.term();
  }

  atom(): MNode[] {
    this.ws();
    if (this.atEnd()) return fail("unexpected end");
    const c = this.s[this.i];
    if (c === "{") {
      const g = this.braced();
      this.ws();
      if (g.length === 0 && /[_^]/.test(this.s[this.i] ?? "")) return this.preScripts();
      // A group is transparent; keep it as a single x-node when it has several parts so scripts apply to all of it.
      if (g.length > 1) return [xnode(emit(g))];
      return g;
    }
    if (c === "\\") return this.command();
    this.i++;
    if (c === "^" || c === "_" || c === "}" || c === "]" && false) return fail("unexpected " + c);
    if (c === "~") return [{ k: "ch", c: "\u00a0" }];
    if (c === "-") return [{ k: "ch", c: "−" }];
    return [{ k: "ch", c }];
  }

  private preScripts(requireBase=false): MNode[] {
    let lo: MNode[] | undefined;
    let hi: MNode[] | undefined;
    for (let n = 0; n < 2; n++) {
      this.ws();
      const c = this.s[this.i];
      if (c === "_") {
        this.i++;
        if (lo) fail("double prescript");
        lo = this.operand();
      } else if (c === "^") {
        this.i++;
        if (hi) fail("double prescript");
        hi = this.operand();
      }
    }
    const e = this.tail();
    // An empty OMML base displays a placeholder in Word. Use an invisible base
    // only for a complete standalone subscript, never for a malformed operand.
    if(!e.length && lo?.length && !hi && this.atEnd() && /^\s*_/.test(this.s))
      return this.script([{k:"ch",c:"\u200b"}],lo);
    if (requireBase && (!e.length || (!lo?.length && !hi?.length))) fail("missing prescript base");
    return [xnode(`<m:sPre><m:sPrePr>${CTRL}</m:sPrePr>${wrapE("sub", lo ?? [])}${wrapE("sup", hi ?? [])}${wrapE("e", e)}</m:sPre>`)];
  }

  private expectChar(ch: string) {
    this.ws();
    if (this.s[this.i] !== ch) fail("expected " + ch);
    this.i++;
  }

  private readDelim(): string {
    this.ws();
    const m = /^(\\[A-Za-z]+|\\.|.)/s.exec(this.s.slice(this.i));
    if (!m) return fail("delimiter");
    this.i += m[1].length;
    const d = DELIMS[m[1]];
    if (d === undefined) return fail("delimiter " + m[1]);
    return d;
  }

  private rawGroupText(): string {
    this.ws();
    if (this.s[this.i] !== "{") fail("expected {");
    let depth = 0;
    const start = this.i + 1;
    for (; this.i < this.s.length; this.i++) {
      if (this.s[this.i] === "\\") this.i++;
      else if (this.s[this.i] === "{") depth++;
      else if (this.s[this.i] === "}" && --depth === 0) break;
    }
    if (this.i >= this.s.length) fail("unbalanced {");
    const t = this.s.slice(start, this.i);
    this.i++;
    return t;
  }

  private styled(sty: "p" | "b" | "bi" | "nor", raw: boolean): MNode[] {
    if (raw) {
      const t = this.rawGroupText()
        .replace(/\\([{}$%&#_])/g, "$1")
        .replace(/\\ /g, " ");
      if (/\\/.test(t)) fail("command inside \\text");
      return Array.from(t, (c) => ({ k: "ch", c, sty }) as MNode);
    }
    const inner = this.operand();
    return inner.map((n) => (n.k === "ch" ? { ...n, sty } : n));
  }

  /** Rows of cells until `\end{env}`. */
  private rows(env: string): MNode[][][] {
    const rows: MNode[][][] = [[]];
    for (;;) {
      const cell = this.seq();
      rows[rows.length - 1].push(cell);
      this.ws();
      if (this.s[this.i] === "&") {
        this.i++;
        continue;
      }
      if (this.peekCmd() === "\\") {
        this.i += 2;
        rows.push([]);
        continue;
      }
      if (this.peekCmd() === "end") {
        this.i += 4;
        const name = this.rawGroupText();
        if (name !== env) fail("mismatched environment");
        break;
      }
      fail("unterminated environment");
    }
    // trailing `\\`
    const last = rows[rows.length - 1];
    if (rows.length > 1 && last.length === 1 && last[0].length === 0) rows.pop();
    return rows;
  }

  private matrixXml(rows: MNode[][][],spec=""): string {
    const cols = Math.max(...rows.map((r) => r.length));
    const mr = rows.map((r) => `<m:mr>${r.map((c) => wrapE("e", c)).join("")}${"<m:e/>".repeat(cols - r.length)}</m:mr>`).join("");
    const align={l:"left",c:"center",r:"right"};
    const columns=/[lr]/.test(spec) ? "<m:mcs>"+Array.from(spec,c=>
      '<m:mc><m:mcPr><m:count m:val="1"/><m:mcJc m:val="'+align[c as keyof typeof align]+'"/></m:mcPr></m:mc>'
    ).join("")+"</m:mcs>" : "";
    return `<m:m><m:mPr>${columns}${CTRL}</m:mPr>${mr}</m:m>`;
  }

  private delimXml(beg: string, end: string, es: MNode[][], sep?: string): string {
    const pr =
      `<m:dPr><m:begChr m:val="${esc(beg)}"/>${sep !== undefined ? `<m:sepChr m:val="${esc(sep)}"/>` : ""}` +
      `<m:endChr m:val="${esc(end)}"/>${CTRL}</m:dPr>`;
    return `<m:d>${pr}${es.map((e) => wrapE("e", e)).join("")}</m:d>`;
  }

  private command(): MNode[] {
    const m = /^\\([A-Za-z]+|.)/s.exec(this.s.slice(this.i));
    if (!m) return fail("bad command");
    const name = m[1];
    this.i += m[0].length;
    if (Object.hasOwn(BARS,name)) return [{ k:"ch", c:BARS[name] }];
    if (name === "not") {
      this.ws();
      const cmd=this.peekCmd();
      const negated=NEGATED.get(cmd ? SYMBOLS[cmd] : this.s[this.i]);
      if (!negated) return fail("unsupported negation");
      this.i+=cmd ? cmd.length+1 : 1;
      return [{k:"ch", c:negated}];
    }
    if (Object.hasOwn(SPACES,name)) return SPACES[name] ? [{ k: "ch", c: SPACES[name] }] : [];
    if (/^[{}$%&#_]$/.test(name)) return [{ k: "ch", c: name }];
    if (name === "|") return [{ k: "ch", c: "‖" }];

    if (["lbrace","rbrace","lbrack","rbrack"].includes(name)) return [{k:"ch",c:DELIMS["\\"+name]}];
    if (/^(?:big|Big|bigg|Bigg)l?$/.test(name)) {
      // Word sizes paired delimiters to their contents. Leave unpaired sizes to MathJax.
      const beg=this.readDelim();
      const close=name.replace(/l$/,"r");
      const expected=close===name ? SIZED_PAIRS.get(beg) : undefined;
      if(close===name && !expected) return fail("ambiguous opening delimiter");
      // Do not exhaust the JS stack on a long sequence of unclosed openers.
      if(++this.sizedDepth>64) return fail("delimiter nesting");
      const inner=this.seq(false,close,expected);
      this.sizedDepth--;
      if (this.peekCmd()!==close || !inner.length) return fail("unpaired delimiter");
      this.i+=close.length+1;
      return [xnode(this.delimXml(beg,this.readDelim(),[inner]))];
    }
    if (/^(?:[bB]ra(?:ket)?|[kK]et)$/.test(name)) {
      const arg=this.operand();
      if (!arg.length) return fail("empty Dirac argument");
      const kind=name.toLowerCase();
      const parts:MNode[][]=[[]];
      for(const node of arg){
        if(kind==="braket" && node.k==="ch" && node.c==="|") parts.push([]);
        else parts[parts.length-1].push(node);
      }
      if(parts.some(part=>!part.length)) return fail("ambiguous Dirac separator");
      return [xnode(this.delimXml(kind==="ket"?"|":"⟨",kind==="bra"?"|":"⟩",parts,parts.length>1?"|":undefined))];
    }
    if(name==="comm"){
      this.ws();
      const a=this.braced();
      this.ws();
      const b=this.braced();
      if(!a.length || !b.length) return fail("empty commutator");
      return [xnode(this.delimXml("[","]",[[...a,{k:"ch",c:","},...b]]))];
    }
    if (Object.hasOwn(SYMBOLS,name)) return [{ k: "ch", c: SYMBOLS[name] }];
    if (Object.hasOwn(NARY,name)) {
      const chr = NARY[name];
      let loc = INT_LIKE.has(chr) ? "subSup" : "undOvr";
      for (;;) {
        this.ws();
        const nx = /^\\(limits|nolimits)(?![A-Za-z])/.exec(this.s.slice(this.i));
        if (!nx) break;
        this.i += nx[0].length;
        loc = nx[1] === "limits" ? "undOvr" : "subSup";
      }
      // Scripts are applied by term(): placeholders, then the operand follows.
      let lo: MNode[] | undefined;
      let hi: MNode[] | undefined;
      for (let n = 0; n < 2; n++) {
        this.ws();
        const c = this.s[this.i];
        if (c === "_" && !lo) {
          this.i++;
          lo = this.operand();
        } else if (c === "^" && !hi) {
          this.i++;
          hi = this.operand();
        }
      }
      const e = this.tail();
      const locXml = `<m:limLoc m:val="${loc}"/>`;
      const pr =
        `<m:naryPr><m:chr m:val="${chr}"/>${locXml}${lo ? "" : '<m:subHide m:val="1"/>'}${hi ? "" : '<m:supHide m:val="1"/>'}${CTRL}</m:naryPr>`;
      return [xnode(`<m:nary>${pr}${wrapE("sub", lo ?? [])}${wrapE("sup", hi ?? [])}${wrapE("e", e)}</m:nary>`)];
    }
    if (FUNC_NAMES.has(name) || name === "operatorname" || name==="tr" || name==="Tr") {
      let fname: string;
      if (name === "operatorname") fname = this.rawGroupText();
      else fname = name;
      if (!/^[A-Za-z]+$/.test(fname)) fail("operatorname");
      const fnameXml = runXml(fname, "p");
      if (LIMIT_FUNCS.has(fname) && /^\s*_/.test(this.s.slice(this.i))) {
        this.ws();
        this.i++;
        const lim = this.operand();
        const ll = `<m:limLow><m:limLowPr>${CTRL}</m:limLowPr><m:e>${fnameXml}</m:e>${wrapE("lim", lim)}</m:limLow>`;
        const e = this.tail();
        return [xnode(`<m:func><m:funcPr>${CTRL}</m:funcPr><m:fName>${ll}</m:fName>${wrapE("e", e)}</m:func>`)];
      }
      let fn = fnameXml;
      this.ws();
      const sc = this.s[this.i];
      if (sc === "^" || sc === "_") {
        let lo: MNode[] | undefined;
        let hi: MNode[] | undefined;
        for (let n = 0; n < 2; n++) {
          this.ws();
          const c = this.s[this.i];
          if (c === "_" && !lo) {
            this.i++;
            lo = this.operand();
          } else if (c === "^" && !hi) {
            this.i++;
            hi = this.operand();
          }
        }
        const tag = lo && hi ? "sSubSup" : hi ? "sSup" : "sSub";
        fn =
          `<m:${tag}><m:${tag}Pr>${CTRL}</m:${tag}Pr><m:e>${fnameXml}</m:e>` +
          `${lo ? wrapE("sub", lo) : ""}${hi ? wrapE("sup", hi) : ""}</m:${tag}>`;
      }
      const e = this.tail();
      return [xnode(`<m:func><m:funcPr>${CTRL}</m:funcPr><m:fName>${fn}</m:fName>${wrapE("e", e)}</m:func>`)];
    }
    switch (name) {
      case "cancel":
      case "bcancel":
      case "xcancel": {
        const borders = "<m:hideTop/><m:hideBot/><m:hideLeft/><m:hideRight/>";
        const rising = name === "bcancel" ? "" : "<m:strikeBLTR/>";
        const falling = name === "cancel" ? "" : "<m:strikeTLBR/>";
        const props = borders + falling + rising + CTRL;
        return [xnode(`<m:borderBox><m:borderBoxPr>${props}</m:borderBoxPr>${wrapE("e", this.operand())}</m:borderBox>`)];
      }
      case "frac":
      case "dfrac":
      case "tfrac": {
        const a = this.operand();
        const b = this.operand();
        return [xnode(`<m:f><m:fPr>${CTRL}</m:fPr>${wrapE("num", a)}${wrapE("den", b)}</m:f>`)];
      }
      case "binom":
      case "dbinom":
      case "tbinom": {
        const a = this.operand();
        const b = this.operand();
        const f = `<m:f><m:fPr><m:type m:val="noBar"/>${CTRL}</m:fPr>${wrapE("num", a)}${wrapE("den", b)}</m:f>`;
        return [xnode(this.delimXml("(", ")", [[xnode(f)]]))];
      }
      case "sqrt": {
        this.ws();
        let deg: MNode[] | undefined;
        if (this.s[this.i] === "[") {
          this.i++;
          deg = this.seq(true);
          this.expectChar("]");
        }
        const e = this.operand();
        const pr = `<m:radPr>${deg ? "" : '<m:degHide m:val="1"/>'}${CTRL}</m:radPr>`;
        return [xnode(`<m:rad>${pr}${wrapE("deg", deg ?? [])}${wrapE("e", e)}</m:rad>`)];
      }
      case "left": {
        const beg = this.readDelim();
        const es: MNode[][] = [];
        let sep: string | undefined;
        for (;;) {
          es.push(this.seq());
          this.ws();
          const cmd = this.peekCmd();
          if (cmd === "middle") {
            this.i += 7;
            const s = this.readDelim();
            if (sep !== undefined && sep !== s) fail("mixed separators");
            sep = s;
            continue;
          }
          if (cmd === "right") {
            this.i += 6;
            break;
          }
          fail("unterminated \\left");
        }
        const end = this.readDelim();
        return [xnode(this.delimXml(beg, end, es, sep))];
      }
      case "begin": {
        const env = this.rawGroupText();
        const delims: Record<string, [string, string]> = {
          pmatrix: ["(", ")"], bmatrix: ["[", "]"], Bmatrix: ["{", "}"], vmatrix: ["|", "|"], Vmatrix: ["‖", "‖"],
        };
        if(env==="array") {
          const spec=this.rawGroupText().replace(/\s/g,"");
          if(!/^[lcr]{1,63}(?:\|[lcr]{1,63})?$/.test(spec)) return fail("array layout");
          const rows=this.rows(env), divider=spec.indexOf("|");
          if(rows.some(r=>r.length!==spec.replace("|","").length)) return fail("array width");
          if(divider<0) return [xnode(this.matrixXml(rows,spec))];
          // Each side has independent row heights. Fractions/scripts could
          // silently misalign the rows, so keep those arrays as images.
          if(rows.some(row=>row.some(cell=>!cell.length || cell.some(n=>n.k!=="ch" || !/^[a-zA-Z0-9+−=]$/.test(n.c)))))
            return fail("variable height array");
          const sides=[rows.map(r=>r.slice(0,divider)),rows.map(r=>r.slice(divider))];
          return [xnode(this.delimXml("","",sides.map((side,i)=>[xnode(this.matrixXml(side,spec.split("|")[i]))]),"|"))];
        }
        if (env === "matrix" || env in delims) {
          const mx = this.matrixXml(this.rows(env));
          if (env === "matrix") return [xnode(mx)];
          return [xnode(this.delimXml(delims[env][0], delims[env][1], [[xnode(mx)]]))];
        }
        if (env === "aligned" || env === "align" || env === "align*" || env === "gathered" || env === "cases") {
          const rows = this.rows(env);
          const cells = rows.map((r) => {
            // Cells of one row are joined with an alignment point (`&`), as Word does.
            const out: MNode[] = [];
            r.forEach((c, n) => {
              if (n) out.push({ k: "ch", c: "&" });
              out.push(...c);
            });
            return out;
          });
          const arr = `<m:eqArr><m:eqArrPr>${CTRL}</m:eqArrPr>${cells.map((c) => wrapE("e", c)).join("")}</m:eqArr>`;
          return [xnode(env === "cases" ? this.delimXml("{", "", [[xnode(arr)]]) : arr)];
        }
        return fail("environment " + env);
      }
      case "text":
      case "textrm":
      case "mbox":
      case "hbox":
        return this.styled("nor", true);
      case "mathrm":
        return this.styled("p", false);
      case "mathbf":
        return this.styled("b", false);
      case "boldsymbol":
      case "bm":
        return this.styled("bi", false);
      case "mathcal": {
        const letters=this.operand();
        return letters.map(n=>{
          if (n.k!=="ch" || n.sty || !/^[A-Z]$/.test(n.c)) return fail("unsupported calligraphic operand");
          return {...n,sty:"cal"};
        });
      }
      case "mathbb": {
        const g = this.operand();
        return g.map((n) => (n.k === "ch" && BB[n.c] ? { ...n, c: BB[n.c] } : n));
      }
      case "overline":
      case "underline": {
        const e = this.operand();
        const pos = name === "overline" ? "top" : "bot";
        return [xnode(`<m:bar><m:barPr><m:pos m:val="${pos}"/>${CTRL}</m:barPr>${wrapE("e", e)}</m:bar>`)];
      }
      case "overbrace":
      case "underbrace": {
        const e = this.operand();
        const chr = name === "overbrace" ? "⏞" : "⏟";
        const pos = name === "overbrace" ? "top" : "bot";
        return [xnode(`<m:groupChr><m:groupChrPr><m:chr m:val="${chr}"/><m:pos m:val="${pos}"/>${CTRL}</m:groupChrPr>${wrapE("e", e)}</m:groupChr>`)];
      }
      case "stackrel":
      case "overset":
      case "underset": {
        const lim = this.operand();
        const e = this.operand();
        const tag = name === "underset" ? "limLow" : "limUpp";
        return [xnode(`<m:${tag}><m:${tag}Pr>${CTRL}</m:${tag}Pr>${wrapE("e", e)}${wrapE("lim", lim)}</m:${tag}>`)];
      }
      case "limits":
      case "nolimits":
        return [];
    }
    const accent=name==="widehat" ? "hat" : name==="widetilde" ? "tilde" : name;
    if (Object.hasOwn(ACCENTS,accent)) {
      const e = this.operand();
      return [xnode(`<m:acc><m:accPr><m:chr m:val="${ACCENTS[accent]}"/>${CTRL}</m:accPr>${wrapE("e", e)}</m:acc>`)];
    }
    return fail("command \\" + name);
  }
}

/** LaTeX -> OMML (`<m:oMath>` / `<m:oMathPara>` markup without namespace declarations), or null if unsupported. */
export function latexToOmml(latex: string, display = false): string | null {
  try {
    // Consume escaped pairs first: \\% starts a comment, \% is a percent sign.
    if(latex.includes("%")) latex=latex.replace(/\\[^\r\n]|%[^\r\n]*/g,token=>token[0]==="%"?"":token);
    const p = new Parser(latex);
    const nodes = p.seq();
    p.i < latex.length && /\S/.test(latex.slice(p.i)) && fail("trailing input");
    if (!nodes.length) return null;
    const body = `<m:oMath>${emit(nodes)}</m:oMath>`;
    return display ? `<m:oMathPara>${body}</m:oMathPara>` : body;
  } catch (e) {
    if (e instanceof LatexError) return null;
    throw e;
  }
}
