export const OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
export const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

// ---------------------------------------------------------------------------------------------------------------
// Symbol tables

const GREEK: Record<string, string> = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ϵ", varepsilon: "ε", zeta: "ζ", eta: "η", theta: "θ",
  vartheta: "ϑ", iota: "ι", kappa: "κ", lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", pi: "π", varpi: "ϖ", rho: "ρ",
  varrho: "ϱ", sigma: "σ", varsigma: "ς", tau: "τ", upsilon: "υ", phi: "ϕ", varphi: "φ", chi: "χ", psi: "ψ",
  omega: "ω", Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π", Sigma: "Σ", Upsilon: "Υ",
  Phi: "Φ", Psi: "Ψ", Omega: "Ω",
};

export const SYMBOLS: Record<string, string> = {
  ...GREEK,
  times: "×", cdot: "⋅", pm: "±", mp: "∓", div: "÷", ast: "∗", star: "⋆", circ: "∘", bullet: "∙", oplus: "⊕",
  otimes: "⊗", leq: "≤", le: "≤", geq: "≥", ge: "≥", neq: "≠", ne: "≠", approx: "≈", equiv: "≡", sim: "∼",
  simeq: "≃", cong: "≅", propto: "∝", ll: "≪", gg: "≫", infty: "∞", partial: "∂", nabla: "∇", ell: "ℓ", hbar: "ℏ",
  Re: "ℜ", Im: "ℑ", aleph: "ℵ", emptyset: "∅", varnothing: "∅", to: "→", rightarrow: "→", leftarrow: "←",
  leftrightarrow: "↔", Rightarrow: "⇒", Leftarrow: "⇐", Leftrightarrow: "⇔", implies: "⟹", iff: "⟺",
  mapsto: "↦", uparrow: "↑", downarrow: "↓", in: "∈", notin: "∉", ni: "∋", subset: "⊂", supset: "⊃",
  subseteq: "⊆", supseteq: "⊇", cup: "∪", cap: "∩", setminus: "∖", forall: "∀", exists: "∃", neg: "¬", lnot: "¬",
  land: "∧", wedge: "∧", lor: "∨", vee: "∨", perp: "⊥", parallel: "∥", angle: "∠", triangle: "△", ldots: "…",
  dots: "…", cdots: "⋯", vdots: "⋮", ddots: "⋱", prime: "′", therefore: "∴", because: "∵", degree: "°",
  vdash: "⊢", dashv: "⊣", vDash: "⊨", models: "⊨", Vdash: "⊩", Vvdash: "⊪",
  nvdash: "⊬", nvDash: "⊭", nVdash: "⊮",
  ulcorner: "⌜", urcorner: "⌝", llcorner: "⌞", lrcorner: "⌟",
  nequiv: "≢", nsubseteq: "⊈", nsupseteq: "⊉", nmid: "∤", nparallel: "∦", nleq: "≰", ngeq: "≱",
  nless: "≮", ngtr: "≯", nsim: "≁", ncong: "≇", nexists: "∄",
  langle:"⟨", rangle:"⟩", lang:"⟨", rang:"⟩", lfloor:"⌊", rfloor:"⌋", lceil:"⌈", rceil:"⌉",
  dagger:"†", ddagger:"‡", top:"⊤", bot:"⊥", intercal:"⊺", odot:"⊙", imath:"ı", wp:"℘", backslash:"\\",
  longrightarrow:"⟶", longmapsto:"⟼", hookrightarrow:"↪", rightleftharpoons:"⇌", nearrow:"↗",
  geqslant:"⩾", leqslant:"⩽", lesssim:"≲", gtrsim:"≳", prec:"≺", preceq:"⪯", succeq:"⪰",
  triangleq:"≜", coloneqq:"≔", doteq:"≐", blacksquare:"■", checkmark:"✓",
  subsetneq:"⊊", supsetneq:"⊋", subsetneqq:"⫋", supsetneqq:"⫌", subseteqq:"⫅", supseteqq:"⫆",
  sqsubset:"⊏", sqsupset:"⊐", sqsubseteq:"⊑", sqsupseteq:"⊒", sqcup:"⊔", sqcap:"⊓", uplus:"⊎",
  smallsetminus:"∖", owns:"∋", notni:"∌", ominus:"⊖", oslash:"⊘", multimap:"⊸",
  gets:"←", longleftarrow:"⟵", longleftrightarrow:"⟷", Longrightarrow:"⟹", Longleftarrow:"⟸",
  Longleftrightarrow:"⟺", impliedby:"⟸", hookleftarrow:"↩", leftrightharpoons:"⇋",
  nleftarrow:"↚", nrightarrow:"↛", nleftrightarrow:"↮", nLeftarrow:"⇍", nRightarrow:"⇏", nLeftrightarrow:"⇎",
  twoheadrightarrow:"↠", twoheadleftarrow:"↞", rightarrowtail:"↣", leftarrowtail:"↢",
  updownarrow:"↕", Uparrow:"⇑", Downarrow:"⇓", Updownarrow:"⇕", nwarrow:"↖", searrow:"↘", swarrow:"↙",
  Box: "□", square:"□", mid: "∣", sharp: "♯", flat: "♭",
};

// Only combine relations with a known single-character negation.
export const NEGATED = new Map(Object.entries({
  "→":"↛", "←":"↚", "↔":"↮", "⇒":"⇏", "⇐":"⇍", "⇔":"⇎", "∋":"∌",
  "⊢":"⊬", "⊨":"⊭", "⊩":"⊮",
  "∈":"∉", "=":"≠", "≡":"≢", "⊆":"⊈", "⊇":"⊉", "∣":"∤", "∥":"∦",
  "≤":"≰", "≥":"≱", "<":"≮", ">":"≯", "∼":"≁", "≅":"≇", "∃":"∄",
}));
export const BARS:Record<string,string>={vert:"|",lvert:"|",rvert:"|",Vert:"‖",lVert:"‖",rVert:"‖"};

export const NARY: Record<string, string> = {
  sum: "∑", prod: "∏", coprod: "∐", int: "∫", iint: "∬", iiint: "∭", oint: "∮", oiint: "∯", bigcup: "⋃",
  bigcap: "⋂", bigvee: "⋁", bigwedge: "⋀", bigoplus: "⨁", bigotimes: "⨂",
};
export const INT_LIKE = new Set(["∫", "∬", "∭", "∮", "∯", "∰"]);

export const FUNC_NAMES = new Set([
  "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "coth", "log",
  "ln", "lg", "exp", "det", "dim", "gcd", "deg", "ker", "hom", "arg", "Pr", "lim", "max", "min", "sup", "inf",
  "limsup", "liminf",
]);
export const LIMIT_FUNCS = new Set(["lim", "max", "min", "sup", "inf", "limsup", "liminf"]);

export const ACCENTS: Record<string, string> = {
  hat: "̂", tilde: "̃", bar: "̅", dot: "̇", ddot: "̈", vec: "⃗", check: "̌",
  breve: "̆", acute: "́", grave: "̀",
};
// Other characters seen for the same accents.
export const ACCENT_ALIASES: Record<string, string> = {
  "̄": "̅", "ˆ": "̂", "^": "̂", "~": "̃", "˜": "̃", "→": "⃗",
  "¯": "̅", "´": "́", "`": "̀", "˙": "̇", "¨": "̈", "ˇ": "̌",
};

export const SPACES: Record<string, string> = {
  ",": " ", ";": " ", ":": " ", " ": " ", quad: " ", qquad: "  ", "!": "",
};

export const DELIMS: Record<string, string> = {
  "(": "(", ")": ")", "[": "[", "]": "]", "|": "|", "\\{": "{", "\\}": "}", "\\|": "‖", "\\langle": "⟨",
  "\\rangle": "⟩", "\\lfloor": "⌊", "\\rfloor": "⌋", "\\lceil": "⌈", "\\rceil": "⌉", ...Object.fromEntries(Object.entries(BARS).map(([name,char])=>["\\"+name,char])),
  "\\ulcorner":"⌜", "\\urcorner":"⌝", "\\llcorner":"⌞", "\\lrcorner":"⌟",
  "\\lang":"⟨", "\\rang":"⟩", "\\lbrack":"[", "\\rbrack":"]",
  ".": "", "<": "⟨", ">": "⟩", "/": "/", "\\lbrace": "{", "\\rbrace": "}",
};
export const SIZED_PAIRS=new Map([
  ["(",")"],["[","]"],["{","}"],["⟨","⟩"],["⌊","⌋"],["⌈","⌉"],
  ["⌜","⌝"],["⌞","⌟"],["|","|"],["‖","‖"],
]);
export const DELIM_TO_LATEX: Record<string, string> = {
  "(": "(", ")": ")", "[": "[", "]": "]", "|": "|", "{": "\\{", "}": "\\}", "‖": "\\|", "⟨": "\\langle",
  "⌜":"\\ulcorner", "⌝":"\\urcorner", "⌞":"\\llcorner", "⌟":"\\lrcorner",
  "⟩": "\\rangle", "⌊": "\\lfloor", "⌋": "\\rfloor", "⌈": "\\lceil", "⌉": "\\rceil", "": ".", "/": "/",
};

export const BB: Record<string, string> = { R: "ℝ", N: "ℕ", Z: "ℤ", Q: "ℚ", C: "ℂ", P: "ℙ", H: "ℍ" };
export const BB_REV = Object.fromEntries(Object.entries(BB).map(([k, v]) => [v, k]));

const reverse = (o: Record<string, string>) => {
  const r = new Map<string, string>();
  for (const [k, v] of Object.entries(o)) if (v && !r.has(v)) r.set(v, k);
  return r;
};
export const SYMBOL_REV = reverse(SYMBOLS);
export const NARY_REV = reverse(NARY);
export const ACCENT_REV = reverse(ACCENTS);

/** Package namespaces declared when (re)inserting stored OMML fragments. */
export const OMML_PKG_NAMESPACES =
  `xmlns:m="${OMML_NS}" xmlns:w="${W_NS}" ` +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
