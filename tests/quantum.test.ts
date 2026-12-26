import {expect,it} from "vitest";
import {latexToOmml,ommlSignature,ommlToLatex} from "../src/convert/math";
import {renderMathSvg} from "../src/convert/math-svg";
import {renderNativeRich} from "../src/body/native-rich";
import {checkNote} from "../src/body/preflight";

const r=String.raw;
const symbols="langle rangle lfloor rfloor lceil rceil dagger ddagger top bot intercal odot longrightarrow longmapsto hookrightarrow rightleftharpoons nearrow geqslant leqslant lesssim gtrsim prec preceq succeq triangleq coloneqq doteq square blacksquare checkmark backslash imath wp".split(" ");
const examples=[
  ...symbols.map(name=>"\\"+name),
  r`|\psi\rangle`,r`\langle\phi|\psi\rangle`,r`U^\dagger U=I`,r`A^\top`,
  r`\bra{\phi}`,r`\ket{\psi}`,r`\braket{\phi|\psi}`,r`\Braket{\phi|H|\psi}`,r`\Ket{\frac{a}{b}}`,
  r`\comm{H}{\rho}`,r`\Tr A`,r`\tr B`,r`\widehat{H}`,r`\widetilde{\rho}`,r`\lang x\rang`,
  r`\big(x\big)`,r`\Bigl[x\Bigr]`,r`\biggl\langle x\biggr\rangle`,r`\Bigg|x\Bigg|`,
  r`i\hbar\frac{\partial}{\partial t}|\psi(t)\rangle=\hat{H}|\psi(t)\rangle`,
  r`\rho=\sum_i p_i|\psi_i\rangle\langle\psi_i|`,
  r`\mathcal{E}(\rho)=\sum_k E_k\rho E_k^\dagger`,
  r`\frac{\partial\langle H\rangle}{\partial\theta}=\frac{1}{2}\left[\langle H\rangle_{\theta+\pi/2}-\langle H\rangle_{\theta-\pi/2}\right]`,
  r`k(x,x')=|\langle\phi(x')|\phi(x)\rangle|^2`,
  r`\frac{d\rho}{dt}=-\frac{i}{\hbar}[H,\rho]+\sum_k\left(L_k\rho L_k^\dagger-\frac{1}{2}\{L_k^\dagger L_k,\rho\}\right)`
];
it.each(examples)("preserves OMML structure for %s",source=>{
  const xml=latexToOmml(source);
  expect(xml).toBeTruthy();
  const back=ommlToLatex(xml!)?.latex;
  expect(back).toBeTruthy();
  const again=latexToOmml(back!);
  expect(again).toBeTruthy();
  expect(ommlSignature(again!)).toEqual(ommlSignature(xml!));
});
it("keeps ordinary brackets and avoids incomplete pairs",()=>{
  expect(ommlToLatex(latexToOmml(r`[H,\rho]`)!)?.latex).toBe(r`[H,\rho]`);
  for(const tex of [r`\bigl(x`, r`\comm{x}`,r`\comm{}{H}`,r`\Braket{x||y}`,r`x=1\tag{1}`]) expect(latexToOmml(tex)).toBeNull();
});
it("preserves all equation numbers in one fixed-size image",()=>{
  for(const tex of [r`x=1\tag{1}`,r`\begin{align}x&=1\tag{1}\\y&=2\tag{22}\end{align}`]){
    const svg=renderMathSvg(tex,true);
    expect(svg.querySelector("svg")).toBeNull();
    const [body,labels]=Array.from(svg.firstElementChild!.children);
    expect(body.querySelectorAll("path").length).toBeGreaterThan(1);
    expect(labels.querySelectorAll("path")).toHaveLength(tex.startsWith("x")?3:7);
    expect(labels.getAttribute("transform")).toContain("matrix(1 0 0 -1 0 0)");
    expect(Number(svg.getAttribute("viewBox")!.split(" ")[2])).toBeGreaterThan(3000);
  }
});
it.each(["notag","nonumber"])("keeps unnumbered %s rows in both modes",name=>{
  const tex="x=1\\"+name;
  expect(latexToOmml(tex)).toEqual(latexToOmml("x=1"));
  expect(renderMathSvg(tex,true).getAttribute("viewBox")).toBeTruthy();
});
it("warns at original offsets and keeps repeated failures as inert text",async()=>{
  const bad=r`$\unknownOiw{<img src=x>&_a}$`;
  const source="---\nname: x\n---\n%%skip%%\n"+("ok $x$ "+bad+"\n").repeat(26)+"%%more%%\n$$\\unknownOiw{z}$$";
  const {html,objects,warnings,sidecar}=await renderNativeRich(source,"hybrid",{sizePt:11,color:"#000000"},undefined,checkNote(source).scan);
  expect(objects).toHaveLength(26);
  expect(warnings.map(w=>source.slice(w.from,w.to))).toEqual([...Array(26).fill(bad),"$$\\unknownOiw{z}$$"]);
  expect(sidecar).toBe("");
  const doc=new DOMParser().parseFromString(html,"text/html");
  expect(doc.querySelector("img")).toBeNull();
  expect(doc.body.textContent?.split(bad)).toHaveLength(27);
  expect(doc.querySelectorAll("span")).toHaveLength(27);
});

it("keeps explicit aliases available for image-only output",()=>{
  for(const tex of [r`\comm{H}{\rho}`,r`\lang x\rang`,r`\tr A+\Tr B`]){
    expect(renderMathSvg(tex,false).querySelectorAll("path").length).toBeGreaterThan(1);
  }
});

it.each(["big","Big","bigg","Bigg"])("pairs nested unqualified %s delimiters",size=>{
 const b="\\"+size;
 const nested=b+"( a "+b+"( b "+b+") c "+b+")";
 expect(latexToOmml(nested)).toBe(latexToOmml(r`\left( a \left( b \right) c \right)`));
 expect(latexToOmml(b+"[ "+b+"|x"+b+"| "+b+"]")).toBe(latexToOmml(r`\left[ \left|x\right| \right]`));
 for(const pair of [")(","(]","((","|)","]["])
   expect(latexToOmml(b+pair[0]+" x "+b+pair[1])).toBeNull();
 expect(latexToOmml(b+"l[ x "+b+"r)")).toBeTruthy();
});

it("rejects extremely deep runs of opening delimiters without overflowing",()=>{
 expect(latexToOmml("\\big(".repeat(5000))).toBeNull();
});
