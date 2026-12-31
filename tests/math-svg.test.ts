import {expect,it} from 'vitest';
import {renderMathSvg,safeMathSvg} from '../src/convert/math-svg';
it('keeps boxed and cancellation geometry with direct TeX input',()=>{
 for(const latex of [String.raw`\boxed{x}`,String.raw`\cancel{x}`]){
  const svg=renderMathSvg(latex,true);
  expect(svg.querySelector('rect,line')).not.toBeNull();
 }
});
it('draws the built-in MathJax TeX glyphs as self-contained paths',()=>{
 const svg=renderMathSvg(String.raw`x^2+\pi`,false);
 expect(svg.querySelectorAll('path').length).toBeGreaterThan(2);
 expect(svg.querySelector('foreignObject,image,use,script,style')).toBeNull();
 expect(svg.getAttribute('viewBox')).toMatch(/^-?\d/);
 expect(svg.querySelector('[href],[onload]')).toBeNull();
});
it('keeps literal markup text and drops active content and external resources',()=>{
 const svg=safeMathSvg('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 20" onload="bad()"><script>bad()</script><image href="https://bad"/><foreignObject><div>bad</div></foreignObject><g style="background:url(https://bad)" fill="url(https://bad)"><path d="M0 0L1 1" onclick="bad()"/><text>&lt;img src=x&gt;</text></g></svg>');
 expect(svg.querySelector('script,image,foreignObject,div,[onload],[onclick],[href],[style],[fill]')).toBeNull();
 expect(svg.querySelector('path')!.getAttribute('d')).toBe('M0 0L1 1');
 expect(svg.querySelector('text')!.textContent).toBe('<img src=x>');
});

it("renders negated membership after Word readback and accepts older notni notes",async()=>{
 const {latexToOmml,ommlToLatex}=await import("../src/convert/math");
 const source="a\\not\\ni b";
 const back=ommlToLatex(latexToOmml(source)!)!.latex;
 expect(back).toBe(source);
 for(const tex of [back,"a\\notni b"]) expect(renderMathSvg(tex,false).querySelector("path")).not.toBeNull();
});

it("can rasterize all named OMML symbol and large operator round trips",async()=>{
 const {SYMBOLS,NARY}=await import("../src/convert/math/symbols");
 const {latexToOmml,ommlToLatex}=await import("../src/convert/math");
 for(const cmd of Object.keys({...SYMBOLS,...NARY})){
   const source="a\\"+cmd+" b",xml=latexToOmml(source);
   expect(xml,source).toBeTruthy();
   const back=ommlToLatex(xml!)!.latex;
   expect(renderMathSvg(back,false).querySelector("path,text"),back).not.toBeNull();
 }
},15000);
