import {mathjax} from 'mathjax-full/js/mathjax.js';
import {TeX} from 'mathjax-full/js/input/tex.js';
import 'mathjax-full/js/input/tex/configmacros/ConfigMacrosConfiguration.js';
import 'mathjax-full/js/input/tex/ams/AmsConfiguration.js';
import 'mathjax-full/js/input/tex/newcommand/NewcommandConfiguration.js';
import 'mathjax-full/js/input/tex/boldsymbol/BoldsymbolConfiguration.js';
import 'mathjax-full/js/input/tex/braket/BraketConfiguration.js';
import 'mathjax-full/js/input/tex/cancel/CancelConfiguration.js';
import 'mathjax-full/js/input/tex/color/ColorConfiguration.js';
import 'mathjax-full/js/input/tex/enclose/EncloseConfiguration.js';
import 'mathjax-full/js/input/tex/bbox/BboxConfiguration.js';
import 'mathjax-full/js/input/tex/mathtools/MathtoolsConfiguration.js';
import {SVG} from 'mathjax-full/js/output/svg.js';
import {TeXFont} from 'mathjax-full/js/output/svg/fonts/tex.js';
import {liteAdaptor} from 'mathjax-full/js/adaptors/liteAdaptor.js';
import {RegisterHTMLHandler} from 'mathjax-full/js/handlers/html.js';

const adaptor=liteAdaptor();
RegisterHTMLHandler(adaptor);
// The default MathJax 3 TeX glyphs are paths, so neither OS fonts nor a CDN affect them.
const packages=['base','ams','configmacros','newcommand','boldsymbol','braket','cancel','color','enclose','bbox','mathtools'];
// Font geometry is independent of TeX macros/labels. Reuse it while keeping parser and output state isolated.
const font=new TeXFont();
const NS='http://www.w3.org/2000/svg';
const tags=new Set(['svg','g','path','rect','line','polyline','polygon','circle','ellipse','text','tspan']);
const attrs=new Set(['viewBox','d','transform','x','y','x1','x2','y1','y2','width','height','rx','ry','r','cx','cy','points','fill','stroke','stroke-width','stroke-dasharray','stroke-linecap','stroke-linejoin','fill-rule','font-family','font-size','font-style','font-weight','text-anchor','dx','dy']);

/** Rebuild generated SVG with geometry/text only. No links, external resources, CSS or handlers. */
export function safeMathSvg(markup:string):SVGSVGElement{
  const parsed=new DOMParser().parseFromString(markup,'application/xml');
  const root=parsed.querySelector('svg');
  if(!root || root.namespaceURI!==NS || parsed.querySelector('parsererror'))throw new Error('Invalid math SVG');
  const copy=(source:Element):Element=>{
    const out=document.createElementNS(NS,source.localName);
    for(const attr of source.attributes){
      if(!attr.namespaceURI && attrs.has(attr.name) && !/url\s*\(|[<>]/i.test(attr.value))out.setAttribute(attr.name,attr.value);
    }
    for(const child of source.childNodes){
      if(child.nodeType===3)out.append(document.createTextNode(child.textContent??''));
      else if(child.nodeType===1){
        const el=child as Element;
        if(el.namespaceURI===NS && tags.has(el.localName))out.append(copy(el));
      }
    }
    return out;
  };
  return copy(root) as SVGSVGElement;
}

export function renderMathSvg(latex:string,display:boolean):SVGSVGElement{
  // Per-expression state: user macro definitions and equation labels cannot leak into the next image.
  // All extensions are bundled explicitly; require/autoload/HTML are not enabled.
  const input=new TeX({packages,tags:'none',maxBuffer:10000,maxMacros:1000,
    macros:{degree:"{}^{\\circ}",nequiv:"\\not\\equiv",oiint:"\\mathop{∯}\\nolimits",
      notni:"\\not\\ni",comm:["\\left[#1,#2\\right]",2],tr:"\\operatorname{tr}",Tr:"\\operatorname{Tr}",
      lang:"\\langle",rang:"\\rangle"},
    formatError:(_jax:unknown,error:Error)=>{throw error;}});
  const renderer=mathjax.document('',{InputJax:input,OutputJax:new SVG({fontCache:'none',font})});
  const output=renderer.convert(latex,{display});
  const svg=safeMathSvg(adaptor.outerHTML(output));
  if(!svg.hasAttribute("viewBox") && svg.getAttribute("width")==="100%") flattenTaggedTable(svg);
  return svg;
}

// MathJax 3 topTable uses two one-unit-wide viewports, anchored at the
// centre of the equation and the right edge of its labels. A PNG has no
// surrounding line width. Keep the row translations and give both panels
// one fixed viewport in MathJax units, with one em before the labels.
function flattenTaggedTable(svg:SVGSVGElement) {
  const panels=svg.querySelectorAll("svg");
  if(panels.length!==2 || panels[0].parentElement!==panels[1].parentElement) return;
  const boxes=Array.from(panels,p=>(p.getAttribute("viewBox")??"").split(/\s+/).map(Number));
  const [[half,y,w,h],[label,ly,lw,lh]]=boxes;
  if(!boxes.flat().every(Number.isFinite) || w!==1 || lw!==1 || y!==ly || h!==lh ||
      !(half>0 && h>0 && label>=0)) return;
  const body=panels[0].firstElementChild, tags=panels[1].firstElementChild;
  if(!body || !tags) return;
  const right=2*half+(label ? 1000 : 0);
  tags.setAttribute("transform","translate("+right+",0) "+(tags.getAttribute("transform")??""));
  svg.setAttribute("viewBox",[0,y,right+label,h].join(" "));
  const group=document.createElementNS(NS,"g");
  group.setAttribute("fill","currentColor");
  group.setAttribute("stroke","currentColor");
  group.setAttribute("stroke-width","0");
  group.append(body,tags);
  svg.replaceChildren(group);
}
