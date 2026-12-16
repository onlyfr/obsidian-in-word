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
  const html=markdownToHtml(markdown+source.slice(start));
  return {html,objects,sidecar:Array.from(sidecar.entries()).length ? sidecarToXml(sidecar) : ""};
}
