import {markdownToHtml} from "../convert/obsidian";
import {findMath,wrapPackage} from "../convert/equations";
import {latexToOmml} from "../convert/math";
import {MemorySidecar,sidecarToXml} from "../convert/sidecar";
import {resolveMathImages,mathImagePackageParts,type MathOutputMode} from "../convert/mathimg";
import {mathAppearanceKey,type MathAppearance} from "../convert/math-appearance";

export async function renderNativeRich(source:string,mode:MathOutputMode,appearance:MathAppearance) {
  if (source.length>16000) throw new Error("선택 영역이 너무 큽니다.");
  const sidecar=new MemorySidecar();
  const objects:{marker:string;xml:string}[]=[];
  let prefix="OWBNATIVEMATH";
  while(source.includes(prefix)) prefix+="X";
  let start=0,markdown="";
  for(const span of findMath(source)) {
    const marker=prefix+objects.length+"END";
    const omml=mode==="images" ? null : latexToOmml(span.latex,span.display);
    let xml:string;
    if(omml) xml=wrapPackage("<w:p>"+omml+"</w:p>");
    else {
      const [result]=await resolveMathImages([{...span,marker,omml:"",img:true}],sidecar,
        async()=>(await import("../convert/mathraster")).createRasterizer(appearance),Date.now,mathAppearanceKey(appearance));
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
