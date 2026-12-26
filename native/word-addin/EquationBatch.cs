using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ObsidianInWord.NativePane
{
    // Build the package off-document. A null result never modifies Word.
    internal static class EquationBatch
    {
        private static readonly XNamespace W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace M="http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace P="http://schemas.microsoft.com/office/2006/xmlPackage";
        private static readonly XNamespace R="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace Rel="http://schemas.openxmlformats.org/package/2006/relationships";

        private static readonly XNamespace Wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        // Only insert a package assembled by the host from the validated math node.
        internal static string SinglePackage(XElement equation)
        {
            var body=new XElement(W+"document",new XAttribute(XNamespace.Xmlns+"w",W),
                new XAttribute(XNamespace.Xmlns+"m",M),new XElement(W+"body",new XElement(W+"p",equation)));
            return "<pkg:package xmlns:pkg='"+P+"'>"+
                "<pkg:part pkg:name='/_rels/.rels' pkg:contentType='application/vnd.openxmlformats-package.relationships+xml'>"+
                "<pkg:xmlData><Relationships xmlns='"+Rel+"'><Relationship Id='rId1' Type='"+R+"/officeDocument' "+
                "Target='word/document.xml'/></Relationships></pkg:xmlData></pkg:part>"+
                "<pkg:part pkg:name='/word/document.xml' pkg:contentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'>"+
                "<pkg:xmlData>"+body.ToString(SaveOptions.DisableFormatting)+"</pkg:xmlData></pkg:part></pkg:package>";
        }

        internal static bool IsEquation(RenderItem item) =>
            item.equationRef!=null || !string.IsNullOrEmpty(item.xml);

        // Only the one-at-a-time fallback needs a complete XML package per occurrence.
        internal static void ExpandReferences(RenderItem[] items)
        {
            if(!items.Any(item=>item.equationRef!=null)) return;
            var originals=items.Where(item=>!string.IsNullOrEmpty(item.xml))
                .ToDictionary(item=>item.marker,item=>item.xml);
            for(int i=0;i<items.Length;i++) {
                var key=items[i].equationRef;
                if(key==null) continue;
                string xml=originals[(string)key];
                // Word needs unique drawing IDs even when two runs share a PNG.
                items[i].xml=Regex.Replace(xml,"<wp:docPr id=\"[0-9]+\"",
                    "<wp:docPr id=\""+(items.Length+i+1)+"\"");
            }
        }

        internal static string Prepare(string source,RenderItem[] equations)
        {
            var package=XDocument.Parse(source,LoadOptions.PreserveWhitespace);
            var parts=package.Root.Elements(P+"part").ToDictionary(e=>(string)e.Attribute(P+"name"));
            var body=parts["/word/document.xml"].Descendants(W+"body").Single();
            if(!parts.TryGetValue("/word/_rels/document.xml.rels",out var links)) return null;
            var relationships=links.Descendants(Rel+"Relationships").Single();
            var lookup=equations.ToDictionary(e=>e.marker);
            var pattern=new Regex(@"OWBNATIVEMATHX*[0-9]+END",RegexOptions.CultureInvariant);
            var media=new Dictionary<string,string>();
            // Keep only the resolved run, never the source package or base64 payload.
            var repeated=new HashSet<string>(equations.Where(e=>e.equationRef!=null)
                .Select(e=>e.equationRef));
            var templates=new Dictionary<string,XElement>();
            int seen=0;
            // HTML soft breaks and tabs can share a run with several text nodes.
            // Split that run once so inserting math never drops a sibling break.
            foreach(var original in body.Descendants(W+"r").Where(r=>r.Parent.Name==W+"p" &&
                r.Elements(W+"t").Any(t=>t.Value.Contains("OWBNATIVEMATH"))).ToArray()) {
                var content=original.Elements().Where(e=>e.Name!=W+"rPr").ToArray();
                if(content.Length<=1) continue;
                foreach(var child in content)
                    original.AddBeforeSelf(new XElement(W+"r",original.Attributes(),original.Element(W+"rPr"),child));
                original.Remove();
            }
            foreach(var t in body.Descendants(W+"t").Where(e=>e.Value.Contains("OWBNATIVEMATH")).ToArray()) {
                var run=t.Parent;
                if(run.Name!=W+"r" || run.Parent.Name!=W+"p") continue;
                string text=t.Value;
                int pos=0;
                void Append(string value) {
                    if(value.Length==0) return;
                    var copy=new XElement(run);
                    copy.Element(W+"t").Value=value;
                    copy.Element(W+"t").SetAttributeValue(XNamespace.Xml+"space","preserve");
                    run.AddBeforeSelf(copy);
                }
                foreach(Match match in pattern.Matches(text)) {
                    if(!lookup.TryGetValue(match.Value,out var item)) continue;
                    if(seen==equations.Length || equations[seen++]!=item) return null;
                    XElement element;
                    if(item.equationRef is string key) {
                        if(!templates.TryGetValue((string)key,out var template)) return null;
                        element=new XElement(template);
                        element.Descendants(Wp+"docPr").SingleOrDefault()?.SetAttributeValue("id",equations.Length+seen);
                    } else {
                        var part=XDocument.Parse(item.xml,LoadOptions.PreserveWhitespace);
                        var para=part.Descendants(W+"body").Single().Element(W+"p");
                        element=para?.Elements().SingleOrDefault(e=>e.Name!=W+"pPr");
                        if(element==null) return null;
                        if(element.Name==W+"r") {
                            var embed=element.Descendants().Attributes(R+"embed").Single();
                            string png=part.Descendants(P+"binaryData").Single().Value;
                            if(!media.TryGetValue(png,out var id)) {
                                id="oiw"+Guid.NewGuid().ToString("N");
                                media.Add(png,id);
                                string target="media/"+id+".png";
                                relationships.Add(new XElement(Rel+"Relationship",new XAttribute("Id",id),
                                    new XAttribute("Type",R.NamespaceName+"/image"),new XAttribute("Target",target)));
                                package.Root.Add(new XElement(P+"part",new XAttribute(P+"name","/word/"+target),
                                    new XAttribute(P+"contentType","image/png"),new XElement(P+"binaryData",png)));
                            }
                            embed.Value=id;
                        } else if(element.Name!=M+"oMath" && element.Name!=M+"oMathPara") return null;
                        if(repeated.Contains(match.Value)) templates.Add(match.Value,new XElement(element));
                    }
                    Append(text.Substring(pos,match.Index-pos));
                    run.AddBeforeSelf(element);
                    pos=match.Index+match.Length;
                }
                if(pos>0) {
                    Append(text.Substring(pos));
                    run.Remove();
                }
            }
            if(seen!=equations.Length) return null;
            // Never import the selection's section settings into the following text.
            body.Elements(W+"sectPr").Remove();
            return package.ToString(SaveOptions.DisableFormatting);
        }
    }
}
