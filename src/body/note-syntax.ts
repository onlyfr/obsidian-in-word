export function frontMatterLength(source:string) {
  // Require a metadata key so a pair of horizontal rules cannot hide ordinary prose.
  const front=source.startsWith("---") || source.startsWith("\uFEFF---") ? /^\uFEFF?---[ \t]*\n([\s\S]*?)^(?:---|\.\.\.)[ \t]*(?:\n|$)/m.exec(source) : null;
  if (front?.index===0) {
    const rows=front[1].split("\n").filter(line=>line.trim() && !line.trimStart().startsWith("#"));
    const key=/^[^\s:#][^:\n]*:(?:\s|$)/;
    if (rows.length && key.test(rows[0]) && rows.every(line=>key.test(line) || /^(?:\s|- )/.test(line)))
      return front[0].length;
  }
  return 0;
}

export function parseAttachment(value:string) {
  const [name,...args]=value.replace(/\\\|/g,"|").split("|");
  // Obsidian Excalidraw can export a PNG alongside the drawing. Keep the
  // original embed in the Word alt text for a lossless read back.
  const file=/\.excalidraw(?:\.md)?$/i.test(name) ? name.replace(/\.md$/i,"")+".png" : name;
  const align=args.find(a=>/^(left|center|right)$/i.test(a))?.toLowerCase() ?? "";
  const size=args.find(a=>/^\d{1,5}(?:x\d{1,5})?$/.test(a))?.split("x").map(Number);
  if (!/\.(png|jpe?g|gif|bmp|tiff?)$/i.test(file) || args.some(a=>! /^(left|center|right|\d{1,5}(?:x\d{1,5})?)$/i.test(a))) return null;
  return {file,align,size};
}
