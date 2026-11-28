import { expect, it } from "vitest";
import { paragraphFormats } from "../src/taskpane/paragraph-format";

const format = (runs:string) => paragraphFormats(
  '<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>'+runs+'</w:p></w:body>',["AB"])[0];
const run = (text:string, properties:string) => '<w:r><w:rPr>'+properties+'</w:rPr><w:t>'+text+'</w:t></w:r>';

it("ignores equivalent run splits and tracks where direct formatting changes", () => {
  const plain = format(run("AB",""));
  expect(plain).toBeDefined();
  expect(format(run("A","")+run("B",""))).toBe(plain);
  const red = '<w:color w:val="FF0000"/>';
  expect(format(run("A",red)+run("B",""))).not.toBe(format(run("A","")+run("B",red)));
  expect(format(run("AB",red+"<w:b/>"))).toBe(format(run("AB","<w:b/>"+red)));
});
