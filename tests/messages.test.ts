import {expect,it} from "vitest";
import {readFileSync,readdirSync} from "node:fs";
import messages from "../src/taskpane/messages.json";
import {translateLabel,ui,formatMessage} from "../src/taskpane/interface";

it("covers native controls and literal read/apply errors in the shared catalog",()=>{
  const dir="native/word-addin/";
  const files=readdirSync(dir).filter(file=>file.endsWith(".cs")).map(file=>dir+file);
  files.push("src/body/native-port.ts","src/body/native-rich.ts","src/body/inline-codec.ts","src/taskpane/taskpane.ts");
  for(const file of files){
    const source=readFileSync(file,"utf8");
    for(const [,key] of source.matchAll(/(?:Ui|new (?:Error|\w+Exception))\(["']([^"']*[가-힣][^"']*)["']/g)){
      expect(Object.hasOwn(messages,key),file+" "+key).toBe(true);
    }
  }
});

it("translates both the action and its error without changing unknown text",()=>{
  expect(translateLabel("불러오기 실패: 표 원본을 읽을 수 없습니다")).toBe("Load failed: Cannot read the original table.");
  expect(translateLabel("불러오기 완료 · Word 원본 3개 보존 · 표식은 그대로 두고 일반 문단의 글만 수정하세요.")).toContain("3 Word originals");
  expect(translateLabel("적용 실패: COM 123")).toBe("Apply failed: COM 123");
  expect(translateLabel("constructor")).toBeUndefined();
});

it("selects the current language each time a command is opened",()=>{
  const root=document.documentElement,lang=root.lang;
  try {
    root.lang="en";
    expect(ui("수식 미리보기 전환")).toBe("Toggle equation preview");
    expect(formatMessage("{0}행",14)).toBe("Line 14");
    expect(formatMessage("{0} 다운로드 실패: {1}","$1","$&")).toBe("$1 download failed: $&");
    root.lang="ko";
    expect(ui("수식 미리보기 전환")).toBe("수식 미리보기 전환");
  } finally {root.lang=lang;}
});
