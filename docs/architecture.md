# 코드 구조

| 변경할 기능 | 시작 파일 |
| --- | --- |
| Word 리본과 작업창 | [Addin.cs](../native/word-addin/Addin.cs) |
| Word 선택 읽기와 작업창 전달 | [ReadSelection.cs](../native/word-addin/ReadSelection.cs) |
| 선택 상태와 원본 비교, 보호 범위와 문단 매핑 | [SelectionState.cs](../native/word-addin/SelectionState.cs) · [SelectionSnapshot.cs](../native/word-addin/SelectionSnapshot.cs) |
| 본문 삽입과 첨부 그림 | [RichInsertion.cs](../native/word-addin/RichInsertion.cs) · [Attachments.cs](../native/word-addin/Attachments.cs) |
| 그림 수식의 원문 저장과 병합 | [EquationSidecar.cs](../native/word-addin/EquationSidecar.cs) |
| 요청과 응답의 종류, 취소, 시간 제한 | [apply-protocol.ts](../src/taskpane/apply-protocol.ts) · [ApplyProtocol.cs](../native/word-addin/ApplyProtocol.cs) |
| 선택 검증, 적용 경로, 실행 취소 | [ApplySelection.cs](../native/word-addin/ApplySelection.cs) |
| 편집기 상태와 Word 메시지 처리 | [taskpane.ts](../src/taskpane/taskpane.ts) |
| 문단·표·개체 읽기와 변경 범위 계산 | [native-port.ts](../src/body/native-port.ts) |
| 첨부 경로와 수식 위치 분석, 경고 이동 | [원문 분석](../src/body/preflight.ts) · [경고창](../src/taskpane/preflight.ts) |
| 마크다운과 수식을 Word에 넣을 형식으로 변환 | [native-rich.ts](../src/body/native-rich.ts) |
| Word 수식 변환 API와 공통 기호 | [math.ts](../src/convert/math.ts) · [symbols.ts](../src/convert/math/symbols.ts) |
| OMML → LaTeX와 LaTeX → OMML | [omml-reader.ts](../src/convert/math/omml-reader.ts) · [latex-writer.ts](../src/convert/math/latex-writer.ts) |
| 수식 미리보기와 명령 팔레트 | [editor-tools.ts](../src/taskpane/editor-tools.ts) |
| 한국어·영어 공통 문구 | [messages.json](../src/taskpane/messages.json) |
| 언어·테마 | [interface.ts](../src/taskpane/interface.ts) · [taskpane.css](../src/taskpane/taskpane.css) |
| 플러그인 실행과 편집기 API | [host.ts](../src/plugins/host.ts) · [editor.ts](../src/plugins/editor.ts) |
| 스니펫 가져오기와 목록 관리 | [snippets.ts](../src/plugins/snippets.ts) · [plugins-ui.ts](../src/taskpane/plugins-ui.ts) |

Word에서 선택한 범위를 읽으면 작업창은 편집용 초안을 만들고 네이티브 추가 기능은 원본과 선택 정보를 보관합니다. 적용 시 작업창이 변경 내용을 계산하고 추가 기능이 현재 Word 상태와 대조한 뒤 문서를 수정합니다.

- `readId`는 불러온 Word 범위를, `id`는 한 번의 적용 요청을 식별합니다. 같은 범위에 다시 적용해도 요청 ID는 바뀝니다.
- 작업창은 `kind`에 따라 본문 전체 복원(`restore`), 선택한 그림 수식 재변환(`upgrade`), 전체 삽입·변환(`rich`), 일반 문단 서식(`runs`), 보호 개체 사이의 글(`mixed`), 문단 묶음(`blocks`), 한 문단(`partial`), 표 셀(`cells`) 중 하나를 보냅니다.
- 첨부 경로와 별칭 안의 수식·주석 기호는 문자로 보존합니다. 원문 분석에서 만든 HTML과 이미지 목록을 파일 검사와 Word 삽입에서 공유합니다. 중복 수식을 구별하는 표식을 지운 경우 경고창에서 편집기 원래 위치로 좌표를 되돌립니다.
- 첨부파일 확인과 사용자 검토는 같은 요청의 중간 메시지입니다. 사용자 검토 중에는 90초 제한을 멈추고 검토가 끝나면 다시 시작합니다. 응답 시점에 초안이나 Word 원본이 달라졌다면 다시 확인합니다.

## 적용 응답 계약

[생성기](../scripts/generate-contract.mjs)의 `records`, `plans`, `signals`를 수정하고 `npm run generate`를 실행합니다. 변경한 정의와 생성 결과 세 파일을 함께 커밋합니다.

- [TypeScript 타입](../src/taskpane/apply.generated.ts)은 작업창이 만드는 여덟 가지 적용 계획과 파일 확인·검토·오류 응답을 정의합니다.
- [JSON Schema](apply-reply.schema.json)는 `apply:` 접두사 뒤의 JSON 본문에 적용합니다. 전송 시 붙는 `id`도 포함합니다.
- [C# DTO와 읽기 코드](../native/word-addin/Apply.generated.cs)는 수신 경계에서 필수 필드와 타입을 검사합니다. [Wire.cs](../native/word-addin/Wire.cs)에서 개체 표식 중복과 개체별 필수값을 추가로 검사합니다. 선택 범위와 원본 대조는 Word가 담당합니다.

선택 불러오기와 설정 알림은 이 계약의 범위 밖입니다. 작업창은 읽은 원본과 일치하는지 확인할 때 한국어 개체 표식을 그대로 사용합니다. 표시용 문구만 번역합니다. 추가 기능은 빌드할 때 작업창과 같은 문구 파일을 DLL에 포함합니다.

복원은 빈 본문과 같은 문서·읽기 ID·편집기 원문이 모두 확인된 경우에만 허용합니다. `restore` 응답에는 XML이 없습니다. 추가 기능이 전체 범위를 읽을 때 보관한 WordOpenXML만 사용합니다. 초안 저장소에는 원본 패키지를 쓰지 않습니다. 문서 식별에는 COM 객체의 동일성을 사용합니다. 원본 삽입 후 구역 검증에 실패하면 같은 문서에서 방금 만든 복원 기록만 실행 취소합니다.

## Word 호출 최적화 원칙

한 번의 읽기 안에서 문단 범위를 재사용합니다. Word에서 직접 수정할 수 있는 문단은 부분 적용에 필요한 범위를 보관합니다. 문단 안에서 굵게·기울임·취소선·코드 여부가 같은 연속 구간은 한 번에 서식을 적용합니다. 확인 창이나 비동기 작업 이후에는 선택과 원문을 다시 검사합니다.

[개발 우선순위](roadmap.md) · [빌드와 검사](testing.md)
