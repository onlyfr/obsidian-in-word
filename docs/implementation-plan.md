# 코드 구조

| 변경할 기능 | 시작 파일 |
| --- | --- |
| Word 리본과 선택 읽기 | [Addin.cs](../native/word-addin/Addin.cs) |
| 요청과 응답의 종류, 취소, 시간 제한 | [apply-protocol.ts](../src/taskpane/apply-protocol.ts) · [ApplyProtocol.cs](../native/word-addin/ApplyProtocol.cs) |
| 선택 검증, 적용 경로, 실행 취소 | [ApplySelection.cs](../native/word-addin/ApplySelection.cs) |
| 편집기 상태와 Word 메시지 처리 | [taskpane.ts](../src/taskpane/taskpane.ts) |
| 문단·표·개체 읽기와 변경 범위 계산 | [native-port.ts](../src/body/native-port.ts) |
| 마크다운과 수식을 Word에 넣을 형식으로 변환 | [native-rich.ts](../src/body/native-rich.ts) |
| 수식 미리보기와 명령 팔레트 | [editor-tools.ts](../src/taskpane/editor-tools.ts) |
| 언어·테마 | [interface.ts](../src/taskpane/interface.ts) · [taskpane.css](../src/taskpane/taskpane.css) |
| 플러그인 실행과 편집기 API | [host.ts](../src/plugins/host.ts) · [editor.ts](../src/plugins/editor.ts) |
| 스니펫 가져오기와 목록 관리 | [snippets.ts](../src/plugins/snippets.ts) · [plugins-ui.ts](../src/taskpane/plugins-ui.ts) |

Word에서 선택한 범위를 읽으면 작업창은 편집용 초안을 만들고 네이티브 추가 기능은 원본과 선택 정보를 보관합니다. 적용 시 작업창이 변경 내용을 계산하고 추가 기능이 현재 Word 상태와 대조한 뒤 문서를 수정합니다.

- `readId`는 불러온 Word 범위를, `id`는 한 번의 적용 요청을 식별합니다. 같은 범위에 다시 적용해도 요청 ID는 바뀝니다.
- 작업창은 `kind`에 따라 전체 삽입·변환(`rich`), 일반 문단 서식(`runs`), 보호 개체 사이의 글(`mixed`), 문단 묶음(`blocks`), 한 문단(`partial`), 표 셀(`cells`) 중 하나를 보냅니다.
- 첨부파일 확인과 사용자 검토는 같은 요청의 중간 메시지입니다. 사용자 검토 중에는 90초 제한을 멈추고 검토가 끝나면 다시 시작합니다. 응답 시점에 초안이나 Word 원본이 달라졌다면 다시 확인합니다.

[개발 우선순위](roadmap.md) · [빌드와 검사](native-word-transition.md)
