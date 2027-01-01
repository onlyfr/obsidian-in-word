# 네이티브 추가 기능 빌드와 검증

설치와 업데이트는 [README](../README.md)를 참고합니다. 아래 명령은 Windows에서 저장소 루트를 기준으로 실행합니다.

## 빌드

[Windows 빌드 워크플로](../.github/workflows/windows-build.yml)는 Node.js 22와 .NET SDK 10을 사용합니다. 편집기를 먼저 빌드하면 .NET 프로젝트가 번들을 패키지에 포함합니다.

```powershell
npm.cmd ci
npm.cmd test
npm.cmd run typecheck
npm.cmd run build
dotnet build native/word-addin/NativePane.csproj -c Release
powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/native-pane/check-contract.ps1
```

`npm.cmd test`는 생성 결과가 정의와 다르면 실패합니다. `npm.cmd run build`는 생성부터 실행합니다. 마지막 PowerShell 명령은 Word를 실행하지 않고 빌드한 DLL에서 정상 응답 11종과 잘못된 응답 9건을 검사합니다. [계약 변경 방법](architecture.md#적용-응답-계약)

출력 폴더는 `native/word-addin/bin/Release/net48`입니다. 등록 스크립트와 DLL, `editor`, `runtimes`를 함께 배포합니다.

## 실제 Word 검사

64비트 데스크톱 Word, WebView2, Python과 pywin32가 필요합니다. Word를 닫고 네이티브 추가 기능이 등록되지 않은 시험 계정에서 실행합니다. [검사기](../scripts/native-pane/check.py)는 임시 사본을 등록하며 기존 등록이 있으면 중단합니다. 기본 실행은 백그라운드입니다. 다른 앱은 계속 사용할 수 있지만 시험용 등록이 해제될 때까지 다른 Word 창을 열지 마세요. 숨김 모드에서는 현재 소스와 .NET SDK가 필요합니다.

리본, 작업창 배치, 실제 포커스 이동을 확인하려면 `--visible`을 붙이고 Word 창의 선택이나 포커스를 바꾸지 마세요. 덮어쓰기 확인창(`--actions`), 배포 ZIP(`OIW_NATIVE_PACKAGE`), 이전 버전에서의 업데이트(`OIW_PREVIOUS_NATIVE_PACKAGE`) 검사는 `--visible`이 필수입니다. 화면이 필요한 검사는 자동으로 창을 띄우지 않고 실행 전에 중단합니다.

```powershell
python -m unittest discover -s scripts/native-pane -p test_driver.py
python -u scripts/native-pane/check.py
python -u scripts/native-pane/check.py --restore-sections
python -u scripts/native-pane/check.py --md-stress
python -u scripts/native-pane/check.py --visible --actions
```

[실행기](../scripts/native-pane/check.py)가 검사 옵션을 해석합니다. [Word 세션](../scripts/native-pane/word_session.py)은 임시 등록과 직접 시작한 Word의 종료를 담당합니다. [편집기 준비](../scripts/native-pane/editor_fixture.py)와 [플러그인·초안 준비](../scripts/native-pane/plugin_fixture.py)는 임시 사본에만 시험 코드를 넣습니다.

[기본 검사](../scripts/native-pane/default_checks.py)와 [Word 재시작 검사](../scripts/native-pane/reopen_checks.py)는 문단 서식, 수식과 그림, 병합·중첩 표, 외부 수정 충돌, 실행 취소·다시 실행 및 저장 후 재열기를 확인합니다. 개별 검사는 아래 옵션을 한 번에 하나씩 붙여 실행합니다. `--help`로 목록을 확인할 수 있으며 알 수 없는 옵션은 Word를 열기 전에 거부합니다.

| 검사 대상 | 옵션 | 구현 |
| --- | --- | --- |
| 불러오기 취소·실행 취소 격리·수식 연속 수정·초과 열 차단 | `--edit-session` | [edit_session.py](../scripts/native-pane/edit_session.py) |
| 초안 저장 직후 전환·다른 창의 수정 충돌과 취소 (오프라인) | `--drafts` | [plugin_fixture.py](../scripts/native-pane/plugin_fixture.py) |
| 다단계 목록·체크 상태, 그림 수식 재변환, 고해상도 그림·메모·여러 표와 변경 추적 | `--advanced`, `--upgrade`, `--compound` | [advanced.py](../scripts/native-pane/advanced.py) |
| 전체 삭제 후 원본 복원 | `--restore`, `--restore-sections`, `--restore-rollback` | [restore.py](../scripts/native-pane/restore.py) |
| 목록·책갈피·추적·보호 개체 | `--lists`, `--complex-scopes`, `--dense`, `--embeds`, `--boundaries`, `--protected` | [scope_checks.py](../scripts/native-pane/scope_checks.py) |
| 경고 유형 필터·원문 이동·노트 서식·글머리표 | `--preflight`, `--repeat-style`, `--note-formats`, `--bullets` | [format_checks.py](../scripts/native-pane/format_checks.py) |
| 수식 문법·혼합 편집·글꼴·정렬 | `--omml-syntax`, `--hybrid-edit`, `--mixed-math-font`, `--alignment` | [equation_checks.py](../scripts/native-pane/equation_checks.py) |
| 스타일·적용 동작·첨부 그림 | `--styles`, `--reapply`(Undo 후 재적용·새로 삽입), `--visible --actions`(덮어쓰기 확인창 포함), `--notes` | [style_checks.py](../scripts/native-pane/style_checks.py) |
| 대량 수식·20만 자 입력 | `--many-math`, `--long` | [large_checks.py](../scripts/native-pane/large_checks.py) |
| 다단 문서 복원·대량 편집 | `--stress`, `--md-stress` | [stress.py](../scripts/native-pane/stress.py) |

ZIP을 검사할 때는 `$env:OIW_NATIVE_PACKAGE`에 압축을 푼 `register.ps1`의 상위 폴더를 지정합니다. `--restore-rollback`은 로컬 소스에서 실패를 유도하는 시험용 DLL을 별도로 빌드합니다.

### 검사별 조건

- `--lists`는 글머리표 앞 문단의 중간부터 선택해 끝부분을 지우고 선택 밖 글과 글머리표가 분리된 채 남는지, 한 번에 실행 취소되는지 확인합니다.
- `--notes`는 표 안의 그림 별칭에 수식을 넣고 저장·재열기 후 대체 텍스트에 TeX가 남는지 확인합니다. 본문 수식 개수와 그림 크기도 대조합니다.

- `--conversion-edges`는 중첩 `\big`의 OMML 구조와 잘못된 괄호의 그림 처리, 스타일 표식 제외, 이미지 설명의 수식 경고 위치, 하위 목록 새로 삽입을 검사합니다. 실행 취소·다시 실행과 저장 후 재열기를 포함합니다.
- `--compound`는 Pillow로 고해상도 그림 12개를 만들고 시험 문서에서 그림 자동 압축을 끕니다. 변경 추적과 두 표를 가로지르는 책갈피, 메모 및 콘텐츠 컨트롤 양쪽의 문단을 수정한 뒤 본문과 개체, 미디어 해시를 비교합니다.
- `--quantum`은 Python Pillow를 사용합니다. 양자 수식과 번호 수식, 지원하지 않는 명령과 공백 수식을 섞어 경고 위치와 적용 취소, 변환 결과의 수식별 건수와 원문 이동, 원문 유지, 실행 취소·다시 실행, 재열기를 검사합니다. `--quantum --images`로 모두 그림 모드를 확인합니다. 문서 글꼴 우선 모드는 같은 명령을 실행하기 전에 `$env:OIW_QUANTUM_FONT="document"`를 설정합니다. 저장된 PNG에서 본문과 각 행의 번호 영역에 실제로 그려진 픽셀이 있는지 대조합니다.

- `--plugins`는 네트워크를 사용합니다. 언어·테마 전환, LaTeX Suite 다운로드와 활성화, 수식 미리보기, 명령 팔레트, 스니펫 추가와 복원을 확인합니다.
- `--restore-sections`는 여백과 단 수가 다른 두 구역의 경계와 배치를 비교합니다. `--restore-rollback`은 임시 DLL에서 삽입 직후 구역 검사를 실패시켜 빈 문서로 자동 복귀하고 다음 실행 취소가 이전 삭제를 되돌리는지 확인합니다.
- `--stress`는 실제 Word에서 1단·2단·3단 구역, 단·페이지 나누기, 병합 셀, 수식·그림이 있는 중첩 표를 조합합니다. 본문 전체를 읽고 삭제·복원한 뒤 Word에서 수식과 표, 그림 크기를 바꾸고 약 19만 자를 추가해 반복합니다. 작업창의 전체 Markdown, Word의 구역별 단 수와 여백, 셀 내용, 수식 구조, 그림 데이터 등을 비교하고 실행 취소·다시 실행과 저장 후 재열기까지 검사합니다. 복원에는 같은 작업창이 보관한 원본과 수정하지 않은 Markdown이 필요합니다.
- `--md-stress`는 약 16만 자의 다단 문서에서 작업창 Markdown 일반 문단 800개 중 700개를 수정하고 100개를 삭제하며 100개를 새로 씁니다. 추가로 표 양쪽에 문단을 넣고 수식과 그림 사이 문단을 완전히 지웁니다. 본문 전체와 표·중첩 표·수식·그림·구역을 비교하고 실행 취소, 다시 실행, Markdown 재읽기, 저장 후 재열기를 확인합니다.
- `--hybrid-edit`는 한 문단에 Word 수식과 자동으로 그림이 된 수식을 넣고 주변 글, 각 수식, 수식 형식을 변경합니다. 각 단계의 실행 취소와 다시 실행, 두 문서 간 전환, 저장 후 재열기, 긴 그림 수식의 원문 복원과 재편집을 검사합니다. `OIW_EDIT_DUPLICATES=1`로 실행하면 동일한 수식 두 개 중 첫 번째만 수정하고 식별 표식이 본문에 남지 않는지 확인합니다.
- `--many-math`는 합성 수식, 표, 그림, 각주, 목록, 본문 줄바꿈과 표시 수식 정렬을 확인합니다. `OIW_COUNT`는 반복 행 수(기본 400), `OIW_MODE`는 `hybrid` 또는 `images`입니다. 수식은 행 수보다 4개 많습니다. `OIW_REPEAT=1`로 각 행에 같은 수식을 넣을 수 있습니다. 반복 그림 모드에서는 그림마다 고유한 그리기 ID가 있는지도 확인합니다. 적용 직후와 다시 실행, 저장 후 재열기에서 행·제목 순서, Word 수식의 밑과 위·아래 첨자, 이미지 수식의 대체 텍스트와 문서에 저장된 TeX를 대조합니다. 시간에는 작업창을 열고 적용 완료 표시를 확인하는 과정이 포함됩니다.
- `--long`은 200,001자 거부와 빈 문서에 200,000자 적용, 제목·표·수식·코드 보존 및 실행 취소와 다시 실행을 검사합니다. 중간 본문 전체와 두 수식의 구조를 저장 후 재열기까지 비교합니다.
- `--many-math`에 `OIW_FILL_LIMIT=1`을 지정하면 각 행에 번호가 붙은 한글 본문을 분산해 입력을 정확히 200,000자로 맞춥니다. `hybrid`에서 `OIW_FALLBACK_INTERVAL=13`을 지정하면 첫 행부터 13행마다 이미지로 렌더링되는 수식을 넣습니다. 예를 들어 `OIW_COUNT=1000`이면 Word 수식 927개, 이미지 수식 77개, 첨부 그림 35개가 들어갑니다.
- `--styles`는 `OIW_STYLE`로 `dedicated`, `direct`, `document` 중 하나를 선택하고 `OIW_SIZE`로 글자 크기를 지정합니다.

## 성능 측정

- `node scripts/bench/preflight.mjs`로 20만 자 입력의 사전 검사와 HTML 변환을 측정합니다.
- `node scripts/bench/native-edits.mjs`로 문단 150개와 수식 그림 2,000개의 편집 계획 생성 시간을 측정합니다. Word가 실제 문서에 쓰는 시간은 제외합니다.
- `node scripts/bench/native-blocks.mjs`로 보호 개체 사이의 문단 변경 계산을 측정합니다.
- `pwsh -NoProfile -File scripts/bench/equation-batch.ps1`로 반복 수식의 XML 조립과 미디어 중복을 검사합니다.
- 위 측정에는 Word 삽입이 포함되지 않습니다. 실제 Word에서는 `--dense`로 같은 선택을 세 번 읽습니다. 작업창 응답 대기 시간이 포함되므로 독립 측정과 구분합니다.

## 새 환경에서 확인할 항목

Word가 설치된 새 Windows 계정에서 최초 등록, 리본 표시, 편집 및 저장, Word 재시작, 등록 해제를 순서대로 확인합니다. 이 검사는 별도 환경 준비 전까지 보류합니다.

## Pandoc으로 수식 비교

개발 환경에 Python 3, 프로젝트의 Node 의존성, Pandoc이 있을 때 저장소 루트에서 실행한다. Pandoc이 PATH에 없으면 환경 변수 `PANDOC`에 실행 파일 경로를 지정한다. Word 추가 기능에는 Pandoc을 설치할 필요가 없다.

```powershell
python scripts/bench/pandoc.py "sample.md"
```

작업창의 사전 검사가 찾은 수식을 인라인·블록 구분과 함께 양쪽 변환기에 넣는다. Pandoc에는 수식 노드만 전달하고 DOCX를 메모리에서 검사한다. 결과는 두 변환기 모두 성공, Pandoc만 성공, 자체 변환기만 성공, 양쪽 모두 미지원으로 나눠 출현 횟수와 중복 제거 건수를 출력한다. 문법별 출현 횟수는 중복될 수 있다.

이 비교는 OMML 생성 여부를 측정한다. 수식의 시각적 일치, 의미 보존, Word 재편집 가능성은 실제 Word에서 별도로 확인한다. 두 경로가 같은 사전 검사를 사용하므로 Markdown 단계에서 빠진 수식도 별도로 검사한다.

## 공개 DOCX 회귀 검사

아래 원본 파일을 로컬에 받아 실제 Word 검사와 같은 환경에서 한 번에 하나씩 실행합니다. 외부 문서는 저장소와 빌드에 포함하지 않습니다.

- Ben O’Neill, [Optimal guessing in ‘Guess Who’](https://journals.plos.org/plosone/article?id=10.1371/journal.pone.0247361)의 [부록 DOCX](https://journals.plos.org/plosone/article/file?type=supplementary&id=10.1371/journal.pone.0247361.s001)
- Sadjadi 외, [Retailer Stackelberg game](https://journals.plos.org/plosone/article?id=10.1371/journal.pone.0195109)의 [부록 DOCX](https://journals.plos.org/plosone/article/file?type=supplementary&id=10.1371/journal.pone.0195109.s001)
- 영국 [EIF/GIF 평가 설문지](https://www.gov.uk/government/publications/employer-investment-fund-and-growth-and-innovation-fund-programme-level-evaluation)의 [DOCX](https://assets.publishing.service.gov.uk/media/5a81761640f0b623026976ed/EIF_GIFQuestionnaire_FINAL_for_web.docx)
- 영국 [Taylor Review Pilot 중간 평가 보고서](https://www.gov.uk/government/publications/evaluation-of-the-taylor-review-pilot-emerging-monitoring-and-evaluation-evidence-september-2018-to-march-2019)의 [DOCX](https://assets.publishing.service.gov.uk/media/5e18828eed915d3b07ed038d/Interim_Evalution_of_the_Taylor_Review_Pilot__Word_.docx)
- 영국 [런던 2012 올림픽·패럴림픽 평가 요약 보고서](https://www.gov.uk/government/publications/report-1-scope-research-questions-and-strategy-meta-evaluation-of-the-impacts-and-legacy-of-the-london-2012-olympic-games-and-paralympic-games)의 [DOCX](https://assets.publishing.service.gov.uk/media/5a7c25de40f0b645ba3c6fe5/Meta-evaluation_Summary_Report_12_FINAL.docx)
- 영국 Government Equalities Office, [Zurich 채용 현장실험 보고서](https://www.gov.uk/government/publications/a-field-trial-with-zurich-insurance-to-advertise-all-jobs-as-part-time)의 [DOCX](https://assets.publishing.service.gov.uk/media/60a7a35fe90e071b54214bd9/Zurich_trial.docx)

```powershell
python -u scripts/native-pane/check.py --public .\Zurich_trial.docx
```

원본 SHA-256이 등록된 버전과 일치할 때만 임시 복사본을 만듭니다. 복사본에서 하이퍼링크를 제외한 외부 연결(서식 파일, 외부 OLE 등)을 제거합니다. 편집 보호된 Zurich 문서와 런던 요약 보고서는 적용 거부와 원문 보존까지만 확인합니다. Taylor 보고서는 12만 자 이상의 숨은 책갈피 안에서 일반 문단을 수정하고 책갈피별 본문과 차트 캐시를 대조합니다. 나머지 문서는 작업창에서 고유한 일반 문단 끝에 시험 문자열을 붙이고 본문과 셀 내용, 수식, 그림 데이터, 각주, 필드 코드, 구역별 단 수를 비교합니다. 실행 취소와 다시 실행, Markdown 재읽기, 저장 후 재열기를 포함합니다. EIF/GIF 설문지는 변경 내용 추적을 켠 상태로 검사합니다. 189개 이상 문단을 수정하고 재읽기 후 같은 문단을 한 번 더 편집합니다. 변경 기록과 본문을 대조하며, 버튼 클릭 이후 경과 시간과 UI 자동화를 포함한 전체 시간을 따로 표시합니다. 페이지별 시각 비교는 포함하지 않습니다.

### 공개 보고서와 논문 부록을 합쳐 양방향 편집

Taylor 보고서, Guess Who 부록, Stackelberg 부록을 순서대로 지정합니다. 아래 예시는 내려받은 파일 이름을 짧게 바꾼 경우입니다.

```powershell
python -u scripts/native-pane/check.py --hidden --deep-public .\taylor.docx .\guess.docx .\game.docx
```

`--hidden`은 기본 동작을 명시합니다. [숨김 실행기](../scripts/native-pane/hidden_pane.py)는 임시 빌드에만 `TEST_HIDDEN`을 정의합니다. Word와 문서 창을 숨기고 Word UI 스레드에서 실제 편집기와 WebView2를 초기화합니다. 리본 조작이나 키 입력 없이 읽기·적용 버튼의 이벤트를 호출합니다. 실행 전 Word를 닫고, 시험용 등록을 해제할 때까지 다른 Word 창을 열지 마세요. 다른 앱은 계속 사용할 수 있습니다. 숨겨진 WebView2에서 경고창과 설정창을 닫을 때는 실제 편집기의 닫힘 처리까지 검사합니다.

숨김 실행은 합본에 앞서 별도 문서에서 공백, 문자 참조처럼 생긴 문자열, 꺾쇠 URL을 확인합니다. 이어서 행렬 옆 수식을 고치고 행렬 열 정렬과 색을 실행 취소·다시 실행·저장 후 재열기까지 대조합니다.

[Word 시험](../scripts/native-pane/deep_public.py)이 임시 사본을 합치고 병합 셀과 중첩 표, 그림, 수식, 비교용 문단을 추가합니다. [작업창 시험](../scripts/native-pane/deep-public.mjs)은 고유한 일반 문단에 표시를 붙여 적용합니다. 본문, 수식 구조와 속성, 문단별 그림과 크기, 표, 차트 값, 각주, 필드, 구역을 적용 직후와 실행 취소·다시 실행 후에 대조합니다.

이어서 Word에서 문장, 수식, 바깥 표와 안쪽 표의 셀, 그림 크기를 바꿉니다. 표는 원본 표식으로 유지하고 작업창 전체가 예상한 Markdown과 일치하는지 두 번 읽어 확인합니다. 저장한 문서를 다시 열어 Word 본문과 개체를 비교합니다. 이 시험은 페이지별 시각 비교를 포함하지 않습니다. 공개 문서 시험의 버튼 응답 대기는 최대 95초입니다.

## 공개 Obsidian 노트로 실제 Word 검사

[Daniel Tyukov의 TU/e 노트](https://github.com/danieltyukov/tue-notes/tree/b7551bb9d698884e40efb15e602fe2c4aa7438a0)에서 아래 파일 중 하나를 줄바꿈까지 원본 그대로 별도 폴더의 `input.md`로 복사합니다. 같은 노트 디렉터리의 `attachments/` 내용은 시험 폴더의 `assets/`에, 볼트 기준 경로가 명시된 이미지는 그 경로 그대로 `assets/` 아래에 둡니다. 예를 들어 `5EMA0/attachments/sensitivity.png`는 `assets/5EMA0/attachments/sensitivity.png`로 복사합니다. 플러그인이나 볼트 설정은 필요 없습니다.

| 원본 파일 | 수식 | 표 | 삽입 그림 |
| --- | ---: | ---: | ---: |
| `5EMA0/Math II - 5EMA0.md` | 337 | 0 | 16 |
| `5EWA0/Electromechanics - 5EWA0.md` | 245 | 0 | 74 |
| `5EIB0/resit/Processor Design (resit) - 5EIB0.md` | 0 | 3 | 9 |
| `BEP/Bachelor End Project - BEP.md` | 313 | 11 | 26 |
| `5EPB0/Electromagnetics II - 5EPB0.md` | 365 | 0 | 195 |

`python -u scripts/native-pane/check.py --vault <시험폴더>`로 한 번에 한 노트를 검사합니다. 입력 파일 SHA-256으로 시험 대상을 확인한 후 임시 작업창에서 혼합 수식 모드로 적용합니다. 원문 그림 표기, 표와 셀, 이미지 수식의 LaTeX, 실행 취소·다시 실행, 저장 후 재열기를 확인합니다. 졸업 프로젝트의 누락 그림 6건과 PDF 1건은 원문 링크로 남아야 합니다. Word가 저장할 때 인접 수식을 분리할 수 있어 수식 수는 재열기 후 대조하며 저장 전후에는 수식 텍스트를 순서대로 비교합니다.
