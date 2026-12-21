# 네이티브 추가 기능 빌드와 검증

설치와 업데이트는 [README](../README.md)를 참고합니다. 아래 명령은 Windows에서 저장소 루트를 기준으로 실행합니다.

## 빌드

[Windows 빌드 워크플로](../.github/workflows/windows-build.yml)는 Node.js 22와 .NET SDK 10을 사용합니다. 편집기를 먼저 빌드하면 .NET 프로젝트가 번들을 패키지에 포함합니다.

```powershell
npm.cmd ci
npm.cmd test
npm.cmd run build -- --mode word-native
dotnet build native/word-addin/NativePane.csproj -c Release
```

출력 폴더는 `native/word-addin/bin/Release/net48`입니다. 등록 스크립트와 DLL, `editor`, `runtimes`를 함께 배포합니다.

## 실제 Word 검사

64비트 데스크톱 Word, WebView2, Python과 pywin32가 필요합니다. Word를 닫고 테스트 계정에 네이티브 추가 기능이 등록되어 있는지 확인합니다. 검사기는 임시 사본을 등록하므로 기존 등록이 있으면 중단합니다. 검사 중에는 Word 창의 선택이나 포커스를 바꾸지 마세요.

```powershell
python -u scripts/native-pane/check.py
python -u scripts/native-pane/check.py --plugins
python -u scripts/native-pane/check.py --long
python -u scripts/native-pane/check.py --notes
python -u scripts/native-pane/check.py --protected
python -u scripts/native-pane/check.py --boundaries
python -u scripts/native-pane/check.py --embeds
python -u scripts/native-pane/check.py --lists
python -u scripts/native-pane/check.py --complex-scopes
python -u scripts/native-pane/check.py --dense
python -u scripts/native-pane/check.py --hybrid-edit
python -u scripts/native-pane/check.py --many-math
```

- `--hybrid-edit`는 한 문단에 Word 수식과 자동으로 그림이 된 수식을 넣고 주변 글, 각 수식, 수식 형식을 변경합니다. 각 단계의 실행 취소와 다시 실행, 두 문서 간 전환, 저장 후 재열기, 긴 그림 수식의 원문 복원과 재편집을 검사합니다.
- `--many-math`는 합성 수식, 표, 그림, 각주, 목록, 본문 줄바꿈과 표시 수식 정렬을 확인합니다. `OIW_COUNT`는 반복 행 수(기본 400), `OIW_MODE`는 `hybrid` 또는 `images`입니다. 수식은 행 수보다 4개 많습니다. 시간에는 작업창을 열고 적용 완료 표시를 확인하는 과정이 포함됩니다.
- `--lists`는 실제 글머리표와 숫자 목록, 굵은 글씨와 숨겨진 책갈피를 검사합니다. `--complex-scopes`는 중첩 콘텐츠 컨트롤, 표를 감싸는 책갈피, 변경 추적을 함께 검사합니다.
- `--dense`는 196,039자와 책갈피 1,001개가 있는 문서에서 303문단을 세 번 읽고 한 문단을 삭제한 뒤 실행 취소합니다. 마지막에는 한 문단만 적용합니다. 시간에는 작업창 UI 응답 대기가 포함됩니다.
- `--notes`는 임시 이미지와 합성 문장을 사용해 본문·표 안 이미지, 크기·정렬, 인라인 서식 왕복 및 원본 파일 삭제 후 재열기를 확인합니다.
- `--long`은 200,001자 거부와 빈 문서에 200,000자 적용, 제목·표·수식·코드 보존 및 실행 취소와 다시 실행을 검사합니다.
- 기본 검사는 문단 서식, 수식과 그림, 병합·중첩 표, 외부 수정 충돌, 실행 취소와 다시 실행, 저장 후 재열기를 확인합니다. 대형 문서에서는 선택 영역을 세 번 수정하고 주변 개체와 서식을 비교합니다.
- `--plugins`는 네트워크를 사용합니다. 언어·테마 전환, LaTeX Suite 다운로드와 활성화, 수식 미리보기, 명령 팔레트, 스니펫 추가와 복원을 확인합니다.

ZIP으로도 검사하려면 먼저 `$env:OIW_NATIVE_PACKAGE`에 압축을 푼 `register.ps1`의 상위 폴더 경로를 지정합니다.

## 새 환경에서 확인할 항목

Word가 설치된 새 Windows 계정에서 최초 등록, 리본 표시, 편집 및 저장, Word 재시작, 등록 해제를 순서대로 확인합니다. 이 검사는 별도 환경 준비 전까지 보류합니다.

[검사 스크립트](../scripts/native-pane/check.py) · [날짜별 시험 기록](testing/README.md)
