# Obsidian in Word

Windows용 64비트 Word에서 선택한 내용을 마크다운으로 편집하고 다시 문서에 적용하는 추가 기능입니다. 편집기는 Word 작업창에서 열립니다.

## 설치와 업데이트

1. [Windows 빌드](https://github.com/onlyfr/obsidian-in-word/actions/workflows/windows-build.yml)에서 최근 성공한 `main` 실행을 열고 **Artifacts → windows-native**를 받습니다.
2. 안쪽 `obsidian-in-word-native.zip`까지 풀고, 파일을 계속 둘 폴더에서 64비트 PowerShell을 엽니다.
3. Word를 모두 닫고 다음 명령으로 현재 사용자에게 등록합니다.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\register.ps1
```

업데이트할 때는 Word를 닫고 같은 폴더에 새 패키지를 푼 뒤 등록 명령을 다시 실행합니다. 제거할 때는 명령 끝에 `-Remove`를 붙입니다.

## 문서 편집

1. **홈 → Markdown → 네이티브 편집기**를 엽니다.
2. Word에서 편집할 범위를 선택하고 **선택한 문단 읽기**를 누릅니다. 한 번에 최대 16,000자까지 읽습니다.
3. 작업창에서 수정한 뒤 아래 표에 맞는 버튼을 누릅니다. 결과는 Word에서 확인하고, 되돌릴 때는 Word에서 **Ctrl+Z**를 누릅니다.

| 선택 범위 | 편집 방법 |
| --- | --- |
| 문단 또는 문단 일부 | 텍스트, 강조, 목록, 수식 등을 고치고 **선택한 본문 적용**을 누릅니다. |
| 표·도형을 포함한 본문 | Word 원본 표식을 유지하고 주변 문단을 고칩니다. 일반 문단 한 곳만 수정했다면 **한 문단만 적용**을 사용합니다. |
| 일반 표 전체 | 마크다운 표에서 셀을 고치고 **수정한 셀 적용**을 누릅니다. |
| 병합·중첩 표나 그림이 있는 표 | 바깥 표 전체를 읽고 `[2행 3열]` 같은 주소 뒤의 텍스트만 고칩니다. 여러 셀을 함께 적용할 수 있습니다. |

Word에서 선택이나 원본이 바뀌어 적용이 중단되면 초안을 복사해 두고 해당 범위를 다시 읽으세요. [표·그림·도형 편집 범위](docs/object-model.md)

## 자주 쓰는 설정과 단축키

- **설정 → 옵션 → 화면 설정**에서 한국어·English와 라이트·다크를 선택합니다. 기본값은 한국어와 라이트입니다.
- **Ctrl+P** 또는 **명령**으로 실행 취소, 다시 실행, 설정, 수식 미리보기와 활성 플러그인 명령을 검색합니다. 방향키로 선택하고 Enter로 실행하거나 Esc로 닫습니다.
- **수식**은 `$x^2$`처럼 한 줄에 쓰거나 `$$…$$`로 독립 수식을 만듭니다. 커서를 수식에 두면 하단에 미리보기가 나타납니다. Word 출력은 **설정 → 옵션 → 수식**에서 선택합니다. [수식 출력과 글꼴](docs/unsupported-syntax.md)
- **설정 → 커뮤니티 플러그인**에서 LaTeX Suite를 설치하고 켭니다. 기본 `mk`와 `dm`을 유지하려면 **스니펫 추가**를 사용하세요. [사용자 스니펫과 백업](docs/plugin-compat.md)

## 개발

[빌드와 실제 Word 검사](docs/native-word-transition.md) · [코드 구조](docs/implementation-plan.md) · [로드맵](docs/roadmap.md)

Microsoft 및 Obsidian과 무관한 비공식 프로젝트입니다.
