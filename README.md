# esg-daily-quote

매일 ESG 관련 기사·칼럼·인터뷰에서 **'오늘의 ESG 한마디'** 후보 문장을 찾아,
화자·출처와 함께 정리하고 운영관리 엑셀의 `오늘의 한마디` 탭 형식에 맞게
**다음 번호로 붙여넣을 한 줄**을 만들어 주는 [Claude Code](https://claude.com/claude-code) 스킬입니다.

## 무엇을 하나요

- **읽기(안정)** — 엑셀 `오늘의 한마디` 탭에서 다음 일련번호와 기존 항목을 읽어 중복을 방지합니다. (파일이 Excel에 열려 있어도 안전하게 읽습니다.)
- **문장 찾기** — 한경ESG 등 국내 출처와 해외 ESG 칼럼/인터뷰에서 소개할 한 문장을 고릅니다.
- **정리** — 내용/인물/출처(하이퍼링크) 형식으로 다듬어 바로 붙여넣을 한 줄을 제시합니다.
- **(옵션) 자동 추가** — 파일이 닫혀 있을 때만, 직전 행 서식을 복사해 새 행을 추가합니다.

> 기본 동작은 **반자동**입니다. 후보를 사용자에게 보여주고 확인받은 뒤에만 엑셀에 반영합니다.

## 구성

```
esg-daily-quote/
├── SKILL.md                    # 스킬 정의 + 작업 절차(핵심)
└── scripts/
    ├── read_context.ps1        # 다음 No. + 기존 항목(JSON) 추출 (읽기 전용, 안전)
    └── append_quote.ps1        # 새 한마디 1건 추가 (Excel COM, 파일이 닫혀 있을 때만)
```

## 설치

Claude Code 스킬 폴더에 복사하면 됩니다.

```powershell
Copy-Item -Recurse .\esg-daily-quote "$env:USERPROFILE\.claude\skills\"
```

이후 Claude Code에서 `/esg-daily-quote` 로 호출하거나, ESG 한마디 관련 요청 시 자동으로 사용됩니다.

## 사용법

대상 엑셀 경로는 스크립트의 `-Path` 인자로 넘깁니다. (기본값은 `.\ESG_운영관리.xlsx`)

```powershell
# 1) 컨텍스트 읽기 — 다음 번호와 기존 항목
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$env:USERPROFILE\.claude\skills\esg-daily-quote\scripts\read_context.ps1" `
  -Path ".\ESG_운영관리.xlsx"

# 2) (옵션) 엑셀에 바로 추가 — 파일이 닫혀 있을 때만
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$env:USERPROFILE\.claude\skills\esg-daily-quote\scripts\append_quote.ps1" `
  -Content "문장" -Person "이름, 직함" -Url "https://기사링크" -Path ".\ESG_운영관리.xlsx"
```

자세한 절차·탭 구조·선정 기준은 [`SKILL.md`](./SKILL.md)를 참고하세요.

## 참고

- 스크립트는 한글을 포함하므로 **UTF-8 BOM**으로 저장되어야 합니다 (Windows PowerShell 5.1 호환).
- `append_quote.ps1`은 Excel COM을 사용합니다. 대상 파일이 크거나 열려 있으면 불안정할 수 있어, 실패 시 붙여넣기 방식으로 대체합니다.
- SKILL.md에 언급된 `esg-quote-hunter` 서브에이전트는 선택 사항이며 이 저장소에는 포함되어 있지 않습니다.

## 환경

- Windows + Windows PowerShell 5.1
- Microsoft Excel (자동 추가 기능 사용 시)
