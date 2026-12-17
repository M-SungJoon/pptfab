# 피티팹 PPT-Fab

**보고서형 PPTX를 위한 디자인 시스템.** 착수보고 · 주민설명회 · 사후환경영향조사 제안처럼 *근거와 숫자로 설득하는* 발표자료를 한 가지 감각으로 만듭니다. Claude가 이 규칙대로 PPTX를 만들도록 **스킬**로 묶었습니다.

- 브랜드북: [`plugins/pptfab/skills/pptfab/project/README.md`](plugins/pptfab/skills/pptfab/project/README.md)
- 디자인 시안(색 팔레트 8종 × 글꼴 3종 × 표지 디자인 17종 미리보기): https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5

## 필요한 환경

| | 필요 |
|---|---|
| OS | Windows 10/11 |
| 앱 | PowerPoint 데스크톱 (글꼴 포함 저장 · PNG/PDF 내보내기) |
| 그 밖 | Python 3.10 이상 — 처음 한 번 `SETUP.cmd`가 패키지와 글꼴을 설치합니다 |

## 설치 — 셋 중 하나

### ① Claude Code / Claude 데스크톱 앱 (권장, 업데이트 자동)

```
/plugin marketplace add M-SungJoon/pptfab
/plugin install pptfab@pptfab
```

업데이트: `/plugin marketplace update pptfab`

### ② claude.ai에 스킬로 올리기

1. [Releases](https://github.com/M-SungJoon/pptfab/releases)에서 `pptfab-skill.zip`을 받습니다.
2. claude.ai *설정 › 기능 › 스킬*에서 zip을 올립니다.

claude.ai 환경에는 PowerPoint가 없어 **초안 PPTX까지만** 만듭니다. 글꼴 포함 · PNG/PDF 내보내기는 Windows PC에서 합니다.

### ③ 폴더째 쓰기 (Codex · Gemini/Antigravity 포함)

저장소를 받아 `plugins/pptfab/skills/pptfab` 폴더를 엽니다. Codex는 `AGENTS.md`, Gemini·Antigravity는 `GEMINI.md`를 읽습니다.

## 처음 한 번 — SETUP.cmd

설치한 스킬 폴더(`plugins/pptfab/skills/pptfab`, 플러그인으로 설치했다면 Claude가 경로를 알려 줍니다)의 **`SETUP.cmd`를 직접 더블클릭**합니다. Python 패키지 · 글꼴(Pretendard · Freesentation · 나눔고딕)을 설치하고 점검까지 합니다.

## 쓰기

```
피티팹으로 착수보고 PPT 만들어 줘. 구성은 sample.pptx, 내용은 memo.docx
```

Claude가 디자인 시안을 열고 CI · 색 팔레트 · 글꼴 · 표지 디자인을 선택지로 물은 뒤 빌드합니다.

## 관리자 — 새 버전 내보내기

작성 폴더(`field-deck/`)에서:

```
python project/tools/fd_make_repo.py <이 저장소 폴더> [--version X.Y.Z]
```

스킬 폴더와 매니페스트를 다시 만들고 `release/pptfab-skill.zip`을 만듭니다. 커밋 · 푸시한 뒤 GitHub Release에 zip을 올립니다. 버전을 올려야 플러그인 사용자에게 업데이트가 갑니다.

## 라이선스

제3자 구성요소(글꼴 · 아이콘)의 라이선스는 [`NOTICE.md`](NOTICE.md)에 있습니다. 이 저장소 자체는 [MIT License](LICENSE)입니다.
