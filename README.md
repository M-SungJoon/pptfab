# 피티팹 PPT-Fab

**보고서형 PPTX를 위한 디자인 시스템.** 착수보고 · 주민설명회 · 사후환경영향조사 제안처럼 *근거와 숫자로 설득하는* 발표자료를 한 가지 감각으로 만듭니다. AI(Claude Code · Codex · Antigravity/Gemini)가 이 규칙대로 PPTX를 만들도록 키트로 묶었습니다.

- 브랜드북: [`plugins/pptfab/skills/pptfab/project/README.md`](plugins/pptfab/skills/pptfab/project/README.md)
- 디자인 시안(색 팔레트 8종 × 글꼴 3종 × 표지 디자인 17종 미리보기): https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5

## 필요한 환경

Windows 10/11 · PowerPoint 데스크톱 · Python 3.10 이상(없으면 설치 중에 설치를 제안합니다)

## 설치 — 모든 AI 앱 공통

1. [Releases](https://github.com/M-SungJoon/pptfab/releases/latest)에서 `pptfab-skill.zip`을 받아 압축을 풉니다.
2. 풀린 `pptfab` 폴더의 **`INSTALL.cmd`를 더블클릭**합니다. AI 앱 안에서 실행하지 말고 탐색기에서 직접 실행하세요.
3. 끝. 압축 푼 폴더는 지워도 됩니다.

`INSTALL.cmd`가 하는 일:

| 순서 | 내용 |
|---|---|
| 1 | GitHub 최신 릴리스를 `%LOCALAPPDATA%\pptfab`에 설치 (PC에 한 벌) |
| 2 | Python 패키지 · 글꼴(Pretendard · Freesentation · 나눔고딕) 설치, 선택하면 gpt-image 스킬도 설치 |
| 3 | 설치된 AI 앱에 연결 — 아래 표 |

| 앱 | 연결 방법 |
|---|---|
| Claude Code (데스크톱 앱 포함) | `~/.claude/skills/pptfab` → 키트 폴더 연결. "피티팹"이라고 말하면 스킬이 자동으로 불려 옵니다 |
| Codex | `~/.codex/skills/pptfab` 연결 + `~/.codex/AGENTS.md`에 안내 문단 |
| Antigravity · Gemini CLI | `~/.gemini/GEMINI.md`에 안내 문단 |

안내 문단은 `<!-- pptfab:begin -->` ~ `<!-- pptfab:end -->` 구간만 쓰고 고칩니다. 처음 고칠 때 원래 파일을 `*.pptfab.bak`으로 남깁니다. 앱을 나중에 설치했다면 `INSTALL.cmd`(또는 `UPDATE.cmd`)를 다시 실행하면 연결됩니다.

> claude.ai(웹)만 쓴다면 `pptfab-skill.zip`을 *설정 › 기능 › 스킬*에 올립니다. PowerPoint가 없는 환경이라 초안 PPTX까지만 만듭니다.

## 쓰기

아무 프로젝트 폴더에서:

```
피티팹으로 착수보고 PPT 만들어 줘. 구성은 sample.pptx, 내용은 memo.docx
```

키트는 `%LOCALAPPDATA%\pptfab` 한 곳에 있고, 덱 · 빌드 스크립트 · 그림은 그 프로젝트 폴더에 만들어집니다. 열려 있던 앱은 새 세션부터 반영됩니다.

## 업데이트 · 제거

| | 실행할 파일 |
|---|---|
| 업데이트 | `%LOCALAPPDATA%\pptfab\UPDATE.cmd` |
| 제거 | `%LOCALAPPDATA%\pptfab\UNINSTALL.cmd` (글꼴 · Python 패키지는 남김) |

## 라이선스

이 저장소는 [MIT License](LICENSE)입니다. 글꼴 · 아이콘 같은 제3자 구성요소는 각자의 라이선스를 따르며 [`NOTICE.md`](NOTICE.md)에 정리했습니다.
