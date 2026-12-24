# 피티팹 PPT-Fab

**보고서형 PPTX를 위한 디자인 시스템.** 착수보고 · 주민설명회 · 사후환경영향조사 제안처럼 *근거와 숫자로 설득하는* 발표자료를 한 가지 감각으로 만듭니다. AI(Claude Code · Codex · Antigravity/Gemini)가 이 규칙대로 PPTX를 만들도록 키트로 묶었습니다.

- 브랜드북: [`plugins/pptfab/skills/pptfab/project/README.md`](plugins/pptfab/skills/pptfab/project/README.md)
- 디자인 시안(색 팔레트 8종 × 글꼴 3종 × 글자 크기 2종 × 표지 디자인 17종 미리보기): https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5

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

## AI에게 설치 맡기기

아래 프롬프트를 AI 앱(Claude · Codex · Antigravity 등)에 그대로 붙여 넣습니다. **`INSTALL.cmd`는 AI가 아니라 직접 더블클릭**합니다 — 앱 안에서 실행하면 그 앱 전용 공간에 설치되어 다른 앱과 PowerPoint가 키트 · 글꼴을 못 볼 수 있습니다.

**① 설치**

```
피티팹(PPT-Fab)을 설치하려고 해.
1. https://github.com/M-SungJoon/pptfab/releases/latest/download/pptfab-skill.zip 을 내 다운로드 폴더에 받아서 압축을 풀어 줘.
2. 풀린 pptfab 폴더를 탐색기로 열어 줘.
3. INSTALL.cmd는 네가 실행하지 말고, 내가 직접 더블클릭하라고 안내해 줘.
```

**② 설치 확인** — `INSTALL.cmd`가 끝나면 AI 앱을 새로 시작한 뒤:

```
피티팹이 제대로 설치됐는지 확인해 줘. %LOCALAPPDATA%\pptfab\VERSION 버전을 알려 주고, python "%LOCALAPPDATA%\pptfab\project\tools\fd_check_setup.py" 를 실행해서 MISSING 항목이 있으면 알려 줘.
```

**③ 처음 써 보기** — 아무 프로젝트 폴더에서:

```
피티팹으로 착수보고 PPT 만들어 줘. 구성은 sample.pptx, 내용은 memo.docx
```

Codex나 Antigravity가 피티팹을 알아듣지 못하면 ③ 앞에 `%LOCALAPPDATA%\pptfab\AGENTS.md를 읽고 그대로 따라 줘.`를 붙입니다(Antigravity는 `GEMINI.md`). 다운로드 링크는 늘 최신 릴리스를 가리키므로 버전이 바뀌어도 프롬프트는 그대로입니다.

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
