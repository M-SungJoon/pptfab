# 피티팹 PPT-Fab

**이름** — 국문 **피티팹**, 영문 **PPT-Fab**. 둘은 같은 시스템의 이름입니다. 사용자가 *피티팹 · 피티 팹 · PPT-Fab · PPT Fab · PPTFab · pptfab* 중 어느 것으로 부르든, 또는 이 시스템의 옛 이름(Field Deck)으로 부르든 이 브랜드북을 따라 덱을 만듭니다. 제목에는 두 이름을 함께 적습니다(*피티팹 PPT-Fab*).

**보고서형 PPTX를 위한 디자인 시스템.** 착수보고 · 주민설명회 · 사후환경영향조사 제안 같은 *근거와 숫자로 설득하는* 발표자료를 한 가지 감각으로 묶습니다. 주제가 바뀌어도(환경평가, 공공사업, 내부 보고, AI 사례 공유) 그대로 씁니다.

- **Built from:** 실제 사용된 발표자료 3종(전략환경영향평가 착수보고 · 에너지시설 주민설명회 · 산업단지 사후환경영향조사), 무료 템플릿 4종(원형 게이지 · 아이콘 카드 · 쉐브론 흐름 · 진행 막대), HTML 발표자료 2종(Pretendard · #004442 계열 딥그린).
- **Palette:** Color Hunt [`#004445 #2C786C #F8B400 #FAF5E4`](https://colorhunt.co/palette/0044452c786cf8b400faf5e4)에서 출발했고, 앰버만 한 단계 차분한 **#EAA700**으로 바꿔 씁니다. 레퍼런스에서 가장 완성도 높던 사후환경영향조사 자료의 딥그린(#004442)과 HTML 자료의 베이지(#F2F0E8)를 거의 그대로 잇는 조합입니다.
- **Canvas:** 16:9, 13.333 × 7.5 in. 모든 수치는 1280 × 720 px 기준이며 **1px = 0.75pt** 입니다.

### 용어 — 덱마다 고르는 세 가지와 미리 보는 곳
| 용어 | 뜻 | 종류 | 코드 · 파일 |
|---|---|---|---|
| **색 팔레트** | 슬라이드 전체의 색. 짙은 색 · 보조 · 강조 · 바탕 네 역할의 조합 | 8종(기본 포레스트) | `FD_PALETTE`, `tools/fd_presets.py` (§3-2) |
| **글꼴** | 제목 · 본문 글꼴 | 3종(기본 Pretendard) | `FD_FONT` (§3-2) |
| **표지 디자인** | 표지 · 목차 · 간지에 까는 라인 드로잉 그림 한 벌 | 사업유형별 17종(미리 생성) · 새로 생성 · 가진 이미지 | `theme` id, Assets › Themes, 패턴 ThemeSet (§8-1) |
| **디자인 시안** | 위 세 가지의 조합을 실제 슬라이드로 렌더해 둔 미리보기 페이지 | — | [https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5](https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5) |

- **"테마"는 단독으로 쓰지 않습니다.** PowerPoint 파일 안의 색 · 글꼴 설정은 *PowerPoint 테마 색 · 테마 글꼴*처럼 PowerPoint를 붙여 부릅니다. 코드와 파일 이름의 `theme` · `Themes` · `ThemeSet`은 *표지 디자인*을 가리키며, 호환을 위해 이름은 그대로 둡니다.

---

## 1. 원칙

1. **제목은 주제, 결론은 메시지 바.** 제목(`title`) 아래에 리드 줄을 두지 않습니다. 제목은 "무엇에 대한 슬라이드인지"를, 결론("그래서 무엇인지")은 하단 키 메시지 바가 말합니다.
2. **하단 키 메시지 바 — 넣기 전에 반드시 확인.** 레퍼런스(사후환경영향조사 자료)의 시그니처 — 딥그린 띠 위에 크림 문장, 핵심 구절만 앰버(`accent`). 슬라이드당 하나. **어느 슬라이드에 넣을지는 AI가 정하지 않습니다.** 후보 슬라이드와 문장 초안을 표로 보여 주고, 사용자가 고른 슬라이드에만 넣습니다(§10 3단계).
3. **앰버는 한 번, 의미가 있을 때만.** `accent`는 슬라이드당 하나의 아이디어(핵심 수치, 지연 항목, 강조 막대)에만. 두 군데 이상 칠하면 아무것도 강조되지 않습니다. **절차 단계·대등한 카드를 나열할 때 앰버를 그중 한 칸의 색(마지막 단계, 번갈아 칠하기 등)으로 쓰지 않습니다.** 키 메시지나 본문이 그 항목을 짚을 때만 앰버로 표시하고, 짚는 항목이 없으면 앰버 없이 둡니다.
4. **크림 종이 위의 딥그린.** 배경은 흰색(`surface-000`), 묶음은 크림 패널(`surface-100`), 구조는 딥그린(`brand-fill`). 회색 대신 따뜻한 크림·샌드 계열을 씁니다.
5. **숫자는 크게, 근거는 작게.** KPI는 `kpi` 스타일로 크게, 출처·법 조항·Note는 `caption`으로 `ink-muted`.

## 2. 슬라이드 구조 (SlideFrame)

| 영역 | 위치 | 내용 |
|---|---|---|
| Header | top 22px, 높이 87px | 섹션 태그(`fd-tag`, pill, y 22) · **10px 띄고** 제목 32px/800 `brand`(y 58) · 우상단 로고 슬롯 · **y 107 구분선 2px 그라데이션**(#004445 → #347C73 → #769E9F → `line`). **리드 줄 없음** |
| Body | top 128px ~ bottom 80px(바) / 48px(꼬리말) | 12컬럼, gutter 24px(`space-6`), 좌우 여백 48px(`space-12`) |
| Message bar | 하단 64px | `palette-deep` → `palette-deep-2` 그라데이션 배경, 좌측 라벨(KEY MESSAGE/결론), 중앙 문장 21.33px(16pt)/700, 강조는 `palette-amber`, **오른쪽 끝에 페이지 번호**(크림 70%) |
| Footer | 하단 16px | 메시지 바가 없을 때: **오른쪽 페이지 번호만**(`caption`, `ink-muted`). 왼쪽 출처 줄은 두지 않습니다 |

- **페이지 번호는 모든 본문 슬라이드에, 늘 같은 자리**(오른쪽 아래, x 1132–1232 · y 690)에 들어갑니다. 메시지 바가 있는 장도 자리는 같고 색만 바 위에서 읽히게 바뀝니다(#B3C7C0).
- **표지·간지**는 `data-theme="dark"`(딥그린 바탕)를 씁니다. 본문 슬라이드는 항상 light.

### 2-1. 슬라이드 마스터 — 장(章)마다 하나

PPTX는 슬라이드에 머리·꼬리를 직접 그리지 않습니다. **장마다 슬라이드 마스터를 하나씩** 만들고, 슬라이드에는 그 마스터의 레이아웃을 적용합니다. 장 이름·태그를 바꿀 때 마스터 한 곳만 고치면 되고, 페이지 번호는 자동 필드로 매겨집니다.

| 마스터 | 레이아웃 | 레이아웃이 갖는 것 | 슬라이드에 남는 것 |
|---|---|---|---|
| `PPT-Fab · 공통` | 표지 · 표지 사진 · 목차 | 표지 디자인 그림 + 그라데이션(표지 사진은 어두운 바탕만) | 표지 문구, 목차 항목(표지 사진은 사진도) |
| `Ⅰ 과업의 개요` 등 장마다 | 간지 | 표지 디자인의 간지 그림, CHAPTER, 장 번호(앰버), 장 제목 개체 틀 | 장 제목, 하위 목차(최대 4줄) |
| 〃 | 본문 | (마스터에서) 섹션 태그 · 로고 · 그라데이션 구분선 · 제목 개체 틀 · 오른쪽 아래 페이지 번호 | 제목, 본문 도형·표·차트 |
| 〃 | 본문 + 키 메시지 | 위 + 메시지 바 · KEY MESSAGE · 문장 개체 틀 · 페이지 번호(`본문`과 같은 자리, 바 위 #B3C7C0) | 제목, 메시지 문장, 본문 |

- 마스터 이름 = 섹션 태그 문구(예: `Ⅱ 과업 수행 계획`). PowerPoint 테마 색 12슬롯과 테마 글꼴(고른 글꼴)은 모든 마스터에 같이 들어갑니다.
- 제목은 반드시 제목 개체 틀에 씁니다(개요 보기·접근성·목차가 이를 읽습니다). 메시지 문장도 개체 틀에 쓰고, 강조 구절만 글꼴 색 #EAA700.
- 새 장을 더하려면 *보기 › 슬라이드 마스터*에서 장 마스터를 복제해 이름·태그·간지 번호·제목을 바꿉니다. 빌드할 때는 `tools/fd_master.py`가 만듭니다(§10).

## 3. 색

| 역할 | 토큰 | 값 | 쓰는 곳 |
|---|---|---|---|
| 브랜드(채움) | `brand-fill` | #004445 | 헤더 태그, 카드 탭, 아이콘 상자, 칩, 메시지 바 — 내용 안에서는 톤 그라데이션으로 |
| 글자 | `ink` / `ink-sub` | #1E1E1E / #4D4D4D | 모든 본문·표 글자 / 세부(수준 2)만 |
| 브랜드(글자) | `brand` | #004445 | 제목, 강조 명사, 표 속 핵심 숫자 |
| 보조 틸 | `brand-2` | #2C786C | 카드 제목, 날짜 메모, 단계 2, 차트 2 |
| 톤 단계 | `palette-deep-2` · `palette-teal-1` · `palette-teal-2` · `palette-mist` | #0D5054 · #206664 · #347C73 · #769E9F | 그라데이션 정지점, 순서 단계 |
| 표 머리 채움 | `brand-tint` / `brand-tint-2` | #DCEBE6 / #EEF4F1 | 톤 1 / 톤 2 표의 머리행 |
| 크림 | `surface-100` | #FAF5E4 | 카드·패널 바탕 |
| 앰버 | `accent` / `accent-ink` | #EAA700 / #8A5F00 | 강조 채움 / 밝은 바탕 위 강조 글자 |
| 위험 | `risk` | #C2410C | 과태료·위반·지연 — 글자와 4px 마커만 |

### 3-1. 한 색, 톤으로 나누기 — 딥그린 단일 계열

색상은 **딥그린 한 계열**만 씁니다(보조 색상 계열 없음). 단조로움은 **그라데이션 + 의미 묶음별 톤**으로 풉니다.

| 톤 | 채움(탭·태그·아이콘 상자·칩·진한 표 머리) | 선(탭 아래 경계선) | 언제 |
|---|---|---|---|
| **틀** | 섹션 태그 #004445 → #0D5054 → #206664 · 메시지 바 #004445 → #0D5054 | 머리 구분선 #004445 → #347C73 → #769E9F → `line` | 섹션 태그·제목·구분선·메시지 바. 슬라이드마다 같음 |
| **톤 1** | #004445 → #0D5054 → #206664 | #004445 → #347C73 → #769E9F | 슬라이드의 첫 번째 의미 묶음(기본값) |
| **톤 2** | #206664 → #347C73 | #347C73 → #769E9F → 투명 | 두 번째 의미 묶음(예: 4p 과업 개요 / 추진경위, 6p 전략 / 기후변화 표) |

- **같은 자격의 항목은 같은 톤.** 4~5개 카드가 대등하면 모두 톤 1입니다. 톤을 번갈아 쓰면 없는 위계가 생깁니다.
- **순서가 있는 단계**(절차·STEP)만 #004445 → #0D5054 → #206664 → #347C73 램프로 진해짐 → 옅어짐을 나타냅니다. 램프에 앰버를 잇지 않습니다(마지막 단계·도착점도 램프 색). 크림 글자를 얹을 수 있는 가장 옅은 채움은 #347C73(4.5:1). #769E9F는 선 끝과 잉크 글자 바탕에만 씁니다.
- PowerPoint: 채움 *그라데이션 채우기 › 선형 0°*, 정지점 위 표 그대로. 선은 *선 › 그라데이션 선*.

규칙
- 흰·크림 바탕 위 글자에 `accent`(#EAA700)를 쓰지 않습니다 — 대비 약 2.1:1. 대신 `accent-ink`. 딥그린 위 앰버 글자는 5.2:1로 통과합니다.
- 앰버 위 글자는 `on-accent`(딥 잉크), 딥그린 위 글자는 `on-brand`(크림).
- 모든 글자 토큰은 놓이는 바탕에서 4.5:1 이상(각 토큰 usage에 수치 기재). 가장 옅은 글자는 `ink-muted`.
- 차트는 `chart-1 → chart-5` 순서. 강조할 막대 하나만 `chart-3`(앰버), 비교 기준은 `chart-5`(샌드).

### PowerPoint 테마 색 매핑
디자인 → 디자인 탭 → 적용 → 색 → *색 사용자 지정*에 그대로 입력합니다.

| 슬롯 | 값 | | 슬롯 | 값 |
|---|---|---|---|---|
| 텍스트/배경 - 어둡게 1 | #1E1E1E | | 강조 1 | #004445 |
| 텍스트/배경 - 밝게 1 | #FFFFFF | | 강조 2 | #2C786C |
| 텍스트/배경 - 어둡게 2 | #004445 | | 강조 3 | #EAA700 |
| 텍스트/배경 - 밝게 2 | #FAF5E4 | | 강조 4 | #8FB9A8 |
| 하이퍼링크 | #2C786C | | 강조 5 | #C9C0A3 |
| 열어 본 하이퍼링크 | #5F6E6A | | 강조 6 | #C2410C |

### 3-2. 색 팔레트 · 글꼴 — 8가지 × 3가지 중 고르기
이 브랜드북의 색값과 컴포넌트 미리보기는 모두 **기본 조합(포레스트 + Pretendard)** 입니다. 덱을 만들 때 아래 색 팔레트와 글꼴 중 하나씩 골라 바꿀 수 있습니다. 바뀌는 것은 색과 글꼴뿐이고, 레이아웃·크기·컴포넌트·대비 기준(§3)은 모든 조합에서 같습니다. 모든 조합을 실제 슬라이드로 보려면 **디자인 시안**(https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5)을 엽니다.

- **고르는 법** — 빌드할 때 환경변수 `FD_PALETTE`(색 팔레트 id)와 `FD_FONT`(글꼴 id)를 줍니다. 없으면 기본 조합입니다. 예: `$env:FD_PALETTE="harbor"; $env:FD_FONT="pretendard"; python tools/fd_build_starter.py`. 표지 디자인 그림(표지·목차·간지)은 `fd_master.theme_dir()`가 고른 색으로 자동으로 다시 칠합니다(`fd_theme_recolor.py`, 임시 폴더에 보관). 모든 색값은 `tools/fd_presets.py`의 네 가지 역할 색(짙은 색 · 보조 · 강조 · 바탕)에서 같은 공식으로 만들고, 대비 기준을 넘을 때까지 자동으로 조정합니다. `python tools/fd_presets.py`가 팔레트별 대비 점검표를 보여 줍니다(LOW 0이어야 함).
- **덱을 시작할 때 묻기** — 사용자가 색·글꼴을 말하지 않았으면 §10 0단계에서 CI와 함께 물어보고, 답이 없으면 기본 조합으로 만듭니다.

| 순서 | id | 이름 | 모드 | 짙은 색 | 보조 | 강조 | 바탕 | 참고 |
|---|---|---|---|---|---|---|---|---|
| 1 | `forest` | 포레스트 (기본) | 어두운 | #004445 | #2C786C | #EAA700 | #FAF5E4 | 이 브랜드북의 값 그대로 |
| 2 | `peacock` | 피콕 | 어두운 | #184848 | #007878 | #A8C030 | #E6F2E7 | 포레스트와 같은 청록 계열, 강조는 올리브 그린 |
| 3 | `ocean` | 오션 블루 | 어두운 | #1B365D | #005A9C | #60C1E5 | #F4FAFC | |
| 4 | `harbor` | 하버 블루 | **밝은** | #22456A | #3368A0 | #0C59D1 | #EDF7FE | 글자 강조는 #09439D. 노트 카드와 핵심 메시지 띠의 바탕을 서로 바꿔 씀(띠 #C2D6F4) |
| 5 | `midnight` | 미드나잇·틸 | 어두운 | #1C2541 | #3A506B | #5BC0BE | #F3F4F1 | |
| 6 | `darkyellow` | 다크·옐로 | 어두운 | #222831 | #4F5966 | #FFD369 | #EEEEEE | |
| 7 | `blush` | 블러시·차콜 | 어두운 | #4A4A4A | #A8737F | #440E14 | #FFF5F5 | 강조가 짙어 핵심 메시지 띠는 연한 분홍 띠 + 버건디 강조. 표지·간지의 장 번호는 밝힌 로즈 #E68791 |
| 8 | `charcoal` | 차콜·오렌지 | 어두운 | #303841 | #4F7F86 | #FF7B52 | #EFE8DD | |

| id | 글꼴 | 참고 |
|---|---|---|
| `pretendard` | Pretendard (기본) | 다섯 굵기(400~800) |
| `freesentation` | Freesentation | 다섯 굵기(4 Regular ~ 8 ExtraBold). 쓰는 PC에 설치해야 함 |
| `nanum` | 나눔고딕 | 굵기가 4단계뿐이라 500→Regular, 600→Bold로 묶이고, 글자 폭이 넓어 흐름도 칸에서 줄이 넘어갈 수 있음. 쓰는 PC에 설치해야 함 |

- **두 모드** — *어두운 모드*: 표지·목차·간지·핵심 메시지 띠가 짙은 색 바탕 + 바탕색 글자 + 강조색 구절. *밝은 모드*(하버 블루): 같은 자리가 바탕색 위 짙은 색 글자 + 진한 강조 구절, 핵심 메시지 띠는 연한 띠. 연한 강조색은 칠로만 쓰고 글자에는 짙게 맞춘 강조 글자색을 씁니다.
- **강조색 = 앰버 규칙** — 다른 색 팔레트에서는 그 팔레트의 강조색이 `accent`(앰버) 자리를 그대로 맡습니다. §1-3의 "한 번, 의미가 있을 때만" 규칙도 같습니다.
- **짙은 강조색** — 강조색이 짙은 바탕에서 4.5:1이 안 되면 짙은 바탕 위(장 번호 등)에서는 밝힌 강조색을 쓰고, 핵심 메시지 띠는 연한 띠로 바꿔 강조색을 그대로 씁니다(블러시·차콜).
- **포레스트가 아닌 조합에서 이 브랜드북의 색값(#004445 등)을 직접 쓰지 않습니다.** 도구가 주는 값(`fd_presets.tokens(id)`)을 씁니다.

## 4. 타이포그래피

한 서체, **Pretendard**(400·500·600·700·800). 대체: Noto Sans KR → 맑은 고딕. 배포 시 `파일 → 옵션 → 저장 → 파일의 글꼴 포함`을 켭니다(Pretendard는 OFL이라 포함 가능) — 글머리 기호가 Pretendard 안의 기호라서, 글꼴이 없는 PC에서는 기호가 깨집니다. 못 켜면 PDF로 보냅니다.

**글자색은 하나, 위계는 굵기로.** 밝은 슬라이드의 글자는 모두 `ink` **#1E1E1E**입니다. 중요도는 회색 단계가 아니라 **굵기를 한 단계씩** 올려 나눕니다. 색은 강조할 글자에만: 핵심 사실 `brand` #004445, 진행 중 `accent-ink` #8A5F00, 위험 `risk` #C2410C. 세부(수준 2)만 `ink-sub` #4D4D4D.

| 굵기 | PowerPoint 글꼴 이름 | 쓰는 곳 |
|---|---|---|
| 500 | `Pretendard Medium` | 본문, 표 셀, 세부(12pt #4D4D4D) — **기본** |
| 600 | `Pretendard SemiBold` | 줄 머리말(이 줄이 무엇에 관한 것인지), 표 구분 열 |
| 700 | `Pretendard` + 굵게 | 핵심 강조(#004445, 카드당 1~2개), 표 머리, 칩·태그, 메시지 바 문장 |
| 800 | `Pretendard ExtraBold` | 슬라이드 제목, 소제목·카드 제목, 표지·간지, KPI 숫자 |

PowerPoint는 굵게 켜기/끄기만 있어서, 500·600·800은 **글꼴 이름**으로 고릅니다(위 표). PowerPoint 테마 글꼴은 본문 `Pretendard Medium`, 제목 `Pretendard ExtraBold`로 두어 새로 친 글자가 기본 굵기로 나오게 합니다. 400(Regular)은 그림 출처·메모처럼 작은 보조 글자에도 쓰지 않습니다.

| 스타일 | px | PPT pt | 굵기 | 용도 |
|---|---|---|---|---|
| `display` | 60 | 45 | 800 | 표지 제목 (2줄 이내) |
| `section` | 44 | 33 | 800 | 간지 제목, 목차 장 제목 |
| `title` | 32 | 24 | 800 | 본문 슬라이드 제목, `brand` |
| `heading` | 21.33 | 16 | 800 | 카드·패널 제목, 본문 소제목 |
| `body` | 18.67 | 14 | 500 | 불릿·본문 — **청중이 읽어야 할 글자의 최소** |
| `body-strong` | 18.67 | 14 | 700 | 핵심 강조, `brand` |
| `small` | 16 | 12 | 500 | 표 셀, 조직도, 촘촘한 카드, 세부 |
| `label` / `caption` | 14 | 10.5 | 700 / 500 | 칩·태그 / 그림 출처·Note·페이지 |
| 메시지 바 문장 | 21.33 | 16 | 700 | 키 메시지 바 |
| `kpi` | 64 | 48 | 800 | 큰 수치, 단위는 40% 크기 `accent-ink` |
| `numeral` | 120~200 | 90~150 | 800 | 간지 장 번호, 딥그린 위 앰버 |

- 2026-12 개정에서 본문 계열 크기를 한 단계씩 키웠고(caption 10.5 · small 12 · body 14 · heading 16 · 메시지 바 16pt), 2026-12-14 개정에서 본문 굵기를 400 → 500으로 올렸습니다.
- 제목·디스플레이는 자간 −2%. 본문은 0.
- 한글 제목 줄바꿈은 의미 단위에서 직접 끊습니다(`Shift+Enter`).
- 레퍼런스의 "주 민 설 명 회"식 **글자 사이 띄어쓰기는 쓰지 않습니다** — 대신 굵기와 크기로 위계를 만듭니다. 표 머리(`사 업`, `처 분`)처럼 2글자 머리만 예외.

## 5. 간격·모서리·그림자

- 간격 단계: 4 · 8 · 12 · 16 · 24 · 32 · 48 · 64 px (`space-1` … `space-16`). 카드 안쪽 24, 카드 사이 24(4개 이상이면 16), 제목→본문 32.
- 모서리: 카드 12, 탭 위 10, 아이콘 상자 8, 칩 4(`radius-sm`), 표지 패널 16(`radius-lg`), 태그·막대 pill. 메시지 바는 각진 0.
- **탭 카드.** 탭(위 모서리만 둥근 사각형, `brand-fill`) 아래 카드는 **위 모서리 0 · 아래 모서리만 12**인 도형 하나(PowerPoint *양쪽 모서리가 둥근 사각형*, 위 조정값 0)로 만들고, **탭과 카드 경계에 카드 폭 전체로 1.5pt 그라데이션 가로선**(탭의 톤, §3-1)을 긋습니다. 탭이 이 선 위에 올라앉은 모양입니다. **이 선에는 그림자를 넣지 않습니다**(PowerPoint 기본 테마 효과가 붙지 않게 효과 없음). 모서리를 메우는 덧댄 사각형은 쓰지 않습니다. 이 가로선은 아래 *현재 강조* 테두리와 다른 요소라 슬라이드당 횟수 제한이 없습니다.
- **그림자 + 선별 테두리.** 탭 카드는 `shadow-soft`(9% #00302F, blur 15pt, 거리 4.5pt)로 띄우고, 비교 카드처럼 떠 있는 카드만 `shadow-card`. **그림**(위치도·사진·도면 카드)은 카드보다 얕고 또렷한 `shadow-picture` — PowerPoint *그림자 › 바깥쪽*: 검정, 투명도 60%, 흐리게 3pt, 각도 45°, 간격 2pt. 그림 패널은 안쪽 그림자로 살짝 파이게. 그림자만으로 경계가 흐려지는 곳에는 세 가지 테두리만 씁니다.
  - **헤어라인** `line` 0.75pt — 흰 바탕 위 흰 상자(세부 패널, 메모 카드)에 그림자와 함께. 바탕과 색이 다른 상자에는 쓰지 않습니다.
  - **현재 강조** `palette-deep` 1.5pt — 지금 단계·핵심 항목 **하나만**. 흰 채우기 + 딥그린 글자 + 그림자. 덱에서 이 테두리는 슬라이드당 한 번.
  - **조건·선택** `line-strong` 1pt **점선**, 채우기·그림자 없음 — "~시", "필요 시"처럼 생략될 수 있는 단계·칩. 딥그린 띠가 조건 단계일 때는 흰 채우기 + `palette-deep` 1pt 점선 + 딥그린 글자.
  - 그 밖의 상자는 테두리 없이 채우기 색으로 구분합니다. 표의 선은 머리 아래 굵은 선과 행 구분 가는 선뿐입니다.
- **소제목 기호.** 본문 안 소제목(업무분담, 조사항목, 조사일정, 평가서 구성 등) 앞에는 **아이콘 상자**를 둡니다 — 30px(22.5pt) 모서리 8 사각형, 톤 채움 + 크림 선 아이콘 18px, 간격 10px, 소제목 21.33px(16pt)/800 `brand`(`fd-sub`). 아이콘은 이 순서로 찾습니다.
  1. Assets › Icons에 뜻이 맞는 아이콘이 있으면 그것.
  2. 없으면 **최대한 만들어 씁니다** — Lucide 원본 세트(같은 버전, ISC)에서 찾고, 그래도 없으면 같은 규격(24 격자, 선 1.75, 둥근 끝, 채움 없음, `#004445`)으로 새로 그립니다. 만든 아이콘은 Assets › Icons에 더해 다음 덱에서도 씁니다.
  3. 뜻이 통하는 아이콘을 전혀 만들 수 없을 때만, 같은 상자 안에 **기호 하나를 글자로** 넣습니다(! ? # + − ※ ›, 17px/800 크림, 가운데). 상자 도형 자체의 텍스트로 넣어 도형 하나로 끝냅니다. 테두리가 있는 기호(Pretendard의 사각·원 기호)는 상자 안에 넣지 않습니다 — 상자가 겹칩니다.
  - 같은 슬라이드의 소제목은 같은 크기이고, 톤은 그 소제목이 이끄는 묶음을 따릅니다.
- **같은 열 = 같은 너비.** 한 열에 쌓이는 상자는 모두 같은 왼쪽 끝과 너비를 씁니다. 제목 상자와 그 아래 내용 상자로 된 묶음(제목 띠 + 세부 줄, 탭 + 카드 등)은 내용 상자를 제목 상자보다 좁히거나 들여 놓지 않고 같은 너비로 맞춥니다. 같은 방식으로 만든 상자는 어느 패턴에서든 같은 규칙을 따르며, 줄이고 싶으면 상자 대신 안쪽 여백을 줄입니다.

## 6. 슬라이드 패턴 (Components)

| 그룹 | 패턴 | 언제 |
|---|---|---|
| Structure | CoverSlide · CoverPhoto · AgendaSlide · SectionDivider · ThemeSet · SlideFrame | 덱의 뼈대 — 표지·목차·간지는 표지 디자인(§8-1) |
| Content | OverviewCards · IconCards · Comparison · ProcessFlow · ProcedureFlow · ProcedureTracks · OrgChart · IssueCards · RiskList | 개요, 분야별 항목, 전후 비교, 단계(5개 내외), 법정 절차도(세로·근거 법령·세부 패널), 두 갈래 절차도(본 절차 + 병행 절차), 조직, 현안, 법적 리스크 |
| Data | DataTable · GanttSchedule · KpiGauges · ProgressList · BarChart | 표, 공정표, 이행률, 진척도, 비교 수치 |
| Elements | MessageBar · Chips · IconSet | 모든 슬라이드에서 재사용 |

각 패턴 README에 PowerPoint에서 만드는 방법(도형·크기·색)을 적었습니다.

**스타터 덱** — Assets › Templates의 `PPT-Fab-Starter.pdf`(15장)와 같은 내용의 `PPT-Fab-Starter.pptx`가 있습니다. PPTX에는 공통 마스터와 장 마스터 3개(§2-1), PowerPoint 테마 색 12슬롯과 테마 글꼴(Pretendard)이 설정되어 있으니, 새 덱은 이 파일을 복제하거나 `fd_master.py`로 시작하세요. 슬라이드 노트에 각 패턴의 수치가 적혀 있습니다.

## 7. 글쓰기 (Content fundamentals)

- **보고서 문체, 명사형 종결.** "~수행", "~확보", "~필요". 서술형 "~합니다"는 발표 대본에만.
- **결론 문장 = 숫자가 들어간 한 문장.** 키 메시지 바에 씁니다(리드 줄은 없앴습니다). ❌ "환경현황 조사 진척도" ✅ "현장조사 6개 항목 중 4개 1차 완료 — 동계조류만 일정 지연".
- **불릿은 3~5개, 한 줄.** 두 줄이 넘으면 카드를 나누거나 표로.
- **라벨 : 값.** 개요 카드는 `과업명 : …` 형식, 라벨만 `ink` 굵게.
- **법령 표기.** 「환경영향평가법」 제36조 — 낫표 + 조항, 조항은 `caption` 크기로 붙임.
- **출처는 그림에 붙여서.** 꼬리말 왼쪽 출처 줄은 두지 않습니다. 외부 사진·기사·인용 그림만 그 그림 바로 아래(또는 그림 안 우하단)에 `caption`으로 "출처 : 매체, YYYY.MM.DD". 표·법령 근거는 본문(표 머리, 절차도 근거 법령 열)에 이미 있으므로 따로 적지 않습니다.
- **날짜** `2026. 02. 25.` (표지), 본문은 `2026.02`. **단위** km, ㎡, 억원 — 숫자와 붙여 씀.

## 7-1. 표와 불릿 — PPTX에서 편집되게

결과물은 PowerPoint에서 계속 고치는 파일입니다. 그래서 모양보다 **편집 구조**가 먼저입니다.

- **표는 기본 표 하나, 떠 있는 흰 카드로.** *삽입 › 표*, 스타일 "스타일 없음, 표 눈금 없음". **머리행 채움** `brand-tint` #DCEBE6(두 번째 묶음 표는 `brand-tint-2` #EEF4F1), 머리 글자 #004445 700, 본문 셀 500 #1E1E1E(구분 열 600), 머리행 아래 1.5pt #004445(톤 2는 #347C73), 본문 행 흰색 + 아래 0.75pt #EEE9DA, 세로선·줄무늬 없음. 본문 행은 흰색으로 채우고 표 자체에 그림자(*표 디자인 › 효과 › 그림자*, `shadow-soft` 값)를 줘 카드처럼 띄웁니다 — 덧댄 도형 없이 표 하나입니다. 진한 머리(톤 1 그라데이션 + 크림 글자)는 슬라이드의 핵심 표 하나에만. **셀은 기본 가운데 정렬**이고, 불릿이 있는 개조식 칸만 왼쪽 정렬합니다. 표가 한 장에 여러 개면 표마다 소제목 기호(§5)를 붙이고, 표 사이를 40px 이상 띄웁니다. 셀마다 서식이 있어 행·열을 넣으면 이웃 서식이 복사됩니다. 강조는 제목이 주장하는 근거 한 종류만 #004445 굵게(DataTable).
- **카드 목록은 기본 글머리 기호, 기호는 Pretendard 사용자 정의 영역에서.** 카드 도형 하나의 텍스트이고, 수준별 서식은 도형의 목록 스타일에 넣어 Enter·Tab·Shift+Tab만으로 위계가 유지됩니다(OverviewCards). *글머리 기호 › 사용자 지정 › 글꼴 Pretendard › 하위 집합 사용자 정의 영역*에서 문자 코드로 고릅니다. 기호 크기는 모두 **텍스트의 100%**입니다.

| 쓰임 | 수준 1 | 수준 2 | 수준 3 |
|---|---|---|---|
| **기본** | `F055` 채운 사각 꺾쇠 #004445 | `F045` 꺾쇠 › #347C73 | `F056` 작은 원 #769E9F |
| **순서 목록**(절차·STEP) | `F01D`~`F025` 채운 사각 번호 1~9(10~20은 `F026`~`F030`), 딥그린 램프 #004445 → #0D5054 → #206664 → #347C73 | 기본과 같음 | — |
| **완료·조치 결과** 카드 | `F03C` 채운 사각 ✓ #2C786C | 기본과 같음 | — |
| **다음 조치·향후 계획** 카드 | `F03B` 채운 사각 → #004445 | 기본과 같음 | — |
| **리스크·주의** 카드 | `F031` 채운 사각 ! #C2410C, 확인이 필요한 줄만 `F032` ? #8A5F00 | 기본과 같음 | — |

  - 한 카드 안의 수준 1은 **기호 하나**만 씁니다(리스크 카드의 ? 예외). 줄마다 기호를 바꾸지 않습니다.
- **중요도는 굵기로, 색은 강조에만**(§4). 본문 500 #1E1E1E → 줄 머리말 600 → 핵심 사실 700 #004445(카드당 1~2개) / 진행 중 700 #8A5F00 → 세부 12pt 500 #4D4D4D. 색 막대·작은 대문자 꼬리표·행 전체 칠하기로 중요도를 표시하지 않습니다.
- **겹치지 않는 자리.** 그림 출처는 그림에 붙이고, Note는 본문 안 마지막 요소로 둡니다. 꼬리말에는 페이지 번호만 있습니다.

## 7-2. 하단 여백 — 본문은 바닥까지

슬라이드 아래쪽이 비어 있으면 미완성처럼 보입니다. **모든 내용 슬라이드는 본문 영역 바닥까지 채웁니다.**

- **기준선.** 본문은 y 128px에서 시작합니다. 메시지 바가 있으면 y 640px(바 위 16px), 없으면 y 672px(페이지 번호 위 18px). 마지막 요소와 기준선 사이 **24px 이하**만 허용합니다. 메시지 바 여부는 슬라이드의 레이아웃 이름(`본문 + 키 메시지`)으로 판단합니다.
- **점검.** PPTX를 만든 뒤 `python tools/fd_fill_check.py 덱.pptx`를 돌립니다. FAIL이 하나라도 있으면 그 슬라이드를 다시 작업하고 다시 점검합니다. 요소 사이가 56px보다 벌어지면 WARN입니다. 한 요소만 바닥으로 밀어 "채운" 슬라이드는 여전히 비어 보이기 때문입니다.
- **고치는 순서.** 앞 단계로 안 되면 다음 단계로 갑니다.
  1. **크기·간격 조정(글자 크기 제외).** 도형·표 행·차트·패널 높이와 요소 사이 간격을 늘립니다. 한도는 표 행 48px, 카드 안쪽 여백 32px, 요소 사이 간격 32px, 셰브런·단계 상자 높이 160px입니다. 넘으면 너무 커지거나 성글어 보이므로 2로 갑니다.
  2. **내용 보강.** 이미 있는 데이터에서 나오는 정보만 더합니다. 표 아래 핵심 수치 줄(DataTable), 단계별 산출물·아이콘 행(ProcessFlow), 전체 진척 막대(ProgressList), 세부 줄 하나 더 쓰기가 그 예입니다. 아이콘은 Assets › Icons에서 고릅니다.
  3. **구성 변경.** Note 줄을 더하거나(메시지 바는 사용자 확인을 받은 슬라이드에만), 단이 다른 패턴으로 바꾸거나, 이웃 슬라이드와 합치거나 나눕니다.
  4. **반대로 넘치면** 간격 → 크기 순서로 줄이고(표 행 32px, 간격 12px까지), 그래도 넘치면 문장을 줄이거나 두 장으로 나눕니다. 글자 크기는 4장 표의 최솟값 아래로 내리지 않습니다.
- **스스로 정하지 않고 사용자에게 묻는 경우.** 아래 경우에는 임의로 작업하지 말고, 선택지 2~3개를 짧게 보여 주고 고르게 합니다.
  - 채우려면 원자료에 **없는 사실·수치·일정**이 필요할 때. 예시 데이터를 지어내지 않습니다.
  - 문장을 줄이거나 항목을 빼야 할 때. **무엇을 뺄지**는 발표자가 정합니다.
  - 슬라이드를 **나누거나 합치거나**, 메시지 바 문구처럼 **주장 자체**를 새로 써야 할 때.
  - 1~2단계 한도 안에서 해결되지 않고, 방법이 둘 이상이라 결과가 크게 달라질 때.
  묻는 동안 다른 슬라이드는 계속 작업하고, 질문은 한 번에 모아서 합니다.

## 8. 아이코노그래피·이미지

### 아이콘 — Assets › Icons (32개)

- **Lucide v0.460.0 라인 아이콘 한 세트만** 씁니다(ISC 라이선스, `assets/Icons/LICENSE.txt`). 라인 두께 1.75, 잉크 `brand #004445`로 미리 칠해 두었습니다.
- 크기는 28 / 40 / 56px(0.29 / 0.42 / 0.58in) 세 단계만. 딥그린 바탕에서는 PowerPoint의 그래픽 채우기로 크림 `#FAF5E4`로 바꿉니다.
- 배지로 쓸 때는 지름 = 아이콘 × 1.75, 바탕 `brand-tint`. 강조할 하나만 `accent` 바탕 + `on-accent` 아이콘. → 패턴 **IconCards**, 전체 목록 **IconSet**.
- 컬러 일러스트, 3D, 이모지 아이콘과 섞지 않습니다. 필요한 아이콘이 없으면 lucide.dev의 같은 버전에서 받아 같은 색·두께로 바꿔 추가합니다.

### 8-1. 표지 디자인 — 표지 · 목차 · 간지 (Assets › Themes, 패턴 **ThemeSet**)
- 표지 · 목차 · 간지에는 **표지 디자인 한 벌**을 깔고 그 위에 글자를 얹습니다. 한 벌 = 표지(`{id}-cover.jpg`) · 목차 띠(`{id}-agenda.jpg`, 표지를 세로로 자른 것) · 간지(`{id}-divider.jpg`). 한 덱의 세 화면은 같은 표지 디자인을 씁니다. 사업유형별 17종은 **디자인 시안**(https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5)에서 색 팔레트 · 글꼴과 함께 미리 볼 수 있습니다.
- **세 가지 방법** — 덱을 만들 때 어느 방법으로 할지 **반드시 사용자에게 묻습니다**(§10 0단계, 선택지 양식). 디자인 시안에서도 사업유형 17종과 *새로 생성* · *별도 이미지 첨부* 중에서 고를 수 있습니다. 덱 내용에 맞는 사업유형을 하나 추천하되, 답을 받기 전에는 확정하지 않습니다.
  1. **시안 그대로** — 미리 만들어 둔 사업유형별 디자인을 그대로 씁니다(패턴 ThemeSet 표). 환경영향평가 대상사업 분류: `urban` 도시 · `estate` 산업단지 · `energy` 에너지 · `port` 항만 · `road` 도로 · `water` 수자원 · `rail` 철도 · `airport` 공항 · `river` 하천 · `reclaim` 매립 · `tourism` 관광단지 · `mountain` 산지 · `sports` 체육시설 · `waste` 폐기물 · `defense` 국방·군사 · `quarry` 토석채취. 특정 지역 개발은 `urban`, 사업이 없는 발표나 정하기 어려운 경우는 `general`(겹친 반투명 유리 사각형, 모든 덱의 기본값).
  2. **새로 생성** — 시안에 맞는 디자인이 없거나, 사업이 없는 발표(행정업무, 내부 공유, AI 활용 사례 등)에 주제를 살린 **업무 주제 디자인**을 원할 때. 아래 *만드는 절차*로 그때 만듭니다. gpt-image 스킬과 ChatGPT 유료 플랜이 필요합니다(§11).
  3. **가진 이미지** — 사용자가 준 그림 · 사진으로 만듭니다. `python tools/fd_theme.py <id> <표지 이미지> <간지 이미지> [shift] --out <덱 폴더>/cover-design`으로 한 벌(표지 · 목차 띠 · 간지)로 바꾸고(한 장뿐이면 표지 · 간지에 같은 이미지), 빌드할 때 `FD_THEME_DIR`에 그 폴더를 주면 색 팔레트로 다시 칠하지 않고 원래 색 그대로 씁니다. 표지는 왼쪽에 그라데이션과 제목이 얹히므로 피사체가 오른쪽에 있는 가로 이미지가 알맞습니다. 사진이라면 사진형 표지(CoverPhoto)도 함께 제안합니다. 렌더해 보여 주고 확인받은 뒤 넣으며, 받은 이미지는 그 덱에만 쓰고 디자인 시스템에는 올리지 않습니다.
- **만드는 절차** (2번 · AI가 따름)
  1. 덱 내용에서 주제·키워드를 뽑습니다.
  2. 이미지를 만들기 **전에** 소재 2~3안을 글로 제안하고 사용자가 고르게 합니다.
  3. 고른 소재로 표지·간지 2장을 생성합니다. 목차 띠는 표지에서 자릅니다.
  4. 표지·목차·간지를 렌더해 보여 주고 **확인받은 뒤** 덱에 넣습니다. 고칠 점은 이 단계에서 다시 만듭니다.
  5. 그 덱 폴더에 보관합니다. 업무 주제 디자인은 자주 쓰일 때만 Themes에 올립니다. 사업유형 디자인을 다시 만들 때도 같은 절차를 따르고, 원본 PNG는 `images/generated/types/v2/`, 세 장 변환은 `tools/fd_theme.py`(간지 도면이 하위 목록과 겹치면 오른쪽으로 미는 값 포함)입니다.
- **레시피** (소재만 바뀌고 나머지는 고정 · 사업유형 16종과 새로 만드는 업무 주제 디자인에 적용. 기본값 `general`만 예외로, 선 도면 대신 겹친 반투명 유리 사각형이며 앰버를 쓰지 않습니다 — 원본과 프롬프트는 `images/generated/brand/glass/v2/`)
  - 딥그린 `#00302F` 평면 바탕 + 크림 `#FAF5E4` 단일 굵기의 가는 선(설계 도면풍), 낮은 불투명도. 앰버 `#EAA700`은 **한 곳만**, 가는 선이나 작은 점. (2026-12 이전에 만든 표지 디자인 JPG는 레시피에 #F8B400이 적혀 있었지만, 생성·압축을 거친 실제 앰버는 #C09427~#DBA60F 정도로 이미 #EAA700에 가까워 그대로 씁니다.)
  - 구도: 표지는 오른쪽 55% 안, 간지는 오른쪽 아래 1/3 안. 나머지는 빈 바탕(글자 자리). 간지는 표지보다 선이 적은 확대 상세도.
  - 글자·숫자·로고·사람·실제 지명 표기 금지. 사진풍·3D 렌더·그라데이션 하늘 금지.
  - 프롬프트 틀: `Wide 16:9 {cover|section-divider} background in the style of a refined engineering drawing. Fine single-weight cream (#FAF5E4) line art on a flat deep green (#00302F) ground: {소재}. One small amber (#EAA700) {요소}. Sparse, quiet, elegant, lines at low opacity. All drawing sits in the {right 55% | lower right third} of the frame; the rest is clean empty deep green for the title. No words, no numbers, no letters, no logos.` — `{소재}`·`{요소}`만 바꿉니다.
  - 합격선: 표지에 왼쪽 그라데이션을 얹었을 때 제목보다 도면이 먼저 눈에 들어오면 불합격. 도면이 간지의 하위 목록(4줄)과 겹치면 이미지를 오른쪽으로 밀거나 다시 만듭니다.
- **내부용 밝은 변형** — 내부·행정 발표에서 격식을 낮추고 싶으면 같은 레시피를 반전(크림 바탕 + 딥그린 선)해 만들 수 있습니다. 이때 표지 글자는 딥그린, 그라데이션은 크림으로 바꿉니다.

### 이미지 — 본문용은 덱마다 생성 (브랜드북 › *이미지 생성* 섹션)
- 본문 이미지는 **미리 만들어 둔 것을 골라 쓰지 않고**, 덱의 사업 유형·장소·쟁점에 맞춰 그때 생성합니다. 자리는 `cover`(사진형 표지 CoverPhoto) · `concept` · `spot` 슬롯입니다. 간지는 §8-1 표지 디자인을 씁니다.
- 프롬프트는 `tools/fd_image.py prompt`로 조립하고, 결과는 `tools/fd_image.py grade`로 팔레트에 맞춥니다. Assets › Images의 사진 2장(사진형 표지·개념도)은 톤을 맞출 **스타일 기준**입니다.
- 현황 사진, 위치도, 측정 결과, 민원·사고 사진은 생성하지 않고 실제 자료를 씁니다. 생성 이미지에는 "이미지: AI 생성"을 `caption`으로 표기합니다(표지 디자인의 라인 드로잉은 장식이라 표기하지 않습니다).
- **이미지는 그림 카드 하나로.** 사진·위치도·도면을 카드 위에 따로 얹거나 액자에 넣지 않습니다. **그림 자체를 둥근 사각형으로 자른** 그림 카드 하나입니다(*그림 서식 › 자르기 › 도형에 맞춰 자르기 › 모서리가 둥근 사각형*, 모서리 12, `shadow-picture`). 비율이 맞지 않으면 *자르기 › 채우기*로 잘라 맞추고 늘이지 않습니다. 도형의 그림 채우기는 쓰지 않습니다 — 채우기로 넣으면 *그림 서식 › 자르기*의 '그림 위치'가 비활성화되어 위치·확대를 직접 고칠 수 없습니다. 그림 카드는 *그림 바꾸기*로 위치도·사진만 갈아 끼웁니다. 크림 액자 패널은 두지 않습니다. 이름표 칩("사업지구 위치도")은 그림 위 왼쪽 위에 얹고, 캡션·출처는 상자 밖 아래에. HTML은 `.fd-pic`(`background-size: cover`).
- **자료의 사진·그림은 적극적으로 씁니다.** 작성 내용(보고서·PDF·HWP)에 있는 위치도·배치도·현황사진·조감도는 잘라 내서 해당 슬라이드에 넣습니다. 샘플 덱에는 사진이 있는데 작성 내용에는 대응하는 사진이 없으면 **반드시 사용자에게 묻습니다**(§10 *질문 양식*) — ① 사진을 받아 넣기 ② AI 생성 이미지(concept/spot, 위 규칙) ③ 그림 없는 다른 패턴으로 바꾸기. 샘플의 사진을 그대로 옮겨 쓰지 않습니다.

### 지도·로고
- 위치도·지도도 같은 그림 채우기 상자를 씁니다. 범례·축척은 지도 그림에 들어 있는 것을 살립니다.
- **기관 CI(로고)** — 발주처·수행기관 CI는 본문 슬라이드 우상단 **로고 슬롯**(x 1080, y 34, 152×40px — 마스터의 `Logo slot`)과 표지 우하단에 **한 개만** 넣습니다. 이 시스템에는 실제 기관 CI가 없어 슬롯을 "CI·Logo" 글자로 비워 두었고, 실제 CI는 **그 덱 파일에만** 넣습니다(디자인 시스템 아티팩트에는 올리지 않음).
- **CI는 먼저 묻습니다** — 새 덱을 만들 때(§10 0단계 질문과 함께, §10 *질문 양식*으로) 이렇게 묻습니다: *"기관 CI를 어떻게 넣을까요? ① 파일을 주신다 ② 공식 홈페이지에서 찾아본다 ③ 지금은 'CI·Logo' 자리표시로 둔다"*.
  - ① **파일** — SVG 또는 배경이 투명한 PNG, 가로형(심벌 + 기관명) 시그니처가 가장 좋습니다. 표지용 반전(흰색) 버전이 있으면 함께 받습니다.
  - ② **웹에서 찾기** — 기관 **공식 사이트의 CI 소개 페이지**에서만 찾습니다(블로그·이미지 모음·검색 썸네일은 쓰지 않음). 찾은 이미지와 출처 주소를 먼저 보여 주고, 파일 이름·출처를 확인받은 뒤에 내려받아 넣습니다.
  - ③ **자리표시** — 슬롯에 "CI·Logo" 글자를 두고, 나중에 CI 파일만 받아 다시 빌드합니다.
- **넣는 규칙** — 높이 28px(21pt) 이내 · 폭 152px 이내, 비율 고정, 슬롯 오른쪽 끝·세로 가운데에 맞춥니다. CI는 받은 그대로 — 색을 바꾸거나 다시 그리거나 잘라 쓰지 않습니다. 딥그린 바탕(표지·간지)에는 **반전 버전이 있을 때만** 넣고, 없으면 그 장에는 넣지 않습니다(밝은 판을 덧대지 않음). 도구: `fd_build_starter.py --logo CI파일 --logo-dark 반전CI파일` → `fd_finish.ps1`이 슬롯을 CI로 바꿉니다.

## 9. 하지 말 것

- 파랑·보라 그라데이션, 3D 도형, 반사·광택 효과.
- 한 슬라이드에 앰버 두 군데 이상, `risk`를 넓은 면으로 칠하기.
- 절차의 마지막 단계·도착점, 나열한 카드 중 하나를 강조 의미 없이 앰버로 칠하기.
- 회색(#D9D9D9 등) 박스 — 크림·샌드 토큰을 씁니다.
- 12pt 미만 본문(표·촘촘한 카드), 14pt 미만 불릿 본문, 가운데 정렬 불릿 목록.
- 제목 아래 리드 줄, 꼬리말 왼쪽 출처 줄, 사용자 확인 없이 넣은 키 메시지 바.
- 카드 위에 따로 얹은 사진·액자 패널, 그림을 채운 도형(그림 카드를 씁니다), 탭 카드 모서리를 메우는 덧댄 사각형.
- 슬라이드에 직접 그린 머리·꼬리·페이지 번호(장 마스터의 레이아웃을 씁니다).
- 왼쪽 색 테두리 카드 남용(리스크 목록에서만 4px 마커 허용).
- 카드마다 색 막대·작은 대문자 꼬리표 붙이기, 모든 것을 같은 그림자 카드로 감싸기, 표 행을 각각의 카드처럼 만들기.
- 도형·글상자를 줄 맞춰 만든 가짜 표, 글자로 쓴 "■" 불릿 — 편집하면 무너집니다. 기본 표와 기본 글머리 기호를 씁니다.
- 아무 근거 없는 행 하나 칠하기, 처분·값마다 빨간 글씨.
- 본문 아래 빈 띠 남기기(§7-2), 빈자리를 메우려고 근거 없는 수치·장식 도형 넣기.

## 10. 새 덱 만들기 — 샘플 구성 + 작성 내용 → 피티팹(PPT-Fab) PPTX

사용자가 **구성 샘플**(기존 PPTX)과 **작성 내용**(문서·메모·표)을 주면, 샘플은 *무엇을 어떤 순서로 담을지*의 기준으로만 쓰고 생김새는 모두 이 시스템으로 새로 만듭니다. AI가 따르는 순서:

0. **디자인 시안 띄우기 → CI · 색 팔레트 · 글꼴 · 표지 디자인 확인**
   - 질문하기 **전에** 디자인 시안(https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5)을 사용자 화면에 자동으로 엽니다. 브라우저 도구(Claude 앱의 브라우저 창 등)가 있으면 그것으로, 없으면 운영체제 명령(Windows PowerShell `Start-Process "<링크>"` · macOS `open` · Linux `xdg-open`)으로 기본 브라우저에서 엽니다. 열었더라도 메시지에 링크를 함께 적습니다. 공유받지 않아 페이지가 열리지 않으면 멈추지 않고, §3-2 · §8-1의 이름으로 글 선택지를 줍니다. 시안 페이지의 *선택한 조합 복사* 버튼은 색 팔레트 · 글꼴 · 표지 디자인 id를 한 번에 복사하므로, 사용자가 붙여 넣은 값을 그대로 씁니다. 붙여 넣은 표지 디자인이 *새로 생성*이면 ② 새로 생성으로 진행하고(소재 제안부터), *별도 이미지 첨부*이면 ③ 가진 이미지로 진행하며 이미지가 아직 없으면 전달을 요청합니다(자동 복사가 막힌 화면에서는 버튼 아래 상자에 문구가 선택되어 나오므로 Ctrl+C로 복사합니다).
   - 묻는 것(한 번에 모아서, 3단계 질문과 같이 물어도 됨): **기관 CI**(§8 '지도·로고'), **색 팔레트 · 글꼴**(§3-2, 답이 없으면 포레스트 + Pretendard), **표지 디자인**(§8-1, 덱 내용에 맞는 사업유형을 하나 추천). 표지 디자인은 답을 받기 전에는 확정하지 않습니다.
   - **질문 양식 — 항상 선택지로 묻습니다.** 0단계뿐 아니라 이 절의 모든 확인(패턴 2안, 키 메시지 바, 샘플에만 있는 사진, 분량 조정, 새 표지 디자인)에 같은 방식을 씁니다.
     - 선택형 질문 도구(Claude 앱의 질문 상자 등)가 있으면 그것을 씁니다. 없으면 글로 번호 선택지를 적습니다.
     - 질문마다 선택지는 2~4개, 추천안을 맨 앞에 두고 `(추천)`을 붙입니다. 직접 입력도 받습니다.
     - 여러 질문은 한 메시지에 모으고, 맨 끝에 **답하는 방법**을 적습니다. 비워 둔 항목은 추천안으로 합니다.
     - 답을 받으면 고른 값을 한 줄로 되풀이해 확인한 뒤 진행합니다. 예: `CI 파일 · 오션 + 나눔고딕 · 표지 도로 디자인 그대로`.
     - 0단계 예시:

       ```
       디자인 시안 페이지를 열었습니다: https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5
       시안에서 '선택한 조합 복사'를 눌러 붙여 넣으셔도 됩니다. 아니면 아래에서 골라 주세요.

       1. 기관 CI
          ① 파일을 주신다 (추천)
          ② 공식 홈페이지에서 찾는다
          ③ 'CI·Logo' 자리표시로 둔다

       2. 색 팔레트 · 글꼴
          ① 포레스트 + Pretendard (추천)
          ② 하버(밝은 화면) + Pretendard
          ③ 그 밖의 조합 — 시안에서 이름을 알려 주세요

       3. 표지 · 목차 · 간지 (추천 디자인: 도로)
          ① 시안의 도로 디자인을 그대로 쓴다 (추천)
          ② 새로 생성한다
          ③ 가지고 계신 이미지로 만든다 — 이미지를 함께 보내 주세요

       답하는 방법: "1① 2③ 오션+나눔고딕 3①"처럼 번호만 적어 주세요. 비워 둔 항목은 추천안으로 합니다.
       ```
1. **샘플 분석** — 슬라이드마다 역할을 한 줄로 뽑아 목록을 만듭니다("3장 = 과업 개요 표", "5장 = 협의 절차도"). 슬라이드 수, 장(章) 구성, 표·그림·절차도 위치를 적습니다. **사진·그림 목록**도 만듭니다: 샘플의 사진·그림 자리마다 작성 내용에서 대응하는 그림(쪽·그림 번호)을 찾아 적고, 대응이 없는 자리는 표시해 둡니다(§8 *이미지*).
2. **패턴 매칭** — 각 슬라이드를 §6 패턴에 대응시킵니다: 표 → DataTable, 법정 절차 → ProcedureFlow / ProcedureTracks, 단계 5개 내외 → ProcessFlow, 공정 → GanttSchedule, 항목 묶음 → OverviewCards / IconCards, 비교 → Comparison, 현안 → IssueCards / RiskList, 수치 → BarChart / KpiGauges. 맞는 패턴이 없으면 가까운 2안을 제안하고 **사용자에게 묻습니다**.
3. **내용 배치** — 작성 내용을 틀에 나눕니다. 제목은 §7 문체로 다듬습니다(리드 줄 없음). 작성 내용의 사진·그림은 최대한 넣습니다(그림 채우기 상자). 내용에 없는 날짜·기관명·수치는 **지어내지 않고** `○○`로 비운 뒤 목록으로 알립니다.
   - **키 메시지 바는 반드시 확인 후 삽입.** 바를 넣을 후보 슬라이드와 문장 초안을 표(슬라이드 · 제목 · 문장 · 강조 구절)로 보여 주고, 사용자가 고르거나 고친 슬라이드에만 `본문 + 키 메시지` 레이아웃을 씁니다. 답을 받기 전에는 모두 `본문` 레이아웃으로 둡니다.
   - **샘플에만 있는 사진은 반드시 묻습니다**(1단계 목록의 대응 없는 자리). 받기 / AI 생성 / 다른 패턴 중 고르게 합니다.
4. **분량 조정** — 내용이 샘플보다 많거나 적어 슬라이드를 나누거나 합쳐야 하면 **먼저 묻습니다**. 묻는 것은 한 번에 모아서(키 메시지 바 후보, 샘플에만 있는 사진, 분량 조정을 한 번에).
5. **표지 디자인** — 0단계에서 고른 방법대로 준비합니다(§8-1). ① 시안 그대로면 id만 넘기고, ② 새로 생성(소재 제안 → 확인 → 생성)이나 ③ 가진 이미지는 표지·목차·간지를 렌더해 확인받은 뒤 넣습니다.
6. **빌드** — 먼저 `tools/fd_master.py`로 **장 목록대로 슬라이드 마스터를 만들고**(§2-1), 슬라이드는 반드시 해당 장 마스터의 레이아웃(`간지` · `본문` · `본문 + 키 메시지`)으로 추가합니다. 슬라이드에 머리·꼬리·페이지 번호를 직접 그리지 않습니다. 그다음 `tools/fd_build_starter.py`를 복제해 슬라이드 블록을 조립합니다(블록마다 패턴 하나, 노트에 패턴 이름). 절차도는 `tools/fd_proc.py`에 데이터만 넘깁니다. 표·불릿은 반드시 기본 표·기본 글머리 기호(§7-1).
7. **점검** — `tools/fd_finish.ps1`(아이콘·CI·**글꼴 포함 저장**·PNG·PDF) → `tools/fd_fill_check.py`(FAIL 0개, §7-2) → PNG를 직접 보고 겹침·잘림·앰버 2곳 이상을 확인합니다. FAIL이나 겹침이 있으면 고치고 다시 점검합니다.
8. **전달** — PPTX와 PDF를 드리고, 비워 둔 칸·사용자 판단이 필요했던 지점·샘플과 달라진 점을 짧게 알립니다.

### 도구 (`project/tools/`, 로컬 실행)
| 파일 | 하는 일 |
|---|---|
| `fd_master.py` | 장별 슬라이드 마스터 생성(§2-1). `L = build(prs, chapters, theme)` → 공통 마스터(표지·표지 사진·목차) + 장마다 마스터(간지·본문·본문 + 키 메시지), PowerPoint 테마 색·글꼴 포함. `add(prs, L[0]["본문"], title=…, message=(앞, 강조, 뒤))`로 슬라이드 추가. `pic_fill()`은 그림 채우기 카드 |
| `fd_build_starter.py [out.pptx] [--logo CI] [--logo-dark 반전CI]` | 스타터 덱 빌더. `fd_master.py`로 마스터를 만든 뒤 모든 패턴의 PowerPoint 구현을 블록으로 담아 새 덱의 출발점이 됩니다. `THEME`로 표지 디자인 선택. `--logo`를 주면 로고 슬롯을 빈 틀로 남기고, 없으면 "CI·Logo" 자리표시 |
| `fd_proc.py` · `fd_proc_example.py` | 절차도 레이아웃 엔진(바닥까지 채우기·테두리 규칙·같은 열 같은 너비)과 예시 데이터. 예시를 실행하면 두 컴포넌트 미리보기를 다시 만듭니다 |
| `fd_finish.ps1 <deck.pptx>` | PowerPoint로 아이콘 배치, 기관 CI 배치(`Logo slot` 틀 → CI, 높이 28px·폭 152px 이내로 맞춤), **쓴 글꼴을 파일에 넣어 저장**(아래 *글꼴 포함*), 슬라이드 PNG(`<deck>-png/`)·PDF 내보내기 |
| `fd_fill_check.py <deck.pptx>` | 하단 여백 점검(§7-2) |
| `fd_theme.py <id> <cover> <divider> [shift] [--out DIR]` | 생성한 라인 드로잉(또는 가진 이미지) 2장을 표지 디자인 한 벌(표지·목차 띠·간지)로 변환. `--out`으로 덱 폴더에 두고 `FD_THEME_DIR`로 쓰면 다시 칠하지 않음 |
| `fd_image.py` | 본문 이미지 프롬프트 조립·팔레트 보정 |
| `fd_preview.py` · `fd_html_fill.py` | 컴포넌트 미리보기 렌더(Edge)와 HTML 여백 점검(Playwright + Edge) |
| `fd_setup.ps1` (키트의 `SETUP.cmd`) | 새 PC 설치 도우미 — Python(없으면 winget) · 패키지 · 키트에 든 글꼴 3종 중 없는 것 · (선택) gpt-image 스킬을 설치하고 점검까지(§11) |
| `fd_check_setup.py` | 설치 점검 — Python 패키지 · 글꼴(Pretendard 필수, 고른 글꼴) · PowerPoint · 표지 디자인/샘플 이미지 · (선택) gpt-image를 한 번에 확인(§11) |
| `fd_presets.py` · `fd_theme_recolor.py` | 색 팔레트 8종·글꼴 3종 프리셋과 대비 점검표, 표지 디자인 다시 칠하기(§3-2) |
| `fd_make_repo.py <repo_dir>` | GitHub 배포용 플러그인 저장소(`plugins/pptfab/skills/pptfab`)와 `pptfab-skill.zip` 만들기(§11). 키트를 그대로 풀어 `SKILL.md`를 붙임 |
| `fd_install.ps1 [-Uninstall]` | 키트의 `INSTALL.cmd` · `UPDATE.cmd` · `UNINSTALL.cmd`가 부름. GitHub 최신 릴리스를 `%LOCALAPPDATA%\pptfab`에 두고 Claude Code · Codex · Antigravity(Gemini)에 연결(§11) |
| `fd_make_kit.py [out_dir]` | 다른 PC용 키트(`PPT-Fab-Kit.zip`) 만들기(§11). `kit-agents.md`를 키트의 `AGENTS.md` · `GEMINI.md`로 넣음 |

필요한 것: `tools/requirements.txt`(python-pptx · lxml · Pillow · numpy), Windows PowerPoint, Pretendard 다섯 굵기 설치(다른 글꼴을 고르면 그 글꼴도). 미리보기 렌더만 Edge + `playwright`. 표지 디자인 그림은 `FD_THEME_DIR`(지정했을 때) → `project/assets/Themes`(키트) → `field-deck/images/themes`(작성 폴더) 순서로 찾고, 생성 원본과 결과물은 `project/` 바깥 `field-deck/`에 둡니다.

## 11. 다른 PC에서 쓰기 — 피티팹(PPT-Fab) 키트

PPTX를 만드는 도구는 각자의 PC에서 돕니다. 디자인 시스템 페이지를 공유하는 것만으로는 도구·표지 디자인 그림이 그 PC로 가지 않으므로, **키트**를 함께 전합니다.

**보내는 사람 (디자인 시스템 관리자)**
1. claude.ai의 이 디자인 시스템 페이지에서 *공유*로 받을 사람(또는 조직)을 추가합니다 — 규칙을 페이지에서 보게 합니다.
2. `python project/tools/fd_make_kit.py` → `field-deck/dist/PPT-Fab-Kit.zip`(약 35 MB: 브랜드북·토큰·컴포넌트·도구·아이콘 + 표지 디자인 17종·샘플 사진 + 스타터 PPTX/PDF + **설치용 글꼴 3종**(`fonts/`, 모두 SIL OFL 1.1, 라이선스는 `project/fonts/licenses`) + `SETUP.cmd`)을 Google Drive나 메일로 전합니다. 글꼴은 관리자 PC에 설치된 파일을 담으므로 세 글꼴이 모두 설치돼 있어야 합니다.
3. 디자인 시스템을 고칠 때마다 키트를 다시 만들어 전합니다(키트는 만든 시점의 사본).
4. **GitHub로 배포할 때**는 `python project/tools/fd_make_repo.py <저장소 폴더> --version X.Y.Z`로 같은 키트를 저장소(https://github.com/M-SungJoon/pptfab)에 풀어 놓고 `pptfab-skill.zip`을 만들어 Release에 올립니다. 받는 사람은 zip을 풀어 `INSTALL.cmd`를 더블클릭하면 키트가 `%LOCALAPPDATA%\pptfab`에 설치되고 Claude Code · Codex · Antigravity(Gemini)에 연결됩니다.

**받는 사람 (새 PC)**

| 순서 | 할 일 |
|---|---|
| 1 | Windows + **PowerPoint 데스크톱**(Mac·웹 PowerPoint는 `fd_finish.ps1`을 못 돌림), **Claude Code**(데스크톱 앱 또는 CLI) |
| 2 | 키트 압축을 풀고 **`SETUP.cmd`를 더블클릭** — 관리자 권한 없이 현재 사용자에게 설치합니다. 이미 있는 것은 건너뛰고, 여러 번 실행해도 됩니다.<br>① Python 3.12(없으면 winget으로 설치할지 물음) ② 패키지(`requirements.txt`) ③ 글꼴: Pretendard · Freesentation · 나눔고딕 중 없는 파일만 ④ gpt-image 스킬(선택, 묻고 설치) ⑤ `fd_check_setup.py` 점검 |
| 3 | 점검에 MISSING이 없으면 Claude Code에서 키트 폴더를 열고: *"project/README.md를 읽고 피티팹으로 덱을 만들어 줘"*(PPT-Fab이라고 해도 됩니다) — §10 절차(디자인 시안을 띄우고 CI · 색 팔레트 · 글꼴 · 표지 디자인 질문부터)대로 진행됩니다 |

- **SETUP.cmd는 사용자가 직접 실행합니다.** Claude 데스크톱 앱 안에서 실행하면 글꼴이 앱 전용 공간에 설치돼 PowerPoint가 못 볼 수 있습니다. Claude는 `fd_check_setup.py`에 MISSING이 나오면 고치려 하지 말고 SETUP.cmd 실행을 안내합니다.
- **gpt-image 스킬**(선택): 표지 디자인 새로 생성 · 본문 이미지 생성(§8-1)에만 필요합니다. SETUP.cmd에서 Y를 고르면 Node.js 22+ · Git이 없을 때 winget으로 설치하고, 스킬을 공식 저장소(github.com/GENEXIS-AI/gpt-image-skill)에서 `%USERPROFILE%\gpt-image-skill`로 받아 스킬 자체의 설치 명령(`bootstrap`)을 실행합니다. 이 명령이 Codex CLI를 OpenAI 설치 프로그램으로 설치하고 **ChatGPT 로그인 창**을 엽니다 — 로그인은 본인이 브라우저에서 하며, 이미지 생성이 되는 **유료 ChatGPT 플랜**이 필요합니다(무료 플랜 불가). API 키는 쓰지 않습니다. 설치 후 Claude Code를 다시 시작합니다.
- **키트만으로 되는 것**: 장별 마스터·스타터 빌드, 아이콘·CI 배치, PNG/PDF 내보내기, 여백 점검, 사업유형별 표지 디자인 17종과 가진 이미지로 만든 표지 디자인, 색 팔레트 8종 × 글꼴 3종(§3-2, 표지 디자인은 고른 색 팔레트로 자동으로 다시 칠함).
- **각자 준비해야 하는 것**: 이미지 생성용 ChatGPT 유료 플랜. 없으면 시안의 표지 디자인을 그대로 쓰거나 가진 이미지로 만듭니다. CI를 웹에서 찾으려면 Claude의 웹 검색이 켜져 있어야 합니다.
- **다른 AI에서 쓰기** — 키트 맨 위의 `AGENTS.md`(Codex 등)와 `GEMINI.md`(Gemini · Antigravity)에 이 브랜드북을 읽고 §10 순서를 따르라는 지침이 들어 있어, ChatGPT(Codex)나 Gemini(Antigravity)에서도 키트 폴더를 열고 같은 방법으로 덱을 만듭니다. 자동으로 읽지 않으면 *"AGENTS.md와 project/README.md를 읽고 PPT-Fab으로 덱을 만들어 줘"*라고 요청합니다. 두 파일은 `tools/kit-agents.md` 하나에서 만들어지므로 지침을 고칠 때는 그 파일을 고치고 키트를 다시 만듭니다. 디자인 시스템을 고치고 게시하는 일은 Claude에서만 됩니다.
- **글꼴 포함** — Pretendard · Freesentation · 나눔고딕은 받는 PC에 없을 때가 많습니다. 글꼴을 넣지 않은 PPTX를 그런 PC에서 열면 PowerPoint가 맑은 고딕 같은 다른 글꼴로 바꿔 보여 주고, 글자 폭이 달라 **제목이 한 줄 더 늘어나 부제와 겹칩니다**(example/04). 그래서 `fd_finish.ps1`은 **쓴 글자만 담는 방식(부분 포함)**으로 글꼴을 넣어 저장하고(파일이 0.5~1 MB 늘어남), 결과 줄에 `fonts embedded`, 빠진 글꼴이 있으면 `NOT embedded: …`를 적습니다. 빌더도 파일에 *글꼴 포함* 설정을 켜 두어, 나중에 PowerPoint에서 고쳐 저장해도 글꼴이 유지됩니다.
  - **그래도 깨지는 경우**: ① `fd_finish.ps1`을 거치지 않은 파일(빌더 출력 그대로 보낸 경우). ② **Mac PowerPoint · 웹 PowerPoint · 한컴 · Keynote**로 다시 저장한 파일 — 이들은 넣어 둔 글꼴을 버리거나 쓰지 않습니다(example/04 백업본이 Mac PowerPoint 14로 저장돼 글꼴이 없음). ③ *부분 포함* 파일을 받은 사람이 **새 글자를 입력**하면 그 글자만 다른 글꼴로 보입니다 — 받는 쪽에서 고쳐야 하면 PowerPoint *파일 › 옵션 › 저장 › 모든 문자 포함*으로 다시 저장해 보냅니다. ④ 글꼴 파일이 '포함 금지'로 표시된 경우(지금 세 글꼴은 모두 포함 허용).
  - **확실히 하려면** 보내기 전에 PDF를 함께 보냅니다(`fd_finish.ps1`이 만들어 둠). 발표 PC가 정해져 있으면 그 PC에 글꼴을 설치하는 것이 가장 안전합니다(키트의 SETUP.cmd).
- **디자인 시스템 자체를 고치는 일**은 관리자 PC에서 합니다(게시 권한과 작성 폴더가 거기 있음). 받는 사람은 고칠 점을 관리자에게 전합니다.

---

## Consuming this system (generated — do not edit)

Every path named below is under `project/` in this design system: read `project/api/tokens.md`, not `api/tokens.md`.

23 components are documented without a runnable `components/bundle.js`: read each component’s card, and its README where it has one (`components/<Comp>/README.md`), and build to those guidelines. Tokens: the values are on `api/tokens.md`; a Slides deck or Design canvas also takes `tokens.json` by file path. On a Design canvas, also copy `tokens.css` to `project/ds/<folder>/tokens.css` in the call that installs this system, and link it in each artboard that uses this system, right after the `support.js` line and before the system’s other stylesheets: `<link rel="stylesheet" href="ds/<folder>/tokens.css">` (with one `../` in front for each folder the artboard is in).

Fonts: `tokens.css` loads each font from its file, by path.

- **Design canvas:** copy `fonts/Pretendard-Regular.woff2`, `fonts/Pretendard-Medium.woff2`, `fonts/Pretendard-SemiBold.woff2`, `fonts/Pretendard-Bold.woff2` and `fonts/Pretendard-ExtraBold.woff2` to the same paths under the canvas’s `project/ds/<folder>/` (`<folder>` is the folder you install this system under; `fonts/Pretendard-Regular.woff2` lands on `project/ds/<folder>/fonts/Pretendard-Regular.woff2`), in the same call that installs this system; the copy of `tokens.css` that each artboard links loads them from there. If the install’s reply leaves a font out, bring that font in as for any other page.
- **Slides deck:** for each family you use in the deck (`faces` holds at most the number of typefaces Slides’ `deck-files.md` gives), install its file with the system and name the path it lands on as that family’s `src` in `project/deck.json` `faces`, under the key in the Slides column. A deck takes a font as a file only under the rule in Slides’ `fonts.md` (no space or leading underscore in its path, for two): any other font, or one kept by id, is uploaded as `fonts.md` says.
- **Any other page:** one file per family is enough (below: the upright face nearest regular weight; bold and italic synthesize). Fetch it as the fetch column says (Artifact tool `read`, that id or path as `path`), upload it as an asset (`publish`, `file_path`, `asset:true`) and declare it with an `@font-face { font-family: "<family>"; src: url(<uploaded>) }` rule.

| family | file | fetch | CSS | Slides `faces` key |
| --- | --- | --- | --- | --- |
| Pretendard | `fonts/Pretendard-Regular.woff2` (weight 400) | `read` the file with `project/` in front | `var(--font-sans)` | `pretendard` |

**Read, per thing:** a component’s props, parts and examples: `api/components/<Comp>.md`; token values: `api/tokens.md`; stored assets and their paths: `api/assets/<Group>.md`. After this README, fetch the cards and fonts you need in ONE message as parallel calls — none depends on another.

**Two rules.** Before you use a thing — a component, a token group, an icon, an asset — read its card from the index below; a value you did not read from a card is a guess. `tokens.json`, `manifest.json` and `design-system.json` are sources for tools: hand them over. `components/<Comp>/README.md` and `assets/<Group>/README.md` are the long-form second read a card links to; `SKILL.md` and `artifact-type/` beside them are authoring guidance, not needed to consume the system.

## Index (generated — do not edit)

**Tokens**

- `api/tokens.md` — Every token: surface, text, fill, chart, palette, type, spacing, radius, shadow, slide. (16.2k)

**Icons and assets**

- `api/assets/Templates.md` — 1 file, by asset id. (1.3k)
- `api/assets/Themes.md` — 9 files, by asset id. (1.9k)
- `api/assets/Images.md` — 2 files, by asset id. (1.5k)
- `api/assets/Icons.md` — 32 files, by asset id. (4.1k)

**Guidelines** (the rest of this brand book, a file each)

- `image-generation.md`

**Components** (`api/components/<Comp>.md`, 23)

- **Slides · Structure**: `AgendaSlide` — Contents slide: a side panel cut from the theme cover, and a ruled list of roman-numbered chapters that fills the slide to the bottom · `CoverPhoto` — The photo variant of the title slide: a full-bleed image under a deep-teal gradient, title and meta on the left · `CoverSlide` — The title slide: a deck-theme line drawing on deep green, a left shade, a two-line display title and a meta row · `SectionDivider` — Chapter opener (간지): the theme's close-up line drawing in the lower right, a huge amber chapter number, the chapter title and its numbered sub-sections · `SlideFrame` — The content-slide anatomy every body slide shares: header band, 12-column body, key-message bar or footer · `ThemeSet` — The deck themes available now: one line-drawing set (cover · agenda strip · divider) per project type, plus the general default
- **Data**: `BarChart` — Paired column chart (baseline vs. ours) with the one bar to look at in amber, plus a deep takeaway panel · `DataTable` — Report table built as a native PowerPoint table — no card around it, no grid: one deep rule under the head, hairlines between rows, one kind of emphasis · `GanttSchedule` — 예정공정표: task rows against year/quarter columns, bars in teal with one amber milestone · `KpiGauges` — Two to four ring gauges for rates (이행률, 달성률), each with a label and a two-line explanation · `ProgressList` — Labelled horizontal progress bars in two columns — for 3 to 8 items with a percentage each
- **Elements**: `Chips` — Small labels: status chips, the header section tag, and the Note callout · `IconSet` — The icon library at a glance: 32 Lucide line icons, stroke 1.75, inked in brand — the files live in Assets › Icons · `MessageBar` — The bottom key-message band: one sentence of conclusion on deep teal, the decisive phrase in amber
- **Slides · Content**: `Comparison` — Before → after: a muted 'general' column, a teal arrow, and a raised 'our scope' column listing additions · `IconCards` — Three to five equal cards, each led by a line icon in a tinted circle — for 조사 항목, 분야, 서비스 범위 · `IssueCards` — A 2×2 grid of news/issue cards — photo, source chip and date, headline, two bullets · `OrgChart` — Project organisation tree: one lead, one working lead, discipline heads, and field teams · `OverviewCards` — Two tabbed cards (과업 개요 · 추진계획) with ranked bullets beside a figure panel — the first body slide of most reports · `ProcedureFlow` — Vertical legal procedure: one column of steps, the legal basis beside each step, and detail panels on the right wired to the step they explain · `ProcedureTracks` — Two-track procedure: the main procedure down the middle, the actor or condition for each step on the left, and a parallel procedure on the right (예: 약식전략환경영향평가… · `ProcessFlow` — Five chevron steps on the brand ramp, each with an icon, duration, description, owner and output underneath; amber only on the step the slide is about · `RiskList` — Two columns (e.g. 공사시 / 운영시) of legal-risk rows, each with statute, trigger and penalty
