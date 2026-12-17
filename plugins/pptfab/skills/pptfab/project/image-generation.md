# 이미지 생성 — 덱마다, 내용에 맞게

PPT-Fab은 **미리 만들어 둔 이미지를 골라 쓰지 않습니다.** 덱을 만들 때마다 그 발표의 사업·장소·쟁점에 맞춰 이미지를 새로 생성하고, 아래 규칙으로 **스타일만 고정**합니다. Assets › Images의 2장은 재사용 소재가 아니라 *스타일 기준(reference)*입니다.

---

## 1. 언제 이미지를 만드나 — 슬롯

이미지는 정해진 자리(슬롯)에만 들어갑니다. 슬롯이 정해지면 비율·여백·주제 범위가 따라 정해집니다.

| 슬롯 | 들어가는 패턴 | 비율 · 출력 | 글자 자리(비워 둘 곳) | 그릴 것 |
|---|---|---|---|---|
| `cover` | CoverPhoto | 16:9 · 1920×1080 | 왼쪽 55% 어둡고 단순하게 | 사업 대상지의 **성격**(하천 계곡, 산단 부지, 도로 회랑…) — 실제 장소 재현이 아님 |
| `divider` | SectionDivider 배경 | 16:9 · 1920×1080 | 왼쪽 60% | 장 주제의 추상화(물결, 등고선, 격자, 바람결) |
| `concept` | OverviewCards·Comparison 그림 패널 | 4:3 · 1440×1080 | 없음 | 개념 장면(침사지가 있는 공사장, 어도가 있는 보 …) |
| `spot` | IconCards 옆, 표 옆 작은 삽화 | 1:1 · 1024 투명 PNG | 없음 | 단일 사물 일러스트(방음벽 단면, 측정 장비) — 플랫, 2~3색 |

**만들지 않는 것** — 현황 사진, 위치도, 측정 결과, 민원·사고 사진, 사람 얼굴, 실제 기관·기업 로고. 이것들은 반드시 실제 자료를 씁니다. 생성 이미지가 근거처럼 보이면 보고서의 신뢰가 무너집니다.

## 2. 내용에서 주제 뽑기

덱의 표지·목차·첫 개요 슬라이드에서 세 가지를 읽습니다.

1. **사업 유형** → 장면 어휘(아래 표)
2. **장소 성격** — 산지 / 평야 / 해안 / 도심 / 하천변, 계절(조사 시기)
3. **쟁점** — 이 덱이 강조하는 것(수질, 소음, 생태, 민원 …) → 장면 안의 *작은 단서* 하나

| 사업 유형 | 장면 어휘 (prompt subject) |
|---|---|
| 소하천·하천정비 | narrow natural stream curving through a rural valley, rice paddies, levee path |
| 산업단지·반도체 클러스터 | large industrial complex under construction beside forest, sediment settling pond |
| 도로·철도 | new road corridor cutting through forested hills, retaining walls, viaduct |
| 수열·에너지 | water intake facility beside a calm reservoir, pipelines, data center roofs |
| 택지·도시개발 | graded land parcels at the edge of a small city, green buffer strips |
| 골프장·관광 | rolling grass terraces against mountain forest, small ponds |
| 매립·폐기물 | engineered landfill cells with liner, leachate pond, surrounding trees |
| 해안·항만 | coastline with breakwater and tidal flat, fishing boats far away |

쟁점 단서 예: 수질 → *a silt fence along the stream*, 소음 → *a sound barrier wall along the road*, 생태 → *a wildlife crossing bridge*, 민원 → 그리지 않음(사람·갈등 장면 금지).

## 3. 프롬프트 조립

프롬프트는 항상 **[슬롯 틀] + [주제] + [단서] + [스타일 잠금] + [금지]** 순서입니다. `tools/fd_image.py prompt`가 이 순서로 조립해 줍니다.

```
[슬롯 틀]   cover:   High drone photograph looking down at
            divider: Minimal abstract background of
            concept: Clean documentary photograph of
            spot:    Flat vector-style illustration of a single
[주제]      a narrow natural stream curving through a rural valley with rice paddies
[단서]      , a silt fence along the stream bank
[스타일 잠금] soft overcast light, slightly desaturated, cool dark green and deep teal tones,
            warm cream highlights, one tiny amber accent, calm and documentary,
            large calm negative space on the left
[금지]      no text, no letters, no logos, no people, no watermark
```

- **색은 말로.** hex 코드를 넣으면 모델이 색을 *사물*로 그리는 경우가 있습니다(실제로 컬러 오두막이 나왔음). "deep teal, sage, cream, a tiny amber accent"로 씁니다.
- **한 장면, 한 단서.** 쟁점을 여러 개 넣으면 산만해집니다.
- `spot`은 스타일 잠금을 바꿉니다: *flat 2D, deep teal and sage with cream, one amber detail, transparent background, generous padding*.

## 4. 생성 도구

| 순위 | 도구 | 인증·비용 | 쓰는 법 |
|---|---|---|---|
| **1** | **GPT Image Skill** ([GENEXIS-AI/gpt-image-skill](https://github.com/GENEXIS-AI/gpt-image-skill)) | ChatGPT 구독 로그인(Codex). API 요금 없음, 구독 사용량 차감(일반 대화의 3~5배). Free 플랜 불가 | Claude Code에서 `/gpt-image`, Codex에서 `$gpt-image`. 스타일 기준을 참고 이미지로 함께 넘김 |
| 2 | Gamma `generate_image` | Gamma 크레딧(장당 70) | type `photo`/`abstract`, sizePreset `slide` |
| 3 | Gemini 이미지 | 키·크레딧 | 프롬프트만 |

**GPT Image Skill 명령 예** — 프롬프트는 `fd_image.py prompt`로 만든 것을 그대로 넣습니다.

```
node %LOCALAPPDATA%\gpt-image-skill\gpt-image\scripts\gpt_image.mjs generate ^
  --prompt "<fd_image.py prompt 결과>" ^
  --reference ref/style-cover.jpg ^
  --reference-role "style and tone reference only: match its color grading, light and aerial viewpoint; do not copy its exact layout" ^
  --size 16:9 --quality final --out out/cover.png --json
```

**Windows에서 확인한 주의점**
- Codex CLI는 최신이어야 합니다(`npm i -g @openai/codex@latest`). 오래된 CLI는 구독 계정에서 막힌 모델을 골라 `model_not_in_accessible_catalog`로 실패합니다.
- Codex 샌드박스가 작업 폴더에 쓰지 못해 "did not write the requested image"로 끝나는 경우가 있습니다. 이미지는 이미 만들어져 `%USERPROFILE%\.codex\generated_images\<thread>\*.png`에 있으니, 다시 생성하지 말고 그 파일을 가져와 5단계로 넘깁니다.
- 출력 크기는 정확한 픽셀이 아니라 비율 요청입니다(16:9 요청 → 1679×937 등). 최종 크기는 `grade`가 맞춥니다.

**덱 하나 안에서는 같은 도구, 같은 스타일 기준**을 씁니다. 첫 장(보통 표지)을 만든 뒤, 그 결과를 다음 이미지들의 참고 이미지로 넘기면 톤이 이어집니다.

## 5. 후보정 — 팔레트에 맞추기

생성 결과는 항상 `tools/fd_image.py grade`로 마무리합니다.

```
python tools/fd_image.py grade 원본.png --slot cover --strength 0.2 -o cover.jpg
```

- 슬롯 비율로 가운데 자르기 → 1920px(또는 슬롯 크기)로 축소 → **그라데이션 맵**(#00302F → #004445 → #2C786C → #8FB9A8 → #FAF5E4)을 `strength`만큼 섞기 → JPEG 86.
- 권장 강도: 사진 `cover`·`concept` 0.15~0.25, `divider` 0.8~1.0(색이 어긋났으면 1.0), `spot`은 보정하지 않음.
- PowerPoint만 있을 때: 그림 서식 → 색 → 다시 칠하기 → "강조 1, 어둡게"가 비슷한 효과(강도 1.0에 가까움).

## 6. 배치와 표기

- `cover`: CoverPhoto 패턴 — 왼쪽 `palette-deep` 그라데이션으로 글자 대비 4.5:1 이상.
- `divider`: SectionDivider의 우측 블록 대신 전면 배경, 숫자·제목은 그대로. 기준 이미지는 따로 두지 않고 Assets › Themes의 표지 디자인(간지)과 톤을 맞춥니다.
- **표지(CoverSlide)·목차·간지의 표지 디자인**은 이 슬롯 규칙이 아니라 브랜드북 §8-1(표지 디자인 레시피와 확인 절차)을 따릅니다. 이 문서의 `divider` 슬롯은 표지 디자인 대신 사진·추상 배경을 쓰고 싶을 때만 씁니다.
- `concept`: 카드 상자 자체를 이 그림으로 채웁니다(그림 채우기, 모서리 12, 액자 없음 — 브랜드북 §8). 좌상단 칩으로 무엇인지 표시("개념도").
- 생성 이미지가 들어간 슬라이드 우하단에 `caption` 크기로 **"이미지: AI 생성"**.

## 7. 검수 체크리스트

- [ ] 글자·로고·사람 얼굴이 없다 (확대해서 확인)
- [ ] 실제 장소·현장 사진으로 오해될 여지가 없다 (현황 슬라이드에 쓰지 않았다)
- [ ] 슬롯의 글자 자리가 비어 있고, 제목이 밝은 부분(하늘·물) 위에 오지 않는다
- [ ] 덱의 다른 이미지와 톤이 같다 (같은 도구 · 같은 기준 · 같은 보정 강도)
- [ ] 앰버가 이미지 안에서 한 군데를 넘지 않는다
- [ ] 1920px 이하, 장당 700KB 이하
