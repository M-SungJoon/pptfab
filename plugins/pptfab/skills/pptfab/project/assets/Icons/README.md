# Icons

Lucide v0.460.0 (ISC License, `LICENSE.txt`) 중 보고서형 발표에 자주 쓰는 32개를 골랐습니다. 24×24 viewBox, 라인 두께 **1.75**, 잉크 **#004445**(`brand`)로 고정해 두었습니다.

## 쓰는 법
- **PowerPoint:** 삽입 → 그림 → 이 장치에서 → SVG 선택. 크기는 28px(0.29in) / 40px(0.42in) / 56px(0.58in) 세 단계만. 딥그린 바탕 위에서는 그래픽 형식 → 그래픽 채우기·윤곽선을 크림 `#FAF5E4`로 바꿉니다. 비율 고정, 늘이지 않기.
- **아이콘 원(배지):** 지름 = 아이콘 × 1.75, 바탕 `brand-tint #DCEBE6`, 아이콘 `brand`. 강조할 하나만 바탕 `accent #EAA700` + 아이콘 `on-accent #10231F`.
- 한 슬라이드에 한 크기, 한 스타일. 컬러 일러스트·3D·이모지 아이콘과 섞지 않습니다.
- 새 아이콘이 필요하면 lucide.dev에서 같은 버전의 SVG를 받아 `stroke="#004445"`, `stroke-width="1.75"`로 바꿔 이 그룹에 추가하세요. Lucide에도 없으면 **같은 규격으로 새로 그립니다**: 24×24 viewBox, 2px 안쪽 여백, 선 1.75, `stroke-linecap/linejoin="round"`, 채움 없음, 단순한 선 2~5개. 파일 이름은 영문 소문자-하이픈(예: `river-section.svg`), 맨 위에 `<!-- PPT-Fab original -->`.
- **소제목 상자**(브랜드북 §5)에는 크림 `#FAF5E4` 18px로 넣습니다(`fd_finish.ps1`가 색을 바꿔 넣음). 아이콘을 만들 수 없을 때만 상자 안에 기호 글자 하나(! ? # + − ※ ›).

## 목록
| 분야 | 파일 |
|---|---|
| 물·하천 | `droplets` `waves` `cloud-rain` `fish` |
| 생태·자연 | `trees` `leaf` `bird` `recycle` |
| 산단·공사 | `factory` `building-2` `hard-hat` `truck` |
| 환경질 | `wind`(대기) `volume-2`(소음) `flask-conical`(수질·분석) `gauge`(측정) |
| 위치 | `map-pin` `map` `search` |
| 행정·법령 | `file-text` `scale` `clipboard-check` `calendar-days` |
| 사람·협의 | `users` `network`(조직) `handshake`(협력) `messages-square`(민원·의견) |
| 상태 | `triangle-alert`(위험) `circle-check`(완료) `shield-check`(안전·준수) `chart-column` `arrow-right` |
