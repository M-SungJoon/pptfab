# CoverPhoto

The photo variant of the title slide: a full-bleed image under a deep-teal gradient, title and meta on the left.

**구성** — 배경 사진 전면(1280×720, `object-fit: cover`), 왼쪽에 `palette-deep` 그라데이션(92% → 0%, 0~70% 폭). 글자는 CoverSlide와 같은 위치·크기, 색은 cream. 앰버 칩과 하단 앰버 룰 하나만.

**PowerPoint** — 그림을 슬라이드 전체 크기로 넣고 맨 뒤로. 그 위에 사각형(전체) → 채우기: 그라데이션, 선형 0°, 중지점 0% #004445 투명도 8% / 55% #004445 투명도 45% / 80% #004445 투명도 100%.

**규칙** — 배경은 덱마다 내용에 맞춰 `cover` 슬롯으로 생성합니다(브랜드북 › 이미지 생성). 미리보기의 하천 사진은 스타일 기준일 뿐입니다. 사진의 밝은 부분(하늘, 물)이 제목 뒤로 오지 않게 자르세요.
