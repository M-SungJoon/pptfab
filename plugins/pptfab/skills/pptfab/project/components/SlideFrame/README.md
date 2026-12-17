# SlideFrame

The content-slide anatomy every body slide shares: header band (tag + title, no lead), 12-column body, key-message bar or page-number footer — drawn once on the chapter's slide master, never on the slide.

**치수(1280×720)** — 좌우 여백 48px · 헤더 top 22 / 높이 87(섹션 태그 y 22 · 10px 간격 · 제목 y 58 · 2px 그라데이션 구분선 y 107) · 본문 top 128 ~ bottom 80(메시지 바) / 48(꼬리말) · 메시지 바 64 · 12컬럼, gutter 24.
**PowerPoint(13.333×7.5in)** — 여백 0.5in · 섹션 태그 top 0.23in · 제목 개체 틀 top 0.60in · 구분선 1.11in(두께 1.5pt, *그라데이션 선* #004445 → #347C73 → #769E9F → #E3DCC4) · 본문 top 1.33in · 메시지 바 높이 0.67in.

**헤더** — 섹션 태그 `fd-tag`(pill, `brand-fill`, 10.5pt) → 제목 `title`(24pt, 제목 개체 틀). **리드 줄은 두지 않습니다.** 우상단 로고 슬롯.

**꼬리** — 페이지 번호는 모든 본문 슬라이드에. 자리는 늘 오른쪽 아래(x 1132–1232, y 690, `caption` 10.5pt)로 같고, 메시지 바가 있는 장은 바 위라서 색만 #B3C7C0(크림 70%)로 바뀝니다. 왼쪽 출처 줄은 두지 않습니다(그림 출처는 그림에 붙입니다).

**슬라이드 마스터(브랜드북 §2-1)** — 헤더·구분선·로고·페이지 번호(자동 필드)는 장 마스터에, 메시지 바는 `본문 + 키 메시지` 레이아웃에 있습니다. 슬라이드에는 제목·메시지 문장(개체 틀)과 본문만 둡니다.

**규칙** — 제목은 한 줄. 결론은 메시지 바에(사용자 확인 후).
