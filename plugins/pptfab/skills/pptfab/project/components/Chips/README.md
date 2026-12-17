# Chips

Small labels: status chips, the header section tag, the Note callout, body sub-headings and the bullet sets.

**칩 종류** — `brand`(실시근거·구분), `soft`(+ 추가·보조), `accent`(핵심·기본 — 슬라이드당 하나), `risk`(과태료·위반), `line`(중립·기본 수행). 높이 24px, 12px/700, `radius-sm`.
**섹션 태그** — `fd-tag` pill 22px, 헤더 왼쪽 위.
**Note** — `accent-tint` 바탕, "Note" 라벨 `accent-ink`, 본문 14px.

**소제목** — `fd-sub`: 30px 상자(모서리 8, 톤 그라데이션) + 크림 선 아이콘 18px + 21.33px/800 `brand`. 아이콘 고르는 순서: ① Assets › Icons → ② 없으면 Lucide 원본 세트에서 찾거나 같은 규격(24 격자, 선 1.75, 둥근 끝, 채움 없음, `#004445`)으로 **새로 그려** Assets › Icons에 추가 → ③ 뜻이 통하는 아이콘이 전혀 없을 때만 같은 상자 안에 **기호 하나를 글자로**(! ? # + − ※ ›, 17px/800 크림). 테두리가 있는 기호(Pretendard의 사각 기호)는 상자 안에 넣지 않습니다.
**글머리 기호** — Pretendard 사용자 정의 영역 기호. 기본 `fd-list`: 수준 1 U+F055(채운 사각 꺾쇠, `palette-deep`) · 수준 2 U+F045(꺾쇠 ›, `palette-teal-2`) · 수준 3 U+F056(작은 원, `palette-mist`). 순서 목록 `.num`: U+F01D~(채운 사각 번호, 딥그린 램프). 카드 성격별 `.done` ✓ U+F03C · `.next` → U+F03B · `.risk` ! U+F031(`risk`) · `li.ask` ? U+F032(`accent-ink`) — 한 카드 안은 한 기호.

**규칙** — 칩 글자는 2~5자. 칩을 버튼처럼 늘어놓지 말고 행/카드의 맨 앞 하나만.
