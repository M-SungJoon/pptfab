# MessageBar

The bottom key-message band: one sentence of conclusion on deep teal, the decisive phrase in amber, the page number at the right — inserted only on slides the user has confirmed.

**구성** — 높이 64px, `palette-deep` → `palette-deep-2` 그라데이션(선형 0°; 앰버 강조가 4.4:1 이상 유지되도록 #0D5054에서 멈춤). 좌측 라벨(KEY MESSAGE / 결론) 14px/800 cream + 틸 세로선. 문장 21.33px(16pt)/700 cream 가운데 정렬, 강조 구절은 `<em>` → `palette-amber`(#EAA700). 오른쪽 끝 `fd-page` 페이지 번호 14px cream 70%.

**PowerPoint** — `본문 + 키 메시지` 레이아웃에 들어 있습니다: 전체 폭 사각형(높이 0.67in, 맨 아래, 그라데이션 #004445 → #0D5054), KEY MESSAGE 라벨, 틸 세로선, 문장 개체 틀(16pt Bold #FAF5E4 가운데), 페이지 번호(자동 필드) — `본문` 레이아웃과 같은 자리(x 1132–1232, y 690), 색만 #B3C7C0. 슬라이드에서는 문장 개체 틀에 쓰고, 강조 구절만 글꼴 색 #EAA700. 바를 빼려면 레이아웃을 `본문`으로 바꿉니다.

**규칙** — **넣기 전에 반드시 사용자에게 확인**: 후보 슬라이드와 문장 초안을 표로 보여 주고, 고른 슬라이드에만 넣습니다. 한 문장, 강조 구절은 하나. 따옴표 인용(“…”)은 강조 구절 안에 넣습니다. 제목과 같은 말을 반복하지 말고 "그래서 무엇을 하는지"를 씁니다.
