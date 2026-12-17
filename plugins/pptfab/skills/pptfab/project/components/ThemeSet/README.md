# ThemeSet

The cover designs (표지 디자인): one image set (cover · agenda strip · divider) per project type — the glass-square general default plus 16 line-drawing sets for the Korean EIA project categories, all made in advance.

| id | 이름 | 환경영향평가 대상사업 분류 | 소재 (표지 / 간지) |
|---|---|---|---|
| `general` | 일반 | 기본값 | 겹친 반투명 유리 사각형(앰버 없음) / 오른쪽 아래 유리 사각형 |
| `road` | 도로 | 도로의 건설 | 노선 선형 · 성토 단면 / 도로 횡단면 |
| `estate` | 산업단지 | 산업입지 및 산업단지의 조성 | 단지 배치도 / 공장동 · 저류지 · 완충녹지 |
| `urban` | 도시 개발 | 도시의 개발 · 특정 지역의 개발 | 가로망 · 주거 블록 · 선형 공원 / 주동 3개 블록 |
| `energy` | 에너지 | 에너지 개발 | 능선 풍력 · 태양광 · 송전선로 / 풍력발전기 입면 |
| `port` | 항만 | 항만의 건설 | 방파제 · 안벽 · 크레인 / 케이슨 방파제 단면 |
| `water` | 수자원 | 수자원의 개발 | 댐 · 저수지 · 여수로 / 중력식 댐 단면 |
| `rail` | 철도 | 철도의 건설 | 노선 · 교량 · 터널 갱구 / 자갈 궤도 단면 |
| `airport` | 공항 | 공항의 건설 | 활주로 · 유도로 · 터미널 / 활주로 끝 · 진입등 |
| `river` | 하천 | 하천의 이용 및 개발 | 사행 하천 · 제방 · 보 / 하천 횡단면 |
| `reclaim` | 매립 | 개간 및 공유수면의 매립 | 매립지 · 호안 · 갯벌 / 경사식 호안 단면 |
| `tourism` | 관광단지 | 관광단지의 개발 | 리조트 · 호수 · 산책로 · 케이블카 / 케이블카 · 능선 |
| `mountain` | 산지 | 산지의 개발 | 절토 사면 · 옹벽 · 진입로 / 계단식 사면 단면 |
| `sports` | 체육시설 | 체육시설의 설치 | 골프장 코스 배치 / 그린 · 벙커 |
| `waste` | 폐기물 | 폐기물 처리시설의 설치 | 매립장 · 소각시설 · 굴뚝 / 차수층 단면 |
| `defense` | 국방·군사 | 국방·군사 시설의 설치 | 울타리 안 시설 배치 / 울타리 · 단층 건물 |
| `quarry` | 토석채취 | 토석·모래·자갈·광물 등의 채취 | 노천 채석장 계단 / 채석 계단 단면 |

파일은 Assets › Themes(`{theme}-cover.jpg` · `-agenda.jpg` · `-divider.jpg`)에 있습니다. 빌드할 때 `FM.build(prs, chapters, theme="port")`처럼 id를 넘기면 고른 색 팔레트(`FD_PALETTE`)로 다시 칠해 씁니다. 한 사업에 두 분류가 걸리면 발표의 중심 시설로 고르고, 정하지 못하면 `general`. 색 팔레트 · 글꼴과 함께 실제 슬라이드로 보려면 디자인 시안(https://claude.ai/artifact/N7Mv1D6chc6cwERzGwYbR5)을 엽니다. 시안 그대로 쓸지, 새로 생성할지, 가진 이미지로 만들지는 덱마다 사용자에게 묻습니다(브랜드북 §8-1 · §10).
