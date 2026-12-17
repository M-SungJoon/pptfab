# GanttSchedule

예정공정표: task rows against year/quarter columns, bars in teal with one amber milestone.

**구성** — 머리 2단(연차 `brand-fill`, 분기 `palette-teal`). 행 구분 `line`, 짝수 행 크림. 하위 작업은 들여쓰기 + `ink-sub`. 막대 높이 18px `radius-sm`: 주요 작업 `chart-1`, 세부 회차 `chart-2`(라벨 1차/2차/춘계…), 대외 일정(설명회 등) `accent`, 예비 일정 `chart-5`.

**PowerPoint 표 머리** — 머리 2줄(연도 / 월), 맨 왼쪽 `구분` 칸은 두 줄을 **세로 병합**. 머리 아래 굵은 선(1.5pt #004445)은 둘째 머리 줄의 모든 칸 **그리고 병합된 `구분` 칸의 시작 칸(첫째 줄)** 에도 넣습니다 — PowerPoint는 병합된 칸의 테두리를 시작 칸에서 읽기 때문에, 둘째 줄에만 넣으면 `구분` 칸 아래만 선이 빠집니다. (DataTable처럼 머리가 여러 줄인 표 모두 같은 규칙.)

**규칙** — 막대 색은 의미로만 4종. 표 아래 "Note : 계획 추진일정에 따라 일부 변경될 수 있음".
