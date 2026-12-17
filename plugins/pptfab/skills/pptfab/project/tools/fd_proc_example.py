"""Example data for ProcedureFlow / ProcedureTracks. Run it to regenerate both component previews from fd_proc."""
import sys, os
from pathlib import Path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fd_proc as F
P = str(Path(__file__).resolve().parent.parent / "components")
L1, L1R = "「환경영향평가법」", "「환경영향평가법 시행령」"

FLOW = dict(steps=[
  dict(title="환경영향평가협의회 심의", law=[L1 + " 제24조"]),
  dict(title="환경영향평가서(초안) 제출", sub="[○○시 → 관계 행정기관]", law=[L1 + " 제25조", L1R + " 제35조"]),
  dict(title="평가서(초안) 공람 및 주민설명회 개최 공고", law=[L1R + " 제36조"], note="’22.05.17 신문·홈페이지 공고"),
  dict(title="주민설명회 개최", hi=True, law=[L1R + " 제39조"], note="’22.05.25"),
  dict(title="주민 및 관계기관 의견수렴", note="’22.05.17 ~ 06.16"),
  dict(title="환경영향평가서 작성 및 제출", sub="[○○시 → ○○도 → ○○지방환경청]", law=[L1 + " 제28조"]),
  dict(title="환경영향평가서 협의"),
  dict(title="협의내용 통보", sub="[○○지방환경청 → ○○도 → ○○시]", law=[L1 + " 제29조"]),
], panels=[
  dict(step=0, cond=True, title="환경영향평가 협의회", qual="(전략환경영향평가 시)", items=[("구성", "○○시"), ("심의", "서면심의"), ("심의내용", "평가항목, 범위 등")]),
  dict(step=1, title="평가서(초안) 제출기관", items=[("승인기관", "○○도"), ("행정기관", "○○도, ○○시"), ("협의기관", "○○지방환경청")]),
  dict(step=3, title="공람 및 주민설명회", items=[("주민설명회 개최", "공람기간 내"), ("공람기간", "20일 이상 (공휴일·토요일 제외)"), ("공람장소", "○○시청, ○○면, ○○읍")]),
  dict(step=6, title="평가서 협의기관", items=[("협의기관", "○○지방환경청"), ("협의기간", "45일 (공휴일·토요일 제외)")]),
])
TRACKS = dict(heads=("약식전략환경영향평가", "기후변화영향평가"), steps=[
  dict(title="평가준비서 작성", desc=["환경영향평가협의회 구성·심의"]),
  dict(title="평가항목·범위 등 결정내용 공개"),
  dict(title="약식전략환경영향평가서 제출", desc=["약식전략환경영향평가서 작성 및 제출 (협의요청)"]),
  dict(title="평가서 공람 및 설명회 공고", desc=["주민설명회 개최"]),
  dict(title="주민 등의 의견 접수 및 취합", desc=["관계기관 / 주민의견 수렴결과 통보"]),
  dict(title="보완보고서 제출 ", tag="(의견 발생 시)", cond=True),
  dict(title="협의내용 통보"),
  dict(title="최종보고서 제출", desc=["약식전략환경영향평가서 최종보고서 작성 및 제출"]),
], left=[
  dict(step=0, title="계획수립기관 ", qual="(○○시)"),
  dict(step=2, title="○○시 → 관계기관", lines=["○○지방환경청, ○○도, ○○시 등"]),
  dict(step=3, title="주민공람 및 설명회", lines=["공람기간 20~40일, 일간·지역신문 공고"]),
  dict(step=6, title="검토기관 ", qual="(전문검토기관 등)", lines=["30일 이내 (10일 연장 가능)", "공휴일·토요일, 보완기간 제외"]),
], right=[
  dict(step=0, band=True, title="기후변화영향평가 내용 포함", lines=["기후분야 위원 추천 (관련 공무원 또는 민간전문가)"]),
  dict(step=2, title="기후변화영향평가서(별책)", lines=["제출 및 의견수렴"]),
  dict(step=3, title="기후변화영향평가 포함하여 추진"),
  dict(step=7, title="협의내용 반영결과 통보", lines=["기후변화영향평가 포함 이행·관리"]),
], chips=[dict(step=3, text="공청회 (필요 시)")])

SLIDES = {
 "ProcedureFlow": dict(card='group="Slides · Content" height=720 width=1280 subtitle="Vertical procedure — legal basis left, steps centre, linked detail panels right"',
   tag="Ⅲ 평가 절차", title="환경영향평가 협의 절차", page=6, fn=lambda c: F.procedure_flow(c, **FLOW)),
 "ProcedureTracks": dict(card='group="Slides · Content" height=720 width=1280 subtitle="Two-track procedure — main track, actor notes, parallel track"',
   tag="Ⅲ 평가 절차", title="약식전략환경영향평가 협의 절차", page=7, fn=lambda c: F.procedure_tracks(c, **TRACKS)),
}

def html(name, d):
    c = F.Canvas(); d["fn"](c)
    return f'''<!-- @dsCard {d["card"]} -->
<!doctype html>
<html lang="ko">
<head><meta charset="utf-8"><title>{name}</title></head>
<body>
<div class="fd-slide">
<div class="fd-header"><span class="fd-tag">{d["tag"]}</span><h1>{d["title"]}</h1><div class="fd-logo">CI·Logo<small>CONFIDENTIAL</small></div></div>
{F.to_html(c)}
<div class="fd-foot"><span class="fd-page">{d["page"]}</span></div>
</div>
</body>
</html>
'''

if __name__ == "__main__":
    for n, d in SLIDES.items():
        os.makedirs(f"{P}/{n}", exist_ok=True)
        open(f"{P}/{n}/preview.html", "w", encoding="utf-8", newline="\n").write(html(n, d))
        print(n)
