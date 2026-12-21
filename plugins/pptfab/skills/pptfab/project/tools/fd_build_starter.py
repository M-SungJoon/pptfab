"""PPT-Fab starter deck builder.

Usage:  python tools/fd_build_starter.py [out.pptx]      (default: field-deck/PPT-Fab-Starter.pptx)
Then:   powershell -File tools/fd_finish.ps1 <out.pptx>   (icons, PNG + PDF export via PowerPoint)
        python tools/fd_fill_check.py <out.pptx>          (bottom-fill rule, brand book 7-2)

The deck is built on slide masters (brand book §2-1): fd_master.build() makes a common master (cover, photo cover,
agenda) and one master per chapter (divider, body, body + key message). Every slide is added on a layout with
FM.add(); the header, gradient rule, logo and page number come from the master — never draw them on the slide.
Every slide below is a function-free block; copy the block of the pattern you need when building a new deck.
THEME picks the cover design (표지 디자인) images in field-deck/images/themes/{THEME}-cover|agenda|divider.jpg (brand book 8-1).
Key-message layouts are used here as samples; in a real deck use them only on slides the user has confirmed.
"""
import sys
from pathlib import Path
TOOLS = Path(__file__).resolve().parent          # project/tools
PROJECT = TOOLS.parent                            # project/
ROOT = PROJECT.parent                             # field-deck/ (images, outputs)
def sample_image(name):
    """Sample photos: field-deck/images/<name>-1920.jpg in the authoring folder, project/assets/Images/<name>.jpg in the kit."""
    for p in (ROOT / "images" / f"{name}-1920.jpg", PROJECT / "assets" / "Images" / f"{name}.jpg"):
        if p.exists(): return p
    raise FileNotFoundError(f"sample image '{name}' not found — run tools/fd_check_setup.py")
sys.path.insert(0, str(TOOLS))
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from lxml import etree
import fd_master as FM
import fd_layouts as FL                        # layout (FD_LAYOUT, brand book §2-2): cover · agenda · divider blocks + body zone
from fd_master import (px, H, ns, A, rect, text, pic_fill, FONT, NOTEBG, DEEP, TEAL, AMBER, CREAM, INK, SUB, MUTED, LINE, S200,
                       TINT, SAGE, SAND, RISK, RTINT, NIGHT, ACCINK, ATINT, TRACK, TINT2, TEAL2, TONE, LTONE, RAMP, RAMP5, SOFT1, SOFT2, ROWLINE, ONACC,
                       ONSURF, ONSURF2, ONSURF3, HILITE, ACCBAR, ONACCBAR, PHOTOSH, grad, grad_line, weight, BULLET, MARK, NUM)

# usage: python fd_build_starter.py [out.pptx] [--logo ci.svg|png] [--logo-dark ci-reverse.svg|png]
# --logo: client CI for the body-slide logo slot (light ground). --logo-dark: reverse (white) CI for the cover;
# without it the cover carries no logo (brand book §8). Neither: the 'CI·Logo' text placeholder.
_a = sys.argv[1:]
def _opt(k):
    if k in _a: i = _a.index(k); v = _a[i + 1]; del _a[i:i + 2]; return str(Path(v).resolve())
LOGO, LOGO_DARK = _opt("--logo"), _opt("--logo-dark")
OUT = _a[0] if _a else str(ROOT / "PPT-Fab-Starter.pptx")
THEME = "general"   # 표지 디자인(사업유형별 17종): general | road | estate | urban | energy | port | water | rail | airport | river | reclaim | tourism | mountain | sports | waste | defense | quarry (ThemeSet)

prs = FM.new()
# chapters: (numeral, name, sub-items) — sub-items feed the agenda and the editorial rail
CHAPTERS = [("Ⅰ", "과업의 개요", ["과업의 내용 및 추진경위", "환경현황 조사 항목"]),
            ("Ⅱ", "과업 수행 계획", ["과업 협의절차", "법정 절차도", "두 갈래 절차도"]),
            ("Ⅲ", "리스크·용역비 검토", ["처분 사례로 본 리스크", "용역비 비교 검토"])]
DOC = "○○시 소하천정비종합계획 전략환경영향평가"
INFO = dict(badge="착수보고", eye="STRATEGIC EIA · 2026", title=("○○시 소하천정비종합계획", "전략환경영향평가"), sub="과업 착수보고회",
            meta=[("DATE", "2026. 02. 25."), ("CLIENT", "○○도 ○○시"), ("VERSION", "v1.0")], doc=DOC)
FL.set_logos(light=LOGO, dark=LOGO_DARK)
L = FM.build(prs, CHAPTERS, theme=THEME, logo=bool(LOGO), doc=DOC)
BODY, BAR, DIV = "본문", "본문 + 키 메시지", "간지"
SK = FL.SK                                     # the chosen layout's cover · agenda · divider blocks
ICON_SLOTS = []                                # [slide, icon, x, y, size, on] — placed by fd_finish.ps1

def notes(s, t): s.notes_slide.notes_text_frame.text = t

# Body data for the five patterns a layout draws in its own design (FD_LAYOUT ≠ default; fd_bodies.py, brand book §2-2).
# The default layout draws the same content with the blocks below. **text** = emphasis run.
PAT = {
    "ov": dict(info=[("과업명", "○○시 소하천정비종합계획 전략환경영향평가"), ("위치", "○○도 ○○시 관내 소하천"),
                     ("과업 규모", "**총 연장 352.16km, 183개소**"), ("과업기간", "2025.12 ~ 2028.05")],
               plan=[("2025.12", "전략환경영향평가 착수"), ("2026.02~03", "환경영향평가협의회 구성 및 심의요청", "평가 항목·범위 결정내용 공개", True),
                     ("2027 상반기", "평가서 제출 및 **주민설명회**", "일간·지역신문 공고, 주민 의견수렴")],
               stats=[("총 연장", "352.16", "km"), ("대상 소하천", "183", "개소"), ("과업기간", "30", "개월")],
               img=sample_image("concept-industrial-site"), cap="개념도 · 이미지: AI 생성", cap_e="과업 대상지 개념도"),
    "sv": dict(items=[("수질", ["하천수질 7항목 · 저질 5항목", "분기 1회 측정"], "6", "지점", False, "droplets"),
                      ("대기질", ["비산먼지 · PM10 · PM2.5", "공사 구역 경계"], "6", "지점", False, "wind"),
                      ("소음·진동", ["주간 · 야간 등가소음도", "방음벽 효과 검증"], "8", "지점", True, "volume-2"),
                      ("동·식물상", ["법정보호종 이식 모니터링", "춘계 · 하계 · 동계"], "2", "구간", False, "trees")]),
    "pr": dict(steps=[("평가준비서 작성", "3개월", "평가항목·범위 설정, 대안 검토", "○○시 · 수행기관", "평가준비서", False, "file-text"),
                      ("평가협의회 심의", "1개월", "평가 항목 등 결정내용 공개", "환경영향평가협의회", "심의 결과 · 결정내용 공개문", False, "users"),
                      ("초안 공람·설명회", "20~40일", "일간·지역신문 공고, 주민 의견수렴", "○○시 → 주민", "평가서 초안 · 설명회 자료", True, "messages-square"),
                      ("평가서 본안 협의", "30일", "지방환경청 검토 및 보완", "○○지방환경청", "평가서 본안 · 보완서", False, "handshake"),
                      ("협의의견 반영·완료", "보완 후 확정", "협의의견 조치계획 수립·통보", "○○시 · 수행기관", "조치계획서 · 최종 평가서", False, "circle-check")],
               note="계획 추진일정 및 관계기관 협의 결과에 따라 일부 변경될 수 있음 · 근거 「환경영향평가법」 제16조 ~ 제18조"),
    "wf": dict(lanes=["약식전략환경영향평가", "기후변화영향평가"],
               steps=[("평가준비서 작성", "환경영향평가협의회 구성 · 심의"), ("평가항목 · 범위 등 결정내용 공개", ""),
                      ("약식전략환경영향평가서 제출", "작성 및 제출(협의요청)"), ("평가서 공람 및 설명회 공고", "주민설명회 개최", True),
                      ("주민 등의 의견 접수 및 취합", "관계기관 · 주민의견 수렴결과 통보"), ("보완보고서 제출", "의견 발생 시", False, True),
                      ("협의내용 통보", ""), ("최종보고서 제출", "최종보고서 작성 및 제출")],
               actors=[(1, 2, "계획수립기관", "○○시"), (3, 1, "○○시 → 관계기관", "○○지방환경청 · ○○도 · ○○시"),
                       (4, 3, "주민공람 및 설명회", "공람 20~40일 · 일간 · 지역신문 공고"), (7, 2, "검토기관", "전문검토기관 등 · 30일 이내(10일 연장 가능)")],
               climate=[(1, 1, "기후변화영향평가 내용 포함", "기후분야 위원 추천"), (3, 1, "기후변화영향평가서(별책)", "제출 및 의견수렴"),
                        (4, 1, "기후변화영향평가 포함하여 추진", "공청회(필요 시)"), (8, 1, "협의내용 반영결과 통보", "기후변화영향평가 포함 이행 · 관리")],
               note="검토기관 30일 이내(10일 연장 가능) · 공휴일 · 토요일 · 보완기간 제외"),
    "rk": dict(cap=("처분 사례", "최근 6건 · 예시 데이터"), head=["사업", "연도", "발생한 문제", "원인", "처분"],
               rows=[("A 일반산단", "2026", "운영시 사후조사 누락", "공사시 종료 → **운영시 전환 후 미착수**", "과태료"),
                     ("B 일반산단", "2023", "운영시 사후조사 누락", "준공 후 **관리 주체 이관 · 담당자 교체**", "과태료"),
                     ("C 일반산단", "2020", "운영시 사후조사 일부 누락", "공사사 → 운영사 **수행업체 변경** 후 누락", "고발 + 벌금"),
                     ("D 농공단지", "2020", "운영시 사후조사 누락", "공사사 → 운영사 **수행업체 변경** 후 누락", "고발"),
                     ("E 일반산단", "2020", "운영시 사후조사 누락", "공사사 → 운영사 **수행업체 변경** 후 누락", "형사고발", True),
                     ("F 일반산단", "2020", "운영시 사후조사 중단", "사업자 교체 과정에서 누락", "고발")],
               stats=[("5", "/ 6건", "수행사 · 관리주체 교체 직후 발생"), ("4", "건", "고발 이상 처분 (과태료 2건 외)"), ("4", "건", "2020년 한 해에 집중")],
               src="자료: 처분 사례 예시 데이터"),
}

# 1 Cover — theme image + shade live on the layout '표지'; the text block is the layout's own (FL.SK.cover)
s = FM.add(prs, L["공통"]["표지"])
SK.cover(s, INFO, ICON_SLOTS)
notes(s, "CoverSlide — 배경(표지 디자인 그림 + 왼쪽 그라데이션)은 공통 마스터의 '표지' 레이아웃에 있습니다. 표지 디자인을 바꾸려면 보기 › 슬라이드 마스터에서 그림 'Theme cover'를 그림 바꾸기. 내부 발표는 정보 칸을 DATE · 부서 · 발표자로.")

# 1b CoverPhoto — layout '표지 사진' is an empty dark ground; the photo and its gradient are slide content
s = FM.add(prs, L["공통"]["표지 사진"])
s.shapes.add_picture(str(sample_image("cover-river-valley")), 0, 0, px(1280), px(720))
FM.shade(s, 0, 0, 1280, 720, ((0, 94), (38, 82), (62, 35), (80, 0)), col=PHOTOSH)
FL.Default().cover_text(s, INFO, ONSURF)       # photo cover: the same text block in every layout
rect(s, 64, 468, 96, 4, ACCBAR)
text(s, 976, 692, 256, 18, "이미지: AI 생성", size=10.5, color=ONSURF, align=PP_ALIGN.RIGHT)
notes(s, "CoverPhoto — 배경은 덱마다 내용에 맞춰 cover 슬롯으로 생성(image-generation.md). 왼쪽 그라데이션: #004445 투명도 6%→18%→65%→100%.")

# 2 Agenda — strip of the theme cover, 'Contents' and the rules live on the layout '목차'
s = FM.add(prs, L["공통"]["목차"])
SK.agenda(s, CHAPTERS, ICON_SLOTS)
notes(s, "AgendaSlide — 왼쪽 패널(표지 디자인 그림 띠)과 'Contents'는 공통 마스터의 '목차' 레이아웃에 있습니다. 장 제목은 장 마스터 이름과 같게. 항목 수가 바뀌면 행 간격을 조정해 마지막 선이 y 640~660px에 오게 합니다(§7-2).")

# 3 Section divider Ⅰ — number, art and the CHAPTER label live on the chapter's '간지' layout; title = placeholder
s = FM.add(prs, L[0][DIV], title="과업의 개요")
SK.divider(s, [("1.1", "과업의 내용 및 추진경위"), ("1.2", "환경현황 조사 항목")])
notes(s, "SectionDivider — 장 마스터 'Ⅰ 과업의 개요'의 '간지' 레이아웃: 표지 디자인의 간지 그림, CHAPTER, 장 번호(앰버). 장 제목은 제목 개체 틀, 하위 목차(최대 4줄)만 슬라이드에 씁니다.")

# 4 Overview cards + picture-filled figure card
CARD = CREAM
def soft_shadow(sh, blur=15, dist=4.5, alpha=9):
    spPr = sh._element.spPr
    for e in spPr.findall(A + 'effectLst'): spPr.remove(e)
    eff = etree.SubElement(spPr, A + 'effectLst')
    o = etree.SubElement(eff, A + 'outerShdw', blurRad=str(int(Pt(blur))), dist=str(int(Pt(dist))), dir='5400000', algn='t', rotWithShape='0')
    c = etree.SubElement(o, A + 'srgbClr', val=NIGHT); etree.SubElement(c, A + 'alpha', val=str(alpha * 1000))

def list_style(tf, mark=None):
    """Bullet levels live in the shape's list style, so Enter / Tab / Shift+Tab in PowerPoint keep the hierarchy.
    Bullets are Pretendard private-use glyphs (brand book §7-1); mark = done | next | risk swaps the level-1 symbol."""
    txBody = tf._txBody
    ls = txBody.find(A + 'lstStyle')
    if ls is None:
        ls = etree.Element(A + 'lstStyle'); txBody.insert(1, ls)
    for ch in list(ls): ls.remove(ch)
    spec = {1: (22, -22, BULLET[1][1], str(BULLET[1][2] * 1000), BULLET[1][0], 14, INK, 600),
            2: (42, -20, BULLET[2][1], str(BULLET[2][2] * 1000), BULLET[2][0], 12, SUB, 150)}
    if mark: spec[1] = (22, -22, MARK[mark][1], '100000', MARK[mark][0], 14, INK, 600)
    for lvl, (mar, ind, bcol, bsz, ch, sz, col, sb) in spec.items():
        pp = etree.SubElement(ls, A + f'lvl{lvl}pPr', marL=str(px(mar)), indent=str(px(ind)), algn='l')
        ln = etree.SubElement(pp, A + 'lnSpc'); etree.SubElement(ln, A + 'spcPct', val='125000')
        bf = etree.SubElement(pp, A + 'spcBef'); etree.SubElement(bf, A + 'spcPts', val=str(sb * 1))
        bc = etree.SubElement(pp, A + 'buClr'); etree.SubElement(bc, A + 'srgbClr', val=bcol)
        etree.SubElement(pp, A + 'buSzPct', val=bsz)
        etree.SubElement(pp, A + 'buFont', typeface='Pretendard', pitchFamily='2', charset='0')
        etree.SubElement(pp, A + 'buChar', char=ch)
        d = etree.SubElement(pp, A + 'defRPr', sz=str(int(sz * 100)))
        sf = etree.SubElement(d, A + 'solidFill'); etree.SubElement(sf, A + 'srgbClr', val=col)
        weight(d, 500)

STYLE = {'lead': (None, 600), 'em': (DEEP, 700), 'now': (ACCINK, 600), 'body': (None, None), 'sub': (None, None)}
def bullets(tf, items, mark=None):
    """items: [(level 0|1, [(text, style)...])]; only lead-ins and emphasis runs carry their own formatting
    (lead 600 · em 700 #004445 · now 600 #8A5F00); body text takes 500 from the list style."""
    tf.word_wrap = True; list_style(tf, mark)
    for i, (lvl, segs) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = lvl
        for k in ('algn', 'marL', 'indent'): p._p.get_or_add_pPr().attrib.pop(k, None)
        for t, st in segs:
            r = p.add_run(); r.text = t
            col, w = STYLE[st]
            if w: weight(r.font, w)
            if col: r.font.color.rgb = H(col)

TAB_H = 34
def card(s, x, y, w, h, tab, items, tone=1, mark=None):
    """Tabbed card: tab (top corners round, tone gradient) + card with a square top and round bottom, 1.5pt gradient
    rule between them (no shadow). tone 1 = first meaning group, tone 2 = the second (brand book §3-1)."""
    tb = rect(s, x, y, 32 + len(tab) * 19, TAB_H, DEEP, MSO_SHAPE.ROUND_2_SAME_RECTANGLE)
    tb.adjustments[0] = 10 / TAB_H; tb.adjustments[1] = 0; grad(tb, TONE[tone])
    text(s, 0, 0, 0, 0, tab, size=14, color=CREAM, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=tb)   # same size as the card text (14pt)
    tb.name = f"Card tab · {tab}"
    body = rect(s, x, y + TAB_H, w, h - TAB_H, CARD, MSO_SHAPE.ROUND_2_SAME_RECTANGLE)
    body.adjustments[0] = 0; body.adjustments[1] = 12 / min(w, h - TAB_H)     # top square, bottom 12px
    soft_shadow(body); body.name = f"Card · {tab}"
    tf = body.text_frame; tf.margin_left = tf.margin_right = px(24); tf.margin_top = px(16); tf.margin_bottom = px(16)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    bullets(tf, items, mark)
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, px(x), px(y + TAB_H), px(x + w), px(y + TAB_H))
    grad_line(ln, LTONE[tone], 1.5); ln.name = f"Card rule · {tab}"
    return body

def cell_style(cell, fill=None, bottom=None):
    """Native-table cell: optional fill, bottom rule only. Children written in schema order (lnL,lnR,lnT,lnB,fill)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for ch in list(tcPr): tcPr.remove(ch)
    for side in ('L', 'R', 'T', 'B'):
        if side == 'B' and bottom:
            col, w = bottom
            ln = etree.SubElement(tcPr, A + 'lnB', w=str(int(w * 12700)), cmpd='sng')
            sf = etree.SubElement(ln, A + 'solidFill'); etree.SubElement(sf, A + 'srgbClr').set('val', col)
        else:
            ln = etree.SubElement(tcPr, A + 'ln' + side, w='0'); etree.SubElement(ln, A + 'noFill')
    if fill:
        sf = etree.SubElement(tcPr, A + 'solidFill'); etree.SubElement(sf, A + 'srgbClr').set('val', fill)
    else:
        etree.SubElement(tcPr, A + 'noFill')

def data_table(s, x, y, w, rows, widths, hh=40, rh=56, tone=1, solid=False, left=(), name="DataTable"):
    """Native table lifted by its own shadow (brand book §7, DataTable): head row filled with the tone tint (tone 1 #DCEBE6,
    tone 2 #EEF4F1) over a 1.5pt rule, or solid deep with cream text for the one key table; white body rows with a
    0.75pt hairline; every cell centred except the bullet-list columns in `left`. rh = row height or a list per row.
    A cell value may be a string, a run tuple ((text, opts), ...) or a list of bullet strings (left-aligned)."""
    rhs = list(rh) if isinstance(rh, (list, tuple)) else [rh] * (len(rows) - 1)
    gt = s.shapes.add_table(len(rows), len(widths), px(x), px(y), px(w), px(hh + sum(rhs))); gt.name = name
    tbl = gt.table; tblPr = tbl._tbl.tblPr
    tblPr.set('firstRow', '1'); tblPr.set('bandRow', '0')
    for ch in list(tblPr): tblPr.remove(ch)                # schema order: effectLst, then tableStyleId
    eff = etree.SubElement(tblPr, A + 'effectLst')         # Table Design › Effects › Shadow
    o = etree.SubElement(eff, A + 'outerShdw', blurRad=str(int(Pt(15))), dist=str(int(Pt(4.5))), dir='5400000', algn='t', rotWithShape='0')
    etree.SubElement(etree.SubElement(o, A + 'srgbClr', val=NIGHT), A + 'alpha', val='9000')
    sid = etree.SubElement(tblPr, A + 'tableStyleId'); sid.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'  # No Style, No Grid
    for i, cw_ in enumerate(widths): tbl.columns[i].width = px(cw_)
    head_fill = DEEP if solid else (TINT if tone == 1 else TINT2)
    head_rule = None if solid else ((DEEP if tone == 1 else TEAL2), 1.5)
    for r, row in enumerate(rows):
        tbl.rows[r].height = px(hh if r == 0 else rhs[r - 1])
        for c, v in enumerate(row):
            cell = tbl.cell(r, c)
            cell.margin_left = cell.margin_right = px(12); cell.margin_top = cell.margin_bottom = px(4)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if r == 0:
                cell_style(cell, head_fill, head_rule)
                text(s, 0, 0, 0, 0, v, size=11, color=CREAM if solid else DEEP, wt=700, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=cell)
                continue
            cell_style(cell, "FFFFFF", (ROWLINE, 0.75) if r < len(rows) - 1 else None)
            col, cw8 = INK, (600 if c == 0 else 500)                # body 500, key column 600 (brand book §4)
            if isinstance(v, list):                         # bullet list: native bullets, left-aligned
                text(s, 0, 0, 0, 0, v, size=11, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, shape=cell, spacing=1.25)
                for para in cell.text_frame.paragraphs:
                    pPr = para._p.get_or_add_pPr(); pPr.set('marL', str(int(px(18)))); pPr.set('indent', str(-int(px(18))))
                    bc = etree.SubElement(pPr, A + 'buClr'); etree.SubElement(bc, A + 'srgbClr', val=BULLET[1][1])
                    etree.SubElement(pPr, A + 'buSzPct', val='100000'); etree.SubElement(pPr, A + 'buFont', typeface='Pretendard')
                    etree.SubElement(pPr, A + 'buChar', char=BULLET[1][0])
                continue
            runs = [v] if isinstance(v, tuple) and isinstance(v[0], tuple) else v
            al = PP_ALIGN.LEFT if c in left else PP_ALIGN.CENTER
            text(s, 0, 0, 0, 0, runs, size=12, color=col, wt=cw8, align=al, anchor=MSO_ANCHOR.MIDDLE, shape=cell)
    return gt

s = FM.add(prs, L[0][BAR], title="1. 과업의 내용 및 추진경위", message=("착수 후 ", "30개월 내 협의 완료", " — 2026년 3분기 현장조사 집중"))
if not SK.body(s, "ov", PAT["ov"], ICON_SLOTS):      # the layout's own design (fd_bodies), else the default
    card(s, 48, 128, 578, 240, "과업 개요", [
        (0, [("과업명", 'lead'), (" : ○○시 소하천정비종합계획 전략환경영향평가", 'body')]),
        (0, [("위치", 'lead'), (" : ○○도 ○○시 관내 소하천", 'body')]),
        (0, [("과업 규모", 'lead'), (" : ", 'body'), ("총 연장 352.16km, 183개소", 'em')]),
        (0, [("과업기간", 'lead'), (" : 2025.12 ~ 2028.05", 'body')])])
    card(s, 48, 388, 578, 252, "과업 추진계획", tone=2, items=[
        (0, [("2025.12", 'lead'), ("  전략환경영향평가 착수", 'body')]),
        (0, [("2026.02~03", 'now'), ("  환경영향평가협의회 구성 및 심의요청", 'body')]),
        (1, [("평가 항목·범위 결정내용 공개", 'sub')]),
        (0, [("2027 상반기", 'lead'), ("  평가서 제출 및 ", 'body'), ("주민설명회", 'em')]),
        (1, [("일간·지역신문 공고, 주민 의견수렴", 'sub')])])
    pic_fill(s, 654, 128, 578, 486, sample_image("concept-industrial-site"), name="Picture card · 개념도")
    chip = grad(rect(s, 670, 144, 84, 28, DEEP, MSO_SHAPE.ROUNDED_RECTANGLE, radius=14), TONE[1])
    text(s, 0, 0, 0, 0, "개념도", size=10.5, color=CREAM, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shape=chip)
    text(s, 654, 620, 578, 18, "이미지: AI 생성", size=10.5, color=MUTED, align=PP_ALIGN.RIGHT)
notes(s, "OverviewCards — 탭 카드: 카드는 '양쪽 모서리가 둥근 사각형'(위 0 · 아래 12px), 탭과 카드 경계에 1.5pt 그라데이션 가로선(Card rule, 효과 없음). 탭·선은 의미 묶음별 톤: 과업 개요 = 톤 1(#004445→#0D5054→#206664), 추진계획 = 톤 2(#206664→#347C73). 대등한 카드끼리는 같은 톤. 카드 본문은 도형 하나의 텍스트(기본 글머리 기호). 수준 1 Pretendard F055 #004445 14pt, 수준 2 F045 #347C73 12pt(기호 크기 100%), 서식은 도형 목록 스타일에 있어 Enter·Tab·Shift+Tab으로 위계 유지. 오른쪽 그림은 둥근 사각형으로 자른 그림 하나(Picture card, 그림자 투명도 60%·흐리게 3pt·45°·간격 2pt) — 위치도·사진으로 바꾸려면 그림 바꾸기, 맞추기는 그림 서식 › 자르기(그림 위치·자르기 위치 모두 편집 가능).")

# 4b IconCards
s = FM.add(prs, L[0][BAR], title="2. 환경현황 조사 항목", message=("소음·진동 ", "야간 측정 월 2회로 강화", " — 민원 구간 우선 관리"))
if not SK.body(s, "sv", PAT["sv"], ICON_SLOTS):      # the layout's own design (fd_bodies), else the default
    cards = [("droplets", "수질", "하천수질 7항목 · 저질 5항목 | 분기 1회 측정", "6", "지점", False), ("wind", "대기질", "비산먼지 · PM10 · PM2.5 | 공사 구역 경계", "6", "지점", False), ("volume-2", "소음·진동", "주간 · 야간 등가소음도 | 방음벽 효과 검증", "8", "지점", True), ("trees", "동·식물상", "법정보호종 이식 모니터링 | 춘계 · 하계 · 동계", "2", "구간", False)]
    cw = (1184 - 3 * 24) / 4
    for i, (ic, t, d, v, u, on) in enumerate(cards):
        x = 48 + i * (cw + 24)
        rect(s, x, 128, cw, 512, CREAM, MSO_SHAPE.ROUNDED_RECTANGLE, radius=8)
        rect(s, x + 28, 160, 70, 70, AMBER if on else TINT, MSO_SHAPE.OVAL)
        ICON_SLOTS.append((len(prs.slides), ic, x + 28 + 15, 160 + 15, 40, on))
        text(s, x + 28, 252, cw - 56, 32, t, size=18, color=DEEP, bold=True)
        text(s, x + 28, 294, cw - 56, 160, d.split(" | "), size=14, color=SUB, spacing=1.45)
        rect(s, x + 28, 530, cw - 56, 1, LINE)
        text(s, x + 28, 546, cw - 56, 64, [((v, {'size': 36, 'bold': True, 'color': INK}), ("  " + u, {'size': 14, 'bold': True, 'color': ACCINK}))])
notes(s, "IconCards — 원 0.73in #DCEBE6. 대등한 카드는 모두 같은 색이고, 앰버는 키 메시지·본문이 짚는 카드 하나(여기서는 소음·진동)에만 — 강조할 카드가 없으면 앰버 없음, 아이콘은 Assets › Icons SVG 0.42in. 딥그린·앰버 위 아이콘은 그래픽 채우기로 색 변경.")

# 4c Two tables with subtitles — icon subtitles, tone 1 / tone 2 heads, centred cells, bullet column left
s = FM.add(prs, L[0][BODY], title="3. 환경현황 조사 계획")
FM.subtitle(s, 48, 128, 1184, "조사항목", icon="clipboard-check", slots=ICON_SLOTS, note="예시 데이터")
data_table(s, 48, 170, 1184, [("분야", "조사항목", "조사방법", "횟수 · 지점"),
    ("하천수질", "수온, pH, BOD, COD, TOC, SS, DO, T-N, T-P 등 (18개 항목)", "수질오염공정시험기준", "2회 · 69지점"),
    ("하천저질", "총유기탄소, T-N, T-P, Cu, Pb, Ni, As 등 (11개 항목)", "수질오염공정시험기준", "2회 · 69지점"),
    ("동·식물상", ["식물상(하천식생)", "육상동물상 : 포유류, 양서·파충류, 조류", "육수생물상 : 어류, 저서성대형무척추동물"], "현장조사 · 문헌조사", "2회")],
    [170, 520, 280, 214], rh=[62, 62, 98], name="DataTable · 조사항목")
FM.subtitle(s, 48, 466, 1184, "조사일정(계획)", icon="calendar-days", tone=2, slots=ICON_SLOTS)
data_table(s, 48, 508, 1184, [("구분", "1차", "2차 (장래)"), ("환경질 측정", "2027.08 ~ 10", "2028.04 ~ 07"), ("생태계 조사 (동·식물상)", "2027.08 ~ 10", "2028.04 ~ 07")],
    [384, 400, 400], rh=62, tone=2, name="DataTable · 조사일정")
notes(s, "소제목 + 표 두 개 — 표마다 소제목 기호(아이콘 상자 30px, 톤 그라데이션 + 크림 아이콘; 맞는 아이콘이 없으면 FM.subtitle(icon=None)으로 6×22px 막대). 첫 묶음 = 톤 1(머리 #DCEBE6, 선 #004445), 두 번째 묶음 = 톤 2(머리 #EEF4F1, 선 #347C73). 셀은 가운데 정렬, 불릿 개조식 칸만 왼쪽. 그림자는 표 자체(표 디자인 › 효과 › 그림자). 예시 데이터.")

# 5 Section divider Ⅱ
s = FM.add(prs, L[1][DIV], title="과업 수행 계획")
SK.divider(s, [("2.1", "과업 협의절차"), ("2.2", "환경영향평가 협의 절차"), ("2.3", "약식전략환경영향평가 협의 절차")])
notes(s, "SectionDivider — 장 마스터 'Ⅱ 과업 수행 계획'의 '간지' 레이아웃.")

# 6 Process flow
s = FM.add(prs, L[1][BAR], title="1. 과업 협의절차", message=("5단계 중 ", "주민 의견수렴(STEP 03)", "이 전체 일정의 변수"))
if not SK.body(s, "pr", PAT["pr"], ICON_SLOTS):      # the layout's own design (fd_bodies), else the default
    # Steps of one sequence are all on the brand ramp: the accent is never one of the sequence colours. It marks only the
    # step the slide is about (here STEP 03, named in the key message) — on its icon circle and rule, not on the chevron.
    EMPH = 2
    steps = [("STEP 01", "평가준비서 작성", RAMP5[0], CREAM, "3개월", "평가항목·범위 설정, 대안 검토", "○○시 · 수행기관", "file-text", "평가준비서"),
             ("STEP 02", "평가협의회 심의", RAMP5[1], CREAM, "1개월", "평가 항목 등 결정내용 공개", "환경영향평가협의회", "users", "심의 결과 · 결정내용 공개문"),
             ("STEP 03", "초안 공람·설명회", RAMP5[2], CREAM, "20~40일", "일간·지역신문 공고, 주민 의견수렴", "○○시 → 주민", "messages-square", "평가서 초안 · 설명회 자료"),
             ("STEP 04", "평가서 본안 협의", RAMP5[3], CREAM, "30일", "지방환경청 검토 및 보완", "지방환경청", "handshake", "평가서 본안 · 보완서"),
             ("STEP 05", "협의의견 반영·완료", RAMP5[4], CREAM, "보완 후 확정", "협의의견 조치계획 수립·통보", "○○시 · 수행기관", "circle-check", "조치계획서 · 최종 평가서")]
    w = 248
    for i, (k, t, f_, fc, when, d, who, ic, out) in enumerate(steps):
        x = 48 + i * (w - 14); on = i == EMPH
        sh = rect(s, x, 128, w, 132, f_, MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
        sh.adjustments[0] = 0.25
        text(s, x + (24 if i == 0 else 44), 128, w - 80, 132, [((k, {'size': 10.5, 'bold': True}),), ((t, {'size': 16, 'bold': True}),)], color=fc, spacing=1.2, anchor=MSO_ANCHOR.MIDDLE)
        rect(s, x, 280, 48, 48, AMBER if on else TINT, MSO_SHAPE.OVAL)
        ICON_SLOTS.append((len(prs.slides), ic, x + 10, 290, 28, on))
        rect(s, x, 344, w - 30, 3, AMBER if on else SAND)
        text(s, x, 358, w - 30, 128, [((when, {'size': 18, 'bold': True, 'color': DEEP}),), ((d, {'size': 12, 'color': SUB}),), ((who, {'size': 10.5, 'bold': True, 'color': TEAL}),)], spacing=1.4)
        rect(s, x, 494, w - 30, 1, LINE)
        text(s, x, 506, w - 30, 48, [(("산출물", {'size': 10.5, 'bold': True, 'color': MUTED}),), ((out, {'size': 12, 'bold': True, 'color': INK}),)], spacing=1.3)
    n = rect(s, 48, 572, 1184, 52, NOTEBG, MSO_SHAPE.ROUNDED_RECTANGLE, radius=8)
    text(s, 0, 0, 0, 0, [(("Note   ", {'bold': True, 'color': ACCINK}), ("계획 추진일정 및 관계기관 협의 결과에 따라 일부 변경될 수 있음 · 근거 : 「환경영향평가법」 제16조 ~ 제18조", {}))], size=12, color=INK, anchor=MSO_ANCHOR.MIDDLE, shape=n)
    n.text_frame.margin_left = px(16)
notes(s, "ProcessFlow — 순서 단계는 모두 브랜드 램프(5단계: #004445 → #0D5054 → #206664 → #2A716C → #347C73, 크림 글자). 앰버는 단계 색으로 쓰지 않고, 슬라이드가 말하는 단계 하나(키 메시지의 STEP 03)만 아이콘 원·상단 선을 앰버로. 강조할 단계가 없으면 앰버 없음. 단계 수가 줄면 셰브런 폭을 늘리고, 본문이 비면 산출물 행·아이콘으로 채운다(여백 규칙 §7-2).")

# 7 Procedure diagrams (ProcedureFlow / ProcedureTracks) — shared layout engine fd_proc.py, chapter Ⅱ '본문' layout
import fd_proc as FP, fd_proc_example as GP
for name, title in (("ProcedureFlow", "2. 환경영향평가 협의 절차"), ("ProcedureTracks", "3. 약식전략환경영향평가 협의 절차")):
    d = GP.SLIDES[name]; s = FM.add(prs, L[1][BODY], title=title)
    if not (name == "ProcedureTracks" and SK.body(s, "wf", PAT["wf"], ICON_SLOTS)):
        c = FP.Canvas(); d["fn"](c); FP.to_pptx(c, s, globals())
    notes(s, name + " - 근거 법령(왼쪽, 오른쪽 맞춤) · 단계(가운데) · 세부 패널(오른쪽). Every box, arrow and connector is a native shape. "
          "Add a step: copy a step box + its arrow + its law text, then select all steps and use Align > Distribute Vertically so the column still ends on the footer line.")

# 8 Section divider Ⅲ
s = FM.add(prs, L[2][DIV], title="리스크·용역비 검토")
SK.divider(s, [("3.1", "처분 사례로 본 리스크"), ("3.2", "용역비 비교 검토")])
notes(s, "SectionDivider — 장 마스터 'Ⅲ 리스크·용역비 검토'의 '간지' 레이아웃.")

# 9 Table
s = FM.add(prs, L[2][BAR], title="1. 수행사가 바뀐 직후, 사후조사가 끊겼다", message=("공사시 수행사가 운영시까지 → ", "복잡한 사업일수록 업무 연계성 중요", ""))
if not SK.body(s, "rk", PAT["rk"], ICON_SLOTS):      # the layout's own design (fd_bodies), else the default
    E = lambda t: (t, {'bold': True, 'color': DEEP})          # emphasis run: the cause
    rows = [("사업", "연도", "발생한 문제", "원인", "처분"),
            ("A 일반산단", "2026", "운영시 사후조사 누락", (("공사시 종료 → ", {}), E("운영시 전환 후 미착수")), "과태료"),
            ("B 일반산단", "2023", "운영시 사후조사 누락", (("준공 후 ", {}), E("관리 주체 이관 · 담당자 교체")), "과태료"),
            ("C 일반산단", "2020", "운영시 사후조사 일부 누락", (("공사사 → 운영사 ", {}), E("수행업체 변경"), (" 후 누락", {})), "고발 + 벌금"),
            ("D 농공단지", "2020", "운영시 사후조사 누락", (("공사사 → 운영사 ", {}), E("수행업체 변경"), (" 후 누락", {})), "고발"),
            ("E 일반산단", "2020", "운영시 사후조사 누락", (("공사사 → 운영사 ", {}), E("수행업체 변경"), (" 후 누락", {})), "형사고발"),
            ("F 일반산단", "2020", "운영시 사후조사 중단", "사업자 교체 과정에서 누락", "고발")]
    FM.subtitle(s, 48, 128, 1184, "처분 사례", icon="triangle-alert", slots=ICON_SLOTS, note="최근 6건 · 예시 데이터")
    RH, HH = 50, 40
    data_table(s, 48, 172, 1184, rows, [210, 90, 250, 480, 154], hh=HH, rh=RH)
    tb = 172 + HH + RH * (len(rows) - 1) + 28                 # findings strip fills the rest of the body
    rect(s, 48, tb, 1184, 1, LINE)
    facts = [("5", " / 6건", "수행사·관리주체 교체 직후 발생"), ("4", "건", "고발 이상 처분 (과태료 2건 외)"), ("4", "건", "2020년 한 해에 집중")]
    fw = 1184 / 3
    for i, (n_, u, d) in enumerate(facts):
        x = 48 + i * fw + (0 if i == 0 else 24)
        if i: rect(s, 48 + i * fw, tb + 16, 1, 76, LINE)
        text(s, x, tb + 10, fw - 48, 46, [((n_, {'size': 27, 'bold': True, 'color': DEEP if i == 0 else INK}), (u, {'size': 14, 'bold': True, 'color': SUB}))], anchor=MSO_ANCHOR.BOTTOM)
        text(s, x, tb + 62, fw - 48, 30, d, size=12, color=SUB, anchor=MSO_ANCHOR.MIDDLE)
notes(s, "DataTable — PowerPoint 기본 표(스타일 없음, 표 눈금 없음) + 표 자체 그림자. 머리행 채우기 #DCEBE6 + 아래 1.5pt #004445(11pt 굵게 #004445), 본문 흰색 + 아래 0.75pt #EEE9DA(12pt), 세로선·줄무늬 없음, 셀 가운데 정렬. 강조는 원인 칸 근거 문구만 #004445 굵게. 행·열은 표 레이아웃 › 삽입으로 — 이웃 서식이 복사됨. 꼬리말 출처 줄은 두지 않음. 예시 데이터.")

# 10 Native bar chart + takeaway
s = FM.add(prs, L[2][BODY], title="2. 용역비 비교 검토")
text(s, 48, 128, 600, 20, "단위 : 억원 (VAT 별도) · 예시 데이터", size=10.5, color=MUTED)
cd = CategoryChartData(); cd.categories = ["2026년", "2027년", "2028년"]
cd.add_series("신규 발주", (11.5, 13.0, 12.0)); cd.add_series("설계변경", (10.0, 11.7, 10.6))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, px(48), px(152), px(740), px(520), cd); ch = gf.chart
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False
ch.legend.font.size = Pt(12); ch.legend.font.color.rgb = H(SUB); ch.legend.font.name = FM.WEIGHT[500][0]
pl = ch.plots[0]; pl.gap_width = 60; pl.overlap = -10
pl.has_data_labels = True; dl = pl.data_labels; dl.font.size = Pt(12); dl.font.bold = True; dl.font.color.rgb = H(INK); dl.number_format = '0.0'; dl.number_format_is_linked = False; dl.position = XL_LABEL_POSITION.OUTSIDE_END
for ser, col in zip(pl.series, (SAND, DEEP)):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = H(col)
pt = pl.series[1].points[2]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = H(AMBER)
va = ch.value_axis; va.visible = False; va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = H(LINE); va.maximum_scale = 15
ca = ch.category_axis; ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.color.rgb = H(SUB); ca.format.line.color.rgb = H(SAND)
p = rect(s, 816, 128, 416, 544, DEEP, MSO_SHAPE.ROUNDED_RECTANGLE, radius=8)
import fd_presets as _FP
ACC_ON_DEEP = AMBER if _FP.contrast(AMBER, DEEP) >= 4.5 else _FP._lift_until(AMBER, DEEP, 4.5)   # light palettes: lift the accent until it reads on deep
text(s, 848, 160, 360, 22, "3개년 총 절감", size=12, color=ACC_ON_DEEP, bold=True)
text(s, 848, 190, 360, 80, [(("4.2", {'size': 48, 'bold': True, 'color': CREAM}), (" 억원", {'size': 19.5, 'bold': True, 'color': ACC_ON_DEEP}))])
text(s, 848, 290, 352, 100, "신규 발주 대비 설계변경 시 착수·인수인계 비용이 발생하지 않습니다.", size=14, color=SOFT2, spacing=1.5)
kb = text(s, 848, 546, 352, 100, ["조사 공백 0일 — 연속 데이터 확보", "협의 창구 일원화", "재조사 비용 미발생"], size=12, color=CREAM, spacing=1.6)
for para in kb.text_frame.paragraphs:                     # native bullets, not typed squares
    pPr = para._p.get_or_add_pPr(); pPr.set('marL', str(int(px(18)))); pPr.set('indent', str(-int(px(18))))
    bc = etree.SubElement(pPr, A + 'buClr'); etree.SubElement(bc, A + 'srgbClr', val=ACC_ON_DEEP)
    etree.SubElement(pPr, A + 'buSzPct', val='100000'); etree.SubElement(pPr, A + 'buFont', typeface='Pretendard')
    etree.SubElement(pPr, A + 'buChar', char=BULLET[1][0])
notes(s, "BarChart — 기준 계열 #C9C0A3, 비교 #004445, 강조할 막대 하나만 #EAA700. 세로 축 숨김 + 데이터 레이블. 단위는 차트 위에 붙여 씀(꼬리말 출처 줄 없음).")

# 11 Blank content template
s = FM.add(prs, L[2][BAR], title="슬라이드 제목 (주제, 한 줄)", message=("결론 문장 — ", "강조할 구절 하나만 앰버", "로"))
r = rect(s, 48, 128, 1184, 512, None, MSO_SHAPE.ROUNDED_RECTANGLE, line=SAND, radius=8)
r.line.dash_style = 7
text(s, 48, 370, 1184, 30, "BODY · 12 columns · gutter 24px(0.25in) · 좌우 여백 48px(0.5in) · y 128–640px", size=12, color=MUTED, align=PP_ALIGN.CENTER)
notes(s, "빈 본문 틀 — 장 마스터의 '본문 + 키 메시지' 레이아웃. 메시지 바가 필요 없으면(또는 사용자가 고르지 않았으면) 레이아웃을 '본문'으로 바꿉니다.")

FL.fit_body(prs, ICON_SLOTS)                   # the other body blocks are drawn for the default zone: map them into the layout's
prs.core_properties.keywords = f"PPT-Fab layout={FL.FP.LAYOUT_ID}"      # fd_fill_check reads the layout's body zone
prs.save(OUT)
import json
json.dump(ICON_SLOTS, open(OUT + ".icons.json", "w"))
json.dump({"deep": DEEP, "cream": CREAM, "onacc": ONACC}, open(OUT + ".palette.json", "w"))   # icon strokes for fd_finish
if LOGO or LOGO_DARK: json.dump({"light": LOGO, "dark": LOGO_DARK}, open(OUT + ".logo.json", "w"))
print("saved", OUT)
