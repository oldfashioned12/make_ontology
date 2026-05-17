"""
DineWise 온톨로지 개념 정리 + 구현 설명 PPTX 생성기
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ─────────────────────────────────────────────
# 팔레트
# ─────────────────────────────────────────────
C_BG        = RGBColor(0x0F, 0x17, 0x2A)   # 짙은 네이비 배경
C_ACCENT    = RGBColor(0x4A, 0x9E, 0xFF)   # 밝은 블루 강조
C_ACCENT2   = RGBColor(0x00, 0xD4, 0xAA)   # 민트 포인트
C_WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT     = RGBColor(0xCC, 0xDD, 0xFF)   # 연한 블루-화이트
C_GRAY      = RGBColor(0x8A, 0x9B, 0xBF)
C_CARD      = RGBColor(0x1A, 0x27, 0x45)   # 카드 배경
C_HIGHLIGHT = RGBColor(0xFF, 0xC8, 0x4A)   # 노란 강조
C_RED       = RGBColor(0xFF, 0x5E, 0x62)
C_GREEN     = RGBColor(0x00, 0xD4, 0x7E)

W = Inches(13.33)   # 와이드 슬라이드 너비
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H

BLANK = prs.slide_layouts[6]   # 완전 빈 레이아웃


# ─────────────────────────────────────────────
# 헬퍼 함수
# ─────────────────────────────────────────────
def add_rect(slide, x, y, w, h, fill_rgb=None, alpha=None, border_rgb=None, border_pt=0):
    shape = slide.shapes.add_shape(1, x, y, w, h)   # MSO_SHAPE.RECTANGLE
    shape.line.width = Pt(border_pt)
    if border_rgb:
        shape.line.color.rgb = border_rgb
    else:
        shape.line.fill.background()
    if fill_rgb:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
    else:
        shape.fill.background()
    return shape


def add_text(slide, text, x, y, w, h,
             font_size=18, bold=False, color=None, align=PP_ALIGN.LEFT,
             italic=False, wrap=True):
    txb = slide.shapes.add_textbox(x, y, w, h)
    txb.word_wrap = wrap
    tf  = txb.text_frame
    tf.word_wrap = wrap
    p   = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(font_size)
    run.font.bold  = bold
    run.font.italic = italic
    run.font.color.rgb = color or C_WHITE
    return txb


def bg(slide, color=C_BG):
    add_rect(slide, 0, 0, W, H, fill_rgb=color)


def title_bar(slide, title, subtitle=None):
    # 상단 강조 바
    add_rect(slide, 0, 0, W, Inches(0.07), fill_rgb=C_ACCENT)
    add_text(slide, title,
             Inches(0.5), Inches(0.18), Inches(12), Inches(0.7),
             font_size=32, bold=True, color=C_WHITE)
    if subtitle:
        add_text(slide, subtitle,
                 Inches(0.5), Inches(0.82), Inches(12), Inches(0.45),
                 font_size=16, color=C_GRAY)
    # 하단 구분선
    add_rect(slide, Inches(0.5), Inches(1.28), Inches(12.3), Inches(0.03),
             fill_rgb=C_ACCENT)


def card(slide, x, y, w, h, fill=C_CARD, border=C_ACCENT, border_pt=1.5):
    add_rect(slide, x, y, w, h, fill_rgb=fill, border_rgb=border, border_pt=border_pt)


def badge(slide, label, x, y, w=Inches(2), h=Inches(0.38),
          bg_color=C_ACCENT, text_color=C_WHITE, font_size=13):
    add_rect(slide, x, y, w, h, fill_rgb=bg_color)
    add_text(slide, label, x, y, w, h,
             font_size=font_size, bold=True, color=text_color, align=PP_ALIGN.CENTER)


def bullet_lines(slide, lines, x, y, w, h, font_size=15, color=C_LIGHT,
                 line_gap=Inches(0.36), bullet="▸ "):
    cy = y
    for line in lines:
        add_text(slide, bullet + line, x, cy, w, Inches(0.35),
                 font_size=font_size, color=color)
        cy += line_gap


def code_block(slide, code, x, y, w, h, font_size=11.5):
    add_rect(slide, x, y, w, h, fill_rgb=RGBColor(0x05, 0x0C, 0x1A),
             border_rgb=C_ACCENT, border_pt=1)
    txb = slide.shapes.add_textbox(x + Inches(0.15), y + Inches(0.12),
                                   w - Inches(0.3), h - Inches(0.24))
    txb.word_wrap = False
    tf = txb.text_frame
    tf.word_wrap = False
    first = True
    for line in code.strip().split("\n"):
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        run.font.size = Pt(font_size)
        run.font.name = "Consolas"
        run.font.color.rgb = RGBColor(0xAB, 0xDB, 0xFF)


# ══════════════════════════════════════════════
# 슬라이드 1 — 표지
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)

# 배경 장식 원
add_rect(sl, Inches(9.5), Inches(-1), Inches(5), Inches(5),
         fill_rgb=RGBColor(0x1A, 0x2F, 0x55))
add_rect(sl, Inches(10.5), Inches(4.5), Inches(4), Inches(4),
         fill_rgb=RGBColor(0x12, 0x22, 0x3F))

add_rect(sl, 0, 0, Inches(0.12), H, fill_rgb=C_ACCENT)
add_rect(sl, 0, Inches(6.9), W, Inches(0.6), fill_rgb=C_CARD)

add_text(sl, "DineWise Ontology",
         Inches(0.6), Inches(1.3), Inches(9), Inches(1.1),
         font_size=52, bold=True, color=C_WHITE)
add_text(sl, "Python & owlready2로 배우는 온톨로지 설계와 추론",
         Inches(0.6), Inches(2.5), Inches(9), Inches(0.6),
         font_size=22, color=C_ACCENT, italic=True)

add_rect(sl, Inches(0.6), Inches(3.2), Inches(3.5), Inches(0.05),
         fill_rgb=C_ACCENT2)

for i, tag in enumerate(["OWL  /  owlready2", "HermiT Reasoner", "SPARQL Query"]):
    badge(sl, tag, Inches(0.6 + i * 2.8), Inches(3.5),
          w=Inches(2.5), bg_color=C_CARD, font_size=13)

add_text(sl, "참고: data-analysis-hagrid.tistory.com/165",
         Inches(0.6), Inches(7.05), Inches(8), Inches(0.35),
         font_size=12, color=C_GRAY)


# ══════════════════════════════════════════════
# 슬라이드 2 — 온톨로지란?
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "온톨로지(Ontology)란?",
          "지식을 구조화하여 기계가 추론할 수 있게 만드는 형식 체계")

# 왼쪽: 정의 카드
card(sl, Inches(0.4), Inches(1.5), Inches(5.9), Inches(5.6))
add_text(sl, "정의",
         Inches(0.6), Inches(1.65), Inches(5), Inches(0.45),
         font_size=18, bold=True, color=C_ACCENT)
add_text(sl,
    "\"실세계의 개념과 개념 간의 관계를\n"
    "공식적으로 명세한 공유 개념화\"\n\n"
    "— Tom Gruber (1993)",
         Inches(0.6), Inches(2.15), Inches(5.5), Inches(1.2),
         font_size=14, color=C_LIGHT, italic=True)

add_rect(sl, Inches(0.6), Inches(3.45), Inches(5.5), Inches(0.03),
         fill_rgb=C_ACCENT)

add_text(sl, "핵심 구성 요소",
         Inches(0.6), Inches(3.6), Inches(5.5), Inches(0.4),
         font_size=16, bold=True, color=C_ACCENT)

components = [
    ("Class (클래스)",       "도메인의 개념 분류  예) Dish, Restaurant"),
    ("Individual (인스턴스)", "클래스의 실제 개체  예) 마르게리타 피자"),
    ("Property (프로퍼티)",  "개체 간 관계/속성  예) hasIngredient"),
    ("Axiom (공리)",         "반드시 참인 제약 조건·규칙"),
]
cy = Inches(4.05)
for name, desc in components:
    add_text(sl, name, Inches(0.7), cy, Inches(2.1), Inches(0.32),
             font_size=13, bold=True, color=C_HIGHLIGHT)
    add_text(sl, desc, Inches(2.85), cy, Inches(3.3), Inches(0.32),
             font_size=12, color=C_LIGHT)
    cy += Inches(0.42)

# 오른쪽: DB vs 온톨로지 비교
card(sl, Inches(6.7), Inches(1.5), Inches(6.2), Inches(5.6))
add_text(sl, "온톨로지 vs 관계형 DB",
         Inches(6.9), Inches(1.65), Inches(5.8), Inches(0.45),
         font_size=18, bold=True, color=C_ACCENT2)

rows = [
    ("특성",           "온톨로지",         "관계형 DB"),
    ("지식 표현",      "클래스·규칙",      "테이블·컬럼"),
    ("추론",           "자동 추론 가능",    "별도 쿼리 필요"),
    ("분류 변경",      "규칙만 수정",      "스키마 변경 필요"),
    ("불확실성",       "Open World",       "Closed World"),
    ("적합 도메인",    "의료·법률·식품",   "CRUD 앱"),
]
col_x = [Inches(6.9), Inches(8.8), Inches(10.9)]
col_w = [Inches(1.8), Inches(2.0), Inches(2.0)]

for ri, row in enumerate(rows):
    bg_fill = C_ACCENT if ri == 0 else (C_CARD if ri % 2 else RGBColor(0x14, 0x20, 0x38))
    row_y = Inches(2.2) + ri * Inches(0.75)
    for ci, (cx, cw, txt) in enumerate(zip(col_x, col_w, row)):
        add_rect(sl, cx, row_y, cw, Inches(0.68), fill_rgb=bg_fill)
        fc = C_WHITE if ri == 0 else (C_ACCENT2 if ci == 1 else C_LIGHT)
        add_text(sl, txt, cx + Inches(0.1), row_y + Inches(0.12),
                 cw - Inches(0.1), Inches(0.44),
                 font_size=12, bold=(ri == 0), color=fc, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════
# 슬라이드 3 — 클래스 계층 구조
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "클래스(Class) 계층 구조",
          "DineWise 도메인을 구성하는 OWL 클래스와 서브클래스 관계")

# 계층도를 박스+화살표로 표현
def cls_box(slide, label, sublabel, x, y, w=Inches(2.4), h=Inches(0.75),
            fill=C_CARD, border=C_ACCENT):
    card(slide, x, y, w, h, fill=fill, border=border)
    add_text(slide, label, x, y + Inches(0.08), w, Inches(0.35),
             font_size=15, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, sublabel, x, y + Inches(0.4), w, Inches(0.28),
             font_size=11, color=C_GRAY, align=PP_ALIGN.CENTER)

def arrow_h(slide, x1, y, x2, color=C_ACCENT):
    line = slide.shapes.add_connector(1, x1, y, x2, y)
    line.line.color.rgb = color
    line.line.width = Pt(1.5)

def arrow_v(slide, x, y1, y2, color=C_ACCENT):
    line = slide.shapes.add_connector(1, x, y1, x, y2)
    line.line.color.rgb = color
    line.line.width = Pt(1.5)

# Thing (최상위)
cls_box(sl, "owl:Thing", "OWL 최상위 클래스",
        Inches(5.4), Inches(1.5), fill=RGBColor(0x1E, 0x35, 0x60), border=C_ACCENT2)

# 3개 주요 클래스
arrow_v(sl, Inches(4.0), Inches(2.25), Inches(2.8))
arrow_v(sl, Inches(6.6), Inches(2.25), Inches(2.8))
arrow_v(sl, Inches(9.2), Inches(2.25), Inches(2.8))

cls_box(sl, "Restaurant", "레스토랑", Inches(2.8), Inches(2.8))
cls_box(sl, "Dish",       "요리",     Inches(5.4), Inches(2.8))
cls_box(sl, "Ingredient", "재료",     Inches(8.0), Inches(2.8))

# Dish → VegetarianDish
arrow_v(sl, Inches(5.8), Inches(3.55), Inches(4.3))
cls_box(sl, "VegetarianDish", "채식 요리  ≡ 추론 자동분류",
        Inches(4.6), Inches(4.3), fill=RGBColor(0x0D, 0x2E, 0x22), border=C_GREEN)
add_text(sl, "equivalent_to 정의",
         Inches(4.6), Inches(5.1), Inches(2.4), Inches(0.3),
         font_size=11, color=C_GREEN, align=PP_ALIGN.CENTER)

# Ingredient → 서브
arrow_v(sl, Inches(8.5), Inches(3.55), Inches(4.3))
arrow_v(sl, Inches(9.7), Inches(3.55), Inches(4.3))

cls_box(sl, "PlantIngredient", "식물성 재료",
        Inches(7.4), Inches(4.3), fill=RGBColor(0x0A, 0x2A, 0x1A), border=C_GREEN)
cls_box(sl, "MeatIngredient", "육류 재료",
        Inches(10.0), Inches(4.3), fill=RGBColor(0x2A, 0x0A, 0x0A), border=C_RED)

add_text(sl, "AllDisjoint",
         Inches(8.4), Inches(5.15), Inches(2.2), Inches(0.3),
         font_size=12, bold=True, color=C_HIGHLIGHT, align=PP_ALIGN.CENTER)
# 분리 표시 바
add_rect(sl, Inches(8.85), Inches(5.1), Inches(1.0), Inches(0.04),
         fill_rgb=C_HIGHLIGHT)

# 왼쪽 설명
card(sl, Inches(0.3), Inches(1.5), Inches(2.3), Inches(5.6))
notes = [
    "Thing",
    "최상위 클래스",
    "",
    "3가지 핵심 클래스",
    "모두 Disjoint",
    "",
    "VegetarianDish",
    "equivalent_to 로",
    "자동 분류",
    "",
    "Plant / Meat",
    "Disjoint 선언 →",
    "OWA 문제 해결",
]
cy = Inches(1.7)
for n in notes:
    fc = C_ACCENT2 if n in ("VegetarianDish", "Plant / Meat") else (
         C_HIGHLIGHT if "Disjoint" in n else C_LIGHT)
    add_text(sl, n, Inches(0.45), cy, Inches(2.0), Inches(0.33),
             font_size=11, color=fc)
    cy += Inches(0.33)


# ══════════════════════════════════════════════
# 슬라이드 4 — 프로퍼티 설계
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "프로퍼티(Property) 설계",
          "ObjectProperty · DataProperty · FunctionalProperty")

props = [
    # (이름, 종류, domain, range, 설명, 색)
    ("servesDish",    "ObjectProperty",   "Restaurant", "Dish",       "레스토랑이 제공하는 요리", C_ACCENT),
    ("hasIngredient", "ObjectProperty",   "Dish",       "Ingredient", "요리에 포함된 재료",       C_ACCENT),
    ("hasName",       "DataProperty\n+ Functional", "Thing", "xsd:string", "이름 (단일값 보장)",  C_ACCENT2),
    ("hasLocation",   "DataProperty\n+ Functional", "Restaurant", "xsd:string", "레스토랑 위치", C_ACCENT2),
    ("hasDescription","DataProperty\n+ Functional", "Thing", "xsd:string", "설명",               C_ACCENT2),
    ("hasPrice",      "DataProperty\n+ Functional", "Dish",  "xsd:float",  "가격",               C_ACCENT2),
]

col_titles = ["프로퍼티명", "종류", "Domain", "Range", "설명"]
col_x = [Inches(0.3), Inches(2.7), Inches(4.3), Inches(5.9), Inches(7.5), Inches(9.8)]
col_w = [Inches(2.35), Inches(1.55), Inches(1.55), Inches(1.55), Inches(2.2)]

# 헤더
for ci, (cx, cw, title) in enumerate(zip(col_x, col_w, col_titles)):
    add_rect(sl, cx, Inches(1.5), cw, Inches(0.5), fill_rgb=C_ACCENT)
    add_text(sl, title, cx + Inches(0.08), Inches(1.58), cw, Inches(0.35),
             font_size=13, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

for ri, (name, kind, dom, rng, desc, color) in enumerate(props):
    row_y = Inches(2.1) + ri * Inches(0.72)
    row_fill = C_CARD if ri % 2 else RGBColor(0x14, 0x20, 0x38)
    for ci, (cx, cw) in enumerate(zip(col_x, col_w)):
        add_rect(sl, cx, row_y, cw, Inches(0.65), fill_rgb=row_fill,
                 border_rgb=RGBColor(0x2A, 0x3F, 0x66), border_pt=0.5)
    vals = [name, kind, dom, rng, desc]
    colors = [color, C_GRAY, C_LIGHT, C_LIGHT, C_WHITE]
    bolds  = [True, False, False, False, False]
    for ci, (cx, cw, val, fc, bo) in enumerate(zip(col_x, col_w, vals, colors, bolds)):
        add_text(sl, val, cx + Inches(0.08), row_y + Inches(0.08),
                 cw - Inches(0.1), Inches(0.5),
                 font_size=12, bold=bo, color=fc, align=PP_ALIGN.CENTER)

# 하단 코드 예시
card(sl, Inches(0.3), Inches(6.45), Inches(12.7), Inches(0.8))
add_text(sl, "코드 예시",
         Inches(0.5), Inches(6.5), Inches(2), Inches(0.3),
         font_size=12, bold=True, color=C_ACCENT)
add_text(sl,
    "class hasIngredient(ObjectProperty):  domain=[Dish]  range=[Ingredient]\n"
    "class hasPrice(DataProperty, FunctionalProperty):  range=[float]",
         Inches(2.3), Inches(6.5), Inches(10.5), Inches(0.7),
         font_size=11, color=RGBColor(0xAB, 0xDB, 0xFF))


# ══════════════════════════════════════════════
# 슬라이드 5 — 샘플 인스턴스 데이터
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "샘플 인스턴스(Individual) 데이터",
          "레스토랑 2곳 · 요리 4개 · 재료 10개로 구성된 DineWise 지식 그래프")

# 왼쪽: 재료
card(sl, Inches(0.3), Inches(1.5), Inches(3.9), Inches(5.7))
add_text(sl, "재료 (Ingredient)", Inches(0.5), Inches(1.65), Inches(3.5), Inches(0.4),
         font_size=16, bold=True, color=C_ACCENT)

plant_ings = ["토마토", "모짜렐라", "바질", "파스타 면", "올리브오일", "버섯", "시금치"]
meat_ings  = ["페퍼로니", "닭고기", "베이컨"]

add_text(sl, "PlantIngredient (식물성)",
         Inches(0.5), Inches(2.15), Inches(3.5), Inches(0.35),
         font_size=13, bold=True, color=C_GREEN)
cy = Inches(2.55)
for ing in plant_ings:
    add_rect(sl, Inches(0.55), cy, Inches(3.3), Inches(0.3),
             fill_rgb=RGBColor(0x0D, 0x28, 0x18), border_rgb=C_GREEN, border_pt=0.5)
    add_text(sl, ing, Inches(0.7), cy, Inches(3.0), Inches(0.3),
             font_size=12, color=C_LIGHT)
    cy += Inches(0.33)

cy += Inches(0.1)
add_text(sl, "MeatIngredient (육류)",
         Inches(0.5), cy, Inches(3.5), Inches(0.35),
         font_size=13, bold=True, color=C_RED)
cy += Inches(0.38)
for ing in meat_ings:
    add_rect(sl, Inches(0.55), cy, Inches(3.3), Inches(0.3),
             fill_rgb=RGBColor(0x28, 0x0A, 0x0A), border_rgb=C_RED, border_pt=0.5)
    add_text(sl, ing, Inches(0.7), cy, Inches(3.0), Inches(0.3),
             font_size=12, color=C_LIGHT)
    cy += Inches(0.33)

# 중앙: 요리
card(sl, Inches(4.4), Inches(1.5), Inches(4.7), Inches(5.7))
add_text(sl, "요리 (Dish)", Inches(4.6), Inches(1.65), Inches(4.3), Inches(0.4),
         font_size=16, bold=True, color=C_ACCENT)

dishes = [
    ("마르게리타 피자",  "15,000원", "토마토·모짜렐라·바질",      True),
    ("버섯 크림 파스타", "13,000원", "파스타면·버섯·올리브오일·시금치", True),
    ("페퍼로니 피자",   "17,000원", "토마토·모짜렐라·페퍼로니",   False),
    ("치킨 파스타",     "14,000원", "파스타면·닭고기·베이컨·올리브오일", False),
]
cy = Inches(2.15)
for name, price, ings, veg in dishes:
    fc_border = C_GREEN if veg else C_RED
    fc_fill   = RGBColor(0x0D, 0x28, 0x18) if veg else RGBColor(0x28, 0x0A, 0x0A)
    add_rect(sl, Inches(4.5), cy, Inches(4.4), Inches(1.15),
             fill_rgb=fc_fill, border_rgb=fc_border, border_pt=1)
    label = "채식" if veg else "비채식"
    badge(sl, label, Inches(7.7), cy + Inches(0.08), w=Inches(1.0), h=Inches(0.28),
          bg_color=fc_border, font_size=10)
    add_text(sl, name, Inches(4.65), cy + Inches(0.08), Inches(3), Inches(0.35),
             font_size=13, bold=True, color=C_WHITE)
    add_text(sl, price, Inches(4.65), cy + Inches(0.42), Inches(3), Inches(0.28),
             font_size=12, color=C_HIGHLIGHT)
    add_text(sl, ings, Inches(4.65), cy + Inches(0.72), Inches(4.0), Inches(0.35),
             font_size=10, color=C_GRAY)
    cy += Inches(1.28)

# 오른쪽: 레스토랑
card(sl, Inches(9.4), Inches(1.5), Inches(3.6), Inches(5.7))
add_text(sl, "레스토랑 (Restaurant)", Inches(9.6), Inches(1.65), Inches(3.2), Inches(0.4),
         font_size=14, bold=True, color=C_ACCENT)

restos = [
    ("파이썬 비스트로", "서울 강남구",
     ["마르게리타 피자", "페퍼로니 피자", "버섯 크림 파스타"]),
    ("아울 키친", "서울 마포구",
     ["치킨 파스타", "버섯 크림 파스타", "마르게리타 피자"]),
]
cy = Inches(2.15)
for rname, loc, menu in restos:
    card(sl, Inches(9.5), cy, Inches(3.3), Inches(2.5),
         fill=RGBColor(0x14, 0x20, 0x38), border=C_ACCENT2)
    add_text(sl, rname, Inches(9.65), cy + Inches(0.1), Inches(3.0), Inches(0.38),
             font_size=13, bold=True, color=C_WHITE)
    add_text(sl, loc, Inches(9.65), cy + Inches(0.48), Inches(3.0), Inches(0.28),
             font_size=11, color=C_GRAY)
    add_text(sl, "메뉴", Inches(9.65), cy + Inches(0.82), Inches(3.0), Inches(0.28),
             font_size=11, bold=True, color=C_ACCENT2)
    for mi, m in enumerate(menu):
        add_text(sl, "• " + m, Inches(9.75), cy + Inches(1.12) + mi * Inches(0.38),
                 Inches(2.9), Inches(0.35), font_size=11, color=C_LIGHT)
    cy += Inches(2.75)


# ══════════════════════════════════════════════
# 슬라이드 6 — Open World Assumption
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "Open World Assumption (OWA)",
          "OWL 추론이 직관과 다르게 동작하는 핵심 이유")

# 왼쪽: OWA 설명
card(sl, Inches(0.3), Inches(1.5), Inches(5.9), Inches(5.7))
add_text(sl, "OWA란?",
         Inches(0.5), Inches(1.65), Inches(5.5), Inches(0.42),
         font_size=18, bold=True, color=C_ACCENT)

add_text(sl,
    "\"명시적으로 거짓이라고 선언되지 않은 것은\n"
    " 참일 수도 있다\"",
         Inches(0.5), Inches(2.15), Inches(5.6), Inches(0.9),
         font_size=14, color=C_LIGHT, italic=True)

add_rect(sl, Inches(0.5), Inches(3.1), Inches(5.6), Inches(0.03), fill_rgb=C_ACCENT)

add_text(sl, "추론 실패 시나리오",
         Inches(0.5), Inches(3.2), Inches(5.6), Inches(0.38),
         font_size=15, bold=True, color=C_HIGHLIGHT)

scenario = [
    "① 마르게리타 피자 재료: 토마토, 모짜렐라, 바질 선언",
    "② VegetarianDish ≡ hasIngredient.only(PlantIngredient)",
    "③ 추론기 생각: \"혹시 아직 모르는 재료가 있지 않을까?\"",
    "④ 결론: 분류 보류 → 채식 아님으로 남음",
]
cy = Inches(3.65)
for s in scenario:
    fc = C_RED if "③" in s or "④" in s else C_LIGHT
    add_text(sl, s, Inches(0.6), cy, Inches(5.5), Inches(0.38),
             font_size=12, color=fc)
    cy += Inches(0.42)

add_rect(sl, Inches(0.5), Inches(5.55), Inches(5.6), Inches(0.03), fill_rgb=C_RED)
add_text(sl, "→ Closed World를 가정하는 RDB와 근본적으로 다름",
         Inches(0.5), Inches(5.65), Inches(5.6), Inches(0.38),
         font_size=12, bold=True, color=C_RED)

# 오른쪽: 해결 방법
card(sl, Inches(6.5), Inches(1.5), Inches(6.5), Inches(5.7))
add_text(sl, "해결: Closure Axiom (클로저 공리)",
         Inches(6.7), Inches(1.65), Inches(6.1), Inches(0.42),
         font_size=18, bold=True, color=C_ACCENT2)

add_text(sl, "\"이 목록이 재료의 전부\"라고 명시",
         Inches(6.7), Inches(2.15), Inches(6.1), Inches(0.35),
         font_size=13, color=C_LIGHT)

code_block(sl,
"""# OneOf 로 재료 목록을 닫음 (Closure Axiom)
margherita.is_a.append(
    hasIngredient.only(
        OneOf([tomato, mozzarella, basil])
    )
)
# 추론기 체인:
#  OneOf([tomato, mozzarella, basil])
#    ⊆ PlantIngredient   (각각 PlantIngredient 선언)
#  → hasIngredient.only(PlantIngredient)
#  → VegetarianDish 분류 완료""",
           Inches(6.6), Inches(2.55), Inches(6.3), Inches(2.85))

add_rect(sl, Inches(6.7), Inches(5.55), Inches(6.1), Inches(0.03), fill_rgb=C_GREEN)
add_text(sl,
    "Plant / Meat AllDisjoint 선언도 필수\n"
    "→ 추론기가 둘을 명확히 구분 가능",
         Inches(6.7), Inches(5.65), Inches(6.0), Inches(0.45),
         font_size=12, bold=True, color=C_GREEN)


# ══════════════════════════════════════════════
# 슬라이드 7 — 핵심 코드 구조
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "핵심 코드 구조",
          "owlready2로 온톨로지를 프로그래밍 방식으로 정의하는 패턴")

# 왼쪽: 클래스+equivalent_to
card(sl, Inches(0.3), Inches(1.5), Inches(6.1), Inches(5.7))
add_text(sl, "클래스 · equivalent_to · Disjoint",
         Inches(0.5), Inches(1.65), Inches(5.7), Inches(0.38),
         font_size=15, bold=True, color=C_ACCENT)

code_block(sl,
"""with onto:
    class Dish(Thing): pass
    class PlantIngredient(Ingredient): pass
    class MeatIngredient(Ingredient): pass

    # 프로퍼티 먼저 선언 (순서 중요!)
    class hasIngredient(ObjectProperty):
        domain = [Dish]
        range  = [Ingredient]

    # equivalent_to → 추론기가 자동 분류
    class VegetarianDish(Dish):
        equivalent_to = [
            Dish & hasIngredient.only(PlantIngredient)
        ]

    # Disjoint → OWA 해결의 핵심
    AllDisjoint([PlantIngredient, MeatIngredient])""",
           Inches(0.35), Inches(2.1), Inches(6.0), Inches(4.9))

# 오른쪽: 인스턴스 + 추론 실행
card(sl, Inches(6.7), Inches(1.5), Inches(6.3), Inches(5.7))
add_text(sl, "인스턴스 추가 · 클로저 · 추론 실행",
         Inches(6.9), Inches(1.65), Inches(5.9), Inches(0.38),
         font_size=15, bold=True, color=C_ACCENT2)

code_block(sl,
"""with onto:
    # 재료 인스턴스 (PlantIngredient 명시)
    tomato = PlantIngredient("Tomato")
    tomato.hasName = "토마토"
    pepperoni = MeatIngredient("Pepperoni")

    # 요리 인스턴스 + 클로저 공리
    margherita = Dish("MargheritaPizza")
    margherita.hasIngredient = [tomato, mozzarella, basil]
    margherita.is_a.append(           # ← 클로저!
        hasIngredient.only(
            OneOf([tomato, mozzarella, basil])
        )
    )

# 추론기 실행 → VegetarianDish 자동 분류
with onto:
    sync_reasoner_hermit(
        infer_property_values=True,
        debug=0
    )

# 결과 확인
for d in VegetarianDish.instances():
    print(d.hasName)  # 마르게리타 피자, 버섯 크림 파스타""",
           Inches(6.75), Inches(2.1), Inches(6.2), Inches(4.9))


# ══════════════════════════════════════════════
# 슬라이드 8 — 추론 결과
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "추론(Reasoning) 결과",
          "HermiT OWL Reasoner가 자동으로 분류한 채식 요리")

# 상단: 전 vs 후
add_text(sl, "추론 전",
         Inches(0.5), Inches(1.5), Inches(5.5), Inches(0.4),
         font_size=18, bold=True, color=C_RED)
add_text(sl, "추론 후",
         Inches(7.0), Inches(1.5), Inches(5.5), Inches(0.4),
         font_size=18, bold=True, color=C_GREEN)

before_dishes = [
    ("마르게리타 피자",  "15,000원", "비채식"),
    ("버섯 크림 파스타", "13,000원", "비채식"),
    ("페퍼로니 피자",   "17,000원", "비채식"),
    ("치킨 파스타",     "14,000원", "비채식"),
]
after_dishes = [
    ("마르게리타 피자",  "15,000원", "채식"),
    ("버섯 크림 파스타", "13,000원", "채식"),
    ("페퍼로니 피자",   "17,000원", "비채식"),
    ("치킨 파스타",     "14,000원", "비채식"),
]

for i, (name, price, label) in enumerate(before_dishes):
    cy = Inches(2.0) + i * Inches(0.85)
    card(sl, Inches(0.4), cy, Inches(5.8), Inches(0.75),
         fill=RGBColor(0x28, 0x10, 0x10), border=C_RED)
    add_text(sl, name,  Inches(0.6),  cy + Inches(0.08), Inches(3.5), Inches(0.35),
             font_size=13, bold=True, color=C_WHITE)
    add_text(sl, price, Inches(0.6),  cy + Inches(0.42), Inches(2.0), Inches(0.28),
             font_size=11, color=C_GRAY)
    badge(sl, label, Inches(4.8), cy + Inches(0.2), w=Inches(1.2), h=Inches(0.32),
          bg_color=C_RED, font_size=11)

add_text(sl, "►", Inches(6.3), Inches(3.6), Inches(0.6), Inches(0.6),
         font_size=36, bold=True, color=C_ACCENT, align=PP_ALIGN.CENTER)
add_text(sl, "sync_reasoner_hermit()",
         Inches(6.0), Inches(4.25), Inches(1.5), Inches(0.6),
         font_size=9, color=C_ACCENT, align=PP_ALIGN.CENTER)

for i, (name, price, label) in enumerate(after_dishes):
    cy = Inches(2.0) + i * Inches(0.85)
    is_veg = label == "채식"
    fc_fill   = RGBColor(0x0D, 0x28, 0x18) if is_veg else RGBColor(0x28, 0x10, 0x10)
    fc_border = C_GREEN if is_veg else C_RED
    card(sl, Inches(7.2), cy, Inches(5.8), Inches(0.75),
         fill=fc_fill, border=fc_border)
    add_text(sl, name,  Inches(7.4),  cy + Inches(0.08), Inches(3.5), Inches(0.35),
             font_size=13, bold=True, color=C_WHITE)
    add_text(sl, price, Inches(7.4),  cy + Inches(0.42), Inches(2.0), Inches(0.28),
             font_size=11, color=C_GRAY)
    badge(sl, label, Inches(11.6), cy + Inches(0.2), w=Inches(1.2), h=Inches(0.32),
          bg_color=fc_border, font_size=11)

# 하단: 인사이트
card(sl, Inches(0.3), Inches(5.6), Inches(12.7), Inches(1.55))
add_text(sl, "핵심 인사이트",
         Inches(0.5), Inches(5.72), Inches(3), Inches(0.35),
         font_size=14, bold=True, color=C_ACCENT)
insights = [
    "코드 수정 없이 규칙만으로 자동 분류",
    "새 요리 추가 시 재료 목록만 입력하면 채식 여부 자동 판별",
    "if/else 조건문 대신 온톨로지 규칙으로 비즈니스 로직 표현",
]
for i, ins in enumerate(insights):
    add_text(sl, "✓ " + ins,
             Inches(0.5) + i * Inches(4.2), Inches(6.1),
             Inches(4.1), Inches(0.35),
             font_size=12, color=C_ACCENT2)


# ══════════════════════════════════════════════
# 슬라이드 9 — SPARQL 쿼리
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "SPARQL 쿼리",
          "온톨로지 지식 그래프를 SQL처럼 질의하기")

# 왼쪽: SPARQL 개념
card(sl, Inches(0.3), Inches(1.5), Inches(5.1), Inches(5.7))
add_text(sl, "SPARQL이란?",
         Inches(0.5), Inches(1.65), Inches(4.7), Inches(0.4),
         font_size=17, bold=True, color=C_ACCENT)
add_text(sl,
    "RDF 그래프를 질의하는 표준 언어\n"
    "(SQL의 RDF 버전)",
         Inches(0.5), Inches(2.1), Inches(4.8), Inches(0.55),
         font_size=13, color=C_LIGHT)

add_rect(sl, Inches(0.5), Inches(2.72), Inches(4.8), Inches(0.03), fill_rgb=C_ACCENT)

bullets = [
    "SELECT — 조회할 변수 지정",
    "WHERE  — 트리플 패턴 매칭",
    "FILTER — 조건 필터링",
    "ORDER BY / LIMIT 지원",
    "PREFIX로 IRI 축약 표현",
]
cy = Inches(2.82)
for b in bullets:
    add_text(sl, "▸ " + b, Inches(0.55), cy, Inches(4.7), Inches(0.35),
             font_size=12, color=C_LIGHT)
    cy += Inches(0.38)

add_text(sl, "owlready2 연동",
         Inches(0.5), cy + Inches(0.1), Inches(4.7), Inches(0.35),
         font_size=14, bold=True, color=C_ACCENT2)
add_text(sl,
    "default_world.as_rdflib_graph()\n"
    "→ RDFlib 그래프로 변환 후 쿼리",
         Inches(0.5), cy + Inches(0.48), Inches(4.7), Inches(0.55),
         font_size=12, color=C_LIGHT)

# 오른쪽: 실제 쿼리 + 결과
card(sl, Inches(5.7), Inches(1.5), Inches(7.3), Inches(3.5))
add_text(sl, "쿼리: 15,000원 이하 요리 조회",
         Inches(5.9), Inches(1.65), Inches(6.9), Inches(0.38),
         font_size=14, bold=True, color=C_ACCENT2)

code_block(sl,
"""PREFIX onto: <http://example.org/dinewise#>
SELECT ?name ?price WHERE {
    ?dish a onto:Dish .
    ?dish onto:hasName  ?name  .
    ?dish onto:hasPrice ?price .
    FILTER (?price <= 15000)
}
ORDER BY ?price""",
           Inches(5.75), Inches(2.1), Inches(7.2), Inches(2.65))

# 결과 테이블
card(sl, Inches(5.7), Inches(5.2), Inches(7.3), Inches(2.0))
add_text(sl, "결과",
         Inches(5.9), Inches(5.3), Inches(7.0), Inches(0.35),
         font_size=14, bold=True, color=C_ACCENT)
results = [
    ("버섯 크림 파스타", "13,000원"),
    ("치킨 파스타",      "14,000원"),
    ("마르게리타 피자",  "15,000원"),
]
for ci, col in enumerate(["요리명", "가격"]):
    add_rect(sl, Inches(5.8) + ci * Inches(3.5), Inches(5.7),
             Inches(3.4), Inches(0.38), fill_rgb=C_ACCENT)
    add_text(sl, col, Inches(5.8) + ci * Inches(3.5), Inches(5.78),
             Inches(3.4), Inches(0.3), font_size=12, bold=True,
             color=C_WHITE, align=PP_ALIGN.CENTER)
for ri, (name, price) in enumerate(results):
    ry = Inches(6.1) + ri * Inches(0.32)
    rf = C_CARD if ri % 2 else RGBColor(0x14, 0x20, 0x38)
    for ci, val in enumerate([name, price]):
        add_rect(sl, Inches(5.8) + ci * Inches(3.5), ry, Inches(3.4), Inches(0.3),
                 fill_rgb=rf)
        add_text(sl, val, Inches(5.9) + ci * Inches(3.5), ry,
                 Inches(3.3), Inches(0.3), font_size=11, color=C_LIGHT,
                 align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════
# 슬라이드 10 — 전체 흐름 정리
# ══════════════════════════════════════════════
sl = prs.slides.add_slide(BLANK)
bg(sl)
title_bar(sl, "전체 구현 흐름 정리",
          "온톨로지 설계 → 코딩 → 추론 → 질의의 5단계 파이프라인")

steps = [
    ("1", "온톨로지\n생성",        "get_ontology(IRI)\n빈 온톨로지 초기화",                        C_ACCENT),
    ("2", "클래스·\n프로퍼티\n정의", "Thing 서브클래스 선언\nObjectProperty / DataProperty\nequivalent_to 공리", C_ACCENT2),
    ("3", "인스턴스\n추가",         "Individual 생성\n프로퍼티 값 설정\nOneOf 클로저 공리 적용",   C_ACCENT),
    ("4", "추론기\n실행",           "sync_reasoner_hermit()\nVegetarianDish 자동 분류\nJava 21+ 필요", C_HIGHLIGHT),
    ("5", "결과\n조회·저장",        "instances() 조회\nSPARQL 쿼리\nonto.save() OWL 저장",          C_ACCENT2),
]

box_w = Inches(2.3)
box_h = Inches(4.5)
gap   = Inches(0.35)
start_x = Inches(0.35)

for i, (num, title, desc, color) in enumerate(steps):
    bx = start_x + i * (box_w + gap)
    # 박스
    card(sl, bx, Inches(1.5), box_w, box_h, fill=C_CARD, border=color)
    # 번호 배지
    badge(sl, num, bx + Inches(0.85), Inches(1.6), w=Inches(0.6), h=Inches(0.48),
          bg_color=color, font_size=20)
    # 제목
    add_text(sl, title, bx, Inches(2.2), box_w, Inches(0.9),
             font_size=14, bold=True, color=color, align=PP_ALIGN.CENTER)
    # 설명
    add_text(sl, desc, bx + Inches(0.1), Inches(3.2), box_w - Inches(0.2), Inches(2.6),
             font_size=11, color=C_LIGHT, align=PP_ALIGN.CENTER)
    # 화살표
    if i < len(steps) - 1:
        ax = bx + box_w + Inches(0.05)
        ay = Inches(3.75)
        add_text(sl, "→", ax, ay, gap, Inches(0.5),
                 font_size=22, bold=True, color=color, align=PP_ALIGN.CENTER)

# 하단 핵심 메시지
card(sl, Inches(0.35), Inches(6.2), Inches(12.65), Inches(1.0),
     fill=RGBColor(0x0A, 0x18, 0x35), border=C_ACCENT2)
add_text(sl,
    "온톨로지의 핵심 가치: 비즈니스 로직을 코드가 아닌 규칙(Rule)으로 표현 → "
    "if/else 없이 새 카테고리 추가 가능, 비개발자도 규칙 수정 가능",
         Inches(0.6), Inches(6.35), Inches(12.3), Inches(0.65),
         font_size=14, bold=True, color=C_ACCENT2, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════
# 저장
# ══════════════════════════════════════════════
output = "dinewise_ontology.pptx"
prs.save(output)
print(f"저장 완료: {output}  ({prs.slides.__len__()} 슬라이드)")
