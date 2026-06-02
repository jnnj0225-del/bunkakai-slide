from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

BLUE       = RGBColor(0x00, 0x30, 0x87)
MID_BLUE   = RGBColor(0x1a, 0x5f, 0xa8)
LIGHT_BLUE = RGBColor(0xe8, 0xf2, 0xfb)
ACCENT     = RGBColor(0xc8, 0xa0, 0x00)
RED        = RGBColor(0xc0, 0x39, 0x2b)
WHITE      = RGBColor(0xff, 0xff, 0xff)
GRAY       = RGBColor(0x44, 0x44, 0x44)
LIGHT_GOLD = RGBColor(0xff, 0xfb, 0xe6)
LIGHT_RED  = RGBColor(0xfd, 0xf0, 0xef)

W = Inches(13.33)
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H

blank_layout = prs.slide_layouts[6]  # blank

def add_slide():
    return prs.slides.add_slide(blank_layout)

def rgb_fill(shape, color):
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, l, t, w, h, color):
    shape = slide.shapes.add_shape(1, l, t, w, h)
    rgb_fill(shape, color)
    shape.line.fill.background()
    return shape

def add_textbox(slide, l, t, w, h, text, size=18, bold=False, color=RGBColor(0,0,0),
                align=PP_ALIGN.LEFT, wrap=True):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return tb

def add_para(tf, text, size=16, bold=False, color=RGBColor(0,0,0),
             align=PP_ALIGN.LEFT, space_before=0):
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return p

def section_header(slide, title):
    # 左の青アクセントバー
    add_rect(slide, Inches(0.4), Inches(0.3), Inches(0.12), Inches(0.65), MID_BLUE)
    # タイトルテキスト
    add_textbox(slide, Inches(0.65), Inches(0.28), Inches(11), Inches(0.7),
                title, size=28, bold=True, color=BLUE)
    # 区切り線
    line = slide.shapes.add_shape(1, Inches(0.4), Inches(1.05), Inches(12.5), Pt(2))
    rgb_fill(line, MID_BLUE)
    line.line.fill.background()

def box(slide, l, t, w, h, text, size=16, bg=LIGHT_BLUE, border=MID_BLUE,
        text_color=RGBColor(0x22,0x22,0x22), bold=False):
    # 背景
    rect = slide.shapes.add_shape(1, l, t, w, h)
    rgb_fill(rect, bg)
    rect.line.color.rgb = border
    rect.line.width = Pt(1.5)
    # テキスト
    tf = rect.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = text_color
    # margin
    from pptx.util import Pt as Pt2
    tf.margin_left   = Inches(0.15)
    tf.margin_right  = Inches(0.15)
    tf.margin_top    = Inches(0.1)
    tf.margin_bottom = Inches(0.1)
    return rect

def card(slide, l, t, w, h, icon, title, body):
    rect = slide.shapes.add_shape(1, l, t, w, h)
    rgb_fill(rect, RGBColor(0xf4,0xf8,0xff))
    rect.line.color.rgb = RGBColor(0xb8,0xd4,0xf0)
    rect.line.width = Pt(1.5)
    tf = rect.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.1)
    tf.margin_top = tf.margin_bottom = Inches(0.08)

    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run(); r0.text = icon; r0.font.size = Pt(26)

    add_para(tf, title, size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER, space_before=4)
    add_para(tf, body,  size=13, bold=False, color=GRAY, align=PP_ALIGN.CENTER, space_before=4)

# ─────────────────────────────────────────────
# スライド① タイトル
# ─────────────────────────────────────────────
s1 = add_slide()
# 背景グラデーション風（2枚重ね）
add_rect(s1, 0, 0, W, H, BLUE)
add_rect(s1, 0, 0, W, H, RGBColor(0x1a,0x5f,0xa8))  # 上部を少し明るく（重ねると混ざる）

# NEW バッジ
badge = s1.shapes.add_shape(1, Inches(5.5), Inches(1.4), Inches(2.33), Inches(0.42))
rgb_fill(badge, ACCENT)
badge.line.fill.background()
btf = badge.text_frame
bp = btf.paragraphs[0]; bp.alignment = PP_ALIGN.CENTER
br = bp.add_run(); br.text = "2026年　新規開始"
br.font.size = Pt(15); br.font.bold = True; br.font.color.rgb = WHITE

# メインタイトル
add_textbox(s1, Inches(1.5), Inches(2.0), Inches(10.3), Inches(1.8),
            "尿道再建術　開始のご案内", size=44, bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)

# 英語サブタイトル
add_textbox(s1, Inches(1.5), Inches(3.75), Inches(10.3), Inches(0.6),
            "Urethral Reconstruction — Now Available at Nagoya University",
            size=17, bold=False, color=RGBColor(0xcc,0xe5,0xff), align=PP_ALIGN.CENTER)

# 区切り線
line = s1.shapes.add_shape(1, Inches(5.4), Inches(4.5), Inches(2.53), Pt(2))
rgb_fill(line, RGBColor(0x80,0xb0,0xd8)); line.line.fill.background()

# 所属・氏名・メール
add_textbox(s1, Inches(1.5), Inches(4.7), Inches(10.3), Inches(0.45),
            "名古屋大学大学院医学系研究科　泌尿器科学教室",
            size=16, color=RGBColor(0xcc,0xe5,0xff), align=PP_ALIGN.CENTER)
add_textbox(s1, Inches(1.5), Inches(5.15), Inches(10.3), Inches(0.55),
            "永山　洵",
            size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_textbox(s1, Inches(1.5), Inches(5.7), Inches(10.3), Inches(0.4),
            "jnnj0225@gmail.com",
            size=14, color=RGBColor(0xaa,0xcc,0xee), align=PP_ALIGN.CENTER)

# ─────────────────────────────────────────────
# スライド② 背景
# ─────────────────────────────────────────────
s2 = add_slide()
add_rect(s2, 0, 0, W, H, WHITE)
section_header(s2, "背景")

box(s2, Inches(0.4), Inches(1.15), Inches(12.5), Inches(0.85),
    "尿道狭窄は患者QOLを著しく低下させるが、専門的な再建手術を行える施設は限られており、\n内視鏡治療（DVIU）を繰り返すケースが多いのが現状である",
    size=16, bg=LIGHT_BLUE, border=MID_BLUE)

card(s2, Inches(0.4),  Inches(2.2), Inches(5.9), Inches(4.5),
     "😟", "患者の課題",
     "排尿困難・尿勢低下\n反復性尿路感染（UTI）\n内視鏡治療（DVIU）の繰り返し\n遠方施設への通院負担")

card(s2, Inches(7.0), Inches(2.2), Inches(5.9), Inches(4.5),
     "🏥", "地域の課題",
     "東海地区では\n尿道再建専門施設が\n非常に限られている")

# ─────────────────────────────────────────────
# スライド③ 名大の取り組み
# ─────────────────────────────────────────────
s3 = add_slide()
add_rect(s3, 0, 0, W, H, WHITE)
section_header(s3, "名大泌尿器科の取り組み")

cw = Inches(3.9)
card(s3, Inches(0.4),  Inches(1.2), cw, Inches(3.6),
     "👨‍⚕️", "専門チーム編成", "尿道再建に特化した\n専任チームを構築")
card(s3, Inches(4.7),  Inches(1.2), cw, Inches(3.6),
     "🦷", "口腔粘膜移植（BMG）",
     "長区域狭窄の\nGold Standard 術式を\n積極導入")
card(s3, Inches(9.0),  Inches(1.2), cw, Inches(3.6),
     "🤝", "多職種連携",
     "口腔外科・形成外科と\n連携した\n周術期管理体制")

box(s3, Inches(0.4), Inches(5.0), Inches(12.5), Inches(0.82),
    "目標：東海地区における尿道再建の地域センターとして、紹介・逆紹介体制を整備する",
    size=17, bg=LIGHT_GOLD, border=ACCENT)

# ─────────────────────────────────────────────
# スライド④ 対象疾患
# ─────────────────────────────────────────────
s4 = add_slide()
add_rect(s4, 0, 0, W, H, WHITE)
section_header(s4, "対象疾患・紹介のご案内")

# テーブル
rows = [
    ("尿道狭窄",   "炎症性・医原性（内視鏡後など）・外傷性"),
    ("尿道下裂",   "成人例・小児再手術例"),
    ("骨盤骨折後", "後部尿道断裂・狭窄"),
    ("再手術例",   "他院での尿道形成術後再狭窄"),
]
header_h = Inches(0.5)
row_h    = Inches(0.62)
tl = Inches(0.4); tt = Inches(1.2); tw = Inches(12.5)

# ヘッダー行
add_rect(s4, tl, tt, Inches(3.5), header_h, BLUE)
add_rect(s4, tl + Inches(3.5), tt, Inches(9.0), header_h, BLUE)
add_textbox(s4, tl + Inches(0.1), tt + Inches(0.05), Inches(3.3), header_h,
            "対象", size=16, bold=True, color=WHITE)
add_textbox(s4, tl + Inches(3.6), tt + Inches(0.05), Inches(8.8), header_h,
            "具体例", size=16, bold=True, color=WHITE)

for i, (col1, col2) in enumerate(rows):
    y = tt + header_h + row_h * i
    bg = LIGHT_BLUE if i % 2 == 0 else WHITE
    add_rect(s4, tl, y, Inches(3.5), row_h, bg)
    add_rect(s4, tl + Inches(3.5), y, Inches(9.0), row_h, bg)
    # 罫線
    line = s4.shapes.add_shape(1, tl, y + row_h - Pt(1), tw, Pt(1))
    rgb_fill(line, RGBColor(0xdd,0xdd,0xee)); line.line.fill.background()
    add_textbox(s4, tl + Inches(0.1), y + Inches(0.1), Inches(3.3), row_h,
                col1, size=15, bold=True, color=BLUE)
    add_textbox(s4, tl + Inches(3.6), y + Inches(0.1), Inches(8.8), row_h,
                col2, size=15, color=RGBColor(0x22,0x22,0x22))

box(s4, Inches(0.4), Inches(5.15), Inches(12.5), Inches(0.82),
    "DVIU を 2 回以上繰り返している症例は、根治的再建術をご検討のうえ積極的にご紹介ください",
    size=16, bg=LIGHT_RED, border=RED)

# ─────────────────────────────────────────────
# スライド⑤ 連絡先
# ─────────────────────────────────────────────
s5 = add_slide()
add_rect(s5, 0, 0, W, H, WHITE)
section_header(s5, "ご紹介・お問い合わせ")

items = [
    "術前検査：逆行性尿道造影・排泄性尿路造影・尿流測定",
    "入院期間の目安：7〜10 日間",
    "術後フォロー：逆行性尿道造影による客観的評価",
]
for i, text in enumerate(items):
    add_textbox(s5, Inches(0.8), Inches(1.2) + Inches(0.52) * i,
                Inches(12.0), Inches(0.5),
                f"●  {text}", size=16, color=RGBColor(0x22,0x22,0x22))

# 連絡先ボックス
cb = s5.shapes.add_shape(1, Inches(0.4), Inches(3.0), Inches(12.5), Inches(2.6))
rgb_fill(cb, BLUE); cb.line.fill.background()
ctf = cb.text_frame; ctf.word_wrap = True
ctf.margin_left = ctf.margin_right = Inches(0.2)
ctf.margin_top = ctf.margin_bottom = Inches(0.15)

def cp(tf, text, size=16, bold=False, color=WHITE, align=PP_ALIGN.LEFT, sp=0):
    p = tf.add_paragraph()
    p.alignment = align; p.space_before = Pt(sp)
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color

p0 = ctf.paragraphs[0]; p0.alignment = PP_ALIGN.LEFT
r0 = p0.add_run()
r0.text = "🏥  名古屋大学医学部附属病院　泌尿器科"
r0.font.size = Pt(18); r0.font.bold = True; r0.font.color.rgb = RGBColor(0xff,0xd9,0x66)

cp(ctf, "地域医療連携室を通じてご紹介いただけます", size=15, sp=4)
cp(ctf, "〒466-8550　名古屋市昭和区鶴舞町65番地", size=14, color=RGBColor(0xcc,0xe5,0xff))
cp(ctf, "✉  jnnj0225@gmail.com　（永山　洵）", size=15, color=RGBColor(0xcc,0xe5,0xff), sp=4)

box(s5, Inches(0.4), Inches(5.85), Inches(12.5), Inches(0.72),
    "患者さんのQOL向上のため、お気軽にご相談ください",
    size=17, bg=LIGHT_GOLD, border=ACCENT)

prs.save("/home/user/bunkakai-slide/尿道再建術_開始のご案内.pptx")
print("done")
