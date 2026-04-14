from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

BG = RGBColor(0x1C, 0x14, 0x0F)
GOLD = RGBColor(0xD4, 0xA5, 0x37)
CREAM = RGBColor(0xF5, 0xE6, 0xC8)
DIM = RGBColor(0x9C, 0x8B, 0x72)
GREEN = RGBColor(0x4E, 0xC9, 0x4E)
RED = RGBColor(0xFF, 0x45, 0x45)
ROW_DARK = RGBColor(0x24, 0x1C, 0x14)
ROW_LIGHT = RGBColor(0x2E, 0x24, 0x1A)
HEADER_BG = RGBColor(0x3A, 0x2A, 0x10)

FONT = 'Cormorant Garamond'
FONT_TITLE = 'Playfair Display'

def add_bg(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = BG

def text(slide, left, top, width, height, txt, size=24, color=CREAM, bold=False, align=PP_ALIGN.CENTER, font=FONT, italic=False):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = txt
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.italic = italic
    p.font.name = font
    p.alignment = align
    return box

def cell(slide, left, top, width, height, txt, size=20, bg_color=ROW_DARK, text_color=CREAM, bold=False):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = bg_color
    shp.line.color.rgb = RGBColor(0x3A, 0x2E, 0x20)
    shp.line.width = Pt(0.5)
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = txt
    p.font.size = Pt(size)
    p.font.color.rgb = text_color
    p.font.bold = bold
    p.font.name = FONT
    p.alignment = PP_ALIGN.CENTER
    return shp

def divider(slide, top):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.5), Inches(top), Inches(4.333), Inches(0.02))
    shp.fill.solid()
    shp.fill.fore_color.rgb = GOLD
    shp.line.fill.background()

# ═══════ SLIDE 1: Bảng 7 tính chất ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)

text(s, 0.5, 0.2, 12, 0.8, "7 TÍNH CHẤT CỦA TIỀN", size=40, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 1.1)

# Table layout
col_x = [1.5, 5.5, 8.0, 10.5]  # Property, Tiền giấy, Vàng, Ghi chú
col_w = [3.8, 2.3, 2.3, 2.3]    # widths
row_h = 0.7
start_y = 1.4

# Header
headers = ["Tính chất", "💵 Tiền giấy", "🥇 Vàng", ""]
for i, h in enumerate(headers):
    cell(s, col_x[i], start_y, col_w[i], row_h, h, size=18, bg_color=HEADER_BG, text_color=GOLD, bold=True)

# Data rows
rows = [
    ("1. Phương tiện trao đổi", "✅", "✅", ""),
    ("2. Đơn vị tính toán", "✅", "✅", ""),
    ("3. Di động", "✅", "✅", ""),
    ("4. Bền", "✅", "✅", ""),
    ("5. Chia được", "✅", "✅", ""),
    ("6. Đồng nhất (Fungible)", "✅", "✅", ""),
    ("7. LƯU TRỮ GIÁ TRỊ", "❌", "✅", "⭐"),
]

for idx, (prop, paper, gold, note) in enumerate(rows):
    y = start_y + row_h * (idx + 1)
    bg = ROW_DARK if idx % 2 == 0 else ROW_LIGHT
    
    is_last = idx == 6
    prop_color = GOLD if is_last else CREAM
    prop_bold = is_last
    prop_size = 20 if is_last else 18
    
    cell(s, col_x[0], y, col_w[0], row_h, prop, size=prop_size, bg_color=bg, text_color=prop_color, bold=prop_bold)
    
    paper_color = GREEN if paper == "✅" else RED
    cell(s, col_x[1], y, col_w[1], row_h, paper, size=22, bg_color=bg, text_color=paper_color)
    
    cell(s, col_x[2], y, col_w[2], row_h, gold, size=22, bg_color=bg, text_color=GREEN)
    
    if note:
        cell(s, col_x[3], y, col_w[3], row_h, note, size=22, bg_color=bg, text_color=GOLD)
    else:
        cell(s, col_x[3], y, col_w[3], row_h, "", size=22, bg_color=bg)

# Bottom text
text(s, 1, 7.0, 11, 0.4, "Tiền tệ = 6/7  •  Tiền thật = 7/7", size=24, color=GOLD, bold=True, italic=True)

# ═══════ SLIDE 2: Tính chất thứ 7 deep dive ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)

text(s, 0.5, 0.3, 12, 1, "Tính chất thứ 7", size=28, color=DIM, italic=True)
text(s, 0.5, 1, 12, 1.2, "LƯU TRỮ GIÁ TRỊ LÂU DÀI", size=48, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 2.4)

text(s, 1, 3, 11, 1.5, 
    "Tính chất tách TIỀN THẬT ra khỏi TIỀN TỆ.\nTiền thật phải giữ được sức mua qua\nthập kỷ — thế kỷ — ngàn năm.", 
    size=26, color=CREAM, italic=True)

divider(s, 5)
text(s, 2, 5.5, 9, 1.5, 
    "Tiền giấy không có tính chất này.",
    size=34, color=RED, bold=True, font=FONT_TITLE)

# ═══════ SLIDE 3: Vàng qua thời gian ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)

text(s, 0.5, 0.3, 12, 0.8, "VÀNG: 2.000 NĂM — SỨC MUA KHÔNG ĐỔI", size=36, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 1.3)

# Roman era
box_bg = RGBColor(0x2A, 0x1F, 0x16)
shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1.8), Inches(5.3), Inches(2.5))
shp.fill.solid()
shp.fill.fore_color.rgb = box_bg
shp.line.color.rgb = GOLD
shp.line.width = Pt(1)
tf = shp.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = "🏛 Thời La Mã"
p.font.size = Pt(24)
p.font.color.rgb = GOLD
p.font.bold = True
p.font.name = FONT_TITLE
p.alignment = PP_ALIGN.CENTER
p2 = tf.add_paragraph()
p2.text = "\n1 ounce vàng =\nToga + Thắt lưng + Giày"
p2.font.size = Pt(22)
p2.font.color.rgb = CREAM
p2.font.name = FONT
p2.alignment = PP_ALIGN.CENTER

# Modern era
shp2 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7), Inches(1.8), Inches(5.3), Inches(2.5))
shp2.fill.solid()
shp2.fill.fore_color.rgb = box_bg
shp2.line.color.rgb = GOLD
shp2.line.width = Pt(1)
tf2 = shp2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = "🏙 Ngày nay"
p.font.size = Pt(24)
p.font.color.rgb = GOLD
p.font.bold = True
p.font.name = FONT_TITLE
p.alignment = PP_ALIGN.CENTER
p2 = tf2.add_paragraph()
p2.text = "\n1 ounce vàng (~90 triệu) =\nVest + Thắt lưng + Giày"
p2.font.size = Pt(22)
p2.font.color.rgb = CREAM
p2.font.name = FONT
p2.alignment = PP_ALIGN.CENTER

# Arrow
text(s, 5.6, 2.5, 1.2, 1, "→", size=60, color=GOLD, bold=True)

text(s, 1, 4.8, 11, 0.8, "2.000 năm. Cùng sức mua.", size=32, color=GOLD, bold=True, italic=True, font=FONT_TITLE)

# ═══════ SLIDE 4: Tiền giấy mất giá ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)

text(s, 0.5, 0.3, 12, 0.8, "TIỀN GIẤY: CÂU CHUYỆN MẤT GIÁ", size=36, color=RED, bold=True, font=FONT_TITLE)
divider(s, 1.3)

# USD
shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1.8), Inches(5.3), Inches(2))
shp.fill.solid()
shp.fill.fore_color.rgb = box_bg
shp.line.color.rgb = RED
shp.line.width = Pt(1)
tf = shp.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = "🇺🇸 Đô la Mỹ (USD)"
p.font.size = Pt(22)
p.font.color.rgb = GOLD
p.font.bold = True
p.font.name = FONT
p.alignment = PP_ALIGN.CENTER
p2 = tf.add_paragraph()
p2.text = "\nMất 95% sức mua từ 1913\n$100 (1913) = $5 (nay)"
p2.font.size = Pt(20)
p2.font.color.rgb = RED
p2.font.name = FONT
p2.alignment = PP_ALIGN.CENTER

# VND
shp2 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7), Inches(1.8), Inches(5.3), Inches(2))
shp2.fill.solid()
shp2.fill.fore_color.rgb = box_bg
shp2.line.color.rgb = RED
shp2.line.width = Pt(1)
tf2 = shp2.text_frame
tf2.word_wrap = True
p = tf2.paragraphs[0]
p.text = "🇻🇳 Tiền đồng (VND)"
p.font.size = Pt(22)
p.font.color.rgb = GOLD
p.font.bold = True
p.font.name = FONT
p.alignment = PP_ALIGN.CENTER
p2 = tf2.add_paragraph()
p2.text = "\n2000: 14.000đ = $1\n2024: 25.500đ = $1\nMất 45% so với USD"
p2.font.size = Pt(20)
p2.font.color.rgb = RED
p2.font.name = FONT
p2.alignment = PP_ALIGN.CENTER

# Gold VN
shp3 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(3), Inches(4.3), Inches(7), Inches(2))
shp3.fill.solid()
shp3.fill.fore_color.rgb = box_bg
shp3.line.color.rgb = GOLD
shp3.line.width = Pt(1.5)
tf3 = shp3.text_frame
tf3.word_wrap = True
p = tf3.paragraphs[0]
p.text = "🥇 Vàng SJC tại Việt Nam"
p.font.size = Pt(22)
p.font.color.rgb = GOLD
p.font.bold = True
p.font.name = FONT
p.alignment = PP_ALIGN.CENTER
p2 = tf3.add_paragraph()
p2.text = "\n2000: ~4.5 triệu/lượng  →  2024: ~92 triệu/lượng\nTăng gấp 20 lần. Nhưng vàng KHÔNG tốt hơn — tiền đồng MẤT GIÁ."
p2.font.size = Pt(20)
p2.font.color.rgb = CREAM
p2.font.name = FONT
p2.alignment = PP_ALIGN.CENTER

# Bottom
text(s, 1, 6.6, 11, 0.7, "Vàng không tăng giá. Tiền giấy mất giá.", size=30, color=GOLD, bold=True, italic=True, font=FONT_TITLE)

# Save
output = "/Users/andy/.openclaw/workspace-my-bot/slides/Buoi1_Bang7TinhChat.pptx"
prs.save(output)
print(f"✅ {output}")
