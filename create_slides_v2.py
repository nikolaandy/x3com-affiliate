from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Renaissance palette
BG = RGBColor(0x1C, 0x14, 0x0F)  # Dark parchment/umber
BG2 = RGBColor(0x2A, 0x1F, 0x16)  # Warm brown
GOLD = RGBColor(0xD4, 0xA5, 0x37)  # Renaissance gold
CREAM = RGBColor(0xF5, 0xE6, 0xC8)  # Parchment cream
BURGUNDY = RGBColor(0x8B, 0x1A, 0x1A)  # Deep red
WARM_WHITE = RGBColor(0xED, 0xE0, 0xD0)
DIM = RGBColor(0x9C, 0x8B, 0x72)  # Muted text
DEEP_GREEN = RGBColor(0x2D, 0x3A, 0x25)

FONT_TITLE = 'Playfair Display'
FONT_BODY = 'Cormorant Garamond'

def add_bg(slide, color=BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def text(slide, left, top, width, height, txt, size=24, color=CREAM, bold=False, align=PP_ALIGN.CENTER, font=FONT_BODY, italic=False):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = txt
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.italic = italic
    p.font.name = font
    p.alignment = align
    return box

def divider(slide, top, color=GOLD):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.5), Inches(top), Inches(4.333), Inches(0.02))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()

def card(slide, left, top, width, height, txt, size=22, bg_color=BG2, text_color=CREAM):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = bg_color
    shp.line.color.rgb = GOLD
    shp.line.width = Pt(1)
    tf = shp.text_frame
    tf.word_wrap = True
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    p = tf.paragraphs[0]
    p.text = txt
    p.font.size = Pt(size)
    p.font.color.rgb = text_color
    p.font.bold = True
    p.font.name = FONT_BODY
    return shp

# ═══════ SLIDE 1: Title ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
text(s, 1, 1.2, 11, 1, "— BUỔI I —", size=22, color=DIM, font=FONT_BODY, italic=True)
text(s, 1, 2.2, 11, 2, "TIỀN THẬT\nvs\nTIỀN TỆ", size=60, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 5.2)
text(s, 2, 5.6, 9, 1, "Bạn có thực sự hiểu thứ mình đang cầm trong ví?", size=22, color=DIM, italic=True)

# ═══════ SLIDE 2: 3 vật trên bàn ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
text(s, 1, 0.8, 11, 1.2, "Ba vật. Một câu hỏi.", size=44, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 2.2)

card(s, 1.5, 3, 3, 2.5, "💵\n\nTờ 500.000đ", size=24)
card(s, 5.1, 3, 3, 2.5, "🎲\n\nTiền Monopoly", size=24)
card(s, 8.7, 3, 3, 2.5, "🥇\n\nMiếng vàng", size=24)

text(s, 2, 6, 9, 1, "Cái nào không giống hai cái kia?", size=30, color=CREAM, italic=True)

# ═══════ SLIDE 3: Người lớn nói ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
text(s, 1, 1.5, 11, 1, "Người lớn nói:", size=28, color=DIM, italic=True)
text(s, 1.5, 3, 10, 2, "\"Tiền Monopoly khác —\nvì nó là đồ chơi.\"", size=42, color=CREAM, font=FONT_TITLE, italic=True)
divider(s, 5.8)

# ═══════ SLIDE 4: Trẻ con nói ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
text(s, 1, 1.5, 11, 1, "Trẻ 5 tuổi nói:", size=28, color=DIM, italic=True)
text(s, 1.5, 3, 10, 2, "\"Miếng vàng khác —\nvì hai cái kia chỉ là giấy.\"", size=42, color=GOLD, font=FONT_TITLE, italic=True, bold=True)
divider(s, 5.5)
text(s, 2, 6, 9, 1, "Chúng đúng.", size=36, color=CREAM, bold=True, font=FONT_TITLE)

# ═══════ SLIDE 5: Sự thật ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
text(s, 1, 1, 11, 1.5, "Cả hai đều là giấy.", size=48, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 2.8)
text(s, 1.5, 3.5, 10, 2.5, "Cả hai có số in trên đó.\nCả hai do máy in sản xuất.\n\nKhác biệt duy nhất?", size=28, color=WARM_WHITE, italic=True)
text(s, 1, 5.8, 11, 1.2, "Con dấu của chính phủ.", size=40, color=BURGUNDY, bold=True, font=FONT_TITLE)

# ═══════ SLIDE 6: Vàng ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
text(s, 1, 0.8, 11, 1.2, "Vàng không cần ai cho phép\nnó có giá trị.", size=40, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 2.8)
text(s, 2, 3.5, 9, 3, "Hiếm.  Bền.  Đẹp.  Không thể in thêm.", size=30, color=CREAM, italic=True)
divider(s, 5.2)
text(s, 1.5, 5.6, 10, 1.5, "5.000 năm trước, người Ai Cập dùng vàng mua đồ.\nHôm nay bạn vẫn có thể.", size=24, color=DIM, italic=True)

# ═══════ SLIDE 7: Câu hỏi ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
text(s, 1, 2, 11, 2, "Ai thông minh hơn?", size=52, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 4.2)
card(s, 2.5, 4.8, 3.5, 1.5, "Đứa trẻ 5 tuổi", size=26, bg_color=RGBColor(0x2A, 0x1F, 0x16))
card(s, 7.3, 4.8, 3.5, 1.5, "Chúng ta", size=26, bg_color=RGBColor(0x2A, 0x1F, 0x16))

# ═══════ SLIDE 8: Closing ═══════
s = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(s)
divider(s, 2)
text(s, 1, 2.5, 11, 3, "Sau hai ngày này,\nbạn sẽ không bao giờ nhìn\ntờ tiền trong ví\ntheo cách cũ nữa.", size=44, color=GOLD, bold=True, font=FONT_TITLE)
divider(s, 5.8)

# Save
output = "/Users/andy/.openclaw/workspace-my-bot/slides/Buoi1_Renaissance.pptx"
prs.save(output)
print(f"✅ {output}")
