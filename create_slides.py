from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Color palette
BG_DARK = RGBColor(0x1A, 0x1A, 0x2E)
BG_ACCENT = RGBColor(0x16, 0x21, 0x3E)
GOLD = RGBColor(0xFF, 0xD7, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xCC, 0xCC, 0xCC)
ACCENT_BLUE = RGBColor(0x00, 0xD4, 0xFF)
RED = RGBColor(0xFF, 0x45, 0x45)

def add_bg(slide, color=BG_DARK):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_text_box(slide, left, top, width, height, text, font_size=24, color=WHITE, bold=False, align=PP_ALIGN.LEFT, font_name='Montserrat'):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = align
    return txBox

def add_shape_with_text(slide, left, top, width, height, text, font_size=20, bg_color=BG_ACCENT, text_color=WHITE, shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    shp = slide.shapes.add_shape(shape, Inches(left), Inches(top), Inches(width), Inches(height))
    shp.fill.solid()
    shp.fill.fore_color.rgb = bg_color
    shp.line.fill.background()
    tf = shp.text_frame
    tf.word_wrap = True
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = text_color
    p.font.bold = True
    p.font.name = 'Montserrat'
    tf.paragraphs[0].space_before = Pt(10)
    return shp

# ============ SLIDE 1: Title ============
slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
add_bg(slide)
add_text_box(slide, 1, 0.8, 11, 1.5, "BUỔI 1", font_size=28, color=ACCENT_BLUE, bold=True, align=PP_ALIGN.CENTER)
add_text_box(slide, 1, 2, 11, 2, "TIỀN THẬT vs TIỀN TỆ", font_size=54, color=GOLD, bold=True, align=PP_ALIGN.CENTER)
add_text_box(slide, 2, 4.5, 9, 1, "Bạn có thực sự hiểu thứ bạn đang cầm trong ví?", font_size=24, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)
add_text_box(slide, 4, 6, 5, 0.8, "⏱ 8:00 - 10:00", font_size=20, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

# ============ SLIDE 2: Trò chơi mở đầu ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_text_box(slide, 0.5, 0.3, 12, 1, "🎯 TRÒ CHƠI MỞ ĐẦU", font_size=40, color=GOLD, bold=True, align=PP_ALIGN.CENTER)
add_text_box(slide, 1, 1.5, 11, 1, "Trên bàn có 3 thứ. Câu hỏi:", font_size=28, color=WHITE, align=PP_ALIGN.CENTER)
add_text_box(slide, 1, 2.5, 11, 1.2, "CÁI NÀO KHÔNG GIỐNG 2 CÁI KIA?", font_size=44, color=RED, bold=True, align=PP_ALIGN.CENTER)

# 3 items
add_shape_with_text(slide, 1, 4.2, 3.2, 2, "💵\nTờ 500.000đ", font_size=22, bg_color=RGBColor(0x2D, 0x5A, 0x27))
add_shape_with_text(slide, 5, 4.2, 3.2, 2, "🎲\nTiền Monopoly", font_size=22, bg_color=RGBColor(0x8B, 0x45, 0x13))
add_shape_with_text(slide, 9, 4.2, 3.2, 2, "🥇\nMiếng vàng", font_size=22, bg_color=RGBColor(0x8B, 0x7A, 0x00))

# ============ SLIDE 3: Câu trả lời người lớn ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_text_box(slide, 0.5, 0.3, 12, 1, "👨‍💼 CÂU TRẢ LỜI CỦA NGƯỜI LỚN", font_size=40, color=GOLD, bold=True, align=PP_ALIGN.CENTER)

add_shape_with_text(slide, 2, 2, 9, 1.5, 
    '"Tiền Monopoly không giống\n— vì nó là đồ chơi, hai cái kia có giá trị"', 
    font_size=26, bg_color=RGBColor(0x33, 0x33, 0x55))

add_text_box(slide, 1, 4.5, 11, 2, "Đây là câu trả lời của hầu hết người lớn...", font_size=30, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# ============ SLIDE 4: Câu trả lời trẻ con ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_text_box(slide, 0.5, 0.3, 12, 1, "👶 CÂU TRẢ LỜI CỦA TRẺ 5-6 TUỔI", font_size=40, color=GOLD, bold=True, align=PP_ALIGN.CENTER)

add_shape_with_text(slide, 2, 2, 9, 1.5, 
    '"Miếng vàng không giống\n— vì hai cái kia chỉ là GIẤY"', 
    font_size=26, bg_color=RGBColor(0x55, 0x22, 0x22))

add_text_box(slide, 1, 4.2, 11, 1.5, "VÀ CHÚNG ĐÚNG. ✅", font_size=52, color=GOLD, bold=True, align=PP_ALIGN.CENTER)

add_text_box(slide, 2, 5.8, 9, 1, "Trẻ con chưa bị \"lập trình\" để tin vào hệ thống tiền tệ", font_size=22, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# ============ SLIDE 5: So sánh 2 tờ giấy ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_text_box(slide, 0.5, 0.3, 12, 1, "📄 HAI TỜ GIẤY", font_size=40, color=GOLD, bold=True, align=PP_ALIGN.CENTER)

# Left card
add_shape_with_text(slide, 1, 1.8, 5, 4.5, 
    "💵 Tờ 500.000đ\n\n✅ Là giấy\n✅ Có số in trên đó\n✅ Do máy in sản xuất\n✅ Có CON DẤU CHÍNH PHỦ", 
    font_size=22, bg_color=RGBColor(0x2D, 0x5A, 0x27))

# Right card  
add_shape_with_text(slide, 7, 1.8, 5, 4.5, 
    "🎲 Tiền Monopoly\n\n✅ Là giấy\n✅ Có số in trên đó\n✅ Do máy in sản xuất\n❌ Không có con dấu", 
    font_size=22, bg_color=RGBColor(0x8B, 0x45, 0x13))

add_text_box(slide, 1, 6.5, 11, 0.8, 
    "Sự khác biệt DUY NHẤT: Một nhóm người QUYẾT ĐỊNH tờ nào có giá trị", 
    font_size=24, color=RED, bold=True, align=PP_ALIGN.CENTER)

# ============ SLIDE 6: Vàng - giá trị thực ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_text_box(slide, 0.5, 0.3, 12, 1, "🥇 VÀNG — GIÁ TRỊ THỰC", font_size=40, color=GOLD, bold=True, align=PP_ALIGN.CENTER)

add_text_box(slide, 1, 1.8, 11, 1, "Không ai cần ra lệnh cho nó có giá trị.\nNó CÓ giá trị vì chính nó.", font_size=28, color=WHITE, align=PP_ALIGN.CENTER)

bullets = [
    "🔹 Hiếm — không thể IN THÊM",
    "🔹 Bền — không hư theo thời gian", 
    "🔹 Đẹp — giá trị thẩm mỹ tự nhiên",
    "🔹 Phổ quát — mọi nền văn minh đều công nhận"
]
y = 3.5
for b in bullets:
    add_text_box(slide, 2, y, 9, 0.6, b, font_size=26, color=ACCENT_BLUE)
    y += 0.7

add_shape_with_text(slide, 2, 6, 9, 1, 
    "5.000 năm trước người Ai Cập dùng vàng mua đồ.\nHôm nay bạn vẫn có thể. Thử làm vậy với tiền giấy 5.000 năm tuổi?", 
    font_size=20, bg_color=RGBColor(0x55, 0x44, 0x00), text_color=GOLD)

# ============ SLIDE 7: Câu hỏi lớn ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)

add_text_box(slide, 1, 1.5, 11, 2, "Vậy ai thông minh hơn?", font_size=48, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

add_shape_with_text(slide, 2, 3.8, 4, 1.8, "👶\nĐứa trẻ 5 tuổi?", font_size=28, bg_color=RGBColor(0x00, 0x66, 0x88))
add_shape_with_text(slide, 7, 3.8, 4, 1.8, "👨‍💼\nChúng ta?", font_size=28, bg_color=RGBColor(0x88, 0x00, 0x44))

add_text_box(slide, 1, 6.2, 11, 1, "Đó là câu hỏi mà hai ngày tới chúng ta sẽ trả lời.", font_size=24, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# ============ SLIDE 8: Closing ============
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)

add_text_box(slide, 1, 2, 11, 2, "Sau hai ngày này,\nbạn sẽ không bao giờ nhìn\ntờ tiền trong ví mình\ntheo cách cũ nữa.", font_size=42, color=GOLD, bold=True, align=PP_ALIGN.CENTER)

add_text_box(slide, 3, 5.5, 7, 1, "🚀 Hãy bắt đầu hành trình...", font_size=28, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

# Save
output_dir = "/Users/andy/.openclaw/workspace-my-bot/slides"
os.makedirs(output_dir, exist_ok=True)
output_path = os.path.join(output_dir, "Buoi1_TienThat_vs_TienTe.pptx")
prs.save(output_path)
print(f"✅ Saved to {output_path}")
