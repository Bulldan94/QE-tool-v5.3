"""生成一张模拟机械图纸 PDF（矢量文本），覆盖各种尺寸/公差写法，用于验证解析器。"""
import pymupdf

doc = pymupdf.open()
page = doc.new_page(width=842, height=595)  # A4 横放

annots = [
    # (x, y, text)  — 模拟图纸上的标注
    (120, 100, "20±0.05"),
    (200, 100, "30 +0.1/-0.05"),
    (300, 100, "⌀50 +0.039/+0.014"),
    (420, 100, "45°"),
    (500, 100, "(60)"),
    (580, 100, "⌀20 H7"),
    (680, 100, "R25"),
    (120, 180, "1 20±0.05"),   # 带编号的标注（编号1）
    (240, 180, "2 ⌀30"),
    (340, 180, "3 55"),
    (120, 260, "⌖|⌀0.1|A|B|"),
    (340, 260, "⊥|0.05|C"),
    (500, 260, "⌭|0.02"),
    (120, 340, "M8"),
    (200, 340, "M10×1.5"),
    (300, 340, "100"),
    (400, 340, "⌀12"),
    (500, 340, "2.5"),
    (600, 340, "150"),
]

font = pymupdf.Font("helv")
for x, y, text in annots:
    page.insert_text((x, y), text, fontsize=11, fontname="helv")

# 画一个简单矩形边框模拟图框
page.draw_rect(pymupdf.Rect(30, 30, 812, 565), width=0.8)

doc.save("test_drawing.pdf")
print("saved test_drawing.pdf, annots:", len(annots))
