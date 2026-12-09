# 生成一份三页的 PPTX 样本：封面、要点页、表格 + 图片页。
#
#   py -3 make-pptx.py <out.pptx> <image.png>

import sys

from pptx import Presentation
from pptx.util import Inches, Pt


def main() -> int:
    out_path = sys.argv[1]
    image_path = sys.argv[2]

    presentation = Presentation()

    cover = presentation.slides.add_slide(presentation.slide_layouts[0])
    cover.shapes.title.text = "QuickLook 预览样本"
    cover.placeholders[1].text = "第三页有表格和图片，用来看排版是否错位"

    bullets = presentation.slides.add_slide(presentation.slide_layouts[1])
    bullets.shapes.title.text = "这一页放要点"
    body = bullets.placeholders[1].text_frame
    body.text = "第一点：中文与 English 混排，检查换行"
    for line in ("第二点：很长的句子用来测试自动换行是否会把字切掉或者压到边框外面去，这句话故意写得比较长一些",
                 "第三点：数字 1234567.89 与符号 % # @ 混排"):
        paragraph = body.add_paragraph()
        paragraph.text = line
        paragraph.font.size = Pt(18)

    mixed = presentation.slides.add_slide(presentation.slide_layouts[5])
    mixed.shapes.title.text = "表格与图片"

    rows, columns = 4, 3
    table = mixed.shapes.add_table(rows, columns, Inches(0.6), Inches(1.6),
                                   Inches(5.2), Inches(2.0)).table
    headers = ("品名", "数量", "单价")
    for column, header in enumerate(headers):
        table.cell(0, column).text = header
    data = (("帆布包", "12", "35.50"), ("棉T恤", "8", "22.00"), ("帽子", "15", "18.50"))
    for row, values in enumerate(data, start=1):
        for column, value in enumerate(values):
            table.cell(row, column).text = value

    mixed.shapes.add_picture(image_path, Inches(6.0), Inches(1.6), width=Inches(3.4))

    presentation.save(out_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
