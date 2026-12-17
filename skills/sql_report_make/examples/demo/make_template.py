# -*- coding: utf-8 -*-
"""可选的空白 A4 母本生成器，运行后将配置 template 设为 template.docx。"""
import os

from docx import Document
from docx.shared import Pt


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    out = os.path.join(here, "template.docx")

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Pt(595.3)          # A4 宽
    sec.page_height = Pt(841.9)         # A4 高
    sec.top_margin = Pt(72)
    sec.bottom_margin = Pt(72)
    sec.left_margin = Pt(90)
    sec.right_margin = Pt(90)

    # 母本的 Normal 样式：宋体 12 磅（生成器会在此基础上统一改黑）
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(12)

    with open(out, "xb") as f:
        doc.save(f)
    print("已生成母本：", out)


if __name__ == "__main__":
    main()
