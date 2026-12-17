"""Build a Python lab report from ordered questions and local evidence."""
import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def lines(value):
    if isinstance(value, str):
        return value.splitlines()
    if isinstance(value, list) and all(isinstance(s, str) for s in value):
        return value
    raise ValueError("正文或伪代码须为字符串或字符串数组")


def build(config, draft=False):
    cfg = json.loads(config.read_text(encoding="utf-8-sig"))
    base = config.parent
    output = (base / cfg["out"]).resolve()
    if output.suffix.lower() != ".docx":
        raise ValueError("out 须为 .docx 文件")
    doc = Document()
    page = doc.sections[0]
    page.page_width, page.page_height = Cm(21), Cm(29.7)
    page.left_margin = page.right_margin = Cm(3.175)
    page.top_margin = page.bottom_margin = Cm(2.54)
    if cfg.get("template"):
        template = (base / cfg["template"]).resolve()
        if template == output:
            raise ValueError("输出不能覆盖母本")
        source = Document(template).sections[0]
        for key in ("orientation", "page_width", "page_height", "left_margin",
                    "right_margin", "top_margin", "bottom_margin",
                    "header_distance", "footer_distance"):
            if getattr(source, key) is not None:
                setattr(page, key, getattr(source, key))
    for grid in page._sectPr.findall(qn("w:docGrid")):
        grid.set(qn("w:type"), "default")
    width = min(Cm(14), page.page_width - page.left_margin - page.right_margin)
    height = min(Cm(15), page.page_height - page.top_margin - page.bottom_margin - Cm(2))
    if min(width, height) <= 0:
        raise ValueError("页边距过大，请检查母本")

    def paragraph(text, role="body"):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        code = role in ("code", "output")
        title = role in ("title", "head", "sub")
        center = role in ("title", "info", "image")
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.first_line_indent = Pt(24 if role == "body" else 0)
        pf.space_before = Pt(10 if role in ("title", "head") else 3 if code else 0)
        pf.space_after = Pt(4 if title else 6)
        pf.line_spacing = 1.0 if role == "image" else Pt(13 if code else 18)
        pf.keep_with_next = title
        pf.keep_together = role == "image" or title
        snap = OxmlElement("w:snapToGrid")
        snap.set(qn("w:val"), "0")
        p._p.get_or_add_pPr().append(snap)
        if role != "image":
            r = p.add_run(text or "\u200b")
            r.bold = title
            r.font.color.rgb = RGBColor(0, 0, 0)
            r.font.name = "Consolas" if code else "宋体"
            r._r.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            r.font.size = Pt(10 if code else 12)
        return p

    def prose(value, role="body"):
        for line in lines(value):
            paragraph(line, role)

    def evidence(paths, label):
        if not paths:
            if not draft:
                raise ValueError(f"{current} 缺少{label}，可用 --draft 查看待补项")
            paragraph(f"待补{label}", "note")
            return
        if not isinstance(paths, list):
            raise ValueError(f"{label}须为按阅读顺序排列的路径数组")
        for filename in paths:
            path = base / filename
            if not path.is_file():
                raise FileNotFoundError(f"{current} 找不到{label} {filename}")
            img = Image.from_file(str(path))
            scale = min(width / img.px_width, height / img.px_height)
            if scale * img.px_width < Cm(5):
                print(f"请检查窄图的可读性，必要时分段截图 {filename}")
            p = paragraph("", "image")
            shape = p.add_run().add_picture(str(path), width=round(img.px_width * scale),
                                            height=round(img.px_height * scale))
            shape._inline.docPr.set("descr", f"{current} {label}")

    if not cfg["questions"]:
        raise ValueError("questions 至少需要一道题")
    paragraph(cfg.get("title", "Python 程序设计实验报告"), "title")
    if draft:
        paragraph("草稿    截图与运行结果待核对", "info")
    if cfg.get("info"):
        paragraph(cfg["info"], "info")
    paragraph("实验名称", "head")
    paragraph(cfg["experiment"], "note")
    paragraph("实验目的", "head")
    prose(cfg["objectives"])
    paragraph("实验内容", "head")
    for q in cfg["questions"]:
        current = q["title"]
        head = paragraph(current, "head")
        if q.get("new_page"):
            head.paragraph_format.page_break_before = True
        prose(q["requirements"])
        paragraph("设计过程和算法描述", "sub")
        prose(q["pseudocode"], "code")
        paragraph("源代码和实验结果分析", "sub")
        programs = q.get("programs", [q])
        if not programs:
            raise ValueError(f"{current} 没有程序")
        for part in programs:
            if part.get("source"):
                source = base / part["source"]
                if not source.is_file() or source.suffix.lower() != ".py":
                    raise ValueError(f"请核对源码路径 {source}")
                paragraph(f"源程序    {source.name}", "sub")
            evidence(part.get("source_images"), "源码截图")
            paragraph("运行结果", "sub")
            if part.get("output_file"):
                if part.get("result_images"):
                    raise ValueError(f"{current} 运行截图和文本输出请选一种")
                result = (base / part["output_file"]).read_text(encoding="utf-8-sig")
                if not result.strip():
                    raise ValueError(f"{current} 输出文件为空")
                prose(result, "output")
            else:
                evidence(part.get("result_images"), "运行截图")
            prose(part["analysis"])
    paragraph("总结", "head")
    prose(cfg["summary"])
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("xb") as f:
        doc.save(f)
    print(f"已生成 {output}，共 {len(doc.inline_shapes)} 张图")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=Path)
    parser.add_argument("--draft", action="store_true", help="标明草稿及缺少的截图")
    args = parser.parse_args()
    build(args.config.resolve(), args.draft)
