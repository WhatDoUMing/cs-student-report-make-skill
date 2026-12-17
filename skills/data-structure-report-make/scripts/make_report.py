"""Generate a seven-section C data structures report after an optional Word cover."""
import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def open_cover(cfg, base):
    if cfg.get("cover"):
        doc = Document(base / cfg["cover"])
        if len(doc.sections) != 1:
            raise ValueError("多节封面请在副本中定点编辑，避免改变分节设置")
        if not doc.paragraphs and not doc.tables:
            raise ValueError("封面为空，请检查 cover")
        doc.add_page_break()
    else:
        doc = Document()
        page = doc.sections[0]
        page.page_width, page.page_height = Cm(21), Cm(29.7)
        page.left_margin = page.right_margin = Cm(2.8)
        page.top_margin = page.bottom_margin = Cm(2.54)
    return doc


def build(config, draft=False):
    base = config.parent
    cfg = json.loads(config.read_text(encoding="utf-8-sig"))
    out = base / cfg["out"]
    if out.suffix.lower() != ".docx":
        raise ValueError("out 须为 .docx 文件")
    doc = open_cover(cfg, base)
    page = doc.sections[-1]
    width = min(Cm(14.4), page.page_width - page.left_margin - page.right_margin)
    height = min(Cm(17), page.page_height - page.top_margin - page.bottom_margin - Cm(3))
    if min(width, height) <= 0:
        raise ValueError("封面页面没有足够的正文空间")

    def text(value, kind="body"):
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"缺少有效的 {kind} 文字")
        for line in value.splitlines():
            p = doc.add_paragraph()
            heading = kind in {"title", "section", "label"}
            code = kind == "pseudo"
            fmt = p.paragraph_format
            fmt.space_before = Pt(9 if heading else 0)
            fmt.space_after = Pt(1 if code else 5)
            fmt.line_spacing = Pt(15 if code else 20)
            fmt.keep_with_next = heading
            fmt.first_line_indent = Pt(24 if kind == "body" else 0)
            if kind in {"title", "info"}:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            snap = OxmlElement("w:snapToGrid")
            snap.set(qn("w:val"), "0")
            p._p.get_or_add_pPr().append(snap)
            run = p.add_run(line or "\u200b")
            run.bold = heading
            run.font.name = "Consolas" if code else "宋体"
            run.font.size = Pt({"title": 16, "section": 14, "pseudo": 10.5}.get(kind, 12))
            run.font.color.rgb = RGBColor(0, 0, 0)
            run._r.rPr.rFonts.set(qn("w:eastAsia"), "黑体" if heading else "宋体")

    def evidence(item, label):
        files = item.get("images", [])
        if not isinstance(files, list):
            raise ValueError("images 须为按阅读顺序排列的文件名数组")
        if not files:
            if not draft:
                raise ValueError(f"{item['label']} 缺少{label}，草稿请指定 --draft")
            text(f"待补{label}", "note")
        for filename in files:
            path = base / filename
            if not path.is_file():
                raise FileNotFoundError(f"{item['label']} 缺少文件 {filename}")
            img = Image.from_file(str(path))
            scale = min(width / img.px_width, height / img.px_height)
            if scale * img.px_width < Cm(5):
                print(f"图片较窄，建议按算法阶段拆分 {filename}")
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.keep_together = True
            p.paragraph_format.space_after = Pt(6)
            shape = p.add_run().add_picture(str(path), width=round(img.px_width * scale),
                                            height=round(img.px_height * scale))
            shape._inline.docPr.set("descr", f"{item['label']} {label}")

    if not cfg["algorithms"] or not cfg["results"]:
        raise ValueError("至少需要一个算法和一组运行结果")
    if not cfg.get("cover"):
        text(cfg.get("title", "数据结构实验报告"), "title")
        if cfg.get("info"):
            text(cfg["info"], "info")
    if draft:
        text("草稿    源码与运行截图待核对", "info")

    text("一、实验名称", "section")
    text(cfg["experiment"])
    text("二、实验目的", "section")
    text(cfg["objectives"])
    text("三、实验内容", "section")
    text(cfg["requirements"])
    if cfg.get("environment"):
        text(cfg["environment"])
    text("四、设计过程和算法描述", "section")
    for item in cfg["algorithms"]:
        text(item["label"], "label")
        text(item["design"])
        if not isinstance(item["pseudocode"], list) or not item["pseudocode"]:
            raise ValueError("pseudocode 须为非空的伪代码行数组")
        text("\n".join(item["pseudocode"]), "pseudo")
        if item.get("complexity"):
            text(item["complexity"])
        text(item.get("source_label", "关键代码"), "label")
        evidence(item, "源码截图")
    text("五、实验结果", "section")
    for item in cfg["results"]:
        text(item["label"], "label")
        if item.get("input"):
            text(item["input"])
        evidence(item, "运行截图")
        text(item["observation"])
    text("六、问题分析", "section")
    text(cfg["analysis"])
    text("七、总结", "section")
    text(cfg["summary"])
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("xb") as f:
        doc.save(f)
    print(f"已生成 {out}，含 {len(cfg['algorithms'])} 个算法和 {len(cfg['results'])} 组结果")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", type=Path)
    parser.add_argument("--draft", action="store_true", help="为暂缺的截图保留标记")
    args = parser.parse_args()
    build(args.config.resolve(), args.draft)
