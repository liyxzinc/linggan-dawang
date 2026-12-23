#!/usr/bin/env python3
"""生成空白日志模板：assets/template.docx。仅在开发时运行，应用运行时不依赖 Python。"""
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "template.docx"

doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.2)
sec.bottom_margin = Cm(2.0)
sec.left_margin = Cm(2.35)
sec.right_margin = Cm(2.35)
sec.header_distance = Cm(1.2)
sec.footer_distance = Cm(1.1)

def set_font(run, name="Microsoft YaHei", size=10.5, color="423C34", bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)

style = doc.styles["Normal"]
style.font.name = "Microsoft YaHei"
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")

def para(text="", size=10.5, color="423C34", bold=False, before=0, after=0, line=1.2, border=None, space_after_twips=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if text:
        set_font(p.add_run(text), size=size, color=color, bold=bold)
    if border:
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), str(border.get("sz", 6)))
        bottom.set(qn("w:space"), str(border.get("space", 4)))
        bottom.set(qn("w:color"), border.get("color", "E3DCD1"))
        pBdr.append(bottom)
        pPr.append(pBdr)
    return p

# 报头
para("灵感大王  /  本地记录", size=8.5, color="B34C34", bold=True, before=0, after=5, line=1.0)
para("灵感与问题记录", size=26, color="1C1A17", bold=True, before=2, after=4, line=1.08)
para("测试现场与日常随想", size=10, color="8A8175", after=14, line=1.1)
para("", size=2, before=0, after=0, line=1.0, border={"sz": 8, "space": 1, "color": "D9CEBC"})

# 页脚：灵感与问题记录 · 第 N 页
footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
def add_run(parent_p, text, size=8.5, color="8A8175"):
    r = parent_p.add_run(text)
    set_font(r, size=size, color=color)
    return r
add_run(fp, "灵感与问题记录  ·  第 ")
r = fp.add_run()
set_font(r, size=8.5, color="8A8175")
for tag, attrs, text in [
    ("w:fldChar", {"w:fldCharType": "begin"}, None),
    ("w:instrText", {"xml:space": "preserve"}, " PAGE "),
    ("w:fldChar", {"w:fldCharType": "end"}, None),
]:
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn(k), v)
    if text:
        el.text = text
    r._r.append(el)
add_run(fp, " 页")

settings = doc.settings.element
compat = settings.find(qn("w:compat"))
if compat is not None:
    # 不需要额外兼容开关；保持 python-docx 默认
    pass

OUT.parent.mkdir(parents=True, exist_ok=True)
doc.save(str(OUT))
print("template written:", OUT, OUT.stat().st_size, "bytes")
