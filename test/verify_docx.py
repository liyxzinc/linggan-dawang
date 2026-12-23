#!/usr/bin/env python3
"""用 python-docx 独立回读生成文件，确认 Word 文档结构、文字、图片数量。"""
import sys
from pathlib import Path
from docx import Document

out = Path(__file__).resolve().parent / "out"
for name, images in [
    ("新文档-两条记录.docx", 1),
    ("新文档-三条记录.docx", 2),
    ("样例-追加后.docx", 2),
]:
    path = out / name
    doc = Document(str(path))
    text = "\n".join(p.text for p in doc.paragraphs)
    print(f"{name}: paragraphs={len(doc.paragraphs)} tables={len(doc.tables)} images={len(doc.inline_shapes)} bytes={path.stat().st_size}")
    assert len(doc.inline_shapes) == images, (name, len(doc.inline_shapes), images)
    if name == "新文档-三条记录.docx":
        assert "灵感" in text and "问题" in text
        assert "Chrome 141 / Windows 11" in text
        assert "第 2 页" in text
        assert "位置" in text
        assert "灵感与问题记录" in text
        # 页脚 PAGE 域仍在
        footer_xml = doc.sections[0].footer.paragraphs[0]._p.xml
        assert "PAGE" in footer_xml
        # 标题段落进入大纲（导航窗格）
        assert any(p._p.xpath('.//w:outlineLvl') for p in doc.paragraphs)
    if name == "样例-追加后.docx":
        assert "移动端详情页的价格解释" in text
        assert "补充：气泡在滚动时跟随。" in text
        assert "筛选「待发货」后翻到第 2 页" in text
print("PYTHON-DOCX VERIFY PASSED")
