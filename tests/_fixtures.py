"""Synthetic minimal fixtures for the regression suite.

All fixtures are generated on the fly so the tests do not depend on the
confidential samples under ``samples/`` (which are gitignored).
"""
from __future__ import annotations

import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class TempDirCase(unittest.TestCase):
    """Test case with a temporary directory cleaned up afterwards."""

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="reviewhub-test-"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)


# --------------------------------------------------------------------------- #
# .eddx
# --------------------------------------------------------------------------- #
def _shape_xml(
    sid: str,
    *,
    fill: str | None = None,
    line: str | None = None,
    x: float = 0.0,
    y: float = 0.0,
    w: float = 100.0,
    h: float = 40.0,
    paragraphs: list[list[tuple[str, str]]] | None = None,
    shape_type: str = "Shape",
) -> str:
    parts = [f'<Shape Type="{shape_type}" ID="{sid}" NameU="T{sid}" Name="t{sid}">']
    parts.append(
        "<Transform>"
        f'<Width V="{w}"/><Height V="{h}"/><Angle V="0"/>'
        f'<GPinX V="{x + w / 2}"/><GPinY V="{y + h / 2}"/>'
        f'<LocPinX V="{w / 2}"/><LocPinY V="{h / 2}"/>'
        "</Transform>"
    )
    if fill or line:
        parts.append("<ShapeFormat>")
        if fill:
            parts.append(f'<FillFormat Type="Solid"><Color V="{fill}"/></FillFormat>')
        if line:
            parts.append(
                f'<LineFormat><LineFill Type="Solid"><Color V="{line}"/></LineFill></LineFormat>'
            )
        parts.append("</ShapeFormat>")
    if paragraphs:
        characters: list[str] = []
        pps: list[str] = []
        ix = 0
        for para in paragraphs:
            tps: list[str] = []
            for text, color in para:
                characters.append(
                    f'<Character IX="{ix}" Family="Microsoft YaHei" Size="10" Color="{color}"/>'
                )
                tps.append(f'<tp CX="{ix}">{escape(text)}</tp>')
                ix += 1
            pps.append(f'<pp PX="0" CX="0" LX="1">{"".join(tps)}</pp>')
        parts.append("<Texts><Text ID=\"1\" Name=\"T1\"><TextBlock>")
        parts.append('<Color V="#ff191919"/>')
        parts.extend(characters)
        parts.append("<Text>" + "".join(pps) + "</Text>")
        parts.append("</TextBlock></Text></Texts>")
    parts.append("</Shape>")
    return "".join(parts)


def _write_eddx(path: Path, shapes: list[str]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    page_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Page ID="100" Type="Page" Name="页-1">' + "".join(shapes) + "</Page>"
    )
    doc_xml = (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<Document Version="15.1.8"><Pages V="1"/></Document>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("pages/page1.xml", page_xml.encode("utf-8"))
        z.writestr("document.xml", doc_xml.encode("utf-8"))
    return path


def make_eddx(path: Path) -> Path:
    """eddx with a two-entry legend, red text, notes, duplicate notes and junk."""
    shapes = [
        # legend: label starts with a colon + colour swatch on its left
        _shape_xml(1, paragraphs=[[("：手动操作", "#191919")]], x=200, y=10, w=120, h=20),
        _shape_xml(2, fill="#ffffc0be", x=150, y=10, w=30, h=20),
        _shape_xml(3, paragraphs=[[("：备注信息", "#191919")]], x=200, y=50, w=120, h=20),
        _shape_xml(4, fill="#fffe9d17", x=150, y=50, w=30, h=20),
        # content
        _shape_xml(
            10, fill="#ffffc0be", line="#ff101843", x=100, y=200, w=240, h=56,
            paragraphs=[[("确认", "#191919"), ("XXX", "#ff0000"), ("信号出现；", "#191919")]],
        ),
        _shape_xml(
            11, fill="#fffe9d17", line="#ff101843", x=100, y=300, w=200, h=40,
            paragraphs=[[("现场人员待命", "#191919")]],
        ),
        _shape_xml(
            12, fill="#ff123456", x=100, y=400, w=200, h=40,
            paragraphs=[[("未分类文本", "#191919")]],
        ),
        # empty legend-coloured shape: must be skipped
        _shape_xml(13, fill="#ffffc0be", x=100, y=500, w=100, h=30),
        # duplicate note text in the same file: both must be kept (no dedup for shapes)
        _shape_xml(
            15, fill="#fffe9d17", line="#ff101843", x=450, y=300, w=200, h=40,
            paragraphs=[[("现场人员待命", "#191919")]],
        ),
    ]
    return _write_eddx(path, shapes)


def make_eddx_fallback(path: Path) -> Path:
    """eddx without a legend: category comes from the built-in colour table."""
    shapes = [
        _shape_xml(
            20, fill="#ff92d050", line="#ff101843", x=10, y=10, w=160, h=40,
            paragraphs=[[("自动步骤", "#191919")]],
        )
    ]
    return _write_eddx(path, shapes)


# --------------------------------------------------------------------------- #
# .docx
# --------------------------------------------------------------------------- #
def make_docx(path: Path) -> Path:
    """docx with a heading, one anchored comment, red runs and a non-red coloured run."""
    document = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="1"/></w:pPr>
      <w:r><w:t>实验指导书</w:t></w:r>
    </w:p>
    <w:p>
      <w:commentRangeStart w:id="0"/>
      <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>功能演示</w:t></w:r>
      <w:commentRangeEnd w:id="0"/>
      <w:r><w:commentReference w:id="0"/></w:r>
      <w:r><w:t>请核对。</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>注意</w:t></w:r>
      <w:r><w:t>：</w:t></w:r>
      <w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t>不得</w:t></w:r>
      <w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t>雷同。</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>红1</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>正文</w:t></w:r>
      <w:r><w:rPr><w:color w:val="00B050"/></w:rPr><w:t>绿字非标红</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
"""
    comments = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="{W_NS}">
  <w:comment w:id="0" w:author="张三" w:date="2026-12-15T10:00:00Z">
    <w:p><w:r><w:t>请补充演示步骤</w:t></w:r></w:p>
  </w:comment>
</w:comments>
"""
    styles = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W_NS}">
  <w:style w:type="paragraph" w:styleId="1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:jc w:val="center"/></w:pPr>
  </w:style>
</w:styles>
"""
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("word/document.xml", document.encode("utf-8"))
        z.writestr("word/comments.xml", comments.encode("utf-8"))
        z.writestr("word/styles.xml", styles.encode("utf-8"))
    return path


def make_docx_revisions(path: Path) -> Path:
    """docx with tracked insertions/deletions (w:ins / w:del), including deleted red text."""
    document = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p><w:r><w:t>开头</w:t></w:r></w:p>
    <w:p>
      <w:r><w:t>正文</w:t></w:r>
      <w:ins w:id="101" w:author="张老师" w:date="2026-12-16T09:15:00Z">
        <w:r><w:t>（新增）</w:t></w:r>
      </w:ins>
    </w:p>
    <w:p>
      <w:del w:id="102" w:author="李工" w:date="2026-12-16T10:02:00Z">
        <w:r><w:delText>旧内容</w:delText></w:r>
      </w:del>
      <w:ins w:id="103" w:author="李工" w:date="2026-12-16T10:02:00Z">
        <w:r><w:t>新内容</w:t></w:r>
      </w:ins>
    </w:p>
    <w:p>
      <w:del w:id="104" w:author="李工" w:date="2026-12-16T10:02:00Z">
        <w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:delText>旧红字</w:delText></w:r>
      </w:del>
      <w:r><w:t>保留</w:t></w:r>
    </w:p>
    <w:p>
      <w:ins w:id="105" w:author="张老师" w:date="2026-12-16T09:15:00Z">
        <w:r><w:t>第一段</w:t></w:r>
        <w:r><w:t>第二段</w:t></w:r>
      </w:ins>
    </w:p>
  </w:body>
</w:document>
"""
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("word/document.xml", document.encode("utf-8"))
    return path


# --------------------------------------------------------------------------- #
# .pdf
# --------------------------------------------------------------------------- #
def make_pdf(path: Path) -> Path:
    """One-page PDF: black line with a highlight comment + one red line."""
    import fitz  # PyMuPDF, imported lazily so non-PDF tests can run without it

    path.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 100), "This is a normal line.", fontsize=12, color=(0, 0, 0))
    page.insert_text((72, 140), "Attention red warning", fontsize=12, color=(1, 0, 0))
    annot = page.add_highlight_annot(fitz.Rect(70, 88, 220, 104))
    annot.set_info(content="请核对这一段", title="李四")
    annot.update()
    doc.save(str(path))
    doc.close()
    return path


# --------------------------------------------------------------------------- #
# Records
# --------------------------------------------------------------------------- #
def make_record(**overrides) -> dict:
    """Complete unified record with sensible defaults."""
    record = {
        "key": "",
        "file": "a.docx",
        "page": 1,
        "locator": "comment-0",
        "locatorType": "comment",
        "shapeType": "批注",
        "category": "批注",
        "fill": None,
        "line": None,
        "x": 0,
        "y": 0,
        "w": 0,
        "h": 0,
        "text": "",
        "marked": [],
        "markedText": "",
        "markedColors": [],
        "runs": [],
        "note": "",
        "author": "",
        "commentDate": "",
        "anchorText": "",
        "revisionText": "",
        "revisionType": "",
        "commentGroup": None,
        "commentCount": 1,
    }
    record.update(overrides)
    return record
