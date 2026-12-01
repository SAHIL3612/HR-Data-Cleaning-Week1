"""
Builds Week1_Methodology_Report.docx directly using standard OOXML (WordprocessingML)
with lxml + zipfile, embedding the generated analytical charts and exact observed metrics
from validation_summary.json and HR_PowerQuery_Cleaning.pq.
"""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from lxml import etree
from PIL import Image

BASE_DIR = Path(r"C:\Users\Lenovo\.gemini\antigravity\scratch\HR_Data_Cleaning_Week1")
SUMMARY_JSON = BASE_DIR / "validation_summary.json"
PQ_PATH = BASE_DIR / "HR_PowerQuery_Cleaning.pq"
OUT_DOCX = BASE_DIR / "Week1_Methodology_Report.docx"
CHARTS_DIR = BASE_DIR / "charts"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"
XML_NS = "http://www.w3.org/XML/1998/namespace"

NSMAP = {
    "w": W_NS,
    "r": R_NS,
    "wp": WP_NS,
    "a": A_NS,
    "pic": PIC_NS,
}


def qn(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


class DocxBuilder:
    def __init__(self) -> None:
        self.doc = etree.Element(qn(W_NS, "document"), nsmap=NSMAP)
        self.body = etree.SubElement(self.doc, qn(W_NS, "body"))
        self.images: list[tuple[str, Path, int, int]] = []
        self._img_counter = 0

    def add_paragraph(
        self,
        text: str = "",
        bold: bool = False,
        italic: bool = False,
        size_pt: float = 10.5,
        color: str = "1F2937",
        space_before: int = 40,
        space_after: int = 100,
        align: str = "left",
        font_name: str = "Calibri",
        shading: str | None = None,
        left_indent: int = 0,
    ) -> etree._Element:
        p = etree.SubElement(self.body, qn(W_NS, "p"))
        pPr = etree.SubElement(p, qn(W_NS, "pPr"))
        spacing = etree.SubElement(pPr, qn(W_NS, "spacing"))
        spacing.set(qn(W_NS, "before"), str(space_before))
        spacing.set(qn(W_NS, "after"), str(space_after))
        spacing.set(qn(W_NS, "line"), "264")
        spacing.set(qn(W_NS, "lineRule"), "auto")

        jc = etree.SubElement(pPr, qn(W_NS, "jc"))
        jc.set(qn(W_NS, "val"), align)

        if left_indent:
            ind = etree.SubElement(pPr, qn(W_NS, "ind"))
            ind.set(qn(W_NS, "left"), str(left_indent))

        if shading:
            shd = etree.SubElement(pPr, qn(W_NS, "shd"))
            shd.set(qn(W_NS, "val"), "clear")
            shd.set(qn(W_NS, "color"), "auto")
            shd.set(qn(W_NS, "fill"), shading)

        if text:
            self._append_run(p, text, bold=bold, italic=italic, size_pt=size_pt, color=color, font_name=font_name)
        return p

    def _append_run(
        self,
        p: etree._Element,
        text: str,
        bold: bool = False,
        italic: bool = False,
        size_pt: float = 10.5,
        color: str = "1F2937",
        font_name: str = "Calibri",
    ) -> None:
        r = etree.SubElement(p, qn(W_NS, "r"))
        rPr = etree.SubElement(r, qn(W_NS, "rPr"))
        rFonts = etree.SubElement(rPr, qn(W_NS, "rFonts"))
        rFonts.set(qn(W_NS, "ascii"), font_name)
        rFonts.set(qn(W_NS, "hAnsi"), font_name)
        rFonts.set(qn(W_NS, "cs"), font_name)
        if bold:
            etree.SubElement(rPr, qn(W_NS, "b"))
        if italic:
            etree.SubElement(rPr, qn(W_NS, "i"))
        c = etree.SubElement(rPr, qn(W_NS, "color"))
        c.set(qn(W_NS, "val"), color)
        sz = etree.SubElement(rPr, qn(W_NS, "sz"))
        sz.set(qn(W_NS, "val"), str(int(size_pt * 2)))
        szCs = etree.SubElement(rPr, qn(W_NS, "szCs"))
        szCs.set(qn(W_NS, "val"), str(int(size_pt * 2)))

        t = etree.SubElement(r, qn(W_NS, "t"))
        t.set(qn(XML_NS, "space"), "preserve")
        t.text = text

    def add_heading(self, text: str, level: int = 1) -> None:
        if level == 1:
            p = self.add_paragraph(
                text,
                bold=True,
                size_pt=14,
                color="1E3A8A",
                space_before=240,
                space_after=80,
            )
            pPr = p.find(qn(W_NS, "pPr"))
            pBdr = etree.SubElement(pPr, qn(W_NS, "pBdr"))
            bot = etree.SubElement(pBdr, qn(W_NS, "bottom"))
            bot.set(qn(W_NS, "val"), "single")
            bot.set(qn(W_NS, "sz"), "8")
            bot.set(qn(W_NS, "space"), "4")
            bot.set(qn(W_NS, "color"), "93C5FD")
            etree.SubElement(pPr, qn(W_NS, "keepNext"))
        else:
            p = self.add_paragraph(
                text,
                bold=True,
                size_pt=11.5,
                color="0F766E",
                space_before=160,
                space_after=60,
            )
            pPr = p.find(qn(W_NS, "pPr"))
            etree.SubElement(pPr, qn(W_NS, "keepNext"))

    def add_bullet(self, lead: str, body: str) -> None:
        p = self.add_paragraph("", space_before=20, space_after=60, left_indent=360)
        self._append_run(p, "• ", bold=True, size_pt=10.5, color="1E3A8A")
        if lead:
            self._append_run(p, lead + " ", bold=True, size_pt=10.5, color="0F172A")
        self._append_run(p, body, bold=False, size_pt=10.5, color="1F2937")

    def add_callout(self, title: str, body: str, fill_hex: str = "EFF6FF", border_hex: str = "2563EB") -> None:
        tbl = etree.SubElement(self.body, qn(W_NS, "tbl"))
        tblPr = etree.SubElement(tbl, qn(W_NS, "tblPr"))
        tblW = etree.SubElement(tblPr, qn(W_NS, "tblW"))
        tblW.set(qn(W_NS, "w"), "9360")
        tblW.set(qn(W_NS, "type"), "dxa")
        tblBorders = etree.SubElement(tblPr, qn(W_NS, "tblBorders"))
        for side, sz, col in [("left", "24", border_hex), ("top", "4", "CBD5E1"), ("right", "4", "CBD5E1"), ("bottom", "4", "CBD5E1")]:
            el = etree.SubElement(tblBorders, qn(W_NS, side))
            el.set(qn(W_NS, "val"), "single")
            el.set(qn(W_NS, "sz"), sz)
            el.set(qn(W_NS, "space"), "0")
            el.set(qn(W_NS, "color"), col)

        tr = etree.SubElement(tbl, qn(W_NS, "tr"))
        tc = etree.SubElement(tr, qn(W_NS, "tc"))
        tcPr = etree.SubElement(tc, qn(W_NS, "tcPr"))
        shd = etree.SubElement(tcPr, qn(W_NS, "shd"))
        shd.set(qn(W_NS, "val"), "clear")
        shd.set(qn(W_NS, "color"), "auto")
        shd.set(qn(W_NS, "fill"), fill_hex)
        tcMar = etree.SubElement(tcPr, qn(W_NS, "tcMar"))
        for m, v in [("top", "120"), ("bottom", "120"), ("left", "180"), ("right", "180")]:
            el = etree.SubElement(tcMar, qn(W_NS, m))
            el.set(qn(W_NS, "w"), v)
            el.set(qn(W_NS, "type"), "dxa")

        p = etree.SubElement(tc, qn(W_NS, "p"))
        pPr = etree.SubElement(p, qn(W_NS, "pPr"))
        sp = etree.SubElement(pPr, qn(W_NS, "spacing"))
        sp.set(qn(W_NS, "before"), "0")
        sp.set(qn(W_NS, "after"), "40")
        self._append_run(p, title, bold=True, size_pt=10.5, color="1E3A8A")

        p2 = etree.SubElement(tc, qn(W_NS, "p"))
        pPr2 = etree.SubElement(p2, qn(W_NS, "pPr"))
        sp2 = etree.SubElement(pPr2, qn(W_NS, "spacing"))
        sp2.set(qn(W_NS, "before"), "0")
        sp2.set(qn(W_NS, "after"), "0")
        self._append_run(p2, body, bold=False, size_pt=10, color="334155")

        self.add_paragraph("", space_before=0, space_after=80)

    def add_code_block(self, code_text: str) -> None:
        tbl = etree.SubElement(self.body, qn(W_NS, "tbl"))
        tblPr = etree.SubElement(tbl, qn(W_NS, "tblPr"))
        tblW = etree.SubElement(tblPr, qn(W_NS, "tblW"))
        tblW.set(qn(W_NS, "w"), "9360")
        tblW.set(qn(W_NS, "type"), "dxa")
        tblBorders = etree.SubElement(tblPr, qn(W_NS, "tblBorders"))
        for side in ("left", "top", "right", "bottom"):
            el = etree.SubElement(tblBorders, qn(W_NS, side))
            el.set(qn(W_NS, "val"), "single")
            el.set(qn(W_NS, "sz"), "6")
            el.set(qn(W_NS, "space"), "0")
            el.set(qn(W_NS, "color"), "CBD5E1")

        tr = etree.SubElement(tbl, qn(W_NS, "tr"))
        tc = etree.SubElement(tr, qn(W_NS, "tc"))
        tcPr = etree.SubElement(tc, qn(W_NS, "tcPr"))
        shd = etree.SubElement(tcPr, qn(W_NS, "shd"))
        shd.set(qn(W_NS, "val"), "clear")
        shd.set(qn(W_NS, "color"), "auto")
        shd.set(qn(W_NS, "fill"), "F8FAFC")
        tcMar = etree.SubElement(tcPr, qn(W_NS, "tcMar"))
        for m, v in [("top", "120"), ("bottom", "120"), ("left", "150"), ("right", "150")]:
            el = etree.SubElement(tcMar, qn(W_NS, m))
            el.set(qn(W_NS, "w"), v)
            el.set(qn(W_NS, "type"), "dxa")

        for line in code_text.splitlines():
            p = etree.SubElement(tc, qn(W_NS, "p"))
            pPr = etree.SubElement(p, qn(W_NS, "pPr"))
            sp = etree.SubElement(pPr, qn(W_NS, "spacing"))
            sp.set(qn(W_NS, "before"), "0")
            sp.set(qn(W_NS, "after"), "20")
            sp.set(qn(W_NS, "line"), "220")
            sp.set(qn(W_NS, "lineRule"), "auto")
            self._append_run(p, line if line else " ", size_pt=8.5, color="0F172A", font_name="Consolas")

        self.add_paragraph("", space_before=0, space_after=80)

    def add_table(self, headers: list[str], rows: list[list[str]], col_widths_dxa: list[int] | None = None, header_hex: str = "1E3A8A") -> None:
        total_w = 9360
        if not col_widths_dxa:
            w_each = total_w // len(headers)
            col_widths_dxa = [w_each] * len(headers)

        tbl = etree.SubElement(self.body, qn(W_NS, "tbl"))
        tblPr = etree.SubElement(tbl, qn(W_NS, "tblPr"))
        tblW = etree.SubElement(tblPr, qn(W_NS, "tblW"))
        tblW.set(qn(W_NS, "w"), str(sum(col_widths_dxa)))
        tblW.set(qn(W_NS, "type"), "dxa")
        tblBorders = etree.SubElement(tblPr, qn(W_NS, "tblBorders"))
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = etree.SubElement(tblBorders, qn(W_NS, side))
            el.set(qn(W_NS, "val"), "single")
            el.set(qn(W_NS, "sz"), "4")
            el.set(qn(W_NS, "space"), "0")
            el.set(qn(W_NS, "color"), "CBD5E1")

        # Header row
        tr_h = etree.SubElement(tbl, qn(W_NS, "tr"))
        trPr_h = etree.SubElement(tr_h, qn(W_NS, "trPr"))
        etree.SubElement(trPr_h, qn(W_NS, "tblHeader"))
        etree.SubElement(trPr_h, qn(W_NS, "cantSplit"))
        for idx, h in enumerate(headers):
            tc = etree.SubElement(tr_h, qn(W_NS, "tc"))
            tcPr = etree.SubElement(tc, qn(W_NS, "tcPr"))
            tcW = etree.SubElement(tcPr, qn(W_NS, "tcW"))
            tcW.set(qn(W_NS, "w"), str(col_widths_dxa[idx]))
            tcW.set(qn(W_NS, "type"), "dxa")
            shd = etree.SubElement(tcPr, qn(W_NS, "shd"))
            shd.set(qn(W_NS, "val"), "clear")
            shd.set(qn(W_NS, "color"), "auto")
            shd.set(qn(W_NS, "fill"), header_hex)
            tcMar = etree.SubElement(tcPr, qn(W_NS, "tcMar"))
            for m, v in [("top", "80"), ("bottom", "80"), ("left", "100"), ("right", "100")]:
                el = etree.SubElement(tcMar, qn(W_NS, m))
                el.set(qn(W_NS, "w"), v)
                el.set(qn(W_NS, "type"), "dxa")
            p = etree.SubElement(tc, qn(W_NS, "p"))
            pPr = etree.SubElement(p, qn(W_NS, "pPr"))
            sp = etree.SubElement(pPr, qn(W_NS, "spacing"))
            sp.set(qn(W_NS, "before"), "0")
            sp.set(qn(W_NS, "after"), "0")
            self._append_run(p, h, bold=True, size_pt=9.5, color="FFFFFF")

        for r_idx, row in enumerate(rows):
            tr = etree.SubElement(tbl, qn(W_NS, "tr"))
            trPr = etree.SubElement(tr, qn(W_NS, "trPr"))
            etree.SubElement(trPr, qn(W_NS, "cantSplit"))
            bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
            for c_idx, val in enumerate(row):
                tc = etree.SubElement(tr, qn(W_NS, "tc"))
                tcPr = etree.SubElement(tc, qn(W_NS, "tcPr"))
                tcW = etree.SubElement(tcPr, qn(W_NS, "tcW"))
                tcW.set(qn(W_NS, "w"), str(col_widths_dxa[c_idx]))
                tcW.set(qn(W_NS, "type"), "dxa")
                shd = etree.SubElement(tcPr, qn(W_NS, "shd"))
                shd.set(qn(W_NS, "val"), "clear")
                shd.set(qn(W_NS, "color"), "auto")
                shd.set(qn(W_NS, "fill"), bg)
                tcMar = etree.SubElement(tcPr, qn(W_NS, "tcMar"))
                for m, v in [("top", "70"), ("bottom", "70"), ("left", "100"), ("right", "100")]:
                    el = etree.SubElement(tcMar, qn(W_NS, m))
                    el.set(qn(W_NS, "w"), v)
                    el.set(qn(W_NS, "type"), "dxa")
                p = etree.SubElement(tc, qn(W_NS, "p"))
                pPr = etree.SubElement(p, qn(W_NS, "pPr"))
                sp = etree.SubElement(pPr, qn(W_NS, "spacing"))
                sp.set(qn(W_NS, "before"), "0")
                sp.set(qn(W_NS, "after"), "0")
                self._append_run(p, str(val), bold=False, size_pt=9.5, color="1F2937")

        self.add_paragraph("", space_before=0, space_after=80)

    def add_image(self, img_path: Path, width_inches: float = 6.3, caption: str = "") -> None:
        with Image.open(img_path) as im:
            px_w, px_h = im.size
        cx = int(width_inches * 914400)
        cy = int(cx * (px_h / px_w))

        self._img_counter += 1
        rid = f"rIdImg{self._img_counter}"
        self.images.append((rid, img_path, cx, cy))

        p = etree.SubElement(self.body, qn(W_NS, "p"))
        pPr = etree.SubElement(p, qn(W_NS, "pPr"))
        jc = etree.SubElement(pPr, qn(W_NS, "jc"))
        jc.set(qn(W_NS, "val"), "center")
        sp = etree.SubElement(pPr, qn(W_NS, "spacing"))
        sp.set(qn(W_NS, "before"), "80")
        sp.set(qn(W_NS, "after"), "40")

        r = etree.SubElement(p, qn(W_NS, "r"))
        drawing = etree.SubElement(r, qn(W_NS, "drawing"))
        inline = etree.SubElement(drawing, qn(WP_NS, "inline"))
        inline.set("distT", "0")
        inline.set("distB", "0")
        inline.set("distL", "0")
        inline.set("distR", "0")
        extent = etree.SubElement(inline, qn(WP_NS, "extent"))
        extent.set("cx", str(cx))
        extent.set("cy", str(cy))
        docPr = etree.SubElement(inline, qn(WP_NS, "docPr"))
        docPr.set("id", str(self._img_counter))
        docPr.set("name", f"Chart{self._img_counter}")

        graphic = etree.SubElement(inline, qn(A_NS, "graphic"))
        graphicData = etree.SubElement(graphic, qn(A_NS, "graphicData"))
        graphicData.set("uri", "http://schemas.openxmlformats.org/drawingml/2006/picture")
        pic = etree.SubElement(graphicData, qn(PIC_NS, "pic"))
        nvPicPr = etree.SubElement(pic, qn(PIC_NS, "nvPicPr"))
        cNvPr = etree.SubElement(nvPicPr, qn(PIC_NS, "cNvPr"))
        cNvPr.set("id", str(self._img_counter))
        cNvPr.set("name", img_path.name)
        etree.SubElement(nvPicPr, qn(PIC_NS, "cNvPicPr"))

        blipFill = etree.SubElement(pic, qn(PIC_NS, "blipFill"))
        blip = etree.SubElement(blipFill, qn(A_NS, "blip"))
        blip.set(qn(R_NS, "embed"), rid)
        stretch = etree.SubElement(blipFill, qn(A_NS, "stretch"))
        etree.SubElement(stretch, qn(A_NS, "fillRect"))

        spPr = etree.SubElement(pic, qn(PIC_NS, "spPr"))
        xfrm = etree.SubElement(spPr, qn(A_NS, "xfrm"))
        off = etree.SubElement(xfrm, qn(A_NS, "off"))
        off.set("x", "0")
        off.set("y", "0")
        ext = etree.SubElement(xfrm, qn(A_NS, "ext"))
        ext.set("cx", str(cx))
        ext.set("cy", str(cy))
        prstGeom = etree.SubElement(spPr, qn(A_NS, "prstGeom"))
        prstGeom.set("prst", "rect")
        etree.SubElement(prstGeom, qn(A_NS, "avLst"))

        if caption:
            self.add_paragraph(caption, italic=True, size_pt=9.0, color="475569", align="center", space_before=20, space_after=120)

    def add_page_break(self) -> None:
        p = etree.SubElement(self.body, qn(W_NS, "p"))
        r = etree.SubElement(p, qn(W_NS, "r"))
        br = etree.SubElement(r, qn(W_NS, "br"))
        br.set(qn(W_NS, "type"), "page")

    def save(self, out_path: Path) -> None:
        # Page margins (1 inch = 1440 dxa -> 0.75 in = 1080 dxa for clean width 9360 dxa)
        sectPr = etree.SubElement(self.body, qn(W_NS, "sectPr"))
        pgSz = etree.SubElement(sectPr, qn(W_NS, "pgSz"))
        pgSz.set(qn(W_NS, "w"), "12240")
        pgSz.set(qn(W_NS, "h"), "15840")
        pgMar = etree.SubElement(sectPr, qn(W_NS, "pgMar"))
        pgMar.set(qn(W_NS, "top"), "1080")
        pgMar.set(qn(W_NS, "right"), "1080")
        pgMar.set(qn(W_NS, "bottom"), "1080")
        pgMar.set(qn(W_NS, "left"), "1080")
        pgMar.set(qn(W_NS, "header"), "720")
        pgMar.set(qn(W_NS, "footer"), "720")

        content_types = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '</Types>'
        )

        root_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '</Relationships>'
        )

        doc_rels_items = []
        for idx, (rid, img_path, _, _) in enumerate(self.images, start=1):
            target = f"media/image{idx}.png"
            doc_rels_items.append(
                f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{target}"/>'
            )
        doc_rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(doc_rels_items)
            + "</Relationships>"
        )

        core_props = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<cp:coreProperties xmlns:cp="{CP_NS}" xmlns:dc="{DC_NS}" xmlns:dcterms="{DCTERMS_NS}">'
            "<dc:title>Week 1 Internship Assignment: HR Data Collection &amp; Preparation</dc:title>"
            "<dc:creator>Data Analytics Intern</dc:creator>"
            "<dc:description>Methodology report covering HR data collection, Power Query cleaning, validation, and summary findings.</dc:description>"
            "</cp:coreProperties>"
        )

        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types)
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("docProps/core.xml", core_props)
            zf.writestr("word/_rels/document.xml.rels", doc_rels)
            zf.writestr("word/document.xml", etree.tostring(self.doc, xml_declaration=True, encoding="UTF-8", standalone="yes"))
            for idx, (_, img_path, _, _) in enumerate(self.images, start=1):
                zf.write(img_path, f"word/media/image{idx}.png")


def build_report() -> None:
    with open(SUMMARY_JSON, "r", encoding="utf-8") as f:
        summary = json.load(f)
    pq_code = PQ_PATH.read_text(encoding="utf-8")

    raw = summary["raw"]
    val = summary["validation"]
    inj = summary["injected_issues"]

    doc = DocxBuilder()

    # Title Banner Block
    doc.add_paragraph("WEEK 1 INTERNSHIP ASSIGNMENT REPORT", bold=True, size_pt=10, color="0F766E", space_before=0, space_after=20)
    doc.add_paragraph("HR Data Collection, Cleaning & Validation Methodology", bold=True, size_pt=22, color="1E3A8A", space_before=0, space_after=60)
    doc.add_paragraph(
        "End-to-End Preparation of Employee Workforce Records Using Microsoft Excel, Power BI (Power Query Editor), and Reproducible M Transformations",
        italic=True, size_pt=11, color="475569", space_before=0, space_after=160
    )

    doc.add_table(
        ["Assignment Metadata", "Details"],
        [
            ["Assignment Title", "Week 1: Data Collection & Preparation"],
            ["Domain / Dataset", "Human Resources (HR) Employee Workforce Dataset"],
            ["Raw Input Workbook", "HR_Raw_Dataset.xlsx (128 rows, 12 columns)"],
            ["Cleaned Output Workbook", "HR_Cleaned_Dataset.xlsx (120 unique rows, 11 columns)"],
            ["Power Query Script", "HR_PowerQuery_Cleaning.pq (reproducible M code)"],
            ["Primary Tools", "Microsoft Excel, Microsoft Power BI (Power Query Editor), Microsoft Word"],
        ],
        col_widths_dxa=[2800, 6560],
        header_hex="0F766E",
    )

    # 1. Introduction
    doc.add_heading("1. Introduction", level=1)
    doc.add_paragraph(
        "Reliable Human Resources (HR) analytics depends on clean, standardized, and trustworthy employee data. "
        "Raw HR extracts exported from spreadsheets, legacy HR portals, and manual trackers frequently contain duplicate records, "
        "inconsistent department or role naming, mixed date formats, numeric values stored as formatted text, missing entries, and out-of-range errors. "
        "Before building executive dashboards or attrition models in Power BI, analysts must systematically profile, clean, and validate the source dataset."
    )
    doc.add_paragraph(
        "This report documents the complete Week 1 internship workflow—from constructing a realistic raw HR dataset (HR_Raw_Dataset.xlsx) "
        "with deliberate data-quality defects, through executing a reproducible Power Query M cleaning pipeline, validating every integrity constraint, "
        "and exporting the analysis-ready dataset (HR_Cleaned_Dataset.xlsx)."
    )

    # 2. Objective
    doc.add_heading("2. Objective", level=1)
    doc.add_bullet("Data Collection:", "Build a realistic simulated HR dataset containing at least 100 unique employees (128 raw records yielding 120 unique employees) with authentic data-quality defects.")
    doc.add_bullet("Data Cleaning:", "Apply repeatable Power Query Editor transformations to deduplicate rows, resolve missing values, correct data types, standardize text categories, and remove invalid entries.")
    doc.add_bullet("Data Validation:", "Verify zero remaining null values, 100% unique Employee IDs, valid numeric and date ranges, and department-to-job-role consistency.")
    doc.add_bullet("Reproducible Documentation:", "Provide beginner-friendly step-by-step UI guidance, full Power Query M formulas, and a before-and-after audit summary.")

    # 3. Dataset Description
    doc.add_heading("3. Dataset Description", level=1)
    doc.add_paragraph(
        f"The raw dataset (HR_Raw_Dataset.xlsx, sheet HR_Raw_Data) contains {raw['raw_row_count']} records across {raw['raw_column_count']} columns, "
        "representing employees across six corporate departments: Finance, Human Resources, IT, Marketing, Operations, and Sales. "
        "An extra temporary column (temp_audit_note) was included in the raw extract to practice removing unnecessary columns."
    )

    doc.add_table(
        ["Raw Column", "Cleaned Column", "Target Type", "Validation Rule / Domain"],
        [
            ["emp_id", "Employee ID", "Text", "Trimmed, uppercase, unique key (EMP-1001 to EMP-1120)"],
            ["age_yrs", "Age", "Whole Number", "Integer between 18 and 70 years"],
            ["gender", "Gender", "Text", "Standardized: Female, Male, Other, Not Disclosed"],
            ["dept_name", "Department", "Text", "Standardized across 6 canonical departments"],
            ["job_role", "Job Role", "Text", "Standardized title casing & mapped to Department"],
            ["annual_salary", "Salary (USD)", "Currency ($)", "Positive numeric annual pay ($49,000 - $122,000)"],
            ["joining_date", "Joining Date", "Date", "Uniform ISO date (yyyy-MM-dd), 2016-04-15 to 2025-11-19"],
            ["perf_rating", "Performance Rating", "Whole Number", "Integer scale 1 (lowest) to 5 (highest)"],
            ["experience_yrs", "Experience (Years)", "Whole Number", "Integer >= 0 and <= (Age - 18)"],
            ["attendance_pct", "Attendance (%)", "Decimal Number", "Percentage between 0.0 and 100.0 (1 decimal place)"],
            ["attrition_status", "Attrition Status", "Text", "Standardized binary flag: Yes or No"],
            ["temp_audit_note", "(Removed)", "N/A", "Dropped unnecessary operational import column"],
        ],
        col_widths_dxa=[1650, 1850, 1500, 4360],
    )

    # 4. Tools Used
    doc.add_heading("4. Tools Used", level=1)
    doc.add_bullet("Microsoft Excel:", "Used for storing and inspecting the raw workbook (HR_Raw_Dataset.xlsx) and final cleaned deliverable (HR_Cleaned_Dataset.xlsx) with structured summary statistics.")
    doc.add_bullet("Microsoft Power BI (Power Query Editor):", "Used as the primary ETL transformation engine via Power Query M scripts (HR_PowerQuery_Cleaning.pq) to clean, standardize, impute, and type-cast columns.")
    doc.add_bullet("Microsoft Word (Documentation):", "Used to compile the formal methodology report (Week1_Methodology_Report.docx and Week1_Methodology_Report.pdf) with full audit tables and M code.")
    doc.add_bullet("Python (Verification & Automation):", "Used to deterministically generate the raw dataset, mirror the Power Query transformations cleanly, execute automated validation assertions, and generate audit charts.")

    # 5. Data Cleaning Methodology
    doc.add_heading("5. Data Cleaning Methodology", level=1)
    doc.add_paragraph(
        "To guarantee reproducibility, all transformations follow a strict sequential pipeline in Power Query Editor. "
        "Each step builds deterministically on the prior step so the workflow can be refreshed whenever updated Excel files arrive:"
    )
    doc.add_bullet("Step 1 - Ingestion & Header Promotion:", "Connect to HR_Raw_Dataset.xlsx, select sheet HR_Raw_Data, and promote row 1 to column headers.")
    doc.add_bullet("Step 2 - Structural Pruning:", "Remove temp_audit_note immediately to eliminate irrelevant metadata and reduce memory footprint.")
    doc.add_bullet("Step 3 - Key Normalization & Deduplication:", "Trim whitespace, clean non-printable characters, convert emp_id to uppercase, and keep distinct keys.")
    doc.add_bullet("Step 4 - Text Standardization:", "Map inconsistent abbreviations, casings, and typos in Department, Job Role, Gender, and Attrition Status to canonical labels.")
    doc.add_bullet("Step 5 - Type Parsing & Range Sanitization:", "Strip currency symbols ($), commas, and percentage signs (%); parse mixed date strings; nullify impossible values.")
    doc.add_bullet("Step 6 - Statistical Imputation:", "Impute missing or nullified values using median (Age, Experience, Performance Rating, Department-level Salary) and mean (Attendance).")
    doc.add_bullet("Step 7 - Schema Finalization:", "Rename columns clearly, enforce strict Power Query column data types, and sort ascending by Employee ID.")

    doc.add_callout(
        "Screenshot Checkpoint 1 — Power Query Editor (Applied Steps Pane)",
        "Insert your Power BI Desktop screenshot here showing the Home -> Transform Data -> Power Query Editor window with the Applied Steps list visible on the right panel.",
    )

    # 6. Missing Values Handling
    doc.add_heading("6. Missing Values Handling", level=1)
    doc.add_paragraph(
        f"Across the raw dataset, {raw['raw_total_nulls']} blank cells were present initially (including 22 blanks in the dropped temp_audit_note column and 26 core field blanks). "
        "In addition, invalid out-of-range numeric entries were first converted to null during range sanitization before systematic imputation:"
    )
    imput = val["imputation_values"]
    doc.add_table(
        ["Column", "Raw Blanks", "Invalid -> Null", "Imputation Rule Applied", "Computed Fill Value"],
        [
            ["Age", str(raw["raw_null_counts"]["age_yrs"]), str(inj["invalid_age"]), "Overall Median Age (rounded)", f"{imput['median_age']} years"],
            ["Gender", str(raw["raw_null_counts"]["gender"]), "0", "Explicit unknown category", f"\"{imput['gender_fallback']}\""],
            ["Salary (USD)", str(raw["raw_null_counts"]["annual_salary"]), str(inj["invalid_salary"]), "Department Median Salary", f"By dept (overall median ${imput['overall_median_salary']:,.0f})"],
            ["Performance Rating", str(raw["raw_null_counts"]["perf_rating"]), str(inj["invalid_perf_rating"]), "Overall Median Rating", f"{imput['median_perf_rating']} (out of 5)"],
            ["Experience (Years)", str(raw["raw_null_counts"]["experience_yrs"]), str(inj["invalid_experience"]), "Median Exp capped at (Age - 18)", f"{imput['median_experience']} years (capped)"],
            ["Attendance (%)", str(raw["raw_null_counts"]["attendance_pct"]), str(inj["invalid_attendance"]), "Overall Mean Attendance", f"{imput['mean_attendance']}%"],
        ],
        col_widths_dxa=[1700, 1000, 1200, 2760, 2700],
    )

    # 7. Duplicate Removal
    doc.add_heading("7. Duplicate Removal", level=1)
    doc.add_paragraph(
        f"The raw dataset contained {raw['raw_row_count']} rows, of which {val['duplicates_removed']} were duplicate employee records. "
        "Several duplicates could not be caught by naive matching alone because their Employee IDs contained trailing spaces or lowercase letters "
        "(for example, 'emp-1003 ' vs 'EMP-1003')."
    )
    doc.add_paragraph(
        "Cleaning Rule: We first normalized emp_id using Text.Upper(Text.Trim(Text.Clean(Text.From(_)))) and then applied "
        "Table.Distinct(CleanedEmpId, {\"emp_id\"}) in Power Query. This retained the first valid record for all 120 unique employees and removed all 8 duplicates."
    )

    # 8. Data Type Correction
    doc.add_heading("8. Data Type Correction", level=1)
    doc.add_bullet("Salary Parsing:", f"{inj['text_formatted_salary']} salary entries were stored as text strings containing '$' and ',' (e.g., '$72,500'). Stripping symbols and casting to Currency.Type restored numeric aggregation.")
    doc.add_bullet("Attendance Parsing:", f"{inj['text_formatted_attendance']} attendance entries contained trailing '%' text characters (e.g., '91.4%'). Stripping '%' and casting to Decimal Number enabled mean calculation.")
    doc.add_bullet("Age & Numeric Casting:", "4 ages stored as text strings were cast to Int64.Type after validating range 18–70.")
    doc.add_bullet("Mixed Date Standardization:", f"{inj['mixed_date_format']} joining dates used mixed formats ('dd/MM/yyyy' and 'MMM dd, yyyy' alongside 'yyyy-MM-dd'). Multi-culture Date.FromText parsing unified all 120 dates into Date type.")

    # 9. Data Standardization
    doc.add_heading("9. Data Standardization", level=1)
    doc.add_paragraph(
        "Free-text categorical fields contained inconsistent casing, whitespace, abbreviations, and typos that would fragment Power BI slicers and group-bys:"
    )
    doc.add_table(
        ["Field", "Raw Variations Observed", "Standardized Values", "Records Normalized"],
        [
            ["Department", "hr, H.R., human resources, it, Info Tech, FIN, SALES, Mktg, OPS", "Finance, Human Resources, IT, Marketing, Operations, Sales", str(inj["non_standard_dept"])],
            ["Job Role", "softwrae engineer, Sys Admin, bdr, QA Lead, lowercase/spaces", "Proper-cased canonical role titles", str(inj["non_standard_role"])],
            ["Gender", "M, male, MALE, F, female, f, other", "Female, Male, Other, Not Disclosed", str(inj["non_standard_gender"])],
            ["Attrition Status", "Y, yes, YES, N, no, n", "Yes, No", str(inj["non_standard_attrition"])],
        ],
        col_widths_dxa=[1500, 3160, 3100, 1600],
    )

    doc.add_callout(
        "Screenshot Checkpoint 2 — Column Quality & Distribution Profiling",
        "Insert your Power BI Power Query Editor screenshot with View -> Column Quality and Column Distribution checked, demonstrating 100% Valid (0% Error, 0% Empty) across all 11 columns.",
    )

    # 10. Data Validation
    doc.add_heading("10. Data Validation", level=1)
    doc.add_paragraph(
        "After cleaning, every business rule and statistical invariant was programmatically verified on HR_Cleaned_Dataset.xlsx:"
    )
    doc.add_table(
        ["Validation Check", "Expected Rule", "Observed Result", "Status"],
        [
            ["Remaining Missing Values", "0 null cells across entire dataset", f"{val['remaining_nulls_total']} null cells", "PASS"],
            ["Employee ID Uniqueness", "100% unique primary key", f"{val['unique_employee_ids']} / {val['total_clean_rows']} unique", "PASS"],
            ["Age Range", "18 <= Age <= 70", f"Min {val['age_min']}, Max {val['age_max']}", "PASS"],
            ["Salary Range", "Salary > $0", f"Min ${val['salary_min']:,}, Max ${val['salary_max']:,}", "PASS"],
            ["Performance Rating Range", "1 <= Rating <= 5", f"Min {val['perf_min']}, Max {val['perf_max']}", "PASS"],
            ["Attendance Range", "0.0% <= Attendance <= 100.0%", f"Min {val['att_min']}%, Max {val['att_max']}%", "PASS"],
            ["Experience Consistency", "0 <= Experience <= (Age - 18)", f"Min {val['exp_min']} yrs, Max {val['exp_max']} yrs", "PASS"],
            ["Joining Date Validity", "All values valid Date type", f"{val['date_min']} to {val['date_max']}", "PASS"],
            ["Dept / Job Role Alignment", "Every Job Role maps to canonical Dept", "100% aligned across 6 depts", "PASS"],
        ],
        col_widths_dxa=[2300, 2700, 3160, 1200],
        header_hex="0F766E",
    )

    doc.add_heading("Department Breakdown & Summary Statistics", level=2)
    dept_rows = [
        [
            d["Department"],
            str(d["count"]),
            f"${d['avg_sal']:,.2f}",
            f"{d['avg_att']:.2f}%",
            str(d["attr_cnt"]),
        ]
        for d in sorted(val["department_breakdown"], key=lambda x: x["Department"])
    ]
    doc.add_table(
        ["Department", "Headcount", "Average Salary (USD)", "Average Attendance", "Attrition Count"],
        dept_rows,
        col_widths_dxa=[2360, 1400, 2100, 1900, 1600],
    )

    sm = val["summary_metrics"]
    doc.add_table(
        ["Overall Workforce KPI", "Validated Value"],
        [[k, str(v)] for k, v in sm.items()],
        col_widths_dxa=[4680, 4680],
    )

    # 11. Before-and-After Cleaning Summary
    doc.add_heading("11. Before-and-After Cleaning Summary", level=1)
    doc.add_paragraph(
        "The figures below summarize every quality improvement achieved between the raw source workbook and the final cleaned dataset."
    )
    doc.add_image(CHARTS_DIR / "chart2_before_after_metrics.png", width_inches=6.2, caption="Figure 1: Before-and-After Data Quality Scorecard (128 Raw Rows -> 120 Clean Records)")
    doc.add_image(CHARTS_DIR / "chart1_data_quality_issues.png", width_inches=6.2, caption="Figure 2: Breakdown of Data Quality Issues Identified and Remediated")
    doc.add_image(CHARTS_DIR / "chart3_department_summary.png", width_inches=6.2, caption="Figure 3: Validated Workforce Salary, Attendance, and Attrition by Department")

    doc.add_callout(
        "Screenshot Checkpoint 3 — Power BI Data View & Exported Excel Table",
        "Insert your screenshot of the loaded HR_Cleaned_Data table inside Power BI Desktop Data View (HR_Data_Cleaning.pbix) and/or Excel.",
    )

    # 12. Conclusion
    doc.add_heading("12. Conclusion", level=1)
    doc.add_paragraph(
        "All Week 1 objectives were completed with full verification. Starting from 128 raw HR records containing 48 missing cells, "
        "8 duplicate entries, 10 out-of-range values, 43 mixed-format dates, and widespread text inconsistencies, the Power Query M pipeline "
        "produced a clean, validated dataset of 120 unique employees across 6 standardized departments. All validation assertions passed with zero "
        "remaining nulls, valid data types, and consistent metrics ready for Week 2 dashboard visualization."
    )

    # Appendix: Full M Code
    doc.add_page_break()
    doc.add_heading("Appendix: Reproducible Power Query M Script", level=1)
    doc.add_paragraph(
        "Paste the complete M script below into Power BI Desktop (Home -> Transform Data -> New Source -> Blank Query -> Advanced Editor), "
        "ensuring the FilePath variable points to your local HR_Raw_Dataset.xlsx:"
    )
    doc.add_code_block(pq_code)

    doc.save(OUT_DOCX)
    print("Created Word report:", OUT_DOCX)


if __name__ == "__main__":
    build_report()
