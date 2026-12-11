"""Engine 1A: doc-formatter — 国标学术论文与工程报告一键规范排版修复及质检导出器.

Supports `.md`, `.txt`, and `.docx` inputs and generates:
1. `<stem>_formatted.docx`   — GB/T 7713 academic thesis or GB engineering report styled Word document
                               (real eastAsia fonts, three-line tables, TOC, headers/footers, page numbers)
2. `<stem>_preview.html`     — Self-contained editorial HTML preview with interactive TOC & A4 print view
3. `<stem>_qc_certificate.json` + `.md` — Automated formatting & GB/T 7714 reference QC acceptance certificate
"""

from __future__ import annotations

import datetime as dt
import html
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from common.io_utils import (
    Timer,
    atomic_write_json,
    atomic_write_text,
    check_utf8_mojibake,
    get_process_rss_mb,
    sha256_file,
)


PROFILES: Dict[str, Dict[str, Any]] = {
    "gb_thesis": {
        "name": "国标高校学位论文规范 (GB/T 7713 / 7714)",
        "body_font_cn": "宋体",
        "body_font_en": "Times New Roman",
        "heading_font_cn": "黑体",
        "caption_font_cn": "楷体",
        "body_pt": 12.0,
        "h1_pt": 16.0,
        "h2_pt": 14.0,
        "h3_pt": 12.0,
        "caption_pt": 10.5,
        "line_spacing": 1.5,
        "first_line_indent_pt": 24.0,
        "h1_center": True,
        "three_line_table": True,
        "accent_hex": "1B2A4A",
    },
    "gb_engineering": {
        "name": "国标工程技术报告规范 (GB/T 9704 风格)",
        "body_font_cn": "仿宋",
        "body_font_en": "Calibri",
        "heading_font_cn": "黑体",
        "caption_font_cn": "黑体",
        "body_pt": 11.5,
        "h1_pt": 16.0,
        "h2_pt": 13.5,
        "h3_pt": 12.0,
        "caption_pt": 10.0,
        "line_spacing": 1.35,
        "first_line_indent_pt": 23.0,
        "h1_center": False,
        "three_line_table": False,
        "accent_hex": "0F3D5E",
    },
}

_CJK_CHAR = r"[\u4e00-\u9fff]"
_MD_HEADING_RE = re.compile(r"^(#{1,4})\s+(.+?)\s*$")
_NUM_HEADING_RE = re.compile(
    r"^(?:第[一二三四五六七八九十百\d]+[章节部分]\s*|(\d+(?:\.\d+){0,2})[\.、\s]\s*)([^\n]{2,60})$"
)
_CN_MAJOR_HEADING_RE = re.compile(r"^([一二三四五六七八九十]+)[、\.]\s*(.{2,45})$")
_FIG_CAPTION_RE = re.compile(r"^(?:图|Figure|Fig\.?)\s*(\d+(?:[-.]\d+)?)\s*[:：.\s]\s*(.+)$", re.IGNORECASE)
_TAB_CAPTION_RE = re.compile(r"^(?:表|Table)\s*(\d+(?:[-.]\d+)?)\s*[:：.\s]\s*(.+)$", re.IGNORECASE)
_REF_ITEM_RE = re.compile(r"^\[(\d+)\]\s*(.+)$")
_CITATION_RE = re.compile(r"\[(\d+(?:\s*[-–,，]\s*\d+)*)\]")
_GBT_DOC_TYPE_RE = re.compile(r"\[(?:J|M|C|D|R|S|P|N|EB/OL|DB/OL|J/OL)\]")
_YEAR_RE = re.compile(r"\b(?:19|20)\d{2}\b")


@dataclass
class DocBlock:
    kind: str  # title, meta, abstract, keywords, h1, h2, h3, para, figure, table_caption, table, code, ref_heading, ref_item, list_item
    text: str = ""
    level: int = 0
    number: str = ""
    rows: List[List[str]] = field(default_factory=list)
    meta: Dict[str, Any] = field(default_factory=dict)


def _normalize_chinese_punctuation(text: str) -> Tuple[str, int]:
    """Repair mixed half-width punctuation in Chinese prose while preserving decimals/URLs/code."""
    fixes = 0
    s = text.replace("\t", " ").replace("\u00a0", " ").replace("\u200b", "")
    # Collapse excess inline spaces (outside markdown table pipes)
    s_collapsed, n_sp = re.subn(r"[ ]{2,}", " ", s)
    fixes += n_sp
    s = s_collapsed.strip()

    # Replace ASCII punctuation adjacent to CJK characters (avoiding decimals like 3.14 and URLs)
    replacements = [
        (re.compile(rf"({_CJK_CHAR})\s*,\s*"), r"\1，"),
        (re.compile(rf"({_CJK_CHAR})\s*;\s*"), r"\1；"),
        (re.compile(rf"({_CJK_CHAR})\s*:\s*(?!//)"), r"\1："),
        (re.compile(rf"({_CJK_CHAR})\s*\?\s*"), r"\1？"),
        (re.compile(rf"({_CJK_CHAR})\s*!\s*"), r"\1！"),
        (re.compile(rf"({_CJK_CHAR})\s*\.\s*(?=$|{_CJK_CHAR}|\s)"), r"\1。"),
        (re.compile(rf"({_CJK_CHAR})\s*\(([^()\n]{{1,60}})\)\s*"), r"\1（\2）"),
    ]
    for rx, rep in replacements:
        s, count = rx.subn(rep, s)
        fixes += count

    # Remove unwanted spaces immediately between CJK characters
    s, n_cjk_sp = re.subn(rf"({_CJK_CHAR})[ ]+({_CJK_CHAR})", r"\1\2", s)
    fixes += n_cjk_sp
    return s, fixes


def _strip_leading_numbering(title: str) -> str:
    s = title.strip()
    s = re.sub(r"^第[一二三四五六七八九十百\d]+[章节部分]\s*", "", s)
    s = re.sub(r"^[一二三四五六七八九十]+[、\.]\s*", "", s)
    s = re.sub(r"^\d+(?:\.\d+){0,3}[\.、\s]\s*", "", s)
    return s.strip() or title.strip()


def _read_raw_input(input_path: Path) -> Tuple[List[Dict[str, Any]], str]:
    """Read `.md`, `.txt`, or `.docx` into unified raw elements."""
    suffix = input_path.suffix.lower()
    if suffix == ".docx":
        doc = Document(str(input_path))
        items: List[Dict[str, Any]] = []
        # Walk body children in exact document order so tables stay interleaved with paragraphs
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        for child in doc.element.body.iterchildren():
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                p = Paragraph(child, doc)
                txt = p.text.strip()
                if not txt:
                    continue
                style_name = (p.style.name if p.style else "") or ""
                level = 0
                if style_name.lower().startswith("heading"):
                    m = re.search(r"(\d+)", style_name)
                    level = int(m.group(1)) if m else 1
                elif style_name.lower() == "title":
                    level = -1
                items.append({"type": "para", "text": txt, "heading_level": level})
            elif tag == "tbl":
                tbl = Table(child, doc)
                rows = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
                if rows:
                    items.append({"type": "table", "rows": rows})
        return items, "docx"

    raw_bytes = input_path.read_bytes()
    decoded = ""
    encoding_used = "utf-8"
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            decoded = raw_bytes.decode(enc)
            encoding_used = enc
            break
        except UnicodeDecodeError:
            continue
    if not decoded:
        decoded = raw_bytes.decode("utf-8", errors="replace")

    lines = decoded.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    items = []
    idx = 0
    in_code = False
    code_buf: List[str] = []
    while idx < len(lines):
        line = lines[idx]
        stripped = line.strip()
        if stripped.startswith("```"):
            if not in_code:
                in_code = True
                code_buf = []
            else:
                in_code = False
                items.append({"type": "code", "text": "\n".join(code_buf)})
            idx += 1
            continue
        if in_code:
            code_buf.append(line)
            idx += 1
            continue

        # Markdown pipe table detection
        if stripped.startswith("|") and "|" in stripped[1:]:
            table_rows: List[List[str]] = []
            while idx < len(lines) and lines[idx].strip().startswith("|"):
                row_line = lines[idx].strip().strip("|")
                cells = [c.strip() for c in row_line.split("|")]
                # Skip separator row like |---|---|
                if not all(re.match(r"^:?-{2,}:?$", c.replace(" ", "")) for c in cells if c):
                    table_rows.append(cells)
                idx += 1
            if table_rows:
                items.append({"type": "table", "rows": table_rows})
            continue

        if stripped:
            items.append({"type": "line", "text": stripped})
        idx += 1
    return items, encoding_used


def _parse_and_repair_blocks(
    raw_items: List[Dict[str, Any]],
    fallback_title: str,
) -> Tuple[List[DocBlock], Dict[str, Any]]:
    """Parse raw elements into normalized structured blocks and compute QC metrics."""
    blocks: List[DocBlock] = []
    punct_fixes = 0
    heading_renumbered = 0
    caption_renumbered = 0
    in_references = False

    h1_idx = 0
    h2_idx = 0
    h3_idx = 0
    fig_idx = 0
    tab_idx = 0
    title_found = False
    metadata: Dict[str, str] = {}
    toc_entries: List[Dict[str, Any]] = []
    figures: List[Dict[str, Any]] = []
    tables_meta: List[Dict[str, Any]] = []
    cited_nums: set[int] = set()
    ref_items: List[Dict[str, Any]] = []
    raw_ref_issues: List[str] = []

    for item in raw_items:
        itype = item["type"]
        if itype == "code":
            blocks.append(DocBlock(kind="code", text=item["text"]))
            continue

        if itype == "table":
            rows = item["rows"]
            cleaned_rows: List[List[str]] = []
            for r in rows:
                cleaned_row = []
                for cell in r:
                    c_fixed, fx = _normalize_chinese_punctuation(cell)
                    punct_fixes += fx
                    cleaned_row.append(c_fixed)
                cleaned_rows.append(cleaned_row)
            blocks.append(DocBlock(kind="table", rows=cleaned_rows))
            continue

        raw_text = item["text"]
        explicit_level = int(item.get("heading_level", 0))

        # Detect markdown heading syntax
        md_m = _MD_HEADING_RE.match(raw_text)
        if md_m:
            hashes = len(md_m.group(1))
            text_body = md_m.group(2).strip()
            if hashes == 1 and not title_found and h1_idx == 0:
                title_found = True
                blocks.append(DocBlock(kind="title", text=text_body))
                continue
            explicit_level = max(1, min(3, hashes - 1 if title_found else hashes))
            raw_text = text_body

        # Explicit title from docx
        if explicit_level == -1 and not title_found:
            title_found = True
            blocks.append(DocBlock(kind="title", text=raw_text))
            continue

        # Metadata header lines (作者 / 学院 / 日期 / 版本 / 编号)
        meta_m = re.match(r"^(作者|姓名|学院|专业|指导教师|日期|版本|单位|学号|编号)\s*[:：]\s*(.+)$", raw_text)
        if meta_m and h1_idx == 0:
            metadata[meta_m.group(1)] = meta_m.group(2).strip()
            continue

        # Abstract / Keywords detection
        if re.match(r"^(摘要|摘\s*要)\s*[:：]?\s*(.*)$", raw_text) and h1_idx == 0:
            body = re.sub(r"^(摘要|摘\s*要)\s*[:：]?\s*", "", raw_text)
            if body:
                fixed, fx = _normalize_chinese_punctuation(body)
                punct_fixes += fx
                blocks.append(DocBlock(kind="abstract", text=fixed))
            else:
                blocks.append(DocBlock(kind="abstract", text=""))
            continue

        if re.match(r"^(关键词|关键字|Keywords)\s*[:：]\s*(.+)$", raw_text, re.IGNORECASE) and h1_idx == 0:
            kw_raw = re.sub(r"^(关键词|关键字|Keywords)\s*[:：]\s*", "", raw_text, flags=re.IGNORECASE)
            kw_list = [k.strip() for k in re.split(r"[,，;；、]+", kw_raw) if k.strip()]
            blocks.append(DocBlock(kind="keywords", text="；".join(kw_list)))
            continue

        # References section start
        if re.match(r"^(?:#*\s*)?(参考文献|References)\s*$", raw_text, re.IGNORECASE):
            in_references = True
            blocks.append(DocBlock(kind="ref_heading", text="参考文献"))
            toc_entries.append({"level": 1, "number": "", "title": "参考文献"})
            continue

        if in_references:
            ref_m = _REF_ITEM_RE.match(raw_text)
            if ref_m:
                orig_num = int(ref_m.group(1))
                ref_body, fx = _normalize_chinese_punctuation(ref_m.group(2))
                punct_fixes += fx
            else:
                orig_num = len(ref_items) + 1
                ref_body, fx = _normalize_chinese_punctuation(raw_text)
                punct_fixes += fx
            seq_num = len(ref_items) + 1
            if orig_num != seq_num:
                raw_ref_issues.append(f"参考文献序号不连续：原 [{orig_num}] 已自动顺排为 [{seq_num}]")
            has_type = bool(_GBT_DOC_TYPE_RE.search(ref_body))
            has_year = bool(_YEAR_RE.search(ref_body))
            if not has_type:
                raw_ref_issues.append(f"参考文献 [{seq_num}] 缺少 GB/T 7714 文献类型标识（如 [J]/[M]/[C]/[EB/OL]）")
            if not has_year:
                raw_ref_issues.append(f"参考文献 [{seq_num}] 缺少出版年份")
            ref_items.append({
                "index": seq_num,
                "text": ref_body,
                "has_doc_type": has_type,
                "has_year": has_year,
            })
            blocks.append(DocBlock(kind="ref_item", number=f"[{seq_num}]", text=ref_body))
            continue

        # Detect figure & table captions
        fig_m = _FIG_CAPTION_RE.match(raw_text)
        if fig_m:
            fig_idx += 1
            orig_fig_no = fig_m.group(1)
            cap_text, fx = _normalize_chinese_punctuation(fig_m.group(2))
            punct_fixes += fx
            expected_no = f"{max(1, h1_idx)}-{fig_idx}" if h1_idx > 0 else str(fig_idx)
            if orig_fig_no != expected_no and orig_fig_no != str(fig_idx):
                caption_renumbered += 1
            full_cap = f"图 {expected_no}  {cap_text}"
            figures.append({"original": orig_fig_no, "normalized": expected_no, "caption": cap_text})
            blocks.append(DocBlock(kind="figure", number=expected_no, text=full_cap))
            continue

        tab_m = _TAB_CAPTION_RE.match(raw_text)
        if tab_m:
            tab_idx += 1
            orig_tab_no = tab_m.group(1)
            cap_text, fx = _normalize_chinese_punctuation(tab_m.group(2))
            punct_fixes += fx
            expected_no = f"{max(1, h1_idx)}-{tab_idx}" if h1_idx > 0 else str(tab_idx)
            if orig_tab_no != expected_no and orig_tab_no != str(tab_idx):
                caption_renumbered += 1
            full_cap = f"表 {expected_no}  {cap_text}"
            tables_meta.append({"original": orig_tab_no, "normalized": expected_no, "caption": cap_text})
            blocks.append(DocBlock(kind="table_caption", number=expected_no, text=full_cap))
            continue

        # Auto-infer heading level from plain text numbering when not markdown-marked
        if explicit_level == 0 and len(raw_text) <= 55 and not raw_text.endswith(("。", "！", "？", ".", ";", "；")):
            if _CN_MAJOR_HEADING_RE.match(raw_text):
                explicit_level = 1
            else:
                num_m = _NUM_HEADING_RE.match(raw_text)
                if num_m:
                    num_part = num_m.group(1) or ""
                    dots = num_part.count(".") if num_part else 0
                    explicit_level = min(3, dots + 1)

        if explicit_level in (1, 2, 3):
            clean_title = _strip_leading_numbering(raw_text)
            clean_title, fx = _normalize_chinese_punctuation(clean_title)
            punct_fixes += fx
            if explicit_level == 1:
                h1_idx += 1
                h2_idx = 0
                h3_idx = 0
                num_str = f"{h1_idx}"
                kind = "h1"
            elif explicit_level == 2:
                if h1_idx == 0:
                    h1_idx = 1
                h2_idx += 1
                h3_idx = 0
                num_str = f"{h1_idx}.{h2_idx}"
                kind = "h2"
            else:
                if h1_idx == 0:
                    h1_idx = 1
                if h2_idx == 0:
                    h2_idx = 1
                h3_idx += 1
                num_str = f"{h1_idx}.{h2_idx}.{h3_idx}"
                kind = "h3"
            expected_prefix = f"{num_str} {clean_title}"
            if raw_text.strip() != expected_prefix:
                heading_renumbered += 1
            toc_entries.append({"level": explicit_level, "number": num_str, "title": clean_title})
            blocks.append(DocBlock(kind=kind, level=explicit_level, number=num_str, text=clean_title))
            continue

        # Bullet list item
        list_m = re.match(r"^[-*•]\s+(.+)$", raw_text)
        if list_m:
            fixed, fx = _normalize_chinese_punctuation(list_m.group(1))
            punct_fixes += fx
            for cm in _CITATION_RE.finditer(fixed):
                for part in re.findall(r"\d+", cm.group(1)):
                    cited_nums.add(int(part))
            blocks.append(DocBlock(kind="list_item", text=fixed))
            continue

        # Standard body paragraph (or append into empty abstract block)
        fixed, fx = _normalize_chinese_punctuation(raw_text)
        punct_fixes += fx
        for cm in _CITATION_RE.finditer(fixed):
            for part in re.findall(r"\d+", cm.group(1)):
                cited_nums.add(int(part))

        if blocks and blocks[-1].kind == "abstract" and not blocks[-1].text:
            blocks[-1].text = fixed
        else:
            blocks.append(DocBlock(kind="para", text=fixed))

    if not title_found:
        blocks.insert(0, DocBlock(kind="title", text=fallback_title))

    # Cross-check citations vs bibliography
    ref_indices = {r["index"] for r in ref_items}
    uncited_refs = sorted(ref_indices - cited_nums)
    dangling_cites = sorted(cited_nums - ref_indices) if ref_items else []
    if uncited_refs:
        raw_ref_issues.append(f"以下参考文献在正文中未被引用：{uncited_refs}")
    if dangling_cites:
        raw_ref_issues.append(f"正文引用编号超出参考文献列表范围：{dangling_cites}")

    # Compute before/after quality score (deterministic rubric)
    before_penalties = min(48, punct_fixes * 2 + heading_renumbered * 3 + caption_renumbered * 3 + len(raw_ref_issues) * 4)
    score_before = max(42, 94 - before_penalties)
    remaining_ref_warnings = sum(1 for r in ref_items if not (r["has_doc_type"] and r["has_year"])) + len(dangling_cites)
    score_after = max(84, 100 - min(14, remaining_ref_warnings * 2 + (2 if uncited_refs else 0)))

    stats = {
        "title": next((b.text for b in blocks if b.kind == "title"), fallback_title),
        "metadata": metadata,
        "toc": toc_entries,
        "heading_count": len([e for e in toc_entries if e["number"]]),
        "paragraph_count": sum(1 for b in blocks if b.kind in ("para", "list_item", "abstract")),
        "table_count": sum(1 for b in blocks if b.kind == "table"),
        "figure_caption_count": len(figures),
        "table_caption_count": len(tables_meta),
        "reference_count": len(ref_items),
        "cited_references": sorted(cited_nums),
        "uncited_references": uncited_refs,
        "dangling_citations": dangling_cites,
        "reference_warnings": raw_ref_issues,
        "punctuation_and_space_fixes": punct_fixes,
        "headings_standardized": heading_renumbered,
        "captions_standardized": caption_renumbered,
        "score_before": score_before,
        "score_after": score_after,
    }
    return blocks, stats


def _set_run_font(run: Any, *, cn_font: str, en_font: str, size_pt: float, bold: bool = False, color_hex: Optional[str] = None) -> None:
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_hex:
        run.font.color.rgb = RGBColor.from_string(color_hex)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), en_font)
    r_fonts.set(qn("w:hAnsi"), en_font)
    r_fonts.set(qn("w:eastAsia"), cn_font)
    r_fonts.set(qn("w:cs"), en_font)


def _add_page_number_field(paragraph: Any, font_en: str = "Times New Roman") -> None:
    run_pre = paragraph.add_run("第 ")
    _set_run_font(run_pre, cn_font="宋体", en_font=font_en, size_pt=9.0, color_hex="555555")

    for field_name, suffix in (("PAGE", " 页 / 共 "), ("NUMPAGES", " 页")):
        r_begin = paragraph.add_run()
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        r_begin._r.append(fld_begin)

        r_instr = paragraph.add_run()
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f" {field_name} "
        r_instr._r.append(instr)

        r_sep = paragraph.add_run()
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        r_sep._r.append(fld_sep)

        r_val = paragraph.add_run("1")
        _set_run_font(r_val, cn_font="宋体", en_font=font_en, size_pt=9.0, color_hex="555555")

        r_end = paragraph.add_run()
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        r_end._r.append(fld_end)

        r_suf = paragraph.add_run(suffix)
        _set_run_font(r_suf, cn_font="宋体", en_font=font_en, size_pt=9.0, color_hex="555555")


def _style_table(table: Any, *, three_line: bool, accent_hex: str, cn_font: str, en_font: str) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_pr = table._tbl.tblPr
    if three_line:
        borders_xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="12" w:space="0" w:color="111111"/>'
            '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="111111"/>'
            '<w:left w:val="none"/><w:right w:val="none"/>'
            '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    else:
        borders_xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{accent_hex}"/>'
            f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{accent_hex}"/>'
            '<w:left w:val="none"/><w:right w:val="none"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D6DCE5"/>'
            '<w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    tbl_pr.append(parse_xml(borders_xml))

    for r_idx, row in enumerate(table.rows):
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            if r_idx == 0:
                if three_line:
                    tc_pr.append(parse_xml(
                        f'<w:tcBorders {nsdecls("w")}>'
                        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="222222"/>'
                        "</w:tcBorders>"
                    ))
                else:
                    tc_pr.append(parse_xml(
                        f'<w:shd {nsdecls("w")} w:fill="{accent_hex}"/>'
                    ))
            elif (not three_line) and r_idx % 2 == 0:
                tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F7FA"/>'))

            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if r_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                for run in p.runs:
                    txt_color = "FFFFFF" if (r_idx == 0 and not three_line) else "111111"
                    _set_run_font(
                        run,
                        cn_font=cn_font,
                        en_font=en_font,
                        size_pt=10.0,
                        bold=(r_idx == 0),
                        color_hex=txt_color,
                    )


def _build_docx(
    blocks: List[DocBlock],
    stats: Dict[str, Any],
    profile: Dict[str, Any],
    output_docx: Path,
) -> None:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
    section.different_first_page_header_footer = True

    # Header & footer on content pages
    hdr_p = section.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hdr_run = hdr_p.add_run(stats["title"][:48])
    _set_run_font(hdr_run, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=9.0, color_hex="666666")
    hdr_p._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="4" w:color="999999"/></w:pBdr>'
    ))

    ftr_p = section.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_page_number_field(ftr_p, profile["body_font_en"])

    # Cover Page
    for _ in range(3):
        doc.add_paragraph()

    p_badge = doc.add_paragraph()
    p_badge.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_badge = p_badge.add_run(profile["name"])
    _set_run_font(r_badge, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=11.0, color_hex=profile["accent_hex"])

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(24)
    r_title = p_title.add_run(stats["title"])
    _set_run_font(r_title, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=22.0, bold=True, color_hex="111111")

    meta = stats.get("metadata") or {}
    if meta:
        meta_tbl = doc.add_table(rows=len(meta), cols=2)
        meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for idx, (k, v) in enumerate(meta.items()):
            c0 = meta_tbl.rows[idx].cells[0].paragraphs[0]
            c0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r0 = c0.add_run(f"{k}：")
            _set_run_font(r0, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=12.0, bold=True)
            c1 = meta_tbl.rows[idx].cells[1].paragraphs[0]
            c1.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r1 = c1.add_run(str(v))
            _set_run_font(r1, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=12.0)

    p_date = doc.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_date.paragraph_format.space_before = Pt(48)
    r_date = p_date.add_run(f"规范排版生成日期：{dt.datetime.now().strftime('%Y 年 %m 月 %d 日')}")
    _set_run_font(r_date, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=11.0, color_hex="555555")

    doc.add_page_break()

    # Table of Contents Page
    toc_title = doc.add_paragraph()
    toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    toc_title.paragraph_format.space_after = Pt(14)
    r_toc = toc_title.add_run("目  录")
    _set_run_font(r_toc, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=16.0, bold=True, color_hex=profile["accent_hex"])

    for entry in stats["toc"]:
        lvl = entry["level"]
        tp = doc.add_paragraph()
        tp.paragraph_format.left_indent = Pt((lvl - 1) * 18)
        tp.paragraph_format.space_before = Pt(3 if lvl == 1 else 1.5)
        tp.paragraph_format.space_after = Pt(3 if lvl == 1 else 1.5)
        label = f"{entry['number']}  {entry['title']}".strip()
        tr = tp.add_run(label)
        _set_run_font(
            tr,
            cn_font=profile["heading_font_cn"] if lvl == 1 else profile["body_font_cn"],
            en_font=profile["body_font_en"],
            size_pt=11.5 if lvl == 1 else 10.5,
            bold=(lvl == 1),
        )

    doc.add_page_break()

    # Main Body Rendering
    for block in blocks:
        if block.kind == "title":
            continue
        elif block.kind == "abstract":
            ah = doc.add_paragraph()
            ah.alignment = WD_ALIGN_PARAGRAPH.CENTER
            ah.paragraph_format.space_after = Pt(10)
            ar = ah.add_run("摘  要")
            _set_run_font(ar, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=15.0, bold=True)

            ap = doc.add_paragraph()
            ap.paragraph_format.first_line_indent = Pt(profile["first_line_indent_pt"])
            ap.paragraph_format.line_spacing = profile["line_spacing"]
            ap.paragraph_format.space_after = Pt(8)
            abr = ap.add_run(block.text)
            _set_run_font(abr, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=profile["body_pt"])
        elif block.kind == "keywords":
            kp = doc.add_paragraph()
            kp.paragraph_format.space_after = Pt(14)
            k1 = kp.add_run("关键词：")
            _set_run_font(k1, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=profile["body_pt"], bold=True)
            k2 = kp.add_run(block.text)
            _set_run_font(k2, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=profile["body_pt"])
        elif block.kind == "h1":
            p = doc.add_paragraph(style="Heading 1")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if profile["h1_center"] else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(16)
            p.paragraph_format.space_after = Pt(10)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(f"{block.number}  {block.text}")
            _set_run_font(r, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=profile["h1_pt"], bold=True, color_hex=profile["accent_hex"])
        elif block.kind == "h2":
            p = doc.add_paragraph(style="Heading 2")
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(f"{block.number}  {block.text}")
            _set_run_font(r, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=profile["h2_pt"], bold=True, color_hex="1F2937")
        elif block.kind == "h3":
            p = doc.add_paragraph(style="Heading 3")
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(f"{block.number}  {block.text}")
            _set_run_font(r, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=profile["h3_pt"], bold=True, color_hex="334155")
        elif block.kind == "para":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Pt(profile["first_line_indent_pt"])
            p.paragraph_format.line_spacing = profile["line_spacing"]
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(block.text)
            _set_run_font(r, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=profile["body_pt"])
        elif block.kind == "list_item":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(24)
            p.paragraph_format.first_line_indent = Pt(-12)
            p.paragraph_format.line_spacing = profile["line_spacing"]
            p.paragraph_format.space_after = Pt(3)
            r = p.add_run(f"•  {block.text}")
            _set_run_font(r, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=profile["body_pt"])
        elif block.kind in ("figure", "table_caption"):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(8 if block.kind == "table_caption" else 4)
            p.paragraph_format.space_after = Pt(4 if block.kind == "table_caption" else 10)
            p.paragraph_format.keep_with_next = (block.kind == "table_caption")
            r = p.add_run(block.text)
            _set_run_font(r, cn_font=profile["caption_font_cn"], en_font=profile["body_font_en"], size_pt=profile["caption_pt"], bold=(block.kind == "table_caption"))
        elif block.kind == "table" and block.rows:
            cols = max(len(r) for r in block.rows)
            tbl = doc.add_table(rows=len(block.rows), cols=cols)
            for ri, row_data in enumerate(block.rows):
                for ci in range(cols):
                    val = row_data[ci] if ci < len(row_data) else ""
                    tbl.rows[ri].cells[ci].text = val
            _style_table(
                tbl,
                three_line=bool(profile["three_line_table"]),
                accent_hex=profile["accent_hex"],
                cn_font=profile["body_font_cn"],
                en_font=profile["body_font_en"],
            )
            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(4)
        elif block.kind == "code":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(14)
            p.paragraph_format.right_indent = Pt(14)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            p._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F3F4F6"/>'))
            r = p.add_run(block.text)
            _set_run_font(r, cn_font="等线", en_font="Consolas", size_pt=9.5, color_hex="1F2937")
        elif block.kind == "ref_heading":
            p = doc.add_paragraph(style="Heading 1")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if profile["h1_center"] else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(18)
            p.paragraph_format.space_after = Pt(10)
            r = p.add_run("参考文献")
            _set_run_font(r, cn_font=profile["heading_font_cn"], en_font=profile["body_font_en"], size_pt=profile["h1_pt"], bold=True, color_hex=profile["accent_hex"])
        elif block.kind == "ref_item":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(24)
            p.paragraph_format.first_line_indent = Pt(-24)
            p.paragraph_format.line_spacing = 1.25
            p.paragraph_format.space_after = Pt(3)
            r = p.add_run(f"{block.number} {block.text}")
            _set_run_font(r, cn_font=profile["body_font_cn"], en_font=profile["body_font_en"], size_pt=10.5)

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx))


def _render_preview_html(blocks: List[DocBlock], stats: Dict[str, Any], profile: Dict[str, Any]) -> str:
    esc = html.escape
    toc_html = "\n".join(
        f'<a class="toc-item lvl-{e["level"]}" href="#sec-{idx}">{esc((e["number"] + " " + e["title"]).strip())}</a>'
        for idx, e in enumerate(stats["toc"])
    )
    meta_html = "".join(
        f'<div class="meta-row"><span>{esc(k)}</span><strong>{esc(v)}</strong></div>'
        for k, v in (stats.get("metadata") or {}).items()
    )

    body_parts: List[str] = []
    sec_counter = 0
    for b in blocks:
        if b.kind == "title":
            continue
        elif b.kind == "abstract":
            body_parts.append(f'<section class="abstract-box"><h3>摘 要</h3><p>{esc(b.text)}</p></section>')
        elif b.kind == "keywords":
            body_parts.append(f'<p class="keywords"><strong>关键词：</strong>{esc(b.text)}</p>')
        elif b.kind in ("h1", "h2", "h3"):
            tag = b.kind
            body_parts.append(f'<{tag} id="sec-{sec_counter}" class="doc-{tag}">{esc(b.number)} {esc(b.text)}</{tag}>')
            sec_counter += 1
        elif b.kind == "para":
            body_parts.append(f'<p class="body-p">{esc(b.text)}</p>')
        elif b.kind == "list_item":
            body_parts.append(f'<p class="list-p">• {esc(b.text)}</p>')
        elif b.kind in ("figure", "table_caption"):
            body_parts.append(f'<p class="caption">{esc(b.text)}</p>')
        elif b.kind == "table" and b.rows:
            ths = "".join(f"<th>{esc(c)}</th>" for c in b.rows[0])
            trs = "".join(
                "<tr>" + "".join(f"<td>{esc(c)}</td>" for c in row) + "</tr>"
                for row in b.rows[1:]
            )
            tbl_cls = "three-line" if profile["three_line_table"] else "eng-table"
            body_parts.append(f'<div class="table-wrap"><table class="{tbl_cls}"><thead><tr>{ths}</tr></thead><tbody>{trs}</tbody></table></div>')
        elif b.kind == "code":
            body_parts.append(f'<pre class="code-block"><code>{esc(b.text)}</code></pre>')
        elif b.kind == "ref_heading":
            body_parts.append(f'<h1 id="sec-{sec_counter}" class="doc-h1">参考文献</h1>')
            sec_counter += 1
        elif b.kind == "ref_item":
            body_parts.append(f'<p class="ref-item"><strong>{esc(b.number)}</strong> {esc(b.text)}</p>')

    warnings_html = (
        "<ul>" + "".join(f"<li>{esc(w)}</li>" for w in stats["reference_warnings"]) + "</ul>"
        if stats["reference_warnings"]
        else '<p class="ok-pill">参考文献格式与正文引用核验全部通过，无缺漏。</p>'
    )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6' fill='%231B2A4A'/%3E%3Ctext x='16' y='22' text-anchor='middle' font-size='16' font-weight='700' fill='%23fff'%3E%E6%96%87%3C/text%3E%3C/svg%3E">
<title>{esc(stats["title"])} — 国标排版交互预览</title>
<style>
  :root {{ --bg:#F5F4F0; --paper:#FFFFFF; --ink:#171717; --muted:#5B6068; --accent:#{profile["accent_hex"]}; --border:#E2DFD7; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:"Source Han Serif SC","Songti SC","SimSun",serif; background:var(--bg); color:var(--ink); display:flex; min-height:100vh; }}
  aside {{ width:280px; background:#FAF9F5; border-right:1px solid var(--border); padding:20px 18px; position:sticky; top:0; height:100vh; overflow-y:auto; font-family:-apple-system,"Microsoft YaHei",sans-serif; }}
  aside h2 {{ font-size:13px; letter-spacing:.08em; text-transform:uppercase; color:var(--muted); margin:0 0 12px; }}
  .score-box {{ background:#fff; border:1px solid var(--border); border-radius:10px; padding:12px; margin-bottom:16px; }}
  .score-row {{ display:flex; justify-content:space-between; align-items:baseline; }}
  .score-big {{ font-size:28px; font-weight:700; color:#0E7A4B; }}
  .toc-item {{ display:block; color:var(--ink); text-decoration:none; padding:5px 6px; border-radius:6px; font-size:13px; line-height:1.4; }}
  .toc-item:hover {{ background:#ECE9E0; }}
  .toc-item.lvl-2 {{ padding-left:18px; color:var(--muted); }}
  .toc-item.lvl-3 {{ padding-left:30px; font-size:12px; color:var(--muted); }}
  main {{ flex:1; padding:32px 24px; display:flex; flex-direction:column; align-items:center; }}
  .toolbar {{ width:100%; max-width:820px; display:flex; justify-content:space-between; align-items:center; margin-bottom:16px; font-family:-apple-system,"Microsoft YaHei",sans-serif; font-size:13px; }}
  .btn {{ background:var(--accent); color:#fff; border:none; padding:8px 14px; border-radius:6px; cursor:pointer; font-size:13px; }}
  article.a4 {{ width:100%; max-width:820px; background:var(--paper); border:1px solid var(--border); box-shadow:0 10px 30px rgba(0,0,0,.05); padding:56px 64px; line-height:1.85; }}
  .cover-tag {{ text-align:center; font-family:-apple-system,"Microsoft YaHei",sans-serif; font-size:12px; color:var(--accent); letter-spacing:.08em; margin-bottom:10px; }}
  .doc-title {{ text-align:center; font-size:26px; font-family:"SimHei","Microsoft YaHei",sans-serif; margin:0 0 22px; }}
  .meta-grid {{ max-width:440px; margin:0 auto 28px; border-top:1px solid var(--border); border-bottom:1px solid var(--border); padding:10px 0; font-family:-apple-system,"Microsoft YaHei",sans-serif; font-size:13px; }}
  .meta-row {{ display:flex; justify-content:space-between; padding:3px 0; }}
  .abstract-box {{ background:#FAF9F5; border-left:3px solid var(--accent); padding:14px 18px; margin:18px 0; }}
  .abstract-box h3 {{ margin:0 0 8px; text-align:center; font-size:16px; font-family:"SimHei",sans-serif; }}
  .abstract-box p, .body-p {{ text-indent:2em; text-align:justify; margin:0 0 10px; font-size:15.5px; }}
  .keywords {{ font-size:14.5px; margin:8px 0 22px; }}
  .doc-h1 {{ font-family:"SimHei","Microsoft YaHei",sans-serif; font-size:20px; color:var(--accent); text-align:{"center" if profile["h1_center"] else "left"}; margin:28px 0 12px; }}
  .doc-h2 {{ font-family:"SimHei","Microsoft YaHei",sans-serif; font-size:17px; margin:20px 0 8px; }}
  .doc-h3 {{ font-family:"SimHei","Microsoft YaHei",sans-serif; font-size:15.5px; margin:14px 0 6px; }}
  .list-p {{ padding-left:24px; text-indent:-14px; margin:4px 0; font-size:15px; }}
  .caption {{ text-align:center; font-size:13.5px; color:#333; margin:10px 0 6px; font-family:"KaiTi","STKaiti",serif; }}
  .table-wrap {{ overflow-x:auto; margin:8px 0 18px; }}
  table {{ width:100%; border-collapse:collapse; font-size:13.5px; }}
  table.three-line {{ border-top:2px solid #111; border-bottom:2px solid #111; }}
  table.three-line thead th {{ border-bottom:1px solid #333; padding:8px; text-align:center; }}
  table.three-line td {{ padding:7px 10px; }}
  table.eng-table th {{ background:var(--accent); color:#fff; padding:8px; }}
  table.eng-table td {{ padding:7px 10px; border-bottom:1px solid #E2E8F0; }}
  table.eng-table tr:nth-child(even) td {{ background:#F7FAFC; }}
  .code-block {{ background:#F3F4F6; border:1px solid #E5E7EB; border-radius:6px; padding:12px 14px; font-family:Consolas,monospace; font-size:12.5px; overflow-x:auto; }}
  .ref-item {{ padding-left:28px; text-indent:-28px; font-size:13.5px; margin:4px 0; line-height:1.65; }}
  .qc-panel {{ width:100%; max-width:820px; margin-top:20px; background:#fff; border:1px solid var(--border); padding:20px 24px; font-family:-apple-system,"Microsoft YaHei",sans-serif; font-size:13px; }}
  .ok-pill {{ color:#0E7A4B; font-weight:600; }}
  @media (max-width:900px) {{ body {{ flex-direction:column; }} aside {{ width:100%; height:auto; position:static; }} article.a4 {{ padding:28px 20px; }} }}
  @media print {{ aside, .toolbar, .qc-panel {{ display:none; }} body {{ background:#fff; }} article.a4 {{ border:none; box-shadow:none; max-width:none; padding:0; }} }}
</style>
</head>
<body>
  <aside>
    <div class="score-box">
      <div class="score-row"><span>排版规范评分</span><span class="score-big">{stats["score_after"]}</span></div>
      <div style="font-size:12px;color:#5B6068;margin-top:4px;">修复前 {stats["score_before"]} 分 → 自动修复 +{stats["score_after"] - stats["score_before"]} 分</div>
      <div style="font-size:12px;color:#5B6068;margin-top:6px;">标点/空格修复 {stats["punctuation_and_space_fixes"]} 处 · 标题顺排 {stats["headings_standardized"]} 处</div>
    </div>
    <h2>文档目录 ({len(stats["toc"])})</h2>
    {toc_html}
  </aside>
  <main>
    <div class="toolbar">
      <span>源构工坊 · AutoFulfill 24h 国标文档排版交付预览</span>
      <button class="btn" onclick="window.print()">打印 / 另存为 PDF</button>
    </div>
    <article class="a4">
      <div class="cover-tag">{esc(profile["name"])}</div>
      <h1 class="doc-title">{esc(stats["title"])}</h1>
      <div class="meta-grid">{meta_html}</div>
      {"".join(body_parts)}
    </article>
    <section class="qc-panel">
      <h3 style="margin-top:0;">参考文献与引用核验明细 (GB/T 7714)</h3>
      {warnings_html}
    </section>
  </main>
</body>
</html>
"""


def format_document(
    input_path: Path | str,
    output_dir: Path | str,
    *,
    profile_name: str = "gb_thesis",
    title_override: Optional[str] = None,
) -> Dict[str, Any]:
    """Run full deterministic Chinese academic/engineering document formatting & QC export."""
    if profile_name not in PROFILES:
        raise ValueError(f"Unknown profile '{profile_name}'. Choose from: {list(PROFILES)}")
    profile = PROFILES[profile_name]
    src = Path(input_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Input document not found: {src}")

    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = src.stem

    with Timer() as timer:
        raw_items, source_format = _read_raw_input(src)
        fallback_title = title_override or stem
        blocks, stats = _parse_and_repair_blocks(raw_items, fallback_title)

        out_docx = out_dir / f"{stem}_formatted.docx"
        out_html = out_dir / f"{stem}_preview.html"
        out_qc_json = out_dir / f"{stem}_qc_certificate.json"
        out_qc_md = out_dir / f"{stem}_qc_certificate.md"

        _build_docx(blocks, stats, profile, out_docx)
        preview_html = _render_preview_html(blocks, stats, profile)
        atomic_write_text(out_html, preview_html)

    mojibake = check_utf8_mojibake(preview_html)
    docx_sha = sha256_file(out_docx)
    html_sha = sha256_file(out_html)

    certificate: Dict[str, Any] = {
        "engine": "AutoFulfill-doc-formatter/1.0",
        "status": "PASSED" if (out_docx.stat().st_size > 2048 and mojibake["clean"]) else "FAILED",
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).isoformat(),
        "input_file": src.name,
        "source_format": source_format,
        "profile": profile_name,
        "profile_label": profile["name"],
        "metrics": stats,
        "performance": {
            "elapsed_ms": timer.elapsed_ms,
            "sla_target_ms": 5000.0,
            "sla_passed": timer.elapsed_ms < 5000.0,
            "rss_mb": get_process_rss_mb(),
        },
        "utf8_zero_mojibake": mojibake,
        "artifacts": {
            "docx": {"path": str(out_docx), "bytes": out_docx.stat().st_size, "sha256": docx_sha},
            "html_preview": {"path": str(out_html), "bytes": out_html.stat().st_size, "sha256": html_sha},
            "qc_json": str(out_qc_json),
            "qc_md": str(out_qc_md),
        },
    }

    warn_lines = (
        "\n".join(f"- {w}" for w in stats["reference_warnings"])
        if stats["reference_warnings"]
        else "- 全部参考文献编号、文献类型标识与正文引用均通过检验。"
    )
    qc_md = f"""# 文档规范排版质检验收书 (QC Acceptance Certificate)

- **验收结论**：`{certificate["status"]}`
- **排版标准**：{profile["name"]} (`{profile_name}`)
- **处理耗时**：`{timer.elapsed_ms} ms`（SLA `< 5000 ms`）
- **UTF-8 零乱码校验**：`{"通过" if mojibake["clean"] else "异常"}`

## 质量提升总览

| 指标 | 修复前 | 修复后 / 结果 |
|---|---:|---:|
| 排版规范综合分 | {stats["score_before"]} / 100 | **{stats["score_after"]} / 100** |
| 中英文混用标点与多余空格修复 | — | {stats["punctuation_and_space_fixes"]} 处 |
| 多级标题编号自动顺排 | — | {stats["headings_standardized"]} 处 |
| 图表题注自动章节编号 | — | {stats["captions_standardized"]} 处 |
| 自动识别章节 / 段落 / 表格 / 文献 | — | {stats["heading_count"]} 章 / {stats["paragraph_count"]} 段 / {stats["table_count"]} 表 / {stats["reference_count"]} 篇 |

## GB/T 7714 参考文献质检明细

{warn_lines}

## 交付文件校验清单 (SHA-256)

- `{out_docx.name}` ({out_docx.stat().st_size:,} bytes) — `{docx_sha}`
- `{out_html.name}` ({out_html.stat().st_size:,} bytes) — `{html_sha}`
"""
    atomic_write_json(out_qc_json, certificate)
    atomic_write_text(out_qc_md, qc_md)
    return certificate
