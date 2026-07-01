"""
Document generator for RedDoc2 — 《学习参考资料》.

Opens the reference .docx template, preserves all formatting, and replaces
variable content: cover info, TOC (inside SDT), articles grouped by category
with section breaks, footnotes, and last-page metadata.

Formatting is matched by extracting reference rPr/pPr XML fragments from
the template's own paragraphs and cloning them for new content.

Template structure (body children):
  Children 0-50: bookmarkStart elements
  P0 (child 51): "学习参考资料"          (Heading 2, 华文中宋 26pt, CENTER)
  P1 (child 52): "2025年第12期…"         (Normal, bold, CENTER)
  P2 (child 53): (empty)                 (Normal)
  P3 (child 54): "党委宣传部 编印 日期"   (Normal, 14pt bold)
  P4 (child 55): "———————…"              (Normal, divider line)
  P5 (child 56): "文化强国建设"           (Normal, CENTER, 18pt thematic title)
  P6 (child 57): abstract paragraph 1    (A-正文)
  P7 (child 58): abstract paragraph 2    (A-正文)
  P8 (child 59): (empty)                 (Normal)
  P9 (child 60): (empty) [SECTION BREAK] (Normal)
  SDT (child 61): TOC in Structured Document Tag
    SDT-P0: "目  录"                     (style 11, 微软雅黑 18pt, CENTER)
    SDT-P1: category header              (style 11, 华文行楷 15pt, CENTER)
    SDT-P2+: TOC entries                 (style 11, HYPERLINK, dot-leader tab)
    ...
  P10+ (child 62+): Article content
    Titles: style "1111" (黑体, CENTER, multi-line)
    Body:   style "A-正文" (宋体, JUSTIFY, indent 2chars)
  ...
  Last section break paragraph
  Empty paragraphs + table (审核/编辑/网址/电话)
"""
import copy
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import lxml.etree as etree

from collection import Collection, CategoryGroup
from scrapers.base import Article

TEMPLATE_PATH = Path(__file__).parent / "template.docx"

TOC_TAB_POS = 7597

TITLE_MAX_DISPLAY_WIDTH = 25
_TITLE_BREAK_CHARS = set("，、；：。！？——…—")
_FOOTNOTE_MARK_CHARS = "※*＊"
_DATE_TITLE_RE = re.compile(r"^（?\d{4}年\d{1,2}月\d{1,2}日）?$")


# ─── Text utilities ──────────────────────────────────

def _char_display_width(ch: str) -> float:
    if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
        return 1.0
    return 0.5


def _display_width(text: str) -> float:
    return sum(_char_display_width(c) for c in text)


def smart_split_title(title: str, max_width: float = TITLE_MAX_DISPLAY_WIDTH) -> list[str]:
    if _display_width(title) <= max_width:
        return [title]
    best_pos = None
    best_distance = float("inf")
    half = max_width / 2
    running_w = 0.0
    for i, ch in enumerate(title):
        running_w += _char_display_width(ch)
        if running_w > max_width:
            break
        if ch in _TITLE_BREAK_CHARS or ch == " ":
            dist = abs(running_w - half)
            if dist < best_distance:
                best_distance = dist
                best_pos = i + 1
    if best_pos is None:
        mid_w = 0.0
        for i, ch in enumerate(title):
            mid_w += _char_display_width(ch)
            if mid_w >= half:
                best_pos = i + 1
                break
    first = title[:best_pos].rstrip()
    rest = title[best_pos:].lstrip()
    if not rest:
        return [first]
    return [first] + smart_split_title(rest, max_width)


def display_article_title(title: str) -> str:
    """Normalize scraped titles for TOC/article title display."""
    title = re.sub(rf"[{re.escape(_FOOTNOTE_MARK_CHARS)}]+", "", title or "")
    title = re.sub(r"\s+", " ", title).strip()
    match = re.match(r"^(?P<body>.+?)\s*习近平$", title)
    if match and not title.startswith("习近平"):
        title = f"习近平：{match.group('body').strip()}"
    return title


def display_article_title_lines(art: Article) -> list[str]:
    """Normalize article title lines while keeping explicit date lines separate."""
    raw_lines = art.title_lines if art.title_lines else [art.title]
    lines = [display_article_title(line) for line in raw_lines]
    lines = [line for line in lines if line]

    if len(lines) >= 2 and lines[-1] == "习近平" and not lines[0].startswith("习近平"):
        lines = [f"习近平：{lines[0]}"] + lines[1:-1]

    if not lines:
        return [display_article_title(art.title)]
    return lines


# ─── Template formatting references ─────────────────

class _TemplateRefs:
    """Holds deep-copied XML fragments from the template."""
    toc_heading_ppr: etree._Element = None   # pPr from TOC "目 录" heading (SDT-P0)
    toc_cat_ppr: etree._Element = None       # pPr from TOC category header (SDT-P1)
    toc_cat_rpr: etree._Element = None       # rPr from TOC category header run
    toc_entry_ppr: etree._Element = None     # pPr from a TOC entry (SDT-P2)
    toc_entry_rpr: etree._Element = None     # rPr from a TOC entry hyperlink run
    article_title_rpr: etree._Element = None # rPr from an article title run (P10)
    body_ppr: etree._Element = None          # pPr from a body paragraph (P11)
    body_rpr: etree._Element = None          # rPr from a body paragraph run
    header_ppr: etree._Element = None        # pPr from an article-section header paragraph
    header_rpr: etree._Element = None        # rPr from an article-section header run
    article_section_sectpr: etree._Element = None  # sectPr for article sections


def _find_sdt(doc):
    """Find the SDT element containing the TOC in the document body."""
    body = doc.element.body
    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'sdt':
            return child
    return None


def _extract_template_refs(doc) -> _TemplateRefs:
    """Extract reference formatting from the template before any modifications."""
    refs = _TemplateRefs()
    nsmap = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

    # --- TOC formatting from SDT ---
    sdt = _find_sdt(doc)
    if sdt is not None:
        sdt_content = sdt.find('.//w:sdtContent', nsmap)
        if sdt_content is not None:
            sdt_paras = sdt_content.findall('w:p', nsmap)

            # SDT-P0: "目 录" heading
            if len(sdt_paras) > 0:
                ppr0 = sdt_paras[0].find('w:pPr', nsmap)
                if ppr0 is not None:
                    refs.toc_heading_ppr = copy.deepcopy(ppr0)

            # SDT-P1: category header (华文行楷 15pt, centered, beforeLines)
            if len(sdt_paras) > 1:
                ppr1 = sdt_paras[1].find('w:pPr', nsmap)
                if ppr1 is not None:
                    refs.toc_cat_ppr = copy.deepcopy(ppr1)
                runs1 = sdt_paras[1].findall('w:r', nsmap)
                if runs1:
                    rpr1 = runs1[0].find('w:rPr', nsmap)
                    if rpr1 is not None:
                        refs.toc_cat_rpr = copy.deepcopy(rpr1)

            # SDT-P2: first TOC entry (has hyperlink with rPr)
            if len(sdt_paras) > 2:
                ppr2 = sdt_paras[2].find('w:pPr', nsmap)
                if ppr2 is not None:
                    refs.toc_entry_ppr = copy.deepcopy(ppr2)
                hl = sdt_paras[2].find('w:hyperlink', nsmap)
                if hl is not None:
                    hl_runs = hl.findall('w:r', nsmap)
                    if hl_runs:
                        rpr_hl = hl_runs[0].find('w:rPr', nsmap)
                        if rpr_hl is not None:
                            refs.toc_entry_rpr = copy.deepcopy(rpr_hl)

    # --- Article title (P10, style "1111") ---
    p10 = doc.paragraphs[10]
    if p10.runs:
        rpr10 = p10.runs[0]._element.find(qn("w:rPr"))
        if rpr10 is not None:
            refs.article_title_rpr = copy.deepcopy(rpr10)

    # --- Body paragraph (P11, style "A-正文") ---
    p11 = doc.paragraphs[11]
    ppr11 = p11._element.find(qn("w:pPr"))
    if ppr11 is not None:
        refs.body_ppr = copy.deepcopy(ppr11)
    if p11.runs:
        rpr11 = p11.runs[0]._element.find(qn("w:rPr"))
        if rpr11 is not None:
            refs.body_rpr = copy.deepcopy(rpr11)

    # --- Article-section header / sectPr (for per-category headers) ---
    if len(doc.sections) > 1:
        article_section = doc.sections[1]
        refs.article_section_sectpr = copy.deepcopy(article_section._sectPr)

        header_paras = article_section.header.paragraphs
        if header_paras:
            header_para = header_paras[0]
            ppr = header_para._element.find(qn("w:pPr"))
            if ppr is not None:
                refs.header_ppr = copy.deepcopy(ppr)

            if header_para.runs:
                ref_run = header_para.runs[0]
                for run in header_para.runs:
                    if run.text.strip():
                        ref_run = run
                        break
                rpr = ref_run._element.find(qn("w:rPr"))
                if rpr is not None:
                    refs.header_rpr = copy.deepcopy(rpr)

    return refs


# ─── XML-level paragraph operations ─────────────────

def _remove_paragraph(paragraph):
    p = paragraph._element
    p.getparent().remove(p)


def _insert_paragraph_after(doc, ref_paragraph, style_name=None):
    from docx.text.paragraph import Paragraph
    new_p = parse_xml(f'<w:p {nsdecls("w")}/>')
    ref_paragraph._element.addnext(new_p)
    new_para = Paragraph(new_p, doc)
    if style_name:
        try:
            new_para.style = doc.styles[style_name]
        except KeyError:
            pass
    return new_para


def _clear_paragraph_content(paragraph):
    p = paragraph._element
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)


def _replace_paragraph_properties(paragraph, ref_ppr):
    """Replace paragraph properties with a deep-copied reference pPr."""
    p = paragraph._element
    existing_ppr = p.find(qn("w:pPr"))
    if existing_ppr is not None:
        p.remove(existing_ppr)
    if ref_ppr is not None:
        p.insert(0, copy.deepcopy(ref_ppr))


def _replace_para_text_preserving_format(paragraph, new_text: str):
    """Replace all text in a paragraph while keeping the first run's formatting."""
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(new_text)
        return
    ref_run = runs[0]
    for r in runs:
        if r.text.strip():
            ref_run = r
            break
    ref_rpr = copy.deepcopy(ref_run._element.find(qn("w:rPr")))
    _clear_paragraph_content(paragraph)
    new_run = paragraph.add_run(new_text)
    if ref_rpr is not None:
        new_run._element.insert(0, ref_rpr)


def _make_body_para(doc, refs: _TemplateRefs, ref_paragraph):
    """Create a new body paragraph with exact template pPr (indent + justify)."""
    para = _insert_paragraph_after(doc, ref_paragraph)
    if refs.body_ppr is not None:
        ppr_copy = copy.deepcopy(refs.body_ppr)
        for child_rpr in ppr_copy.findall(qn("w:rPr")):
            ppr_copy.remove(child_rpr)
        para._element.insert(0, ppr_copy)
    return para


def _add_body_run(para, text: str, refs: _TemplateRefs, bold=None):
    """Add a run with exact template body rPr."""
    run = para.add_run(text)
    if refs.body_rpr is not None:
        rpr_copy = copy.deepcopy(refs.body_rpr)
        if bold:
            b_el = rpr_copy.find(qn("w:b"))
            if b_el is None:
                b_el = etree.SubElement(rpr_copy, qn("w:b"))
        run._element.insert(0, rpr_copy)
    return run


def _add_title_run(para, text: str, refs: _TemplateRefs):
    """Add a run with exact template article title rPr (黑体 15pt)."""
    run = para.add_run(text)
    if refs.article_title_rpr is not None:
        run._element.insert(0, copy.deepcopy(refs.article_title_rpr))
    return run


# ─── Footnote handling ───────────────────────────────

def _get_footnotes_part(doc):
    for rel in doc.part.rels.values():
        if "footnote" in rel.reltype.lower():
            return rel.target_part
    return None


def _add_footnote_to_paragraph(paragraph, footnote_text, doc):
    if not footnote_text:
        return
    footnotes_part = _get_footnotes_part(doc)
    if footnotes_part is None:
        print("  [WARN] No footnotes part in template")
        return

    footnotes_xml = etree.fromstring(footnotes_part.blob)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    existing_ids = []
    for fn in footnotes_xml.findall(".//w:footnote", ns):
        fn_id = fn.get(qn("w:id"))
        if fn_id is not None:
            existing_ids.append(int(fn_id))
    next_id = max(existing_ids, default=-1) + 1

    footnote_el = etree.SubElement(footnotes_xml, qn("w:footnote"))
    footnote_el.set(qn("w:id"), str(next_id))

    fn_para = etree.SubElement(footnote_el, qn("w:p"))
    fn_ppr = etree.SubElement(fn_para, qn("w:pPr"))
    fn_pstyle = etree.SubElement(fn_ppr, qn("w:pStyle"))
    fn_pstyle.set(qn("w:val"), "ab")

    fn_ref_run = etree.SubElement(fn_para, qn("w:r"))
    fn_ref_rpr = etree.SubElement(fn_ref_run, qn("w:rPr"))
    fn_ref_style = etree.SubElement(fn_ref_rpr, qn("w:rStyle"))
    fn_ref_style.set(qn("w:val"), "af2")
    etree.SubElement(fn_ref_run, qn("w:footnoteRef"))

    space_run = etree.SubElement(fn_para, qn("w:r"))
    space_t = etree.SubElement(space_run, qn("w:t"))
    space_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    space_t.text = " "

    text_run = etree.SubElement(fn_para, qn("w:r"))
    text_t = etree.SubElement(text_run, qn("w:t"))
    text_t.text = footnote_text

    footnotes_part._blob = etree.tostring(
        footnotes_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    run_el = etree.SubElement(paragraph._element, qn("w:r"))
    run_rpr = etree.SubElement(run_el, qn("w:rPr"))
    run_rstyle = etree.SubElement(run_rpr, qn("w:rStyle"))
    run_rstyle.set(qn("w:val"), "af2")
    run_rfonts = etree.SubElement(run_rpr, qn("w:rFonts"))
    run_rfonts.set(qn("w:ascii"), "Times New Roman")
    run_rfonts.set(qn("w:hAnsi"), "Times New Roman")
    run_rfonts.set(qn("w:cs"), "Times New Roman")
    fn_ref = etree.SubElement(run_el, qn("w:footnoteReference"))
    fn_ref.set(qn("w:id"), str(next_id))


def _clear_old_footnotes(doc):
    footnotes_part = _get_footnotes_part(doc)
    if not footnotes_part:
        return
    footnotes_xml = etree.fromstring(footnotes_part.blob)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    for fn in list(footnotes_xml.findall(".//w:footnote", ns)):
        fn_type = fn.get(qn("w:type"))
        if fn_type in ("separator", "continuationSeparator"):
            continue
        footnotes_xml.remove(fn)
    footnotes_part._blob = etree.tostring(
        footnotes_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )


# ─── Last page table ────────────────────────────────

def _update_last_page_table(doc, collection: Collection):
    if not doc.tables:
        print("  [WARN] No tables found in document")
        return
    table = doc.tables[-1]
    cell_map = {
        (0, 0): ("审核：", collection.reviewer),
        (0, 1): ("责任编辑：", collection.editors),
        (1, 0): ("网址：", collection.website),
        (1, 2): ("联系电话：", collection.phone),
    }
    for (row_idx, col_idx), (label, value) in cell_map.items():
        if row_idx >= len(table.rows) or col_idx >= len(table.columns):
            continue
        cell = table.cell(row_idx, col_idx)
        for para in cell.paragraphs:
            for run in para.runs:
                run.text = ""
            if para.runs:
                para.runs[0].text = label + value
            else:
                _clear_paragraph_content(para)
                para.add_run(label + value)


# ─── TOC helpers ─────────────────────────────────────

def _make_toc_entry_rpr(refs: _TemplateRefs) -> etree._Element:
    """Clone exact TOC entry rPr from template."""
    if refs.toc_entry_rpr is not None:
        return copy.deepcopy(refs.toc_entry_rpr)
    rpr = etree.Element(qn("w:rPr"))
    no_proof = etree.SubElement(rpr, qn("w:noProof"))
    return rpr


# ─── Section break / header helpers ──────────────────

def _add_section_break_after(doc, ref_paragraph, refs: _TemplateRefs):
    """Insert a next-page section break after ref_paragraph."""
    break_para = _insert_paragraph_after(doc, ref_paragraph)

    if refs.article_section_sectpr is not None:
        sect_pr = copy.deepcopy(refs.article_section_sectpr)
    else:
        sect_pr = copy.deepcopy(doc.sections[-1]._sectPr)

    for child in list(sect_pr):
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag in {"headerReference", "footerReference"}:
            sect_pr.remove(child)

    sect_pr.start_type = WD_SECTION_START.NEW_PAGE
    break_para._element.set_sectPr(sect_pr)
    return break_para


def _set_section_header_text(section, text: str, refs: _TemplateRefs):
    """Set section header text using the template header formatting."""
    header = section.header
    if header.is_linked_to_previous:
        header.is_linked_to_previous = False

    para = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    _replace_paragraph_properties(para, refs.header_ppr)
    _clear_paragraph_content(para)

    run = para.add_run(text)
    if refs.header_rpr is not None:
        run._element.insert(0, copy.deepcopy(refs.header_rpr))

    for extra_para in header.paragraphs[1:]:
        _clear_paragraph_content(extra_para)


# ─── Main generation ─────────────────────────────────

def generate_document(collection: Collection, output_path: str):
    """Generate the full Word document from a Collection."""
    template_path = str(TEMPLATE_PATH)
    print(f"Using template: {template_path}")
    doc = Document(template_path)

    # Extract reference formatting BEFORE any modifications
    refs = _extract_template_refs(doc)

    # 1. Update cover
    _update_cover(doc, collection, refs)

    # 2. Replace TOC (inside SDT)
    _replace_toc_entries(doc, collection, refs)

    # 3. Clear old footnotes
    _clear_old_footnotes(doc)

    # 4. Replace article content (with category sections)
    _replace_articles(doc, collection, refs)

    # 4.1 Update per-category headers after sections are rebuilt
    _update_category_headers(doc, collection, refs)

    # 5. Update last page table
    _update_last_page_table(doc, collection)

    doc.save(output_path)
    print(f"\nDocument saved to: {output_path}")


def _update_cover(doc, collection: Collection, refs: _TemplateRefs):
    """
    Update cover page text by directly modifying existing template runs.
    Preserves all original formatting, spacing, and paragraph structure.

    Template P3 runs: [党委宣传部][  ][编印][...spaces+YEAR][年][M][月][D][日]
    """
    p1 = doc.paragraphs[1]
    p3 = doc.paragraphs[3]
    p5 = doc.paragraphs[5]   # thematic title
    p6 = doc.paragraphs[6]   # abstract para 1
    p7 = doc.paragraphs[7]   # abstract para 2

    # P1: period info — replace text in first non-empty run
    period_text = collection.period_display
    if not period_text:
        period_text = f"{collection.year}年"
    _replace_para_text_preserving_format(p1, period_text)

    # P3: editor + date — only modify the year/month/day runs
    # Run layout: [0]党委宣传部 [1]  [2]编印 [3]...2025 [4]年 [5]9 [6]月 [7]10 [8]日
    p3_runs = p3.runs
    if len(p3_runs) >= 9:
        spaces = p3_runs[3].text
        # Replace trailing year digits in run 3 (preserves leading spaces)
        prefix_spaces = spaces.rstrip("0123456789")
        p3_runs[3].text = prefix_spaces + str(collection.pub_date.year)
        p3_runs[5].text = str(collection.pub_date.month)
        p3_runs[7].text = str(collection.pub_date.day)

    # P5: thematic title — just change the run text directly
    if collection.title:
        if p5.runs:
            p5.runs[0].text = collection.title
        else:
            _replace_para_text_preserving_format(p5, collection.title)
    else:
        _clear_paragraph_content(p5)

    # P6 + P7: abstract — split on first newline into two paragraphs
    abstract_text = (collection.abstract or "").strip()
    if abstract_text:
        parts = abstract_text.split("\n", 1)
        para1 = parts[0].strip()
        para2 = parts[1].strip() if len(parts) > 1 else ""

        if p6.runs:
            p6.runs[0].text = para1
            for r in p6.runs[1:]:
                r.text = ""
        else:
            _replace_para_text_preserving_format(p6, para1)

        if para2:
            if p7.runs:
                p7.runs[0].text = para2
                for r in p7.runs[1:]:
                    r.text = ""
            else:
                _replace_para_text_preserving_format(p7, para2)
        else:
            _clear_paragraph_content(p7)
    else:
        _clear_paragraph_content(p6)
        _clear_paragraph_content(p7)


def _replace_toc_entries(doc, collection: Collection, refs: _TemplateRefs):
    """
    Replace TOC entries inside the SDT by cloning template paragraphs.
    Directly copies existing XML elements and only changes text/anchors,
    preserving all WPS/Word-required attributes (rsidR, etc.).
    """
    sdt = _find_sdt(doc)
    if sdt is None:
        print("  [WARN] No SDT (TOC) found in template, skipping TOC")
        return

    nsmap = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    sdt_content = sdt.find('.//w:sdtContent', nsmap)
    if sdt_content is None:
        print("  [WARN] SDT has no sdtContent, skipping TOC")
        return

    sdt_paras = sdt_content.findall('w:p', nsmap)
    if len(sdt_paras) < 3:
        print("  [WARN] SDT has fewer than 3 paragraphs, cannot clone templates")
        return

    # Deep-copy template paragraphs BEFORE removing anything
    heading_tpl = sdt_paras[0]                    # "目 录"
    cat_header_tpl = copy.deepcopy(sdt_paras[1])  # category header (华文行楷)
    entry_tpl = copy.deepcopy(sdt_paras[2])       # article entry (hyperlink)
    trailing_tpl = copy.deepcopy(sdt_paras[-1])   # trailing empty paragraph

    # Remove all paragraphs except the heading
    for p in sdt_paras[1:]:
        sdt_content.remove(p)

    global_art_idx = 0
    for cat_group in collection.categories:
        # Clone category header, replace text
        cat_p = copy.deepcopy(cat_header_tpl)
        _set_all_text_in_element(cat_p, cat_group.name)
        sdt_content.append(cat_p)

        for art in cat_group.articles:
            bookmark_name = f"_Toc_Art_{global_art_idx}"

            # Clone entry template, update text and anchor
            entry_p = copy.deepcopy(entry_tpl)

            # Update hyperlink anchor
            hl = entry_p.find(qn("w:hyperlink"))
            if hl is not None:
                hl.set(qn("w:anchor"), bookmark_name)
                # Replace all text runs inside hyperlink with article title
                _set_hyperlink_title(hl, display_article_title(art.title), bookmark_name)

            sdt_content.append(entry_p)
            global_art_idx += 1

    # Add trailing empty paragraph
    sdt_content.append(copy.deepcopy(trailing_tpl))


def _set_all_text_in_element(p_el, new_text: str):
    """Replace all w:t text content in a paragraph element with new_text."""
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    t_elements = p_el.findall(f'.//{{{ns_w}}}t')
    if t_elements:
        t_elements[0].text = new_text
        for t in t_elements[1:]:
            t.text = ""


def _set_hyperlink_title(hl_el, title_text: str, bookmark_name: str):
    """
    Update a cloned hyperlink element:
    - Consolidate all pre-tab title runs into the first one with new title text
    - Remove extra title runs (spaces, continuation segments)
    - Update PAGEREF bookmark name in instrText
    """
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    runs = hl_el.findall(f'{{{ns_w}}}r')

    # Split runs into: title runs (before tab) and field runs (tab onward)
    title_runs = []
    field_runs_started = False
    for run in runs:
        if field_runs_started:
            # Update PAGEREF instrText bookmark
            instr = run.find(f'{{{ns_w}}}instrText')
            if instr is not None:
                instr.text = f' PAGEREF {bookmark_name} \\h '
            continue
        tab = run.find(f'{{{ns_w}}}tab')
        if tab is not None:
            field_runs_started = True
            continue
        title_runs.append(run)

    # Set first title run to the full new title, remove extras
    if title_runs:
        t0 = title_runs[0].find(f'{{{ns_w}}}t')
        if t0 is not None:
            t0.text = title_text
        for extra in title_runs[1:]:
            hl_el.remove(extra)


def _replace_articles(doc, collection: Collection, refs: _TemplateRefs):
    """Remove old articles and insert new ones grouped by category."""
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    # Find ALL section break paragraphs
    sect_break_indices = []
    for i, p in enumerate(doc.paragraphs):
        has_sectpr = p._element.find(f'.//{{{ns_w}}}sectPr') is not None
        if has_sectpr:
            sect_break_indices.append(i)

    if len(sect_break_indices) < 2:
        print("[ERROR] Need at least 2 section breaks to locate article area")
        return

    first_break_idx = sect_break_indices[0]
    last_break_idx = sect_break_indices[-1]

    print(f"  Section breaks at paragraph indices: {sect_break_indices}")
    print(f"  Removing articles between P{first_break_idx} and P{last_break_idx}")

    # Remove all paragraphs between first and last section break
    paras_to_remove = []
    for i in range(first_break_idx + 1, last_break_idx):
        paras_to_remove.append(doc.paragraphs[i])
    for p in paras_to_remove:
        _remove_paragraph(p)

    # Insert new content after the first section break paragraph
    sect_break_para = doc.paragraphs[first_break_idx]
    last_inserted = sect_break_para

    # Spacer after section break
    spacer = _insert_paragraph_after(doc, last_inserted)
    last_inserted = spacer

    bookmark_id_counter = 100
    global_art_idx = 0

    for cat_idx, cat_group in enumerate(collection.categories):
        for art_idx_in_cat, art in enumerate(cat_group.articles):
            raw_title_lines = display_article_title_lines(art)
            title_lines: list[str] = []
            for tl in raw_title_lines:
                if _DATE_TITLE_RE.match(tl):
                    title_lines.append(tl)
                else:
                    title_lines.extend(smart_split_title(tl))
            body_paragraphs = art.body_paragraphs
            bookmark_name = f"_Toc_Art_{global_art_idx}"

            # Page break before each article (except first in category)
            if art_idx_in_cat > 0:
                bp = _insert_paragraph_after(doc, last_inserted)
                run = bp.add_run()
                run.add_break(WD_BREAK.PAGE)
                last_inserted = bp

            # Article title (style "1111", centered)
            title_para = _insert_paragraph_after(doc, last_inserted, "1111")
            p_el = title_para._element

            bm_start = etree.SubElement(p_el, qn("w:bookmarkStart"))
            bm_start.set(qn("w:id"), str(bookmark_id_counter))
            bm_start.set(qn("w:name"), bookmark_name)

            for i, line in enumerate(title_lines):
                if i > 0:
                    run_br = title_para.add_run()
                    if refs.article_title_rpr is not None:
                        run_br._element.insert(0, copy.deepcopy(refs.article_title_rpr))
                    run_br.add_break()
                _add_title_run(title_para, line, refs)

            bm_end = etree.SubElement(p_el, qn("w:bookmarkEnd"))
            bm_end.set(qn("w:id"), str(bookmark_id_counter))
            bookmark_id_counter += 1

            # Footnote
            footnote_combined = art.footnote or ""
            if art.extra_footnote:
                if footnote_combined:
                    footnote_combined += f"  {art.extra_footnote}"
                else:
                    footnote_combined = art.extra_footnote
            if footnote_combined:
                _add_footnote_to_paragraph(title_para, footnote_combined, doc)

            last_inserted = title_para

            # Body paragraphs
            for para_data in body_paragraphs:
                is_centered = False
                if isinstance(para_data, list) and para_data:
                    is_centered = para_data[0].get("centered", False)

                if is_centered:
                    body_para = _insert_paragraph_after(doc, last_inserted, "Normal")
                    body_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    body_para = _make_body_para(doc, refs, last_inserted)

                if isinstance(para_data, str):
                    _add_body_run(body_para, para_data, refs)
                else:
                    for seg in para_data:
                        _add_body_run(
                            body_para,
                            seg["text"],
                            refs,
                            bold=seg.get("bold", False) or None,
                        )

                last_inserted = body_para

            global_art_idx += 1

        if cat_idx < len(collection.categories) - 1:
            last_inserted = _add_section_break_after(doc, last_inserted, refs)

    # Move the SDT (TOC) back to its correct position: right after the
    # cover section break and before the first article content.
    # The insertions above used addnext() which pushed the SDT to the end.
    sdt = _find_sdt(doc)
    if sdt is not None:
        body = doc.element.body
        sect_break_el = doc.paragraphs[first_break_idx]._element
        sect_break_el.addnext(sdt)


def _update_category_headers(doc, collection: Collection, refs: _TemplateRefs):
    """Map each category name onto its corresponding article section header."""
    article_sections = list(doc.sections[1:-1])
    for section, cat_group in zip(article_sections, collection.categories):
        _set_section_header_text(section, cat_group.name, refs)
