from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import re
import os

# ---------- Field helpers ----------

def enable_update_fields_on_open(doc):
    """
    Ensure Word updates fields (PAGE/NUMPAGES, TOC) automatically when opening the document.
    Inserts <w:updateFields w:val="true"/> into document settings.
    """
    if not hasattr(doc, "settings") or doc.settings is None:
        return
    settings_el = doc.settings._element
    update_el = settings_el.find(qn('w:updateFields'))
    if update_el is None:
        update_el = OxmlElement('w:updateFields')
        settings_el.append(update_el)
    update_el.set(qn('w:val'), 'true')

def add_field(paragraph, field_code, font_size=None, font_name=None, font_color=None):
    """
    Insert a Word field using the canonical sequence:
      [begin] [instrText] [separate] [result placeholder] [end]
    Word will populate/update the result when fields are refreshed.
    """
    # Begin
    begin_run = paragraph.add_run()
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    begin_run._r.append(fld_begin)

    # Instruction (field code, e.g., 'PAGE', 'NUMPAGES', or 'TOC \\o "1-5" \\h \\z \\u')
    instr_run = paragraph.add_run()
    instr_text = OxmlElement('w:instrText')
    instr_text.set(qn('xml:space'), 'preserve')
    instr_text.text = field_code
    instr_run._r.append(instr_text)

    # Separate
    sep_run = paragraph.add_run()
    fld_separate = OxmlElement('w:fldChar')
    fld_separate.set(qn('w:fldCharType'), 'separate')
    sep_run._r.append(fld_separate)

    # Result placeholder (formatted via python-docx)
    result_run = paragraph.add_run("")
    if font_size:
        result_run.font.size = font_size
    if font_name:
        result_run.font.name = font_name
    if font_color:
        result_run.font.color.rgb = font_color

    # End
    end_run = paragraph.add_run()
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    end_run._r.append(fld_end)

# ---------- Footer token replacement (paragraphs and tables) ----------

# Fixed pattern: allow optional spaces inside braces
TOKEN_PATTERN = re.compile(r'{\s*(PAGE|NUMPAGES)\s*}', re.IGNORECASE)

def _copy_run_format(dst_run, src_run):
    try:
        dst_run.font.size = src_run.font.size
        dst_run.font.name = src_run.font.name
        dst_run.bold = src_run.bold
        dst_run.italic = src_run.italic
        dst_run.underline = src_run.underline
        if getattr(src_run.font, "color", None) and getattr(src_run.font.color, "rgb", None):
            dst_run.font.color.rgb = src_run.font.color.rgb
    except Exception:
        pass

def _rebuild_paragraph_with_fields(paragraph, base_font_name, base_font_size_pt, base_color):
    """
    Replace any {PAGE}/{NUMPAGES} tokens within a paragraph's runs by constructing a new paragraph
    with identical text and formatting, inserting real Word fields at token positions.
    """
    new_para = paragraph.insert_paragraph_before("")
    new_para.alignment = paragraph.alignment
    try:
        new_para.style = paragraph.style
    except Exception:
        pass

    found_token = False

    for run in paragraph.runs:
        text = run.text or ""
        pos = 0
        for m in TOKEN_PATTERN.finditer(text):
            if m.start() > pos:
                before = new_para.add_run(text[pos:m.start()])
                _copy_run_format(before, run)

            token = m.group(1).upper()
            add_field(
                new_para,
                token,
                font_size=run.font.size or base_font_size_pt,
                font_name=run.font.name or base_font_name,
                font_color=(run.font.color.rgb if getattr(run.font, "color", None) and getattr(run.font.color, "rgb", None) else base_color)
            )
            found_token = True
            pos = m.end()

        if pos < len(text):
            after = new_para.add_run(text[pos:])
            _copy_run_format(after, run)

    if not found_token:
        for run in paragraph.runs:
            clone = new_para.add_run(run.text)
            _copy_run_format(clone, run)

    elem = paragraph._element
    parent = elem.getparent()
    if parent is not None:
        parent.remove(elem)

    return found_token

def _replace_footer_tokens_in_story(story, base_font_name, base_font_size_pt, base_color):
    """
    Walk the footer story and replace tokens in both top-level paragraphs and inside tables.
    If no tokens found anywhere, rebuild footer to a standard "Page [PAGE] of [NUMPAGES]".
    """
    replaced_any = False

    for p in list(story.paragraphs):
        if TOKEN_PATTERN.search(p.text or ""):
            if _rebuild_paragraph_with_fields(p, base_font_name, base_font_size_pt, base_color):
                replaced_any = True

    def walk_table(table):
        nonlocal replaced_any
        for row in table.rows:
            for cell in row.cells:
                for p in list(cell.paragraphs):
                    if TOKEN_PATTERN.search(p.text or ""):
                        if _rebuild_paragraph_with_fields(p, base_font_name, base_font_size_pt, base_color):
                            replaced_any = True
                for nested in cell.tables:
                    walk_table(nested)

    for table in story.tables:
        walk_table(table)

    if not replaced_any:
        ftr_el = story._element
        for child in list(ftr_el):
            ftr_el.remove(child)

        std_p = story.add_paragraph("")
        std_p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        run_page = std_p.add_run("Page ")
        run_page.font.size = base_font_size_pt
        run_page.font.name = base_font_name
        run_page.font.color.rgb = base_color

        add_field(std_p, 'PAGE', font_size=base_font_size_pt, font_name=base_font_name, font_color=base_color)

        run_of = std_p.add_run(" of ")
        run_of.font.size = base_font_size_pt
        run_of.font.name = base_font_name
        run_of.font.color.rgb = base_color

        add_field(std_p, 'NUMPAGES', font_size=base_font_size_pt, font_name=base_font_name, font_color=base_color)

# ---------- Margin helpers ----------

def ensure_page_number_start(section, start=1):
    """
    Force page numbering of this section to start at a specific number.
    """
    sectPr = section._sectPr
    pgNumType = None
    for child in sectPr.iterchildren():
        if child.tag == qn('w:pgNumType'):
            pgNumType = child
            break
    if pgNumType is None:
        pgNumType = OxmlElement('w:pgNumType')
        sectPr.append(pgNumType)
    pgNumType.set(qn('w:start'), str(start))

def collapse_body_empty_paragraphs(doc):
    """
    Collapse consecutive empty paragraphs in the document body to a single empty paragraph.
    Header/footer paragraphs are not touched. Paragraphs containing fields are preserved.
    """
    def has_field(paragraph):
        return len(paragraph._p.xpath('.//*[local-name()="fldChar"]')) > 0

    to_delete = []
    prev_empty = False

    for p in doc.paragraphs:
        if has_field(p):
            prev_empty = False
            continue

        is_empty = (p.text.strip() == '')
        if is_empty:
            if prev_empty:
                to_delete.append(p)
            else:
                prev_empty = True
        else:
            prev_empty = False

    for p in to_delete:
        elem = p._element
        parent = elem.getparent()
        if parent is not None:
            parent.remove(elem)

def format_table_fonts(doc, font_name='Calibri', font_size=Pt(12), font_color=RGBColor(0, 0, 0)):
    """
    Apply font formatting to all text in tables (including nested tables).
    """
    def _format_table(table):
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if not paragraph.runs:
                        paragraph.add_run("")
                    for run in paragraph.runs:
                        run.font.name = font_name
                        run.font.size = font_size
                        run.font.color.rgb = font_color
                for nested in cell.tables:
                    _format_table(nested)
    for table in doc.tables:
        _format_table(table)

# ---------- Style normalization helpers ----------

def normalize_headings_and_bold_title_subtitle(doc):
    """
    Convert Heading 1–5 paragraphs to Normal style and keep them bold.
    Ensure Title and Subtitle paragraphs are bold.
    """
    # Try to get Normal style for demotion
    try:
        normal_style = doc.styles['Normal']
    except Exception:
        normal_style = None

    # Also set Title/Subtitle style-level bold (best effort)
    for style_name in ('Title', 'Subtitle'):
        try:
            s = doc.styles[style_name]
            s.font.bold = True
        except Exception:
            pass

    # Walk paragraphs to demote headings and apply bold
    for p in doc.paragraphs:
        style_name = getattr(getattr(p, 'style', None), 'name', '') or ''

        if style_name in {f'Heading {i}' for i in range(1, 6)}:
            # Demote to Normal style, keep bold appearance
            if normal_style is not None:
                try:
                    p.style = normal_style
                except Exception:
                    pass
            if not p.runs:
                p.add_run("")
            for run in p.runs:
                run.bold = True

        elif style_name in {'Title', 'Subtitle'}:
            if not p.runs:
                p.add_run("")
            for run in p.runs:
                run.bold = True

# ---------- TOC helpers ----------

def build_toc_field_code(toc_levels=5, toc_include_styles=None):
    """
    Build the TOC field instruction string.
    Example: 'TOC \\o "1-5" \\h \\z \\u' plus optional \\t mappings.
    """
    parts = [f'TOC \\o "1-{int(toc_levels)}"', '\\h', '\\z', '\\u']
    if toc_include_styles:
        # toc_include_styles: list of (style_name, level)
        mappings = ';'.join(f'{name},{level}' for name, level in toc_include_styles)
        parts.append(f'\\t "{mappings}"')
    return ' '.join(parts)

def _paragraph_contains_toc_field(paragraph):
    """
    Detect if a paragraph contains a TOC field instruction.
    """
    return len(paragraph._p.xpath('.//*[local-name()="instrText" and contains(., "TOC")]')) > 0

def remove_existing_tocs(doc):
    """
    Remove all TOC field paragraphs in the document.
    Returns the number of removed TOCs.
    """
    removed = 0
    for p in list(doc.paragraphs):
        if _paragraph_contains_toc_field(p):
            elem = p._element
            parent = elem.getparent()
            if parent is not None:
                parent.remove(elem)
            removed += 1
    return removed

def style_toc_styles(doc, toc_font_name="Calibri", toc_font_size=12, toc_color=(0, 0, 0),
                     toc_heading_font_name="Calibri", toc_heading_font_size=14, toc_heading_color=(0, 0, 0)):
    """
    Best-effort styling for Word's built-in TOC styles.
    """
    # Style "TOC Heading"
    try:
        s = doc.styles['TOC Heading']
        s.font.name = toc_heading_font_name
        s.font.size = Pt(toc_heading_font_size)
        s.font.color.rgb = RGBColor(*toc_heading_color)
        s.font.bold = True
    except Exception:
        pass

    # Styles "TOC 1" .. "TOC 9"
    for i in range(1, 10):
        try:
            s = doc.styles[f'TOC {i}']
            s.font.name = toc_font_name
            s.font.size = Pt(toc_font_size)
            s.font.color.rgb = RGBColor(*toc_color)
        except Exception:
            pass

def insert_toc_block(doc,
                     toc_levels=5,
                     toc_include_styles=None,
                     toc_font_name="Calibri",
                     toc_font_size=12,
                     toc_color=(0, 0, 0),
                     toc_heading_font_name="Calibri",
                     toc_heading_font_size=14,
                     toc_heading_color=(0, 0, 0)):
    """
    Insert a TOC heading and TOC field near the start of the document.
    """
    # Ensure TOC styles use requested fonts
    style_toc_styles(
        doc,
        toc_font_name=toc_font_name,
        toc_font_size=toc_font_size,
        toc_color=toc_color,
        toc_heading_font_name=toc_heading_font_name,
        toc_heading_font_size=toc_heading_font_size,
        toc_heading_color=toc_heading_color
    )

    # Choose insertion anchor
    target_para = doc.paragraphs[0] if doc.paragraphs else None

    # Insert TOC field paragraph
    field_para = target_para.insert_paragraph_before("") if target_para else doc.add_paragraph("")
    field_code = build_toc_field_code(toc_levels=toc_levels, toc_include_styles=toc_include_styles)
    add_field(
        field_para,
        field_code,
        font_size=Pt(toc_font_size),
        font_name=toc_font_name,
        font_color=RGBColor(*toc_color)
    )

    # Insert TOC heading paragraph just above
    heading_para = field_para.insert_paragraph_before("Table of Contents")
    try:
        heading_para.style = doc.styles['TOC Heading']
    except Exception:
        pass
    for run in heading_para.runs:
        run.font.size = Pt(toc_heading_font_size)
        run.font.name = toc_heading_font_name
        run.font.color.rgb = RGBColor(*toc_heading_color)
        run.bold = True

    return True

# ---------- Main ----------

def format_word_document(
    input_path,
    output_path,
    header_text="",
    base_font_name="Calibri",
    base_font_size=12,
    # TOC-related parameters (now used):
    toc_levels=5,
    toc_include_styles=None,
    toc_font_name="Calibri",
    toc_font_size=12,
    toc_color=(0, 0, 0),
    toc_heading_font_name="Calibri",
    toc_heading_font_size=14,
    toc_heading_color=(0, 0, 0),
    insert_toc=False  # Set True to replace/create TOC
):
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")

    try:
        doc = Document(input_path)
    except Exception as e:
        raise RuntimeError(f"Failed to read input .docx: {e}")

    base_font_size_pt = Pt(base_font_size)
    base_color = RGBColor(0, 0, 0)

    # Page setup and header/footer
    for section in doc.sections:
        section.page_height = Inches(11)
        section.page_width = Inches(8.5)
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

        # Ensure single footer across pages
        section.different_first_page_header_footer = False
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False

        # Header
        header = section.header
        for p in list(header.paragraphs):
            elem = p._element
            parent = elem.getparent()
            if parent is not None:
                parent.remove(elem)
        header_para = header.add_paragraph("")
        header_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        if header_text:
            header_run = header_para.add_run(header_text)
            header_run.font.size = base_font_size_pt
            header_run.font.name = base_font_name
            header_run.font.color.rgb = base_color
            header_run.bold = True

        # Footer: replace tokens or rebuild with PAGE/NUMPAGES fields
        _replace_footer_tokens_in_story(
            section.footer,
            base_font_name=base_font_name,
            base_font_size_pt=base_font_size_pt,
            base_color=base_color
        )

    # Start numbering at 1
    if doc.sections:
        ensure_page_number_start(doc.sections[0], start=1)

    # Replace/create TOC if requested
    if insert_toc:
        # Remove existing TOC(s)
        remove_existing_tocs(doc)
        # Insert new TOC near start
        insert_toc_block(
            doc,
            toc_levels=toc_levels,
            toc_include_styles=toc_include_styles,
            toc_font_name=toc_font_name,
            toc_font_size=toc_font_size,
            toc_color=toc_color,
            toc_heading_font_name=toc_heading_font_name,
            toc_heading_font_size=toc_heading_font_size,
            toc_heading_color=toc_heading_color
        )

    # Body formatting (base font and justification)
    for paragraph in doc.paragraphs:
        if not paragraph.runs:
            paragraph.add_run("")
        for run in paragraph.runs:
            run.font.size = base_font_size_pt
            run.font.color.rgb = base_color
            run.font.name = base_font_name
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

    # Convert Heading 1–5 to Normal but bold; ensure Title/Subtitle are bold
    # Skip heading demotion if inserting TOC, so headings remain discoverable.
    if not insert_toc:
        normalize_headings_and_bold_title_subtitle(doc)

    # Tables formatting
    format_table_fonts(doc, font_name=base_font_name, font_size=base_font_size_pt, font_color=base_color)

    # Collapse only body empty paragraphs (fields preserved)
    collapse_body_empty_paragraphs(doc)

    # Request field updates on open (PAGE/NUMPAGES and TOC best effort)
    enable_update_fields_on_open(doc)

    # Save
    out_dir = os.path.dirname(output_path)
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    try:
        doc.save(output_path)
    except Exception as e:
        raise RuntimeError(f"Failed to save output .docx: {e}")

    return "Document formatted successfully! Page numbers and TOC will auto-update when opened in Word."