#!/usr/bin/env python3
"""
Document merge that follows merge_plan strategies (interleaved, not just append).

Supports strategies:
  - 采用A: take section from A only
  - 采用B: take section from B only
  - 并列展示: show both A and B side-by-side with contract name sub-headings
  - 相似度判定: compare content; similar → use A, different → side-by-side
  - 全部保留: keep all content from both (A first, then B)

Usage: python execute_merge_simple.py <doc_a> <doc_b> <config.json> <output.docx>
"""
import sys
import json
import os
import copy
import difflib
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from lxml import etree


def load_config(config_path):
    """Load merge configuration from JSON file."""
    with open(config_path, 'r', encoding='utf-8') as f:
        return json.load(f)


# ─── OOXML namespace helpers ─────────────────────────────────────────────

NSMAP = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'v': 'urn:schemas-microsoft-com:vml',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
}


def _patch_composer_for_broken_shapes():
    """Not needed for this approach but kept for compatibility."""
    pass


# ─── Section extraction ─────────────────────────────────────────────────

def _is_heading(elem):
    """Check if an element is a heading paragraph."""
    pPr = elem.find(qn('w:pPr'))
    if pPr is not None:
        pStyle = pPr.find(qn('w:pStyle'))
        if pStyle is not None:
            val = pStyle.get(qn('w:val'), '')
            # Check for named styles (Heading 1, Heading 2, etc.)
            if val.startswith('Heading') or val.startswith('heading'):
                return True
            # Check for numeric style IDs (2=Heading1, 3=Heading2, etc.)
            try:
                style_id = int(val)
                return 2 <= style_id <= 10  # IDs 2-10 correspond to Heading 1-9
            except ValueError:
                pass
    return False


def _get_heading_level(elem):
    """Get heading level from element. Returns 0 if not a heading."""
    pPr = elem.find(qn('w:pPr'))
    if pPr is not None:
        pStyle = pPr.find(qn('w:pStyle'))
        if pStyle is not None:
            val = pStyle.get(qn('w:val'), '')
            # Check for named styles (Heading 1, Heading 2, etc.)
            if val.startswith('Heading') or val.startswith('heading'):
                try:
                    return int(val.replace('Heading ', '').replace('heading ', ''))
                except ValueError:
                    return 1
            # Check for numeric style IDs (2=Heading1, 3=Heading2, etc.)
            try:
                style_id = int(val)
                if 2 <= style_id <= 10:
                    return style_id - 1  # Convert ID to level (2->1, 3->2, etc.)
            except ValueError:
                pass
    return 0


def _get_heading_text(elem):
    """Extract text content from a heading element."""
    texts = []
    for t in elem.iter(qn('w:t')):
        if t.text:
            texts.append(t.text)
    return ''.join(texts).strip()


def extract_sections(doc):
    """
    Split document body into sections.

    Returns list of dicts:
      {
        'heading': str,       # heading text (empty for pre-heading content)
        'level': int,         # heading level (0 for pre-heading)
        'elements': list,     # XML elements in this section (including the heading itself)
      }
    """
    body = doc.element.body
    sections = []
    current = {'heading': '', 'level': 0, 'elements': []}

    for elem in body:
        tag = etree.QName(elem.tag).localname
        # Only process paragraphs and tables
        if tag not in ('p', 'tbl'):
            continue

        if tag == 'p' and _is_heading(elem):
            # Save previous section if it has content
            if current['elements']:
                sections.append(current)
            level = _get_heading_level(elem)
            text = _get_heading_text(elem)
            current = {'heading': text, 'level': level, 'elements': [elem]}
        else:
            current['elements'].append(elem)

    # Don't forget the last section
    if current['elements']:
        sections.append(current)

    return sections


def find_section(sections, heading_text, level=None):
    """Find a section by heading text (exact or fuzzy match)."""
    # Exact match first
    for sec in sections:
        if sec['heading'] == heading_text:
            return sec

    # Fuzzy match
    for sec in sections:
        if sec['heading'] and heading_text:
            ratio = difflib.SequenceMatcher(None, sec['heading'], heading_text).ratio()
            if ratio > 0.7:
                return sec

    return None


# ─── Image / relationship handling ──────────────────────────────────────

def _find_image_refs(elem):
    """
    Find all image relationship IDs referenced by an element.
    Returns list of (rId, type) where type is 'embed' or 'link'.
    """
    refs = []
    # a:blip r:embed and r:link (inline/anchor images)
    for blip in elem.iter(qn('a:blip')):
        rid = blip.get(qn('r:embed'))
        if rid:
            refs.append((rid, 'embed'))
        rid = blip.get(qn('r:link'))
        if rid:
            refs.append((rid, 'link'))
    # v:imagedata r:id (VML shapes)
    for imgdata in elem.iter('{%s}imagedata' % NSMAP['v']):
        rid = imgdata.get(qn('r:id'))
        if rid:
            refs.append((rid, 'embed'))
    return refs


def _copy_image_rel(src_doc, dst_doc, rId, rel_type='embed'):
    """
    Copy an image relationship from src_doc to dst_doc.
    Returns the new rId in dst_doc, or None on failure.
    """
    try:
        src_rel = src_doc.part.rels[rId]
        target_part = src_rel.target_part
    except KeyError:
        return None

    # Check if image already exists in dst (by SHA1)
    dst_part = None
    for rel in dst_doc.part.rels.values():
        try:
            if hasattr(rel, 'target_part') and hasattr(rel.target_part, 'sha1'):
                if rel.target_part.sha1 == target_part.sha1:
                    dst_part = rel.target_part
                    break
        except Exception:
            continue

    if dst_part is None:
        # Copy the image blob
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        img_data = target_part.blob
        content_type = target_part.content_type

        # Determine extension from content type
        ext_map = {
            'image/png': '.png',
            'image/jpeg': '.jpg',
            'image/gif': '.gif',
            'image/bmp': '.bmp',
            'image/x-emf': '.emf',
            'image/x-wmf': '.wmf',
            'image/svg+xml': '.svg',
            'image/tiff': '.tif',
        }
        ext = ext_map.get(content_type, '.png')

        # Create image part in destination
        from docx.opc.part import Part
        from docx.opc.packuri import PackURI

        partname = PackURI(f'/word/media/image{len(dst_doc.part.rels) + 1}{ext}')
        dst_part = Part(partname, content_type, img_data, dst_doc.part.package)

        # Add relationship
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        new_rid = dst_doc.part.relate_to(dst_part, RT.IMAGE)
        return new_rid
    else:
        # Image already exists, just create a new relationship
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        new_rid = dst_doc.part.relate_to(dst_part, RT.IMAGE)
        return new_rid


def _remap_image_refs(elem, src_doc, dst_doc):
    """
    Remap all image references in elem from src_doc to dst_doc.
    Modifies elem in place.
    """
    refs = _find_image_refs(elem)
    for rId, rel_type in refs:
        new_rid = _copy_image_rel(src_doc, dst_doc, rId, rel_type)
        if new_rid and new_rid != rId:
            # Update all references to this rId in the element
            attr = qn('r:embed') if rel_type == 'embed' else qn('r:link')
            for ref_elem in elem.iter():
                if ref_elem.get(attr) == rId:
                    ref_elem.set(attr, new_rid)
            # Also handle v:imagedata
            for imgdata in elem.iter('{%s}imagedata' % NSMAP['v']):
                if imgdata.get(qn('r:id')) == rId:
                    imgdata.set(qn('r:id'), new_rid)


# ─── Content copying ────────────────────────────────────────────────────

def _apply_text_color(elements, color_rgb):
    """
    Apply text color to all runs in the given XML elements.

    Args:
        elements: list of lxml elements (paragraphs/tables)
        color_rgb: tuple of (r, g, b) integers 0-255
    """
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    for elem in elements:
        # Find all run elements (w:r)
        for r in elem.iter(qn('w:r')):
            rPr = r.find(qn('w:rPr'))
            if rPr is None:
                # Create rPr if it doesn't exist
                rPr = etree.SubElement(r, qn('w:rPr'))
                # Insert at beginning of r
                r.insert(0, rPr)

            # Remove existing color if any
            existing_color = rPr.find(qn('w:color'))
            if existing_color is not None:
                rPr.remove(existing_color)

            # Add new color
            color_elem = etree.SubElement(rPr, qn('w:color'))
            color_elem.set(qn('w:val'), f'{color_rgb[0]:02x}{color_rgb[1]:02x}{color_rgb[2]:02x}')


def _copy_elements_to_body(elements, src_doc, dst_doc, body, insert_idx=None, text_color=None):
    """
    Copy XML elements from src_doc into dst_doc's body.
    Handles image reference remapping.

    Args:
        elements: list of lxml elements to copy
        src_doc: source Document (for image rels)
        dst_doc: destination Document (for image rels)
        body: destination body element
        insert_idx: index to insert at (None = append at end)
        text_color: optional tuple of (r, g, b) integers 0-255; when set,
            applies this color to all runs in copied elements

    Returns:
        Number of elements added
    """
    count = 0
    for elem in elements:
        # Deep copy the element
        new_elem = copy.deepcopy(elem)

        # Remap image references
        _remap_image_refs(new_elem, src_doc, dst_doc)

        # Also copy style definitions referenced by this element
        _ensure_style_exists(elem, src_doc, dst_doc)

        # Apply text color if specified
        if text_color is not None:
            _apply_text_color([new_elem], text_color)

        if insert_idx is not None:
            body.insert(insert_idx + count, new_elem)
        else:
            body.append(new_elem)
        count += 1

    return count


def _ensure_style_exists(elem, src_doc, dst_doc):
    """
    Ensure that styles referenced by elem exist in dst_doc.
    If not, copy them from src_doc.
    """
    # Find all style references in the element
    style_refs = set()
    for pPr in elem.iter(qn('w:pPr')):
        pStyle = pPr.find(qn('w:pStyle'))
        if pStyle is not None:
            style_refs.add(pStyle.get(qn('w:val'), ''))
    for rPr in elem.iter(qn('w:rPr')):
        rStyle = rPr.find(qn('w:rStyle'))
        if rStyle is not None:
            style_refs.add(rStyle.get(qn('w:val'), ''))

    if not style_refs:
        return

    # Get existing styles in dst - handle case where styles part doesn't exist
    try:
        dst_styles_part = dst_doc.part.package.part_related_by(
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles'
        )
        dst_tree = dst_styles_part._element
        existing_ids = set()
        for style in dst_tree.iter(qn('w:style')):
            sid = style.get(qn('w:styleId'))
            if sid:
                existing_ids.add(sid)
    except (KeyError, Exception):
        # Styles part doesn't exist in destination, skip style copying
        return

    # Copy missing styles from src
    try:
        src_styles_part = src_doc.part.package.part_related_by(
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles'
        )
        src_tree = src_styles_part._element
    except Exception:
        return

    for style_ref in style_refs:
        if style_ref and style_ref not in existing_ids:
            # Find this style in source
            for src_style in src_tree.iter(qn('w:style')):
                if src_style.get(qn('w:styleId')) == style_ref:
                    # Deep copy and append to destination
                    new_style = copy.deepcopy(src_style)
                    dst_tree.append(new_style)
                    existing_ids.add(style_ref)
                    break


# ─── Contract name sub-heading ──────────────────────────────────────────

def _make_contract_heading_element(contract_name, font_name='宋体', font_size_pt=14):
    """
    Create a paragraph element that serves as a contract name sub-heading.
    Format: 宋体四号, bold.
    """
    p = copy.deepcopy(etree.fromstring(
        '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '  <w:pPr>'
        '    <w:pStyle w:val="Heading3"/>'
        '  </w:pPr>'
        '  <w:r>'
        '    <w:rPr>'
        '      <w:b/>'
        '      <w:sz w:val="28"/>'
        '      <w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}"/>'
        '    </w:rPr>'
        '    <w:t xml:space="preserve">{text}</w:t>'
        '  </w:r>'
        '</w:p>'.format(font=font_name, text=contract_name)
    ))
    return p


# ─── Similarity comparison ──────────────────────────────────────────────

def _text_content(elements):
    """Extract plain text from a list of XML elements."""
    texts = []
    for elem in elements:
        for t in elem.iter(qn('w:t')):
            if t.text:
                texts.append(t.text)
    return ''.join(texts).strip()


def _content_similarity(elements_a, elements_b):
    """
    Compute similarity ratio between two sets of elements.
    Uses text content comparison.
    """
    text_a = _text_content(elements_a)
    text_b = _text_content(elements_b)

    if not text_a and not text_b:
        return 1.0
    if not text_a or not text_b:
        return 0.0

    return difflib.SequenceMatcher(None, text_a, text_b).ratio()


# ─── Comparison summary ─────────────────────────────────────────────────

def add_comparison_summary_to_doc(doc, config, filename_a, filename_b):
    """Add embedded comparison summary to the document."""
    doc.add_heading('合并说明', level=1)

    desc = doc.add_paragraph()
    run = desc.add_run('本文档由以下两份文档合并而成:')
    run.bold = True

    doc.add_paragraph(f'- 输入A: {filename_a}')
    doc.add_paragraph(f'- 输入B: {filename_b}')

    table = doc.add_table(rows=1, cols=4)
    table.style = 'Table Grid'

    header_cells = table.rows[0].cells
    header_cells[0].text = '章节'
    header_cells[1].text = '输入A'
    header_cells[2].text = '输入B'
    header_cells[3].text = '合并方式'

    for cell in header_cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True

    for item in config.get('comparison_summary', []):
        row_cells = table.add_row().cells
        row_cells[0].text = item.get('chapter', '')
        row_cells[1].text = '✓' if item.get('has_a', False) else '✗'
        row_cells[2].text = '✓' if item.get('has_b', False) else '✗'
        row_cells[3].text = item.get('strategy', '')

    doc.add_page_break()


# ─── Comparison summary (XML-based) ─────────────────────────────────────

def _build_comparison_summary_elements(config, filename_a, filename_b):
    """
    Build comparison summary as raw XML elements (not python-docx objects).
    This ensures style compatibility with the master document.
    """
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    elements = []

    def _make_heading(text, level=1):
        return etree.fromstring(
            f'<w:p xmlns:w="{W}">'
            f'  <w:pPr><w:pStyle w:val="Heading{level}"/></w:pPr>'
            f'  <w:r><w:t>{text}</w:t></w:r>'
            f'</w:p>'
        )

    def _make_bold_para(text):
        return etree.fromstring(
            f'<w:p xmlns:w="{W}">'
            f'  <w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r>'
            f'</w:p>'
        )

    def _make_para(text):
        return etree.fromstring(
            f'<w:p xmlns:w="{W}">'
            f'  <w:r><w:t>{text}</w:t></w:r>'
            f'</w:p>'
        )

    def _make_page_break():
        return etree.fromstring(
            f'<w:p xmlns:w="{W}">'
            f'  <w:r><w:br w:type="page"/></w:r>'
            f'</w:p>'
        )

    # Heading
    elements.append(_make_heading('合并说明', 1))
    elements.append(_make_bold_para('本文档由以下两份文档合并而成:'))
    elements.append(_make_para(f'- 输入A: {filename_a}'))
    elements.append(_make_para(f'- 输入B: {filename_b}'))

    # Build table
    summary = config.get('comparison_summary', [])
    if summary:
        rows_xml = ''
        # Header row
        rows_xml += (
            '<w:tr xmlns:w="{W}">'
            '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>章节</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>输入A</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>输入B</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>合并方式</w:t></w:r></w:p></w:tc>'
            '</w:tr>'.format(W=W)
        )
        # Data rows
        for item in summary:
            chapter = item.get('chapter', '')
            has_a = '✓' if item.get('has_a', False) else '✗'
            has_b = '✓' if item.get('has_b', False) else '✗'
            strategy = item.get('strategy', '')
            rows_xml += (
                '<w:tr xmlns:w="{W}">'
                '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:t>{ch}</w:t></w:r></w:p></w:tc>'
                '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:t>{ha}</w:t></w:r></w:p></w:tc>'
                '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:t>{hb}</w:t></w:r></w:p></w:tc>'
                '<w:tc><w:tcPr><w:tcW w:w="0"/></w:tcPr><w:p><w:r><w:t>{st}</w:t></w:r></w:p></w:tc>'
                '</w:tr>'.format(W=W, ch=chapter, ha=has_a, hb=has_b, st=strategy)
            )
        table_xml = (
            f'<w:tbl xmlns:w="{W}">'
            f'  <w:tblPr>'
            f'    <w:tblStyle w:val="TableGrid"/>'
            f'    <w:tblW w:w="0" w:type="auto"/>'
            f'    <w:tblBorders>'
            f'      <w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            f'      <w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            f'      <w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            f'      <w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            f'      <w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            f'      <w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            f'    </w:tblBorders>'
            f'  </w:tblPr>'
            f'  {rows_xml}'
            f'</w:tbl>'
        )
        elements.append(etree.fromstring(table_xml))

    elements.append(_make_page_break())
    return elements


# ─── Core merge logic ───────────────────────────────────────────────────

def merge_documents(doc_a_path, doc_b_path, config, output_path):
    """
    Execute merge based on config's merge_plan.

    Args:
        doc_a_path: Path to Input A document
        doc_b_path: Path to Input B document
        config: Merge configuration dict with 'merge_plan'
        output_path: Path for merged output
    """
    print(f"Loading document A: {doc_a_path}")
    doc_a = Document(doc_a_path)

    print(f"Loading document B: {doc_b_path}")
    doc_b = Document(doc_b_path)

    merge_plan = config.get('merge_plan', [])
    contract_name_a = config.get('contract_name_a', '输入A')
    contract_name_b = config.get('contract_name_b', '输入B')

    if not merge_plan:
        print("WARNING: No merge_plan in config, falling back to simple append (A + B)")
        from docxcompose.composer import Composer
        composer = Composer(doc_a)
        composer.append(doc_b)
        composer.save(output_path)
        return

    # Extract sections from both documents
    print("Extracting sections from document A...")
    sections_a = extract_sections(doc_a)
    print(f"  Found {len(sections_a)} sections in A")

    print("Extracting sections from document B...")
    sections_b = extract_sections(doc_b)
    print(f"  Found {len(sections_b)} sections in B")

    # Use doc_a as master (preserves styles, numbering, etc.)
    master = doc_a
    master_body = master.element.body

    # Clear the master body (we'll rebuild it according to merge_plan)
    # But preserve the sectPr (section properties) at the end
    sect_pr = master_body.find(qn('w:sectPr'))
    for child in list(master_body):
        master_body.remove(child)
    # Re-add sectPr at the end after we build the new body

    # Track which sections from B need image parts copied
    # (image copying happens lazily when we actually copy B content)

    added_count = 0
    for plan_item in merge_plan:
        heading = plan_item.get('heading', '')
        level = plan_item.get('level', 0)
        strategy = plan_item.get('strategy', '采用A')
        has_a = plan_item.get('has_a', True)
        has_b = plan_item.get('has_b', False)

        print(f"  [{strategy}] H{level}: {heading or '(pre-heading content)'}")

        # Find matching sections
        sec_a = find_section(sections_a, heading) if has_a else None
        sec_b = find_section(sections_b, heading) if has_b else None

        # Fallback: if exact match failed, try by level + position
        if sec_a is None and has_a and heading:
            for s in sections_a:
                if s['level'] == level and s['heading']:
                    ratio = difflib.SequenceMatcher(None, s['heading'], heading).ratio()
                    if ratio > 0.5:
                        sec_a = s
                        break

        if sec_b is None and has_b and heading:
            for s in sections_b:
                if s['level'] == level and s['heading']:
                    ratio = difflib.SequenceMatcher(None, s['heading'], heading).ratio()
                    if ratio > 0.5:
                        sec_b = s
                        break

        # Apply strategy
        if strategy == '采用A':
            if sec_a:
                n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                added_count += n
            elif sec_b:
                # Fallback: A not found but B exists, use B
                print(f"    WARNING: Section not found in A, using B as fallback")
                n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body)
                added_count += n

        elif strategy == '采用B':
            if sec_b:
                n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body)
                added_count += n
            elif sec_a:
                print(f"    WARNING: Section not found in B, using A as fallback")
                n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                added_count += n

        elif strategy == '并列展示':
            # A content with contract name
            if sec_a:
                heading_elem = _make_contract_heading_element(contract_name_a)
                master_body.append(heading_elem)
                added_count += 1
                n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                added_count += n
            # B content with contract name
            if sec_b:
                heading_elem = _make_contract_heading_element(contract_name_b)
                master_body.append(heading_elem)
                added_count += 1
                n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body)
                added_count += n

        elif strategy == '相似度判定':
            if sec_a and sec_b:
                sim = _content_similarity(sec_a['elements'], sec_b['elements'])
                threshold = 0.75
                print(f"    Similarity: {sim:.2%} (threshold: {threshold:.0%})")
                if sim >= threshold:
                    # Similar content — use A
                    print(f"    → Similar, using A")
                    n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                    added_count += n
                else:
                    # Different content — side by side
                    print(f"    → Different, showing side-by-side")
                    heading_a = _make_contract_heading_element(contract_name_a)
                    master_body.append(heading_a)
                    added_count += 1
                    n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                    added_count += n
                    heading_b = _make_contract_heading_element(contract_name_b)
                    master_body.append(heading_b)
                    added_count += 1
                    n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body)
                    added_count += n
            elif sec_a:
                n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                added_count += n
            elif sec_b:
                n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body)
                added_count += n

        elif strategy == '全部保留':
            # Keep all content from both, A first then B
            if sec_a:
                n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                added_count += n
            if sec_b:
                n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body)
                added_count += n

        else:
            # Unknown strategy, default to A
            print(f"    WARNING: Unknown strategy '{strategy}', defaulting to A")
            if sec_a:
                n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body)
                added_count += n

    print(f"\nTotal elements in merged document: {added_count}")

    # Restore section properties
    if sect_pr is not None:
        master_body.append(sect_pr)
    else:
        # Add default sectPr if none existed
        from docx.oxml import OxmlElement
        sect_pr_elem = OxmlElement('w:sectPr')
        master_body.append(sect_pr_elem)

    # Add comparison summary if requested
    if config.get('add_comparison_summary', True):
        print("Adding comparison summary...")
        summary_elements = _build_comparison_summary_elements(
            config,
            config.get('filename_a', os.path.basename(doc_a_path)),
            config.get('filename_b', os.path.basename(doc_b_path))
        )
        # Insert summary elements at the beginning of master body
        for i, elem in enumerate(summary_elements):
            master_body.insert(i, elem)
        print(f"  Inserted {len(summary_elements)} summary elements at beginning")

    # Save merged document
    print(f"Saving merged document to: {output_path}")
    master.save(output_path)

    # Verify media files
    import zipfile
    with zipfile.ZipFile(output_path, 'r') as z:
        media_files = [f for f in z.namelist() if 'media/' in f and not f.endswith('/')]
        print(f"  Media files in output: {len(media_files)}")

    print("Merge complete!")


def main():
    if len(sys.argv) < 5:
        print("Usage: python execute_merge_simple.py <doc_a> <doc_b> <config.json> <output.docx>")
        sys.exit(1)

    doc_a_path = sys.argv[1]
    doc_b_path = sys.argv[2]
    config_path = sys.argv[3]
    output_path = sys.argv[4]

    # Validate inputs
    if not os.path.exists(doc_a_path):
        print(f"Error: Document A not found: {doc_a_path}", file=sys.stderr)
        sys.exit(1)
    if not os.path.exists(doc_b_path):
        print(f"Error: Document B not found: {doc_b_path}", file=sys.stderr)
        sys.exit(1)
    if not os.path.exists(config_path):
        print(f"Error: Config file not found: {config_path}", file=sys.stderr)
        sys.exit(1)

    # Ensure output directory exists
    output_dir = os.path.dirname(os.path.abspath(output_path))
    if not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)

    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            config = json.load(f)
        merge_documents(doc_a_path, doc_b_path, config, output_path)

    except Exception as e:
        import traceback
        print(f"Error: {e}", file=sys.stderr)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
