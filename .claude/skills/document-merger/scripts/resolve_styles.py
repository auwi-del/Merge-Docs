#!/usr/bin/env python3
"""
Resolve style conflicts between two docx files at ZIP level.
Usage: python resolve_styles.py <merged.docx> <doc_b.docx> <output.docx>
"""
import sys
import zipfile
import tempfile
import shutil
from lxml import etree


# OOXML namespaces
namespaces = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
}


def qn(tag):
    """Convert a namespace-prefixed tag to Clark notation."""
    prefix, local = tag.split(':')
    return f'{{{namespaces[prefix]}}}{local}'


def extract_styles_from_docx(docx_path):
    """Extract styles.xml content from a docx file."""
    with zipfile.ZipFile(docx_path, 'r') as zf:
        if 'word/styles.xml' in zf.namelist():
            return zf.read('word/styles.xml')
    return None


def resolve_style_conflict(style_a_xml, style_b_xml):
    """
    Resolve style conflicts by using A's styles as base
    and appending B's unique styles.

    Args:
        style_a_xml: bytes of styles.xml from document A
        style_b_xml: bytes of styles.xml from document B

    Returns:
        bytes of resolved styles.xml
    """
    tree_a = etree.fromstring(style_a_xml)
    tree_b = etree.fromstring(style_b_xml)

    # Extract style names from A
    a_style_names = set()
    for style in tree_a.findall('.//w:style', namespaces):
        style_id = style.get(qn('w:styleId'))
        if style_id:
            a_style_names.add(style_id)

    # Append B's unique styles to A
    styles_element = tree_a.find('.//w:styles', namespaces)
    if styles_element is None:
        styles_element = tree_a

    for style in tree_b.findall('.//w:style', namespaces):
        style_id = style.get(qn('w:styleId'))
        if style_id and style_id not in a_style_names:
            # Deep copy the style element
            imported_style = etree.SubElement(styles_element, style.tag)
            for attr_name, attr_value in style.attrib.items():
                imported_style.set(attr_name, attr_value)
            # Copy child elements
            for child in style:
                imported_style.append(child)

    return etree.tostring(tree_a, xml_declaration=True, encoding='UTF-8')


def apply_resolved_styles(merged_docx_path, doc_b_path, output_path):
    """
    Apply resolved styles to merged document.

    Args:
        merged_docx_path: Path to the merged document
        doc_b_path: Path to document B (source of additional styles)
        output_path: Path for output with resolved styles
    """
    # Extract styles from both documents
    style_a = extract_styles_from_docx(merged_docx_path)
    style_b = extract_styles_from_docx(doc_b_path)

    if not style_a or not style_b:
        print("Warning: Could not extract styles from one or both documents")
        shutil.copy2(merged_docx_path, output_path)
        return

    # Resolve conflicts
    resolved_style = resolve_style_conflict(style_a, style_b)

    # Create output by copying merged docx and replacing styles
    shutil.copy2(merged_docx_path, output_path)

    # Replace styles.xml in the output
    with zipfile.ZipFile(output_path, 'r') as zf_in:
        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp:
            tmp_path = tmp.name
            with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as zf_out:
                for item in zf_in.infolist():
                    if item.filename == 'word/styles.xml':
                        zf_out.writestr(item, resolved_style)
                    else:
                        zf_out.writestr(item, zf_in.read(item.filename))

    # Replace original with resolved version
    shutil.move(tmp_path, output_path)
    print(f"Resolved styles saved to: {output_path}")


def main():
    if len(sys.argv) < 4:
        print("Usage: python resolve_styles.py <merged.docx> <doc_b.docx> <output.docx>")
        sys.exit(1)

    merged_docx_path = sys.argv[1]
    doc_b_path = sys.argv[2]
    output_path = sys.argv[3]

    try:
        apply_resolved_styles(merged_docx_path, doc_b_path, output_path)

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
