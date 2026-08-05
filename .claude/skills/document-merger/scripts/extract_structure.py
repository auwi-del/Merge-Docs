#!/usr/bin/env python3
"""
Extract document structure (headings) from .docx files.
Usage: python extract_structure.py <docx_path>
Output: JSON with heading hierarchy
"""
import sys
import json
from docx import Document


def extract_headings(docx_path):
    """
    Extract all headings with their levels and text from a docx file.

    Returns:
        List of dicts with 'level', 'text', 'style' keys
    """
    doc = Document(docx_path)
    headings = []

    for para in doc.paragraphs:
        if para.style.name.startswith('Heading'):
            text = para.text.strip()

            # Skip empty headings
            if not text:
                continue

            try:
                level = int(para.style.name.replace('Heading ', ''))
            except ValueError:
                # Handle non-standard heading styles
                level = 1

            headings.append({
                'level': level,
                'text': text,
                'style': para.style.name
            })

    return headings


def extract_contract_name(docx_path):
    """
    Extract contract/product name from the first page of a document.
    Looks for title-like text (Heading 1 or large font).

    Returns:
        Contract name string or None
    """
    doc = Document(docx_path)
    contract_name = None

    # Try to find from first few paragraphs
    for i, para in enumerate(doc.paragraphs[:20]):  # Check first 20 paragraphs
        text = para.text.strip()
        if not text:
            continue

        # Check if it's a Heading 1
        if para.style.name == 'Heading 1':
            contract_name = text
            break

        # Check if it has large font (likely title)
        if para.runs:
            max_font_size = max(
                (run.font.size for run in para.runs if run.font.size),
                default=None
            )
            if max_font_size and max_font_size.pt >= 20:  # 20pt or larger
                contract_name = text
                break

    # Remove common suffixes
    suffixes_to_remove = [
        '需求规格说明书',
        '概要设计说明书',
        '详细设计说明书',
        '需求规格说明',
        '概要设计',
        '详细设计'
    ]

    if contract_name:
        for suffix in suffixes_to_remove:
            if contract_name.endswith(suffix):
                contract_name = contract_name[:-len(suffix)].strip()
                break

    return contract_name


def build_hierarchy(headings):
    """
    Build a hierarchical structure from flat heading list.

    Returns:
        Nested dict representing document structure
    """
    root = {'children': []}
    stack = [(0, root)]  # (level, node)

    for h in headings:
        level = h['level']
        node = {
            'level': level,
            'text': h['text'],
            'style': h['style'],
            'children': []
        }

        # Pop stack until we find a parent
        while stack and stack[-1][0] >= level:
            stack.pop()

        # Add to parent's children
        parent = stack[-1][1]
        parent['children'].append(node)

        # Push current node
        stack.append((level, node))

    return root


def main():
    if len(sys.argv) < 2:
        print("Usage: python extract_structure.py <docx_path>")
        sys.exit(1)

    docx_path = sys.argv[1]

    try:
        headings = extract_headings(docx_path)
        contract_name = extract_contract_name(docx_path)
        hierarchy = build_hierarchy(headings)

        result = {
            'file': docx_path,
            'contract_name': contract_name,
            'total_headings': len(headings),
            'headings': headings,
            'hierarchy': hierarchy['children']
        }

        print(json.dumps(result, ensure_ascii=False, indent=2))

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
