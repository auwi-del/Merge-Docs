#!/usr/bin/env python3
"""
Generate paragraph-level comparison report between two documents.
Outputs a markdown file with a single table comparing paragraphs section by section.

Usage: python generate_paragraph_comparison.py <doc_a> <doc_b> <output.md>
"""
import sys
import os
import difflib
from docx import Document
from lxml import etree

# Import section extraction from execute_merge_simple
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from execute_merge_simple import extract_sections, _text_content, qn


# Truncation length for paragraph preview
PREVIEW_LENGTH = 40


def truncate_text(text, max_len=PREVIEW_LENGTH):
    """Truncate text to max_len characters, adding '...' if truncated."""
    text = text.strip().replace('\n', ' ').replace('\r', ' ')
    if len(text) <= max_len:
        return text
    return text[:max_len] + '...'


def extract_paragraphs_by_section(sections):
    """
    Extract paragraphs grouped by section.

    Returns:
        List of dicts: {'heading': str, 'paragraphs': [str, ...]}
    """
    result = []
    for sec in sections:
        paragraphs = []
        for elem in sec['elements']:
            # Only process paragraph elements (w:p), skip tables
            if etree.QName(elem.tag).localname == 'p':
                text = _text_content([elem])
                if text:  # Skip empty paragraphs
                    paragraphs.append(text)
        result.append({
            'heading': sec['heading'] or '(前言/封面)',
            'level': sec['level'],
            'paragraphs': paragraphs
        })
    return result


def compare_paragraphs(paras_a, paras_b):
    """
    Compare two lists of paragraphs and return aligned results.

    Returns:
        List of tuples: (text_a, text_b, conclusion)
        - text_a/text_b: str or None
        - conclusion: '相同' | '不同' | 'A独有' | 'B独有'
    """
    results = []
    used_b = set()

    for i, pa in enumerate(paras_a):
        best_match = None
        best_ratio = 0.0

        for j, pb in enumerate(paras_b):
            if j in used_b:
                continue
            ratio = difflib.SequenceMatcher(None, pa, pb).ratio()
            if ratio > best_ratio:
                best_ratio = ratio
                best_match = j

        if best_match is not None and best_ratio >= 0.75:
            # Matched
            used_b.add(best_match)
            if best_ratio >= 0.95:
                results.append((pa, paras_b[best_match], '相同'))
            else:
                results.append((pa, paras_b[best_match], '不同'))
        else:
            # No match - A unique
            results.append((pa, None, 'A独有'))

    # Remaining B paragraphs are B-unique
    for j, pb in enumerate(paras_b):
        if j not in used_b:
            results.append((None, pb, 'B独有'))

    return results


def generate_markdown_report(filename_a, filename_b, sections_a, sections_b, aligned_headings):
    """
    Generate markdown comparison report.

    Args:
        filename_a: name of input A file
        filename_b: name of input B file
        sections_a: paragraph data from A (list of {heading, paragraphs})
        sections_b: paragraph data from B (list of {heading, paragraphs})
        aligned_headings: list of (heading_a, heading_b, conclusion, strategy) from comparison

    Returns:
        Markdown string
    """
    lines = []
    lines.append('# 文档段落对比报告\n')
    lines.append(f'**输入A:** {filename_a}')
    lines.append(f'**输入B:** {filename_b}')
    lines.append('')
    lines.append('| 章节 | 段落# | 输入A | 输入B | 对比结论 |')
    lines.append('|------|-------|-------|-------|---------|')

    # Build section lookup for B
    sec_b_by_heading = {}
    for sec in sections_b:
        sec_b_by_heading[sec['heading']] = sec

    para_counter = 0

    for sec_a_data in sections_a:
        heading_a = sec_a_data['heading']
        paras_a = sec_a_data['paragraphs']

        # Find matching section in B
        sec_b_data = None
        for sec_b in sections_b:
            if sec_b['heading'] == heading_a:
                sec_b_data = sec_b
                break
            # Fuzzy match
            ratio = difflib.SequenceMatcher(None, sec_b['heading'], heading_a).ratio()
            if ratio > 0.7:
                sec_b_data = sec_b
                break

        paras_b = sec_b_data['paragraphs'] if sec_b_data else []

        # Compare paragraphs
        comparisons = compare_paragraphs(paras_a, paras_b)

        for text_a, text_b, conclusion in comparisons:
            para_counter += 1
            preview_a = truncate_text(text_a) if text_a else '(无)'
            preview_b = truncate_text(text_b) if text_b else '(无)'
            lines.append(f'| {heading_a} | §{para_counter} | {preview_a} | {preview_b} | {conclusion} |')

    # Add B-only sections
    matched_b_headings = set()
    for sec_a_data in sections_a:
        for sec_b in sections_b:
            if sec_b['heading'] == sec_a_data['heading']:
                matched_b_headings.add(sec_b['heading'])
                break
            ratio = difflib.SequenceMatcher(None, sec_b['heading'], sec_a_data['heading']).ratio()
            if ratio > 0.7:
                matched_b_headings.add(sec_b['heading'])
                break

    for sec_b_data in sections_b:
        if sec_b_data['heading'] not in matched_b_headings:
            for pb in sec_b_data['paragraphs']:
                para_counter += 1
                preview_b = truncate_text(pb)
                lines.append(f'| {sec_b_data["heading"]} | §{para_counter} | (无) | {preview_b} | B独有 |')

    return '\n'.join(lines)


def main():
    if len(sys.argv) < 4:
        print("Usage: python generate_paragraph_comparison.py <doc_a> <doc_b> <output.md>")
        sys.exit(1)

    doc_a_path = sys.argv[1]
    doc_b_path = sys.argv[2]
    output_path = sys.argv[3]

    # Load documents
    print(f"Loading document A: {doc_a_path}")
    doc_a = Document(doc_a_path)
    print(f"Loading document B: {doc_b_path}")
    doc_b = Document(doc_b_path)

    # Extract sections
    print("Extracting sections from A...")
    sections_a_raw = extract_sections(doc_a)
    sections_a = extract_paragraphs_by_section(sections_a_raw)
    print(f"  Found {len(sections_a)} sections in A")

    print("Extracting sections from B...")
    sections_b_raw = extract_sections(doc_b)
    sections_b = extract_paragraphs_by_section(sections_b_raw)
    print(f"  Found {len(sections_b)} sections in B")

    # Generate report
    filename_a = os.path.basename(doc_a_path)
    filename_b = os.path.basename(doc_b_path)

    report = generate_markdown_report(
        filename_a, filename_b,
        sections_a, sections_b,
        []  # aligned_headings not needed for paragraph-level report
    )

    # Save to file
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(report)

    print(f"Report saved to: {output_path}")


if __name__ == '__main__':
    main()
