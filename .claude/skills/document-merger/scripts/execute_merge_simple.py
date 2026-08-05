#!/usr/bin/env python3
"""
Simplified document merge that concatenates content without complex shape handling.
Usage: python execute_merge_simple.py <doc_a> <doc_b> <config.json> <output.docx>
"""
import sys
import json
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from copy import deepcopy


def load_config(config_path):
    """Load merge configuration from JSON file."""
    with open(config_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def copy_paragraph(source_para, target_doc):
    """Copy a paragraph from source to target document."""
    new_para = target_doc.add_paragraph()

    # Copy paragraph style
    if source_para.style:
        new_para.style = source_para.style

    # Copy paragraph alignment
    new_para.alignment = source_para.alignment

    # Copy paragraph format
    if source_para.paragraph_format:
        new_para.paragraph_format.space_before = source_para.paragraph_format.space_before
        new_para.paragraph_format.space_after = source_para.paragraph_format.space_after

    # Copy runs
    for run in source_para.runs:
        new_run = new_para.add_run(run.text)
        if run.font.bold:
            new_run.font.bold = run.font.bold
        if run.font.italic:
            new_run.font.italic = run.font.italic
        if run.font.underline:
            new_run.font.underline = run.font.underline
        if run.font.size:
            new_run.font.size = run.font.size
        if run.font.name:
            new_run.font.name = run.font.name

    return new_para


def copy_table(source_table, target_doc):
    """Copy a table from source to target document."""
    new_table = target_doc.add_table(
        rows=len(source_table.rows),
        cols=len(source_table.columns)
    )

    # Copy table style
    if source_table.style:
        new_table.style = source_table.style

    # Copy cell content
    for i, row in enumerate(source_table.rows):
        for j, cell in enumerate(row.cells):
            new_cell = new_table.cell(i, j)
            new_cell.text = cell.text

    return new_table


def add_comparison_summary(doc, config, filename_a, filename_b):
    """Add embedded comparison summary to the document."""
    # Title
    doc.add_heading('合并说明', level=1)

    # Description
    desc = doc.add_paragraph()
    run = desc.add_run('本文档由以下两份文档合并而成:')
    run.bold = True

    doc.add_paragraph(f'- 输入A: {filename_a}')
    doc.add_paragraph(f'- 输入B: {filename_b}')

    # Add table
    table = doc.add_table(rows=1, cols=4)
    table.style = 'Table Grid'

    # Header row
    header_cells = table.rows[0].cells
    header_cells[0].text = '章节'
    header_cells[1].text = '输入A'
    header_cells[2].text = '输入B'
    header_cells[3].text = '合并方式'

    # Make header bold
    for cell in header_cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True

    # Add data rows from config
    for item in config.get('comparison_summary', []):
        row_cells = table.add_row().cells
        row_cells[0].text = item.get('chapter', '')
        row_cells[1].text = '✓' if item.get('has_a', False) else '✗'
        row_cells[2].text = '✓' if item.get('has_b', False) else '✗'
        row_cells[3].text = item.get('strategy', '')

    doc.add_page_break()


def merge_documents_simple(doc_a_path, doc_b_path, config, output_path):
    """
    Execute simple merge by concatenating content.

    Args:
        doc_a_path: Path to Input A document
        doc_b_path: Path to Input B document
        config: Merge configuration dict
        output_path: Path for merged output
    """
    # Load documents
    doc_a = Document(doc_a_path)
    doc_b = Document(doc_b_path)

    # Create new document
    merged_doc = Document()

    # Add comparison summary
    if config.get('add_comparison_summary', True):
        add_comparison_summary(
            merged_doc,
            config,
            config.get('filename_a', 'Document A'),
            config.get('filename_b', 'Document B')
        )

    # Copy content from document A
    for element in doc_a.element.body:
        if element.tag.endswith('}p'):  # Paragraph
            # Find the corresponding paragraph object
            for para in doc_a.paragraphs:
                if para._element is element:
                    copy_paragraph(para, merged_doc)
                    break
        elif element.tag.endswith('}tbl'):  # Table
            # Find the corresponding table object
            for table in doc_a.tables:
                if table._element is element:
                    copy_table(table, merged_doc)
                    break

    # Add separator
    merged_doc.add_page_break()

    # Add heading for document B content
    contract_b = config.get('contract_name_b', 'Document B')
    merged_doc.add_heading(f'{contract_b} 内容', level=1)

    # Copy content from document B
    for element in doc_b.element.body:
        if element.tag.endswith('}p'):  # Paragraph
            for para in doc_b.paragraphs:
                if para._element is element:
                    copy_paragraph(para, merged_doc)
                    break
        elif element.tag.endswith('}tbl'):  # Table
            for table in doc_b.tables:
                if table._element is element:
                    copy_table(table, merged_doc)
                    break

    # Save merged document
    merged_doc.save(output_path)
    print(f"Merged document saved to: {output_path}")


def main():
    if len(sys.argv) < 5:
        print("Usage: python execute_merge_simple.py <doc_a> <doc_b> <config.json> <output.docx>")
        sys.exit(1)

    doc_a_path = sys.argv[1]
    doc_b_path = sys.argv[2]
    config_path = sys.argv[3]
    output_path = sys.argv[4]

    try:
        config = load_config(config_path)
        merge_documents_simple(doc_a_path, doc_b_path, config, output_path)

    except Exception as e:
        import traceback
        print(f"Error: {e}", file=sys.stderr)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
