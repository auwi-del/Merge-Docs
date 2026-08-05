#!/usr/bin/env python3
"""
Execute document merge based on confirmed configuration.
Usage: python execute_merge.py <doc_a> <doc_b> <config.json> <output.docx>
"""
import sys
import json
from docx import Document
from docxcompose.composer import Composer
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


def load_config(config_path):
    """Load merge configuration from JSON file."""
    with open(config_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def create_cover_page(doc, contract_name, company_name, date):
    """Create a new cover page with merged contract name."""
    # Add title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(contract_name)
    run.font.size = Pt(26)
    run.font.bold = True

    # Add company name
    company = doc.add_paragraph()
    company.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = company.add_run(company_name)
    run.font.size = Pt(16)

    # Add date
    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = date_para.add_run(date)
    run.font.size = Pt(14)

    # Add page break
    doc.add_page_break()


def add_comparison_summary(doc, config, filename_a, filename_b):
    """Add embedded comparison summary to the document."""
    # Title
    title = doc.add_heading('合并说明', level=1)

    # Description
    desc = doc.add_paragraph()
    desc.add_run('本文档由以下两份文档合并而成:').bold = True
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


def merge_documents(doc_a_path, doc_b_path, config, output_path):
    """
    Execute merge based on configuration.

    Args:
        doc_a_path: Path to Input A document
        doc_b_path: Path to Input B document
        config: Merge configuration dict
        output_path: Path for merged output
    """
    # Load documents
    doc_a = Document(doc_a_path)
    doc_b = Document(doc_b_path)

    # Create master document starting with A
    master = doc_a
    composer = Composer(master)

    # If custom cover page is specified, create it
    if config.get('custom_cover'):
        cover_config = config['custom_cover']
        # Note: This would need to be inserted at the beginning
        # For now, we'll use docxcompose which appends

    # Add comparison summary if requested
    if config.get('add_comparison_summary', True):
        add_comparison_summary(
            master,
            config,
            config.get('filename_a', 'Document A'),
            config.get('filename_b', 'Document B')
        )

    # Append document B
    # docxcompose handles image/table/style migration automatically
    composer.append(doc_b)

    # Save merged document
    composer.save(output_path)
    print(f"Merged document saved to: {output_path}")


def main():
    if len(sys.argv) < 5:
        print("Usage: python execute_merge.py <doc_a> <doc_b> <config.json> <output.docx>")
        sys.exit(1)

    doc_a_path = sys.argv[1]
    doc_b_path = sys.argv[2]
    config_path = sys.argv[3]
    output_path = sys.argv[4]

    try:
        config = load_config(config_path)
        merge_documents(doc_a_path, doc_b_path, config, output_path)

    except Exception as e:
        import traceback
        print(f"Error: {e}", file=sys.stderr)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
