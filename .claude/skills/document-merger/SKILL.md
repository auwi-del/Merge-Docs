---
name: document-merger
description: >
  Merge two paired contract documents (.docx files) into a single unified document.
  Use this skill when the user provides two docx files that need to be combined,
  such as contract documents, requirement specifications, design documents, or
  any paired technical documents. Triggers include: "merge documents", "combine docs",
  "合并文档", "合并合同", or when two .docx files are provided together for merging.
  Handles dynamic structure extraction, semantic comparison, and intelligent merging
  with user confirmation. Do NOT use for PDF files, single document editing, or
  simple copy-paste operations.
  KEY FEATURE: Preserves ALL original formatting (fonts, sizes, colors, styles) by
  directly copying XML elements rather than recreating content.
---

# Document Merger

Merge two paired contract documents into a unified document with intelligent structure comparison and user-controlled merge strategies.

**CRITICAL: Format Preservation** - This skill preserves ALL original document formatting by directly copying XML elements. Fonts, sizes, colors, styles, and alignment are all maintained in the merged output.

## Overview

This skill merges two .docx files that represent related products or projects being combined into one. It dynamically extracts document structure, generates comparison reports, and executes merges based on user-confirmed strategies.

**Core Principle:** Never assume document structure - extract it dynamically from the input files.

## Workflow

```
Input A.docx + Input B.docx
         │
         ▼
    ┌─────────────┐
    │ Extract      │  Read Heading 1/2/3/4/5 structures
    │ Skeleton     │  + paragraphs, tables, image references
    └──────┬──────┘
           ▼
    ┌─────────────┐
    │ Generate     │  Markdown table comparing structures
    │ Comparison   │  Identify: same, similar, different, unique
    └──────┬──────┘
           ▼
    ┌─────────────┐
    │ Wait for     │  User confirms or adjusts strategies
    │ Confirmation │
    └──────┬──────┘
           ▼
    ┌─────────────┐
    │ Execute      │  Merge by confirmed strategy
    │ Merge        │  WITH FORMAT PRESERVATION (XML copy)
    └─────────────┘
         │
         ▼
    Output: merged.docx with ALL original formatting preserved
```

## Step 1: Extract Document Structure

Read both input documents and extract their complete heading hierarchy.

### 1.1 Read Input Files

The user will provide either:
- Two file paths directly
- A directory containing paired documents
- A prompt like "merge these two documents"

**Accept inputs as:**
- Absolute file paths: `C:\path\to\docA.docx`
- Relative paths from current directory
- Directory path (find paired .docx files inside)

### 1.2 Extract Headings

Use Python to extract all headings from both documents:

```python
from docx import Document

def extract_headings(docx_path):
    """Extract all headings with their levels and text."""
    doc = Document(docx_path)
    headings = []
    for para in doc.paragraphs:
        if para.style.name.startswith('Heading'):
            level = int(para.style.name.replace('Heading ', ''))
            headings.append({
                'level': level,
                'text': para.text.strip(),
                'style': para.style.name
            })
    return headings
```

### 1.3 Extract Contract Names

From the first page of each document, extract the product/contract name:
- Look for title-like text (usually Heading 1 or large font text)
- Remove document type suffixes like "需求规格说明书", "概要设计说明书"
- Store as `contract_name_a` and `contract_name_b`

## Step 2: Generate Comparison Report

Create a markdown table comparing the two document structures.

### 2.1 Alignment Algorithm

Align headings from both documents by:
1. Match identical headings (same level, same text)
2. Match semantically similar headings (same level, similar meaning)
3. Mark unique headings (exist in only one document)

### 2.2 Comparison Table Format

Generate this exact markdown table:

```markdown
# 文档骨架对比报告

**输入A:** {filename_a}
**输入B:** {filename_b}
**合同名A:** {contract_name_a}
**合同名B:** {contract_name_b}

| 章节层级 | 输入A标题 | 输入B标题 | 对比结论 | 合并策略 |
|---------|----------|----------|---------|---------|
| H1-1    | 引言      | 引言      | 相同     | 相似度判定 |
| H2-1.1  | 用户范围  | 用户背景  | 不同(语义对应) | 并列展示 |
| H2-1.2  | 术语定义  | 术语定义  | 相同     | 相似度判定 |
| H2-1.3  | 需求范围  | (无)      | 仅A有   | 采用A |
| H1-2    | 总体描述  | 系统概述  | 不同(语义对应) | 并列展示 |
| ...     | ...      | ...      | ...     | ... |
```

### 2.3 Comparison Conclusions

| Conclusion | Meaning |
|-----------|---------|
| **相同** | Titles are identical or highly similar |
| **不同(语义对应)** | Different titles but describe same category of content |
| **不同(无对应)** | Different titles, no semantic correspondence |
| **仅A有** | Only exists in Input A |
| **仅B有** | Only exists in Input B |

### 2.4 Merge Strategies

| Strategy | When to use |
|---------|-------------|
| **相似度判定** | Compare content similarity; if similar use A, if different show side-by-side |
| **并列展示** | Content is necessarily different; show both with contract names |
| **采用A** | Only in A; use A's content directly |
| **采用B** | Only in B; use B's content directly |
| **全部保留** | Core functional chapters; keep all modules from both documents |

## Step 3: Wait for User Confirmation

**CRITICAL:** Do NOT proceed to merge until the user confirms the strategy.

Present the comparison report and ask:

```markdown
## 请确认合并策略

以上是文档骨架对比报告。请确认：
1. 是否需要调整某些章节的合并策略？
2. 是否需要重新编排章节顺序？
3. 是否需要跳过某些章节？

回复"确认"继续执行合并，或提出修改意见。
```

Wait for explicit user confirmation before proceeding.

## Step 4: Execute Merge

After user confirmation, execute the merge using the confirmed strategies.

### 4.0 Format Preservation (CRITICAL)

**The merged document MUST preserve ALL original formatting.** This is achieved by:

1. **Direct XML Copy** - Copy paragraph and table XML elements directly
2. **No Format Recreation** - Do NOT recreate content with new formatting
3. **Preserve All Attributes** - Fonts, sizes, colors, styles, alignment, indentation

**What is preserved:**
- ✅ Font names (e.g., 黑体, 宋体, Arial)
- ✅ Font sizes (e.g., 26pt, 14pt)
- ✅ Bold, italic, underline styles
- ✅ Text colors
- ✅ Paragraph alignment
- ✅ Line spacing
- ✅ Table structure and styles
- ✅ Images and shapes

**What is NOT preserved:**
- ❌ Document properties (author, created date)
- ❌ Track changes and comments
- ❌ Custom XML parts

### 4.1 Merge Rules

#### Cover Page (封面)
- Extract contract names from both documents' first pages
- New cover uses combined name (user-specified, or concatenate A+B)
- Company name and date from Input A

#### Document Info / Version History (文档信息/版本记录)
- **Similar** → Use Input A's content
- **Different** → Show side-by-side with contract names as sub-headings

#### Chapter-by-Chapter Merge

For each heading level, apply the confirmed strategy:

**Same structure (identical titles):**
- Compare content similarity
- Similar → Use A's content
- Different → Show side-by-side

**Different but corresponding (semantic match):**
- Keep both contents
- Show side-by-side with contract names as sub-headings

**Only in one document:**
- Use that document's content directly

**Core functional chapters (Heading 3/4/5):**
- Keep ALL modules from both documents
- Order: A's modules first, then B's modules (or user-specified order)
- Preserve all sub-functions under each module

### 4.2 Side-by-Side Format

When showing content side-by-side:

```
{合同名A (宋体四号)}
{Input A's content for this section}

{合同名B (宋体四号)}
{Input B's content for this section}
```

### 4.3 Output Format Requirements

- Preserve original heading hierarchy
- Maintain complete table of contents structure
- Retain images, tables, and non-text content
- Use contract names as sub-headings for side-by-side sections

### 4.4 Embedded Comparison Summary

Insert a brief comparison report in the merged document, after version history and before main content:

```markdown
# 合并说明

本文档由以下两份文档合并而成:
- 输入A: {filename_a}
- 输入B: {filename_b}

| 章节 | 输入A | 输入B | 合并方式 |
|-----|-------|-------|---------|
| {H1标题} | ✓ | ✓ | 相似,取A |
| {H1标题} | ✓ | ✓ | 不同,并列 |
| {H1标题} | ✓ | ✗ | 仅A,采用A |
| {H1标题} | ✗ | ✓ | 仅B,采用B |
| {H2标题} | ✓ | ✓ | 不同,并列 |
| ... | ... | ... | ... |
```

Only list Heading 1 and key Heading 2 levels. Use short labels:
- "相似,取A" / "不同,并列" / "仅A,采用A" / "仅B,采用B" / "全部保留"

## Step 5: Technical Implementation

### 5.1 Required Libraries

| Library | Purpose |
|---------|---------|
| python-docx | Read document structure, extract headings, paragraphs, tables |
| lxml | XML manipulation for format-preserving merge |
| docxcompose | Optional - may fail on complex documents |

### 5.2 Merge Approaches

**Approach 1: XML Copy (Recommended - Preserves All Formatting)**
- Directly copies paragraph and table XML elements
- Preserves ALL formatting: fonts, sizes, colors, styles, alignment
- Most reliable approach
- Use when format preservation is critical

**Approach 2: docxcompose (Optional)**
- Handles images, tables, styles automatically
- May fail on documents with complex shapes or corrupted references
- Use only if Approach 1 fails

**Approach 3: Simple Concatenation (Fallback)**
- Copies text content and recreates formatting
- May lose some formatting details
- Use only if both above approaches fail

### 5.3 Format-Preserving Merge (Recommended)

**Core Principle:** Copy XML elements directly to preserve all formatting.

```python
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def copy_paragraph_with_format(source_para, target_doc):
    """
    Copy paragraph with complete formatting preservation.
    Directly copies XML to retain all format information.
    """
    # Get source paragraph XML
    para_xml = source_para._element

    # Create new paragraph element
    new_para_xml = OxmlElement('w:p')

    # Copy paragraph properties (including style, alignment, etc.)
    if para_xml.find(qn('w:pPr')) is not None:
        pPr = para_xml.find(qn('w:pPr'))
        new_pPr = OxmlElement('w:pPr')

        # Copy all attributes
        for attr in pPr.attrib:
            new_pPr.set(attr, pPr.get(attr))

        # Copy child elements (alignment, indentation, etc.)
        for child in pPr:
            new_pPr.append(child)

        new_para_xml.append(new_pPr)

    # Copy all run elements (contains text and formatting)
    for run in para_xml.findall(qn('w:r')):
        new_run = OxmlElement('w:r')

        # Copy run properties
        if run.find(qn('w:rPr')) is not None:
            rPr = run.find(qn('w:rPr'))
            new_rPr = OxmlElement('w:rPr')

            # Copy all format properties
            for child in rPr:
                new_rPr.append(child)

            new_run.append(new_rPr)

        # Copy text content
        if run.find(qn('w:t')) is not None:
            t = run.find(qn('w:t'))
            new_t = OxmlElement('w:t')
            new_t.text = t.text
            # Preserve spaces
            if t.get(qn('xml:space')):
                new_t.set(qn('xml:space'), t.get(qn('xml:space')))
            new_run.append(new_t)

        new_para_xml.append(new_run)

    # Copy hyperlinks (if any)
    for hyperlink in para_xml.findall(qn('w:hyperlink')):
        new_para_xml.append(hyperlink)

    return new_para_xml

def copy_table_with_format(source_table, target_doc):
    """
    Copy table with complete formatting preservation.
    """
    # Directly copy entire table XML
    return source_table._element

def copy_document_content_preserve_format(source_path, target_doc, part_title):
    """
    Copy document content with complete format preservation.
    """
    source_doc = Document(source_path)

    # Add section title
    target_doc.add_heading(part_title, level=1)
    target_doc.add_paragraph()

    # Get target document body element
    target_body = target_doc.element.body

    # Iterate through all elements in source document
    for element in source_doc.element.body:
        # Check element type
        tag = element.tag.split('}')[-1] if '}' in element.tag else element.tag

        if tag == 'p':  # Paragraph
            # Check if it's a heading
            pPr = element.find(qn('w:pPr'))
            if pPr is not None:
                pStyle = pPr.find(qn('w:pStyle'))
                if pStyle is not None and pStyle.get(qn('w:val')).startswith('Heading'):
                    # It's a heading, extract text and create new heading
                    text_elements = element.findall('.//' + qn('w:t'))
                    text = ''.join([t.text for t in text_elements if t.text])
                    if text.strip():
                        level = int(pStyle.get(qn('w:val')).replace('Heading ', ''))
                        target_doc.add_heading(text, level=level)
                    continue

            # Regular paragraph, copy XML directly
            target_body.append(element)

        elif tag == 'tbl':  # Table
            # Copy table XML directly
            target_body.append(element)

        elif tag == 'sectPr':  # Section properties
            # Skip, use target document's section properties
            pass
```

### 5.4 Cover Page Creation

Create cover page with proper formatting:

```python
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def add_cover_page(doc, contract_name_a, contract_name_b):
    """Add cover page with proper formatting."""
    # Add empty lines
    for _ in range(5):
        doc.add_paragraph()

    # Add title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("需求规格说明书")
    run.font.size = Pt(26)
    run.font.bold = True
    run.font.name = '黑体'
    # Set Chinese font
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

    doc.add_paragraph()

    # Add contract names
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run(f"{contract_name_a} & {contract_name_b}")
    run.font.size = Pt(22)
    run.font.name = '黑体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

    doc.add_paragraph()
    doc.add_paragraph()

    # Add date
    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = date_para.add_run("2024年")
    run.font.size = Pt(14)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    doc.add_page_break()
```

### 5.5 Complete Merge Execution

```python
def merge_documents(doc_a_path, doc_b_path, output_path, contract_name_a, contract_name_b):
    """
    Execute complete document merge with format preservation.

    Args:
        doc_a_path: Path to Input A document
        doc_b_path: Path to Input B document
        output_path: Path for merged output
        contract_name_a: Contract name from document A
        contract_name_b: Contract name from document B
    """
    print("Starting document merge...")

    # Create new document
    merged_doc = Document()

    # 1. Add cover page
    print("Adding cover page...")
    add_cover_page(merged_doc, contract_name_a, contract_name_b)

    # 2. Add merge summary
    print("Adding merge summary...")
    add_merge_summary(merged_doc, doc_a_path, doc_b_path)

    # 3. Copy document A content (preserve format)
    print("Copying document A content...")
    copy_document_content_preserve_format(doc_a_path, merged_doc, f"第一部分：{contract_name_a}")

    # Add page break
    merged_doc.add_page_break()

    # 4. Copy document B content (preserve format)
    print("Copying document B content...")
    copy_document_content_preserve_format(doc_b_path, merged_doc, f"第二部分：{contract_name_b}")

    # 5. Save merged document
    print(f"Saving merged document to: {output_path}")
    merged_doc.save(output_path)

    print("Merge complete!")
```

### 5.6 Style Conflict Resolution (If Needed)

When merging, resolve style conflicts by using A's styles as base and appending B's unique styles:

```python
from lxml import etree

def resolve_style_conflict(style_a_xml, style_b_xml):
    """
    Strategy: Use document A's styles as base,
    append document B's unique styles to target styles.xml
    """
    tree_a = etree.fromstring(style_a_xml)
    tree_b = etree.fromstring(style_b_xml)

    # Extract style names from A
    a_style_names = {
        s.get(qn('w:styleId'))
        for s in tree_a.findall('.//w:style', namespaces)
    }

    # Append B's unique styles to A
    for style in tree_b.findall('.//w:style', namespaces):
        if style.get(qn('w:styleId')) not in a_style_names:
            tree_a.append(style)

    return etree.tostring(tree_a, xml_declaration=True, encoding='UTF-8')
```

## Usage Examples

### Example 1: Direct file paths
```
User: Merge these two documents:
- C:\docs\contract_a.docx
- C:\docs\contract_b.docx
```

### Example 2: Directory input
```
User: Merge the documents in C:\docs\paired_documents\
```

### Example 3: Chinese prompt
```
用户: 合并这两个需求规格说明书
输入A: 合理用药监测系统需求规格说明书.docx
输入B: 实时审方系统需求规格说明书.docx
```

## Error Handling

| Error | Solution |
|-------|---------|
| File not found | Verify path exists, check for typos |
| Not a .docx file | Only .docx format supported |
| No headings found | Document may use custom styles; check style names |
| Permission denied | Close document in Word, retry |
| Style conflicts | Use ZIP-level resolution script |
| Format lost | Use XML copy approach (Section 5.3) |
| docxcompose fails | Use XML copy approach instead |

## Best Practices

### Format Preservation
1. **Always use XML copy approach** - Never recreate content with new formatting
2. **Verify output** - Check that fonts, sizes, and styles match originals
3. **Test with real documents** - Practice with sample documents before production use

### Merge Strategy
1. **Extract structure first** - Always compare structures before merging
2. **Get user confirmation** - Never merge without user approval
3. **Document decisions** - Record merge strategy in the output document

### Error Prevention
1. **Check file permissions** - Ensure files are not open in Word
2. **Validate input files** - Verify files are valid .docx format
3. **Backup originals** - Keep original files unchanged

## Output

The merged document will be saved as:
- `{filename_a}_merged.docx` (default)
- Or user-specified output path

The document includes:
1. New cover page with combined contract name
2. Document info / version history
3. Embedded comparison summary
4. Merged content following confirmed strategies
5. **ALL original formatting preserved** (fonts, sizes, colors, styles)
6. All images, tables, and non-text content preserved

**Format Verification:**
After merge, verify that:
- Font names match original documents
- Font sizes match original documents
- Bold/italic styles are preserved
- Table structures are intact
- Images are displayed correctly
