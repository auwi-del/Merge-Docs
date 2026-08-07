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

### 2.2.1 Report File Output (REQUIRED)

**Every merge MUST generate and save a paragraph-level comparison report as a `.md` file.**

The report is saved to the input files' directory as: `merge_plan_{YYYY-MM-DD}.md`

Use the script:
```bash
python .claude/skills/document-merger/scripts/generate_paragraph_comparison.py <doc_a> <doc_b> <output.md>
```

Report format:
- Single markdown table with all paragraphs
- Grouped by chapter/section name
- Each paragraph truncated to ~40 characters + "..."
- Columns: 章节 | 段落# | 输入A | 输入B | 对比结论

Example:
| 章节 | 段落# | 输入A | 输入B | 对比结论 |
|------|-------|-------|-------|---------|
| 引言 | §1 | "本文档旨在..." | "本文档旨在..." | 相同 |
| 引言 | §2 | "适用范围包括..." | (无) | A独有 |
| 术语定义 | §1 | "API: 应用程序..." | "API: 接口..." | 不同 |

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
| **并列展示** | Content is necessarily different; show both with color coding (A=black, B=blue) |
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

After confirmation, generate the `merge_plan` config JSON. Each entry in `merge_plan` corresponds to one row in the comparison report:

```json
{
  "merge_plan": [
    {"heading": "引言", "level": 1, "strategy": "采用A", "has_a": true, "has_b": true},
    {"heading": "用户范围", "level": 2, "strategy": "并列展示", "has_a": true, "has_b": true},
    {"heading": "功能需求", "level": 1, "strategy": "全部保留", "has_a": true, "has_b": true}
  ]
}
```

## Step 4: Execute Merge

After user confirmation, execute the merge using the merge_plan in the config. The script reads each merge_plan entry and applies the corresponding strategy (采用A, 采用B, 并列展示, 相似度判定, 全部保留) to build the merged document section by section.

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
- **Different** → Show side-by-side with color coding (A=black, B=blue, no sub-headings)

#### Chapter-by-Chapter Merge

For each heading level, apply the confirmed strategy:

**Same structure (identical titles):**
- Compare content similarity
- Similar → Use A's content
- Different → Show side-by-side

**Different but corresponding (semantic match):**
- Keep both contents
- Show side-by-side with color coding (A=black, B=blue, no sub-headings)

**Only in one document:**
- Use that document's content directly

**Core functional chapters (Heading 3/4/5):**
- Keep ALL modules from both documents
- Order: A's modules first, then B's modules (or user-specified order)
- Preserve all sub-functions under each module

### 4.2 Side-by-Side Format

When showing content side-by-side, use **color coding** instead of sub-headings:

- Input A content → **Black text** (RGB 0,0,0)
- Input B content → **Blue text** (RGB 0,0,255)

No contract name sub-headings are inserted. The color alone identifies the source.

**Purpose:** This allows后期统一调色 to de-identify content sources — simply change all text to the same color.

### 4.3 Output Format Requirements

- Preserve original heading hierarchy
- Maintain complete table of contents structure
- Retain images, tables, and non-text content
- Use color coding for side-by-side sections (A=black, B=blue)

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
| difflib | Content similarity comparison for "相似度判定" strategy |

### 5.2 Config Format: merge_plan

The config JSON must include a `merge_plan` field — an ordered list of chapter entries that controls exactly how each section is merged:

```json
{
  "filename_a": "文档A.docx",
  "filename_b": "文档B.docx",
  "contract_name_a": "合同名A",
  "contract_name_b": "合同名B",
  "add_comparison_summary": true,
  "comparison_summary": [
    {"chapter": "引言", "has_a": true, "has_b": true, "strategy": "相似度判定"},
    {"chapter": "功能需求", "has_a": true, "has_b": true, "strategy": "全部保留"}
  ],
  "merge_plan": [
    {"heading": "引言", "level": 1, "strategy": "采用A", "has_a": true, "has_b": true},
    {"heading": "用户范围", "level": 2, "strategy": "并列展示", "has_a": true, "has_b": true},
    {"heading": "术语定义", "level": 2, "strategy": "相似度判定", "has_a": true, "has_b": true},
    {"heading": "需求范围", "level": 2, "strategy": "采用A", "has_a": true, "has_b": false},
    {"heading": "总体描述", "level": 1, "strategy": "并列展示", "has_a": true, "has_b": true},
    {"heading": "功能需求", "level": 1, "strategy": "全部保留", "has_a": true, "has_b": true},
    {"heading": "实时审方系统", "level": 3, "strategy": "采用B", "has_a": false, "has_b": true}
  ]
}
```

**merge_plan entry fields:**

| Field | Type | Description |
|-------|------|-------------|
| `heading` | string | Heading text to match in the document |
| `level` | int | Heading level (1=H1, 2=H2, etc.) |
| `strategy` | string | One of: 采用A, 采用B, 并列展示, 相似度判定, 全部保留 |
| `has_a` | bool | Whether this section exists in document A |
| `has_b` | bool | Whether this section exists in document B |

**The merge_plan determines:**
1. **Order** — sections appear in the merged document in the order listed
2. **Source** — which document(s) to take content from
3. **Strategy** — how to combine content when both documents have the section

### 5.3 Merge Strategies

| Strategy | Behavior |
|----------|----------|
| **采用A** | Copy only A's content for this section (black text) |
| **采用B** | Copy only B's content for this section (blue text) |
| **并列展示** | A's content in black, B's content in blue, no sub-headings |
| **相似度判定** | Compare text similarity: ≥75% → use A (black); <75% → A black + B blue |
| **全部保留** | A's content in black, B's content in blue, no sub-headings |

### 5.4 Interleaved Merge Execution

The merge script (`execute_merge_simple.py`) implements true interleaved merging:

**How it works:**
1. Load both documents; use doc_a as master (preserves styles, numbering)
2. Extract "sections" from each document — content blocks delimited by headings
3. Clear the master's body XML
4. For each entry in `merge_plan`, find the matching section and copy its elements
5. When copying from doc_b, remap image relationship IDs so images display correctly
6. Insert the comparison summary at the beginning

**Section extraction:** Each section = a heading + all paragraphs/tables until the next heading of equal or higher level.

**Image handling:** When copying elements from doc_b, the script:
- Scans for `a:blip r:embed/r:link` and `v:imagedata r:id` references
- Copies the corresponding image blob from doc_b's media parts
- Creates new relationship IDs in the master document
- Updates all references in the copied XML

**Style handling:** When copying elements from doc_b, referenced styles are automatically copied to the master if they don't already exist.

### 5.5 Output Path

Always output to the same directory as the input files:
```python
import os

def get_output_path(doc_a_path, doc_b_path):
    """Generate output path in the same directory as input files."""
    input_dir = os.path.dirname(os.path.abspath(doc_a_path))
    base_a = os.path.splitext(os.path.basename(doc_a_path))[0]
    base_b = os.path.splitext(os.path.basename(doc_b_path))[0]
    output_filename = f"合并-{base_a}+{base_b}.docx"
    return os.path.join(input_dir, output_filename)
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
