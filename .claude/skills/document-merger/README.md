# Document Merger Skill

A Claude skill for merging paired contract documents (.docx files) with intelligent structure comparison and user-controlled merge strategies.

## Overview

This skill merges two .docx files that represent related products or projects being combined into one. It dynamically extracts document structure, generates comparison reports, and executes merges based on user-confirmed strategies.

## Features

- **Dynamic Structure Extraction**: Automatically extracts heading hierarchy (H1-H5) from input documents
- **Semantic Comparison**: Identifies matching, similar, and unique sections between documents
- **Comparison Report**: Generates markdown table showing structure alignment and merge strategies
- **User Confirmation**: Waits for user approval before executing merge
- **Intelligent Merging**: Applies different strategies based on section similarity
- **Style Preservation**: Maintains formatting, images, and tables from both documents

## Installation

### Prerequisites

- Python 3.8+
- Required libraries:
  - python-docx
  - docxcompose
  - lxml

### Install Dependencies

```bash
pip install python-docx docxcompose lxml
```

## Usage

### As a Claude Skill

1. Place this skill folder in your project's `.claude/skills/` directory
2. When you need to merge documents, ask Claude to use the `document-merger` skill
3. Provide two .docx file paths or a directory containing paired documents

### Manual Script Usage

#### Step 1: Extract Structure

```bash
python scripts/extract_structure.py docA.docx > structure_a.json
python scripts/extract_structure.py docB.docx > structure_b.json
```

#### Step 2: Generate Comparison Report

```bash
python scripts/generate_comparison.py structure_a.json structure_b.json > comparison_report.md
```

#### Step 3: Review and Confirm

Review the comparison report and confirm merge strategies.

#### Step 4: Execute Merge

```bash
python scripts/execute_merge.py docA.docx docB.docx config.json merged.docx
```

## Merge Strategies

| Strategy | When to use |
|---------|-------------|
| **相似度判定** | Compare content similarity; if similar use A, if different show side-by-side |
| **并列展示** | Content is necessarily different; show both with color coding (A=black, B=blue) |
| **采用A** | Only in A; use A's content directly |
| **采用B** | Only in B; use B's content directly |
| **全部保留** | Core functional chapters; keep all modules from both documents |

## File Structure

```
document-merger/
├── SKILL.md                          # Main skill instructions
├── README.md                         # This file
└── scripts/
    ├── extract_structure.py          # Extract heading hierarchy
    ├── generate_comparison.py        # Generate comparison report
    ├── execute_merge.py              # Execute document merge
    └── resolve_styles.py             # Resolve style conflicts
```

## Example Workflow

1. **Input**: Two requirement specification documents
   - 合理用药监测系统需求规格说明书.docx
   - 实时审方系统需求规格说明书.docx

2. **Extract Structure**: Get heading hierarchy from both documents

3. **Generate Report**:
   ```markdown
   | 章节层级 | 输入A标题 | 输入B标题 | 对比结论 | 合并策略 |
   |---------|----------|----------|---------|---------|
   | H1-1    | 引言      | 引言      | 相同     | 相似度判定 |
   | H2-2    | 用户范围  | 用户范围  | 相同     | 相似度判定 |
   | H3-14   | 合理用药监测系统 | (无) | 仅A有   | 采用A |
   | H3-55   | (无)      | 实时审方系统 | 仅B有   | 采用B |
   ```

4. **User Confirms**: Review and adjust strategies if needed

5. **Execute Merge**: Generate merged document with:
   - New cover page with combined contract name
   - Embedded comparison summary
   - All sections merged according to confirmed strategies

## Notes

- The skill preserves original formatting, images, and tables
- Style conflicts are resolved by using Document A's styles as base
- Empty headings are automatically filtered out
- Contract names are extracted from the first page of each document

## License

This skill is provided as-is for document merging tasks.
