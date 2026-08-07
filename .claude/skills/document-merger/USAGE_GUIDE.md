# Document Merger Skill - Quick Usage Guide

## Quick Start

### Option 1: Use as Claude Skill (Recommended)

1. Place the `document-merger` folder in your project's `.claude/skills/` directory
2. Ask Claude to merge documents:
   ```
   请使用 document-merger skill 合并这两个文档：
   - C:\path\to\docA.docx
   - C:\path\to\docB.docx
   ```

### Option 2: Manual Script Usage

#### Step 1: Extract Structure
```bash
python .claude/skills/document-merger/scripts/extract_structure.py docA.docx > structure_a.json
python .claude/skills/document-merger/scripts/extract_structure.py docB.docx > structure_b.json
```

#### Step 2: Generate Comparison Report
```bash
python .claude/skills/document-merger/scripts/generate_comparison.py structure_a.json structure_b.json > comparison_report.md
```

#### Step 3: Review Report
Open `comparison_report.md` and review the structure comparison.

#### Step 4: Create Configuration
Create a `merge_config.json` file based on the comparison report. The `merge_plan` field controls how each chapter is merged:

```json
{
  "filename_a": "docA.docx",
  "filename_b": "docB.docx",
  "contract_name_a": "Product A",
  "contract_name_b": "Product B",
  "merged_contract_name": "Combined Product",
  "add_comparison_summary": true,
  "comparison_summary": [
    {"chapter": "引言", "has_a": true, "has_b": true, "strategy": "相似度判定"},
    {"chapter": "功能需求", "has_a": true, "has_b": true, "strategy": "全部保留"}
  ],
  "merge_plan": [
    {"heading": "引言", "level": 1, "strategy": "采用A", "has_a": true, "has_b": true},
    {"heading": "功能需求", "level": 1, "strategy": "全部保留", "has_a": true, "has_b": true},
    {"heading": "仅B有的章节", "level": 1, "strategy": "采用B", "has_a": false, "has_b": true}
  ]
}
```

**merge_plan strategies:**
- `采用A` — take section from A only
- `采用B` — take section from B only
- `并列展示` — show both A and B side-by-side with color coding (A=black, B=blue)
- `相似度判定` — compare content similarity; ≥75% similar → use A, <75% → side-by-side
- `全部保留` — keep all content from both (A first, then B)
```

#### Step 5: Execute Merge
```bash
# Try full-featured merge first
python .claude/skills/document-merger/scripts/execute_merge.py docA.docx docB.docx merge_config.json merged.docx

# If that fails, use simple merge
python .claude/skills/document-merger/scripts/execute_merge_simple.py docA.docx docB.docx merge_config.json merged.docx
```

## Common Scenarios

### Scenario 1: Merge Two Requirement Documents
```
输入: 
- 合理用药监测系统需求规格说明书.docx
- 实时审方系统需求规格说明书.docx

输出:
- 合理用药监测与实时审方系统需求规格说明书.docx
```

### Scenario 2: Merge Design Documents
```
输入:
- 系统A概要设计说明书.docx
- 系统B概要设计说明书.docx

输出:
- 合并系统概要设计说明书.docx
```

## Troubleshooting

### Issue: docxcompose fails with KeyError
**Solution:** Use the simple merge script instead:
```bash
python .claude/skills/document-merger/scripts/execute_merge_simple.py ...
```

### Issue: Empty headings in comparison report
**Solution:** The extract_structure.py script automatically filters empty headings. If you still see issues, check the source documents for empty Heading styles.

### Issue: Styles not preserved
**Solution:** Run the style resolution script after merging:
```bash
python .claude/skills/document-merger/scripts/resolve_styles.py merged.docx docB.docx merged_with_styles.docx
```

## File Locations

- Skill instructions: `.claude/skills/document-merger/SKILL.md`
- Python scripts: `.claude/skills/document-merger/scripts/`
- Test documents: `两两配对后的文档/01-需求规格说明书/`
- Example output: `merged_output_simple.docx`

## Next Steps

1. Review the merged document
2. Adjust formatting if needed
3. Add any missing content from original documents
4. Update table of contents
5. Final review and approval
