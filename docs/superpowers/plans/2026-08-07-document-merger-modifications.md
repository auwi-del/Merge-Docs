# Document Merger 修改实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 修改 document-merger skill，实现全局颜色规则（A黑B蓝）+ 段落级对比报告（保存为 .md 文件）

**Architecture:** 在 `execute_merge_simple.py` 中添加颜色应用逻辑，移除合同名子标题；新建 `generate_paragraph_comparison.py` 实现段落级对比；更新 SKILL.md 文档。

**Tech Stack:** python-docx, lxml, difflib

## Global Constraints

- 合并文档中，所有来自输入A的内容 → 黑色文字（RGB 0,0,0）
- 合并文档中，所有来自输入B的内容 → 蓝色文字（RGB 0,0,255）
- 颜色规则适用于所有合并策略，不分场景
- 并列展示时不再插入合同名子标题，仅靠颜色区分
- 每次合并必须生成并保存 `.md` 格式的段落级对比报告
- 报告格式：单一大表格，按章节分组，段落内容截断预览（前30-50字 + "..."）

---

### Task 1: 在 execute_merge_simple.py 中添加颜色应用功能

**Files:**
- Modify: `.claude/skills/document-merger/scripts/execute_merge_simple.py`

**Interfaces:**
- 新增: `_apply_text_color(elements, color_rgb)` — 为 XML 元素内所有 run 设置文字颜色
- 修改: `_copy_elements_to_body()` — 增加 `text_color` 参数

- [ ] **Step 1: 添加 `_apply_text_color` 函数**

在 `_copy_elements_to_body` 函数之前，添加：

```python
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
```

- [ ] **Step 2: 修改 `_copy_elements_to_body` 函数签名和实现**

将函数签名改为：

```python
def _copy_elements_to_body(elements, src_doc, dst_doc, body, insert_idx=None, text_color=None):
```

在函数体内，deep copy 之后、插入 body 之前，添加颜色应用：

```python
def _copy_elements_to_body(elements, src_doc, dst_doc, body, insert_idx=None, text_color=None):
    count = 0
    for elem in elements:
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
```

- [ ] **Step 3: 验证语法正确**

运行：`python -c "import sys; sys.path.insert(0, '.claude/skills/document-merger/scripts'); import execute_merge_simple; print('OK')"`

预期：输出 `OK`，无语法错误

- [ ] **Step 4: 提交**

```bash
git add .claude/skills/document-merger/scripts/execute_merge_simple.py
git commit -m "feat: add text color application function for merge"
```

---

### Task 2: 修改合并策略执行逻辑 — 应用颜色 + 移除子标题

**Files:**
- Modify: `.claude/skills/document-merger/scripts/execute_merge_simple.py`

**Interfaces:**
- 修改: `merge_documents()` 函数内各策略分支
- 废弃: `_make_contract_heading_element()` 函数（保留但不调用）

- [ ] **Step 1: 定义颜色常量**

在文件顶部（import 之后）添加：

```python
# Color definitions for source identification
COLOR_A = (0, 0, 0)        # Black - content from Input A
COLOR_B = (0, 0, 255)      # Blue - content from Input B
```

- [ ] **Step 2: 修改"采用A"策略 — 应用黑色**

在 `merge_documents` 函数中，找到 `strategy == '采用A'` 分支，修改为：

```python
if strategy == '采用A':
    if sec_a:
        n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body, text_color=COLOR_A)
        added_count += n
    elif sec_b:
        print(f"    WARNING: Section not found in A, using B as fallback")
        n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body, text_color=COLOR_B)
        added_count += n
```

- [ ] **Step 3: 修改"采用B"策略 — 应用蓝色**

```python
elif strategy == '采用B':
    if sec_b:
        n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body, text_color=COLOR_B)
        added_count += n
    elif sec_a:
        print(f"    WARNING: Section not found in B, using A as fallback")
        n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body, text_color=COLOR_A)
        added_count += n
```

- [ ] **Step 4: 修改"并列展示"策略 — 移除子标题 + 应用颜色**

```python
elif strategy == '并列展示':
    # A content in black (no sub-heading)
    if sec_a:
        n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body, text_color=COLOR_A)
        added_count += n
    # B content in blue (no sub-heading)
    if sec_b:
        n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body, text_color=COLOR_B)
        added_count += n
```

- [ ] **Step 5: 修改"相似度判定"策略 — 应用颜色 + 移除子标题**

```python
elif strategy == '相似度判定':
    if sec_a and sec_b:
        sim = _content_similarity(sec_a['elements'], sec_b['elements'])
        threshold = 0.75
        print(f"    Similarity: {sim:.2%} (threshold: {threshold:.0%})")
        if sim >= threshold:
            # Similar content — use A (black)
            print(f"    → Similar, using A")
            n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body, text_color=COLOR_A)
            added_count += n
        else:
            # Different content — side-by-side with colors (no sub-headings)
            print(f"    → Different, showing side-by-side")
            n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body, text_color=COLOR_A)
            added_count += n
            n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body, text_color=COLOR_B)
            added_count += n
    elif sec_a:
        n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body, text_color=COLOR_A)
        added_count += n
    elif sec_b:
        n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body, text_color=COLOR_B)
        added_count += n
```

- [ ] **Step 6: 修改"全部保留"策略 — 应用颜色**

```python
elif strategy == '全部保留':
    # Keep all content from both, A first (black) then B (blue)
    if sec_a:
        n = _copy_elements_to_body(sec_a['elements'], doc_a, master, master_body, text_color=COLOR_A)
        added_count += n
    if sec_b:
        n = _copy_elements_to_body(sec_b['elements'], doc_b, master, master_body, text_color=COLOR_B)
        added_count += n
```

- [ ] **Step 7: 验证语法正确**

运行：`python -c "import sys; sys.path.insert(0, '.claude/skills/document-merger/scripts'); import execute_merge_simple; print('OK')"`

预期：输出 `OK`

- [ ] **Step 8: 提交**

```bash
git add .claude/skills/document-merger/scripts/execute_merge_simple.py
git commit -m "feat: apply color rules (A=black, B=blue) and remove contract name sub-headings"
```

---

### Task 3: 创建段落级对比报告生成脚本

**Files:**
- Create: `.claude/skills/document-merger/scripts/generate_paragraph_comparison.py`

**Interfaces:**
- 输入: 两个 docx 文件路径 + 输出 md 文件路径
- 输出: 保存为 `.md` 文件的段落级对比表格
- 依赖: `extract_sections()` 从 `execute_merge_simple.py` 复用

- [ ] **Step 1: 创建脚本骨架**

创建 `.claude/skills/document-merger/scripts/generate_paragraph_comparison.py`：

```python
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
```

- [ ] **Step 2: 验证脚本语法**

运行：`python -c "import sys; sys.path.insert(0, '.claude/skills/document-merger/scripts'); import generate_paragraph_comparison; print('OK')"`

预期：输出 `OK`

- [ ] **Step 3: 提交**

```bash
git add .claude/skills/document-merger/scripts/generate_paragraph_comparison.py
git commit -m "feat: add paragraph-level comparison report generator"
```

---

### Task 4: 更新 SKILL.md — 反映新的合并行为和报告要求

**Files:**
- Modify: `.claude/skills/document-merger/SKILL.md`

**Interfaces:**
- 更新: Side-by-Side Format 章节
- 更新: Merge Strategies 表格
- 新增: 段落级对比报告要求

- [ ] **Step 1: 更新 Side-by-Side Format (Section 4.2)**

将 Section 4.2 替换为：

```markdown
### 4.2 Side-by-Side Format

When showing content side-by-side, use **color coding** instead of sub-headings:

- Input A content → **Black text** (RGB 0,0,0)
- Input B content → **Blue text** (RGB 0,0,255)

No contract name sub-headings are inserted. The color alone identifies the source.

**Purpose:** This allows后期统一调色 to de-identify content sources — simply change all text to the same color.
```

- [ ] **Step 2: 更新 Merge Strategies 表格 (Section 5.3)**

将 Section 5.3 的表格替换为：

```markdown
| Strategy | Behavior |
|----------|----------|
| **采用A** | Copy only A's content for this section (black text) |
| **采用B** | Copy only B's content for this section (blue text) |
| **并列展示** | A's content in black, B's content in blue, no sub-headings |
| **相似度判定** | Compare text similarity: ≥75% → use A (black); <75% → A black + B blue |
| **全部保留** | A's content in black, B's content in blue, no sub-headings |
```

- [ ] **Step 3: 在 Step 2 (Generate Comparison Report) 中添加报告保存要求**

在 Section 2.2 之后，添加：

```markdown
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
```

- [ ] **Step 4: 提交**

```bash
git add .claude/skills/document-merger/SKILL.md
git commit -m "docs: update skill definition with color rules and report requirements"
```

---

### Task 5: 集成测试 — 用真实文档验证完整流程

**Files:**
- Test with existing sample documents in the project directory

- [ ] **Step 1: 查找测试用文档**

运行：`ls *.docx` 或 `find . -name "*.docx" -type f`

确认存在可测试的 docx 文件对

- [ ] **Step 2: 生成段落级对比报告**

运行：
```bash
python .claude/skills/document-merger/scripts/generate_paragraph_comparison.py <doc_a.docx> <doc_b.docx> test_report.md
```

检查：
- `test_report.md` 已生成
- 表格格式正确
- 段落内容已截断
- 对比结论（相同/不同/A独有/B独有）合理

- [ ] **Step 3: 执行合并并检查颜色**

准备 config.json（包含 merge_plan），然后运行：
```bash
python .claude/skills/document-merger/scripts/execute_merge_simple.py <doc_a.docx> <doc_b.docx> config.json test_merged.docx
```

检查：
- `test_merged.docx` 已生成
- 用 python-docx 或 Word 打开验证：
  - 来自 A 的内容为黑色
  - 来自 B 的内容为蓝色
  - 并列展示部分无合同名子标题

- [ ] **Step 4: 清理测试文件**

```bash
rm test_report.md test_merged.docx config.json 2>/dev/null || true
```

- [ ] **Step 5: 提交最终验证通过标记**

```bash
git add -A
git commit -m "test: integration test passed for color rules and paragraph report"
```

---

## 实施完成标准

1. ✅ `execute_merge_simple.py` 中所有策略分支都应用颜色
2. ✅ 并列展示/相似度判定（不同）/全部保留 不再插入合同名子标题
3. ✅ `generate_paragraph_comparison.py` 可独立运行，生成段落级对比 `.md` 报告
4. ✅ SKILL.md 文档已更新，反映新行为
5. ✅ 集成测试通过
