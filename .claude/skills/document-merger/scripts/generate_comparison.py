#!/usr/bin/env python3
"""
Generate comparison report between two document structures.
Usage: python generate_comparison.py <structure_a.json> <structure_b.json>
Output: Markdown comparison table
"""
import sys
import json


def align_headings(headings_a, headings_b):
    """
    Align headings from two documents for comparison.

    Returns:
        List of tuples: (heading_a, heading_b, conclusion, strategy)
    """
    aligned = []
    used_b = set()

    # Build index for B by level and text
    b_by_level_text = {}
    for i, h in enumerate(headings_b):
        level = h['level']
        text = h['text']
        key = (level, text)
        if key not in b_by_level_text:
            b_by_level_text[key] = []
        b_by_level_text[key].append(i)

    # Also build list by level for sequential matching
    b_by_level = {}
    for i, h in enumerate(headings_b):
        level = h['level']
        if level not in b_by_level:
            b_by_level[level] = []
        b_by_level[level].append((i, h))

    for h_a in headings_a:
        level = h_a['level']
        text_a = h_a['text']

        # Try to find matching heading in B
        match_found = False

        # First try exact match by level and text
        key = (level, text_a)
        if key in b_by_level_text:
            for i_b in b_by_level_text[key]:
                if i_b not in used_b:
                    aligned.append((h_a, headings_b[i_b], '相同', '相似度判定'))
                    used_b.add(i_b)
                    match_found = True
                    break

        # If no exact match, try semantic similarity at same level
        if not match_found and level in b_by_level:
            for idx, (i_b, h_b) in enumerate(b_by_level[level]):
                if i_b in used_b:
                    continue

                text_b = h_b['text']

                # Check for semantic similarity
                if is_semantically_similar(text_a, text_b):
                    aligned.append((h_a, h_b, '不同(语义对应)', '并列展示'))
                    used_b.add(i_b)
                    match_found = True
                    break

        if not match_found:
            aligned.append((h_a, None, '仅A有', '采用A'))

    # Add remaining B headings
    for i_b, h_b in enumerate(headings_b):
        if i_b not in used_b:
            aligned.append((None, h_b, '仅B有', '采用B'))

    return aligned


def is_semantically_similar(text_a, text_b):
    """
    Check if two headings are semantically similar.
    Uses keyword matching and common synonyms.
    """
    # Normalize
    a = text_a.lower().strip()
    b = text_b.lower().strip()

    # Exact match
    if a == b:
        return True

    # Common synonym pairs for document sections
    synonyms = [
        ('引言', '概述'),
        ('总体描述', '系统概述'),
        ('系统目标', '设计目标'),
        ('功能需求', '功能设计'),
        ('非功能需求', '非功能设计'),
        ('接口需求', '接口设计'),
        ('用户范围', '用户背景'),
        ('术语定义', '术语说明'),
        ('需求范围', '设计范围'),
        ('接口业务流程', '接口流程'),
    ]

    for syn_a, syn_b in synonyms:
        if (a == syn_a and b == syn_b) or (a == syn_b and b == syn_a):
            return True

    # Check if one contains the other
    if a in b or b in a:
        return True

    # Check for common keywords
    keywords_a = set(a.replace('(', ' ').replace(')', ' ').split())
    keywords_b = set(b.replace('(', ' ').replace(')', ' ').split())

    # If more than 50% keywords overlap, consider similar
    if keywords_a and keywords_b:
        overlap = len(keywords_a & keywords_b)
        total = min(len(keywords_a), len(keywords_b))
        if total > 0 and overlap / total > 0.5:
            return True

    return False


def generate_report(aligned, filename_a, filename_b, contract_a, contract_b):
    """
    Generate markdown comparison table.
    """
    lines = []
    lines.append("# 文档骨架对比报告\n")
    lines.append(f"**输入A:** {filename_a}")
    lines.append(f"**输入B:** {filename_b}")
    lines.append(f"**合同名A:** {contract_a}")
    lines.append(f"**合同名B:** {contract_b}")
    lines.append("")
    lines.append("| 章节层级 | 输入A标题 | 输入B标题 | 对比结论 | 合并策略 |")
    lines.append("|---------|----------|----------|---------|---------|")

    for i, (h_a, h_b, conclusion, strategy) in enumerate(aligned, 1):
        level = h_a['level'] if h_a else h_b['level']
        text_a = h_a['text'] if h_a else '(无)'
        text_b = h_b['text'] if h_b else '(无)'

        # Format level indicator
        level_prefix = f"H{level}-{i}"

        lines.append(f"| {level_prefix} | {text_a} | {text_b} | {conclusion} | {strategy} |")

    return '\n'.join(lines)


def main():
    if len(sys.argv) < 3:
        print("Usage: python generate_comparison.py <structure_a.json> <structure_b.json>")
        sys.exit(1)

    try:
        with open(sys.argv[1], 'r', encoding='utf-8') as f:
            struct_a = json.load(f)
        with open(sys.argv[2], 'r', encoding='utf-8') as f:
            struct_b = json.load(f)

        aligned = align_headings(struct_a['headings'], struct_b['headings'])

        report = generate_report(
            aligned,
            struct_a['file'],
            struct_b['file'],
            struct_a.get('contract_name', '未知'),
            struct_b.get('contract_name', '未知')
        )

        print(report)

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
