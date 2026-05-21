# -*- coding: utf-8 -*-
"""
文档对比脚本（Track Changes 修复版）

核心修复：在提取文本前，先用 lxml 程序化"接受所有修订"（Track Changes）
- 移除 <w:del> 元素（已删除内容）
- 保留 <w:ins> 中的插入文本（将子元素提升为普通文本）
- 清除 <w:rPrChange> 等格式修订标记

使用方法：
1. 替换下方 FILE_A、FILE_B、OUTPUT_HTML 三个路径变量
2. 确保已安装 python-docx 和 lxml
3. 运行脚本生成 HTML 对比报告
"""

import re
import os
from difflib import SequenceMatcher
from docx import Document
from docx.oxml.ns import qn

# ─── 替换为实际文件路径 ───
FILE_A = r"<原版文件路径>"
FILE_B = r"<修改版文件路径>"
OUTPUT_HTML = r"<输出报告路径>.html"

# ─── Word 命名空间 ───
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ============================================================
#  核心修复：接受所有 Track Changes 修订
# ============================================================

def accept_all_revisions(doc_path):
    """
    读取 .docx 文件，程序化接受所有 Track Changes 修订，
    返回一个 python-docx Document 对象（文本已完整）。

    修复原理：
    - python-docx 的 paragraph.text 会跳过 <w:ins> 和 <w:del> 标记内的文本
    - 这导致含修订的文档提取出"修订残留"而非最终文本
    - 本函数通过 lxml 操作 XML，模拟"接受所有修订"：
      1. 移除 <w:del>（已删除内容不应出现）
      2. 将 <w:ins> 内部的 <w:r> 等元素提升到 ins 的父级（保留插入文本）
      3. 清除所有格式修订标记
    """
    doc = Document(doc_path)
    body = doc.element.body

    # 1) 移除所有 <w:del> 元素
    for del_elem in body.findall(f".//{{{W_NS}}}del"):
        del_elem.getparent().remove(del_elem)

    # 2) 处理 <w:ins>：保留内部文本，去掉 ins 包裹层
    for ins_elem in body.findall(f".//{{{W_NS}}}ins"):
        parent = ins_elem.getparent()
        if parent is None:
            continue
        idx = list(parent).index(ins_elem)
        children = list(ins_elem)
        for i, child in enumerate(children):
            parent.insert(idx + i, child)
        parent.remove(ins_elem)

    # 3) 清除格式修订标记
    for tag in ["rPrChange", "pPrChange", "tblPrChange", "trPrChange",
                "tcPrChange", "sectPrChange"]:
        for change_elem in body.findall(f".//{{{W_NS}}}{tag}"):
            parent = change_elem.getparent()
            if parent is not None:
                parent.remove(change_elem)

    return doc


def detect_track_changes(doc_path):
    """检测文件是否包含 Track Changes 修订标记，返回 (ins_count, del_count)"""
    doc = Document(doc_path)
    body = doc.element.body
    ins_count = len(body.findall(f".//{{{W_NS}}}ins"))
    del_count = len(body.findall(f".//{{{W_NS}}}del"))
    return ins_count, del_count


# ============================================================
#  文本提取
# ============================================================

def extract_paragraphs(doc):
    """从 python-docx Document 提取段落文本列表。返回 [(index, text, style), ...]"""
    paragraphs = []
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        style_name = para.style.name if para.style else ""
        paragraphs.append((i, text, style_name))
    return paragraphs


def extract_tables(doc):
    """提取所有表格内容。每个表格: [[row0_cell0, ...], ...]"""
    tables = []
    for table in doc.tables:
        rows = []
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            rows.append(cells)
        tables.append(rows)
    return tables


# ============================================================
#  字符级 Diff
# ============================================================

def char_diff(old_text, new_text):
    """字符级 diff，返回差异片段列表。每个片段: (tag, text)  tag='equal'|'delete'|'insert'"""
    sm = SequenceMatcher(None, old_text, new_text)
    fragments = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == 'equal':
            fragments.append(('equal', old_text[i1:i2]))
        elif op == 'delete':
            fragments.append(('delete', old_text[i1:i2]))
        elif op == 'insert':
            fragments.append(('insert', new_text[j1:j2]))
        elif op == 'replace':
            fragments.append(('delete', old_text[i1:i2]))
            fragments.append(('insert', new_text[j1:j2]))
    return fragments


# ============================================================
#  变更分类与风险评估
# ============================================================

def classify_change(old_text, new_text):
    """分析变更类型，返回列表如 ['数值变更', '符号变更', '措辞变更']"""
    changes = []

    old_nums = set(re.findall(r'[\d,]+\.?\d*', old_text))
    new_nums = set(re.findall(r'[\d,]+\.?\d*', new_text))
    if old_nums != new_nums:
        changes.append('数值变更')

    old_symbols = set(re.findall(r'[‰%￥¥€$+-/]', old_text))
    new_symbols = set(re.findall(r'[‰%￥¥€$+-/]', new_text))
    if old_symbols != new_symbols:
        changes.append('符号变更')

    old_words = re.sub(r'[\d,]+\.?\d*', '', old_text)
    new_words = re.sub(r'[\d,]+\.?\d*', '', new_text)
    if old_words != new_words:
        changes.append('措辞变更')

    if not changes:
        changes.append('格式/排版变更')

    return changes


def assess_risk(old_text, new_text, change_types):
    """评估变更风险等级：high / medium / low"""
    high_keywords = ['违约', '赔偿', '解除', '终止', '罚款', '责任', '保证金',
                     '违约金', '知识产权', '保密', '不可抗力']
    medium_keywords = ['付款', '价格', '金额', '期限', '交付', '验收', '质保',
                       '维护', '保修', '服务', '质量', '日期']

    combined = old_text + new_text
    for kw in high_keywords:
        if kw in combined:
            if '数值变更' in change_types or '符号变更' in change_types:
                return 'high'
            return 'medium'

    for kw in medium_keywords:
        if kw in combined:
            return 'medium'

    return 'low'


# ============================================================
#  HTML 报告生成
# ============================================================

def html_escape(text):
    """转义 HTML 特殊字符"""
    return text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')


def format_diff_html(fragments):
    """将字符级 diff 片段格式化为 HTML"""
    parts = []
    for tag, text in fragments:
        escaped = html_escape(text)
        if tag == 'equal':
            parts.append(f'<span>{escaped}</span>')
        elif tag == 'delete':
            parts.append(f'<mark class="del">{escaped}</mark>')
        elif tag == 'insert':
            parts.append(f'<mark class="add">{escaped}</mark>')
    return ''.join(parts)


def generate_html_report(file_a_name, file_b_name, diffs, tables_a, tables_b, has_track_changes):
    """生成完整的 HTML 对比报告"""
    import datetime

    total = len(diffs)
    high_count = sum(1 for d in diffs if d['risk'] == 'high')
    medium_count = sum(1 for d in diffs if d['risk'] == 'medium')
    low_count = sum(1 for d in diffs if d['risk'] == 'low')

    h = []
    h.append('''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>文档逐字对比报告</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:"Microsoft YaHei","PingFang SC",sans-serif;background:#f5f7fa;color:#2c3e50;line-height:1.8;padding:20px}
.container{max-width:1200px;margin:0 auto}
h1{text-align:center;font-size:26px;margin-bottom:6px;color:#1a1a2e}
.sub{text-align:center;color:#999;font-size:13px;margin-bottom:30px}

.card{background:#fff;border-radius:12px;padding:24px 28px;margin-bottom:22px;box-shadow:0 2px 12px rgba(0,0,0,0.06)}
.card h2{font-size:18px;margin-bottom:16px;padding-bottom:10px;border-bottom:2px solid #eee;display:flex;align-items:center;gap:8px}
.card h2 .ico{font-size:22px}

.overview{background:linear-gradient(135deg,#667eea 0%,#764ba2 100%);color:#fff;border-radius:12px;padding:28px 32px;margin-bottom:22px;display:flex;justify-content:space-around;flex-wrap:wrap}
.ov-item{text-align:center;min-width:100px;margin:8px}
.ov-item .n{font-size:40px;font-weight:bold}
.ov-item .l{font-size:13px;opacity:.9}

.risk-high{border-left:5px solid #e74c3c}
.risk-medium{border-left:5px solid #f39c12}
.risk-low{border-left:5px solid #27ae60}

.diff{margin-bottom:20px;padding:16px 20px;border-radius:8px;background:#fafbfc}
.diff .loc{font-size:12px;color:#999;margin-bottom:6px;font-weight:bold;letter-spacing:.5px}
.diff .desc{font-size:14px;margin-bottom:10px;font-weight:500}

.old{background:#fdecea;color:#b71c1c;padding:10px 14px;border-radius:6px;font-size:13px;margin:6px 0;white-space:pre-wrap;word-break:break-all;border-left:3px solid #e74c3c}
.new{background:#e8f8f0;color:#1b5e20;padding:10px 14px;border-radius:6px;font-size:13px;margin:6px 0;white-space:pre-wrap;word-break:break-all;border-left:3px solid #27ae60}

.tag{display:inline-block;padding:2px 10px;border-radius:12px;font-size:11px;font-weight:bold;margin-left:6px;vertical-align:middle}
.t-del{background:#fdecea;color:#c0392b}
.t-add{background:#e8f8f0;color:#27ae60}
.t-mod{background:#fff3cd;color:#856404}
.t-risk{background:#e74c3c;color:#fff}
.t-fmt{background:#e3f2fd;color:#1565c0}
.t-sym{background:#f3e5f5;color:#7b1fa2}
.t-num{background:#fff3e0;color:#e65100}

.analysis{background:#fff8e1;border-radius:8px;padding:14px 18px;margin-top:10px;font-size:13px;color:#5d4037}
.analysis strong{color:#e65100}

.summary-box{background:#eef2ff;border-radius:8px;padding:18px 22px;margin-top:14px;font-size:14px;line-height:2}

mark.del{background:#ffcdd2;color:#b71c1c;padding:1px 3px;border-radius:3px;text-decoration:line-through}
mark.add{background:#c8e6c9;color:#1b5e20;padding:1px 3px;border-radius:3px;font-weight:bold}

.fix-badge{display:inline-block;background:#e3f2fd;color:#1565c0;padding:2px 8px;border-radius:10px;font-size:11px;font-weight:bold;margin-left:8px}

table{width:100%;border-collapse:collapse;margin-top:10px;font-size:12px}
th{background:#f0f2f5;padding:8px 10px;text-align:left;font-weight:600;border:1px solid #ddd;white-space:nowrap}
td{padding:8px 10px;border:1px solid #ddd;vertical-align:top}

.legend{display:flex;gap:16px;flex-wrap:wrap;margin:12px 0;font-size:12px;color:#666}
.legend span{display:flex;align-items:center;gap:4px}
.legend .s-del{width:14px;height:14px;background:#ffcdd2;border-radius:3px;display:inline-block}
.legend .s-add{width:14px;height:14px;background:#c8e6c9;border-radius:3px;display:inline-block}
.legend .s-eq{width:14px;height:14px;background:#e0e0e0;border-radius:3px;display:inline-block}

.footer{text-align:center;color:#aaa;font-size:12px;margin-top:30px;padding:20px 0;border-top:1px solid #eee}
</style>
</head>
<body>
<div class="container">
''')

    # 标题
    tc_badge = '<span class="fix-badge">✅ 已修复 Track Changes 修订模式导致的文本提取问题</span>' if has_track_changes else ''
    h.append(f'''
<h1>📄 文档逐字对比报告</h1>
<p class="sub">
文件 A：{html_escape(file_a_name)}（原版）<br>
文件 B：{html_escape(file_b_name)}（修改版）<br>
{tc_badge}
</p>
''')

    # 概览
    h.append(f'''
<div class="overview">
  <div class="ov-item"><div class="n">{total}</div><div class="l">变更处</div></div>
  <div class="ov-item"><div class="n" style="color:#ffcdd2">{high_count}</div><div class="l">高风险</div></div>
  <div class="ov-item"><div class="n" style="color:#fff3cd">{medium_count}</div><div class="l">中风险</div></div>
  <div class="ov-item"><div class="n" style="color:#c8e6c9">{low_count}</div><div class="l">低风险</div></div>
</div>
''')

    # 图例
    h.append('''
<div class="legend">
  <span><span class="s-del"></span> 删除内容（原版有，修改版无）</span>
  <span><span class="s-add"></span> 新增内容（修改版新增）</span>
  <span><span class="s-eq"></span> 未变更内容</span>
</div>
''')

    # 变更详情
    h.append('<div class="card"><h2><span class="ico">🔍</span>变更详情</h2>')

    for i, d in enumerate(diffs, 1):
        risk_class = f"risk-{d['risk']}"
        risk_label = {'high': '🔴 高风险', 'medium': '🟡 中风险', 'low': '🟢 低风险'}[d['risk']]

        tags_html = ""
        for ct in d['change_types']:
            tag_class = {'数值变更': 't-num', '符号变更': 't-sym', '措辞变更': 't-mod',
                         '格式/排版变更': 't-fmt'}.get(ct, 't-mod')
            tags_html += f'<span class="tag {tag_class}">{ct}</span>'

        analysis_html = f'<div class="analysis">💡 {d["analysis"]}</div>' if d.get('analysis') else ''

        h.append(f'''
<div class="diff {risk_class}">
  <div class="loc">📍 段落 {d['para_idx']} | 第 {i} 处变更 | {risk_label}</div>
  <div class="desc">变更类型：{tags_html}</div>
  <div class="old"><strong>原版：</strong>{html_escape(d['old_text'])}</div>
  <div class="new"><strong>修改版：</strong>{html_escape(d['new_text'])}</div>
  <div style="margin-top:8px;font-size:13px;color:#555"><strong>逐字对比：</strong>{format_diff_html(d['fragments'])}</div>
  {analysis_html}
</div>
''')

    h.append('</div>')

    # 表格对比
    if tables_a or tables_b:
        h.append('<div class="card"><h2><span class="ico">📊</span>表格对比</h2>')
        max_tables = max(len(tables_a), len(tables_b))
        for t_idx in range(max_tables):
            tbl_a = tables_a[t_idx] if t_idx < len(tables_a) else None
            tbl_b = tables_b[t_idx] if t_idx < len(tables_b) else None

            if tbl_a and tbl_b:
                has_diff = any(
                    tbl_a[r_idx] != tbl_b[r_idx]
                    for r_idx in range(max(len(tbl_a), len(tbl_b)))
                    if r_idx < len(tbl_a) and r_idx < len(tbl_b)
                ) or len(tbl_a) != len(tbl_b)

                if has_diff:
                    h.append(f'<h3 style="margin:12px 0 8px;font-size:15px">表格 {t_idx + 1}</h3>')
                    h.append('<table>')
                    max_rows = max(len(tbl_a), len(tbl_b))
                    max_cols = max(
                        max((len(r) for r in tbl_a), default=0),
                        max((len(r) for r in tbl_b), default=0)
                    )
                    for r_idx in range(max_rows):
                        row_a = tbl_a[r_idx] if r_idx < len(tbl_a) else []
                        row_b = tbl_b[r_idx] if r_idx < len(tbl_b) else []
                        h.append('<tr>')
                        h.append(f'<th style="background:#eee;width:30px">{r_idx+1}</th>')
                        for c_idx in range(max_cols):
                            cell_a = row_a[c_idx] if c_idx < len(row_a) else ""
                            cell_b = row_b[c_idx] if c_idx < len(row_b) else ""
                            if cell_a == cell_b:
                                h.append(f'<td>{html_escape(cell_a)}</td>')
                            elif not cell_a:
                                h.append(f'<td style="background:#e8f8f0"><span class="tag t-add">新增</span> {html_escape(cell_b)}</td>')
                            elif not cell_b:
                                h.append(f'<td style="background:#fdecea"><span class="tag t-del">删除</span> {html_escape(cell_a)}</td>')
                            else:
                                frags = char_diff(cell_a, cell_b)
                                h.append(f'<td style="background:#fff3cd">{format_diff_html(frags)}</td>')
                        h.append('</tr>')
                    h.append('</table>')
                else:
                    h.append(f'<p style="color:#999;font-size:13px">表格 {t_idx + 1}：内容一致</p>')
            elif tbl_a:
                h.append(f'<p style="color:#c0392b;font-size:13px">表格 {t_idx + 1}：修改版中已删除</p>')
            elif tbl_b:
                h.append(f'<p style="color:#27ae60;font-size:13px">表格 {t_idx + 1}：修改版中新增</p>')
        h.append('</div>')

    # 变更摘要
    h.append('<div class="card"><h2><span class="ico">📝</span>变更摘要与风险提示</h2>')
    summary_items = []
    for d in diffs:
        if d['risk'] == 'high':
            summary_items.append(f'🔴 <strong>高风险</strong>（段落 {d["para_idx"]}）：{d["analysis"]}')
        elif d['risk'] == 'medium':
            summary_items.append(f'🟡 <strong>中风险</strong>（段落 {d["para_idx"]}）：{d["analysis"]}')
    if not summary_items:
        summary_items.append('✅ 本次修改未涉及高风险或中风险变更。')
    h.append(f'<div class="summary-box">{"<br>".join(summary_items)}</div>')
    h.append('</div>')

    # 技术说明（仅在有 Track Changes 时显示）
    if has_track_changes:
        h.append('''
<div class="card">
  <h2><span class="ico">🔧</span>技术说明</h2>
  <div style="font-size:13px;color:#666;line-height:2">
    <p><strong>修复内容：</strong>修改版 .docx 文件包含 Word Track Changes（修订模式）标记。
    使用 python-docx 直接提取文本时，&lt;w:ins&gt;（插入内容）和
    &lt;w:del&gt;（删除内容）会被跳过，导致提取的文本为"修订残留"，而非最终文本。</p>
    <p><strong>修复方法：</strong>先用 lxml 程序化"接受所有修订"——移除 &lt;w:del&gt;，
    保留 &lt;w:ins&gt; 中的文本，清除 &lt;w:rPrChange&gt; 等格式修订标记，
    然后再用 python-docx 提取完整文本。</p>
    <p><strong>对比方法：</strong>逐段落对齐 + 字符级 SequenceMatcher diff，精确到每一个字符的增删改。</p>
  </div>
</div>
''')

    h.append(f'''
<div class="footer">
  报告生成时间：{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} |
  工具：WorkBuddy doc-diff（Track Changes 修复版）
</div>
</div>
</body>
</html>
''')

    return '\n'.join(h)


# ============================================================
#  主流程
# ============================================================

def run_comparison(file_a, file_b, output_html):
    """执行完整的文档对比流程"""
    print("=" * 60)
    print("文档对比脚本（Track Changes 修复版）")
    print("=" * 60)

    # Step 1: 检测 Track Changes
    print("\n[1/5] 检测 Track Changes...")
    ins_a, del_a = detect_track_changes(file_a)
    ins_b, del_b = detect_track_changes(file_b)
    has_tc = (ins_a + del_a + ins_b + del_b) > 0
    print(f"  文件 A: {ins_a} 个插入, {del_a} 个删除")
    print(f"  文件 B: {ins_b} 个插入, {del_b} 个删除")
    if has_tc:
        print("  ⚠️ 检测到 Track Changes，将自动修复")

    # Step 2: 加载文档（统一使用 accept_all_revisions，无修订也安全）
    print("\n[2/5] 加载文档...")
    doc_a = accept_all_revisions(file_a)
    paras_a = extract_paragraphs(doc_a)
    tables_a = extract_tables(doc_a)
    print(f"  文件 A: {len(paras_a)} 个段落, {len(tables_a)} 个表格")

    doc_b = accept_all_revisions(file_b)
    paras_b = extract_paragraphs(doc_b)
    tables_b = extract_tables(doc_b)
    print(f"  文件 B: {len(paras_b)} 个段落, {len(tables_b)} 个表格")

    # Step 3: 逐段落对齐
    print("\n[3/5] 逐段落对比...")
    texts_a = [t for _, t, _ in paras_a]
    texts_b = [t for _, t, _ in paras_b]

    sm = SequenceMatcher(None, texts_a, texts_b)
    matched_pairs = []

    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == 'equal':
            for i, j in zip(range(i1, i2), range(j1, j2)):
                matched_pairs.append((i, j, 'equal'))
        elif op == 'replace':
            ia, ib = i1, j1
            while ia < i2 or ib < j2:
                a_idx = ia if ia < i2 else None
                b_idx = ib if ib < j2 else None
                matched_pairs.append((a_idx, b_idx, 'replace'))
                if ia < i2: ia += 1
                if ib < j2: ib += 1
        elif op == 'delete':
            for i in range(i1, i2):
                matched_pairs.append((i, None, 'delete'))
        elif op == 'insert':
            for j in range(j1, j2):
                matched_pairs.append((None, j, 'insert'))

    # Step 4: 收集差异
    print("\n[4/5] 分析差异...")
    diffs = []

    for a_idx, b_idx, op_type in matched_pairs:
        if op_type == 'equal':
            continue

        text_a = paras_a[a_idx][1] if a_idx is not None else ""
        text_b = paras_b[b_idx][1] if b_idx is not None else ""

        if not text_a and not text_b:
            continue

        fragments = char_diff(text_a, text_b)
        has_real_diff = any(tag != 'equal' and text.strip() for tag, text in fragments)
        if not has_real_diff:
            continue

        change_types = classify_change(text_a, text_b)
        risk = assess_risk(text_a, text_b, change_types)

        # 生成分析描述
        del_parts = [text for tag, text in fragments if tag == 'delete']
        ins_parts = [text for tag, text in fragments if tag == 'insert']
        analysis_parts = []
        if del_parts and ins_parts:
            del_str = "|".join(del_parts)
            ins_str = "|".join(ins_parts)
            analysis_parts.append(f'将 "{del_str}" 修改为 "{ins_str}"')
        elif del_parts:
            del_str = "|".join(del_parts)
            analysis_parts.append(f'删除了 "{del_str}"')
        elif ins_parts:
            ins_str = "|".join(ins_parts)
            analysis_parts.append(f'新增了 "{ins_str}"')

        risk_keywords = [kw for kw in ['违约', '赔偿', '解除', '终止', '罚款', '责任', '保证金']
                         if kw in text_a or kw in text_b]
        if risk_keywords:
            analysis_parts.append(f'⚠️ 涉及关键词：{"、".join(risk_keywords)}')

        analysis = '；'.join(analysis_parts)
        para_idx = (b_idx if b_idx is not None else a_idx) + 1

        diffs.append({
            'para_idx': para_idx,
            'old_text': text_a,
            'new_text': text_b,
            'fragments': fragments,
            'change_types': change_types,
            'risk': risk,
            'analysis': analysis
        })

    print(f"  发现 {len(diffs)} 处差异")

    # Step 5: 生成报告
    print("\n[5/5] 生成 HTML 报告...")
    file_a_name = os.path.basename(file_a)
    file_b_name = os.path.basename(file_b)
    html = generate_html_report(file_a_name, file_b_name, diffs, tables_a, tables_b, has_tc)

    os.makedirs(os.path.dirname(output_html) or '.', exist_ok=True)
    with open(output_html, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f"  报告已保存至: {output_html}")

    # 打印摘要
    print("\n" + "=" * 60)
    print("关键差异摘要:")
    print("-" * 60)
    for d in diffs:
        risk_icon = {'high': '🔴', 'medium': '🟡', 'low': '🟢'}[d['risk']]
        print(f"  {risk_icon} 段落 {d['para_idx']}: {d['analysis']}")
    print("-" * 60)
    print(f"\n✅ 完成！共发现 {len(diffs)} 处差异")

    return diffs


if __name__ == '__main__':
    run_comparison(FILE_A, FILE_B, OUTPUT_HTML)
