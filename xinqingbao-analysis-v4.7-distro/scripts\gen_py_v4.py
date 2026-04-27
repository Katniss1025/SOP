# -*- coding: utf-8 -*-
"""
DOCX Generator v4.1 - 基于 python-docx 库
v4.1 排版升级：完整实现中文公文格式（方正小标宋/黑/楷/仿宋体系）
支持：CJK字体、脚注、表格、四级标题、文章标题、专业排版、固定28磅行距

字号标准：二号=22pt / 三号=16pt / 四号=14pt / 五号=10.5pt / 小四=12pt
"""

import re
import sys
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# ===== 配置（支持命令行参数，分发版通用化）=====
# 用法: python gen_py_v4.py <input.md> <output.docx>
# 示例: python gen_py_v4.py article.md article.docx
# 不传参时使用下方默认值（向后兼容）

import os

def _get_config():
    """从命令行参数或默认值获取输入/输出路径"""
    if len(sys.argv) >= 3:
        md = sys.argv[1]
        out = sys.argv[2]
    elif len(sys.argv) == 2:
        md = sys.argv[1]
        out = os.path.splitext(md)[0] + '.docx'
    else:
        # 默认值（原始硬编码路径，向后兼容）
        md = r'c:\Users\Vito\WorkBuddy\Claw\satellite-news-analysis\output\AllSpace_Hydra4_RCN_Analysis.md'
        out = r'c:\Users\Vito\WorkBuddy\Claw\satellite-news-analysis\output\AllSpace_Hydra4_RCN_Analysis.docx'
    return md, out

MD_FILE, OUT_FILE = _get_config()

# ===== 字体配置（v4.1 中文公文格式）=====
FONT_TITLE   = '方正小标宋简体'   # 文章标题：二号(22pt)
FONT_H1      = '黑体'             # 一级标题：三号(16pt)
FONT_H2      = '楷体'             # 二级标题：三号(16pt)
FONT_H3      = '仿宋'             # 三级标题：三号(16pt) 加粗
FONT_H4      = '仿宋'             # 四级标题：三号(16pt) 不加粗
FONT_BODY    = '仿宋'             # 正文：三号(16pt)
FONT_TABLE   = '仿宋'             # 表格/图题：四号(14pt)
FONT_REF     = '宋体'             # 脚注/参考文献：五号(10.5pt)
FONT_ASCII   = '仿宋'              # ⭐v4.2b：西文字体也用仿宋，保持全文统一

# 字号配置 (points)
SZ_ER_HAO    = 22    # 二号 - 文章标题
SZ_SAN_HAO   = 16    # 三号 - 标题+正文
SZ_SI_HAO    = 14    # 四号 - 表格/图题
SZ_WU_HAO    = 10.5  # 五号 - 脚注/参考文献

FONT_SZ = {
    'title': SZ_ER_HAO,       # 二号 22pt
    'h1':    SZ_SAN_HAO,      # 三号 16pt
    'h2':    SZ_SAN_HAO,      # 三号 16pt
    'h3':    SZ_SAN_HAO,      # 三号 16pt
    'h4':    SZ_SAN_HAO,      # 三号 16pt
    'body':  SZ_SAN_HAO,      # 三号 16pt (正文从五号升级为三号)
    'table': SZ_SI_HAO,       # 四号 14pt (表格从小五9pt升级为四号)
    'ref':   SZ_WU_HAO,       # 五号 10.5pt
}

# 首行缩进2字符（三号字=16pt，2字符=32pt）
INDENT_2CHAR = Pt(32)  # 真正的2个中文字符缩进量


def set_cjk_font(run, font_name='宋体', size_pt=None, bold=False):
    """为run设置CJK中文字体（核心函数！确保中文正确渲染）"""
    run.font.name = FONT_ASCII
    run.font.size = Pt(size_pt) if size_pt else None
    run.font.bold = bold
    # 关键：设置东亚字体（中文）
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)


def setup_document_fonts(doc):
    """设置文档默认样式，确保全局CJK支持（v4.1 中文公文格式）"""
    # 设置 Normal 样式的默认字体 = 正文样式（三号仿宋）
    style = doc.styles['Normal']
    style.font.name = FONT_ASCII
    font = style.font
    font.size = Pt(FONT_SZ['body'])
    # 设置东亚字体为仿宋
    style._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_BODY)

    # 设置Heading 1-4的字体（v4.1 按级别使用不同字体）
    heading_configs = {
        1: (FONT_H1, False, FONT_SZ['h1']),   # ⭐v4.2b：黑体 **不加粗**
        2: (FONT_H2, False, FONT_SZ['h2']),  # 楷体 不加粗
        3: (FONT_H3, True,  FONT_SZ['h3']),   # 仿宋 加粗
        4: (FONT_H4, False, FONT_SZ['h4']),   # 仿宋 不加粗
    }
    for level, (font_name, bold, size) in heading_configs.items():
        try:
            h_style = doc.styles[f'Heading {level}']
            h_style.font.name = FONT_ASCII
            h_style.font.bold = bold
            h_style.font.size = Pt(size)
            h_style._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
        except Exception:
            pass

    # 设置文档语言
    try:
        from lxml import etree
        settings_el = doc.settings.element
        lang_el = settings_el.find(qn('w:lang'))
        if lang_el is None:
            lang_el = etree.SubElement(settings_el, qn('w:lang'))
        lang_el.set(qn('w:val'), 'en-US')
        lang_el.set(qn('w:eastAsia'), 'zh-CN')
        lang_el.set(qn('w:bidi'), 'ar-SA')
    except Exception as e:
        print(f'Warning: Could not set document language: {e}')


def add_doc_title(doc, text):
    """添加文章标题（v4.2 修复，v4.3 升级：CJK 去空格）：二号(22pt) 方正小标宋简体 居中 固定28磅行距"""
    p = doc.add_paragraph()
    _render_text_with_superscript(p, text, FONT_TITLE, FONT_SZ['title'])

    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER  # 居中
    pf.first_line_indent = Cm(0)  # 标题不缩进
    # ⭐ v4.2: 文章标题也使用固定28磅行距
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)

    return p


def add_heading(doc, text, level):
    """
    添加章节标题（v4.2 修复：级别正确映射 + 固定28磅行距 + 无段前段后空行）
    
    ⭐ v4.2 关键修复：由于 MD 中 #1 已被占用为文章标题(doc_title)，
       所以 MD 的 ## 实际对应"一、"一级标题，### 对应"（二）"二级标题，以此类推。
       因此需要将 MD 解析出的 level 做 -1 偏移来获取正确的显示级别。
    
    显示级别（display_level）与格式对应关系：
      display 1: 三号黑体 加粗 首行缩进2字符 (编号格式: "一、")
      display 2: 三号楷体 不加粗 首行缩进2字符 (编号格式: "（一）")
      display 3: 三号仿宋 加粗 首行缩进2字符 (编号格式: "1. ")
      display 4: 三号仿宋 不加粗 首行缩进2字符 (编号格式: "(1) ")
    
    v4.2 统一规则：所有标题均使用固定28磅行距，段前段后均为0（不空行）
    """
    # ⭐ v4.2 核心：级别偏移修正
    # MD level 2("##") → display 1(一级标题"一、")
    # MD level 3("###") → display 2(二级标题"（一）")
    # MD level 4("####") → display 3(三级标题"1.")
    # MD level 5("#####") → display 4(四级标题"(1)")
    display_level = max(1, level - 1) if level > 1 else level
    
    font_map = {
        1: (FONT_H1, False),   # ⭐v4.2b：黑体 **不加粗** → "一、"
        2: (FONT_H2, False),  # 楷体 不加粗 → "（一）"
        3: (FONT_H3, True),   # 仿宋 加粗 → "1."
        4: (FONT_H4, False),  # 仿宋 不加粗 → "(1)"
    }
    font_name, bold = font_map.get(display_level, (FONT_BODY, False))
    sz_key = f'h{display_level}' if f'h{display_level}' in FONT_SZ else 'h4'

    p = doc.add_paragraph()
    # ⭐ v4.3: 标题也支持 [n] 上标 + CJK 去空格
    _render_text_with_superscript(p, text, font_name, FONT_SZ[sz_key], bold)

    # 所有标题统一：首行缩进2字符
    pf = p.paragraph_format
    pf.first_line_indent = INDENT_2CHAR
    
    # ⭐ v4.2 统一：固定28磅行距 + 段前段后均为0（不空行）
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)

    return p


def _clean_text(text):
    """
    v4.3j 全面文本清理器（CJK去空格 + 标点去空格 + 数学符号去空格 + 英文→中文引号）
    
    处理规则：
    1. CJK/标点/数学符号 与 ASCII/数字 之间的空格全部去掉
    2. 英文引号 → 中文引号："..." → "...", '...' → '...'
    """
    # ====== 规则1: CJK/标点 与 ASCII/数字 之间的空格 ======
    # 汉字/标点/CJK符号 + 空格 + ASCII/数字
    text = re.sub(r'([\u4e00-\u9fff\u3000-\uffef])\s+([a-zA-Z0-9])', r'\1\2', text)
    # ASCII/数字 + 空格 + 汉字/标点/CJK符号
    text = re.sub(r'([a-zA-Z0-9])\s+([\u4e00-\u9fff\u3000-\uffef])', r'\1\2', text)
    
    # ====== 规则2: 中文标点前后的空格 ======
    cn_punct = '，。！？；：《》【】""''（）—…·、'
    for punct in cn_punct:
        text = re.sub(r'\s+' + re.escape(punct), punct, text)
        text = re.sub(re.escape(punct) + r'\s+', punct, text)
    
    # ====== 规则3: 数学/单位符号前后的空格（v4.3j 新增）======
    # 逐个字符处理（用list避免raw string中 \ 被拆成独立字符）
    math_symbol_list = ['+', '-', '×', '÷', '=', '>', '<', '≥', '≤', '±',
                        '≈', '≠', '°', '~', '/', '^', '*', '%']
    for sym in math_symbol_list:
        escaped_sym = re.escape(sym)
        # 数字/汉字 + 空格 + 符号 → 去掉左侧空格
        text = re.sub(r'([\d\u4e00-\u9fff])\s+' + escaped_sym, r'\g<1>' + sym, text)
        # 符号 + 空格 + 数字/汉字 → 去掉右侧空格
        text = re.sub(escaped_sym + r'\s+([\d\u4e00-\u9fff])', sym + r'\g<1>', text)
    
    # ====== 规则4: 英文双引号 → 中文引号 ======
    text = _convert_quotes(text)
    
    return text


def _convert_quotes(text):
    """
    将英文引号转换为中文引号。
    
    策略：基于上下文启发式判断左右引号
    - 左引号：出现在行首、前导空格、或（[《"等开放性符号之后
    - 右引号：其他位置
    """
    result = []
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == '"':
            # 判断是左引号还是右引号
            # 向前看前面的字符决定
            is_left = False
            if i == 0:
                is_left = True
            else:
                prev = text[i - 1]
                # 前面是空白、行首、或开放符号→左引号
                if prev in ' \t\n\r（([《【\"\'「『〈':
                    is_left = True
                # 前面是中文文字/标点→左引号
                elif '\u4e00' <= prev <= '\u9fff' or prev in '，。！？；：、—…':
                    is_left = True
            
            result.append('"' if is_left else '"')
            i += 1
            continue
        
        elif ch == "'":
            # 单引号同理，但更保守（只在中文后转）
            is_left = False
            if i > 0:
                prev = text[i - 1]
                if '\u4e00' <= prev <= '\u9fff' or prev in '（([《【「『〈':
                    is_left = True
            result.append('\'' if is_left else '\'')
            i += 1
            continue
        
        result.append(ch)
        i += 1
    
    return ''.join(result)


# 预编译脚注正则（供所有渲染函数共用）
_FN_PATTERN = re.compile(r'\[(\d+(?:[,\-]\d+)*)\]')


def _render_text_with_superscript(p, text, font_name=FONT_BODY, size_pt=None, bold=False):
    """
    v4.3 新增：通用文本渲染器（支持脚注上标 + CJK空格清理）
    
    将文本拆分为普通run和上标run，适用于段落/表格/标题/列表等任意场景。
    
    Args:
        p: python-docx Paragraph 对象
        text: 要渲染的文本（可能包含 [n] 标记）
        font_name: 字体名称
        size_pt: 字号（None 则不设，由调用者控制）
        bold: 是否加粗
    
    Returns:
        has_footnote: bool — 是否检测到脚注标记
    """
    if size_pt is None:
        size_pt = FONT_SZ['body']
    
    # Step 1: 全面文本清理（CJK去空格 + 标点去空格 + 英文引号→中文引号）
    text = _clean_text(text)
    
    # Step 2: 用正则拆分 [n] 标记
    parts = _FN_PATTERN.split(text)
    # parts: ['普通文字', '编号', '普通文字', '编号', ...]
    # 偶数索引=普通文本, 奇数索引=脚注编号
    
    has_footnote = False
    for idx, part in enumerate(parts):
        if idx % 2 == 0:
            # 普通文本
            if part:
                run = p.add_run(part)
                set_cjk_font(run, font_name=font_name, size_pt=size_pt, bold=bold)
        else:
            # 脚注编号 → 纯上标数字（无方括号）
            has_footnote = True
            sup_run = p.add_run(part)   # 如 "1" 或 "1,2"
            set_cjk_font(sup_run, font_name=font_name, size_pt=size_pt - 2)
            sup_run.font.superscript = True
    
    return has_footnote


def add_paragraph_with_footnotes(doc, text):
    """
    v4.3 修复：添加带脚注上标的正文段落（纯视觉模式）
    
    检测正文中的 [n], [n-m], [n,m] 等引用标记，转换为上标数字。
    不使用 Word 脚注机制，上标仅作视觉对应标记。
    格式要求：三号(16pt) 仿宋 / 固定28磅行距 / 首行缩进2字符
    """
    p = doc.add_paragraph()
    has_footnote = _render_text_with_superscript(p, text, FONT_BODY, FONT_SZ['body'])
    
    # 段落格式
    pf = p.paragraph_format
    pf.first_line_indent = INDENT_2CHAR
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)
    
    return p, has_footnote


def add_paragraph(doc, text, is_list_item=False):
    """
    添加正文段落（v4.1 中文公文格式，v4.3升级：支持[n]上标 + CJK去空格）
    
    格式：三号(16pt) 仿宋 不加粗 / 行距固定值28磅 / 首行缩进2字符
    """
    p = doc.add_paragraph()
    _render_text_with_superscript(p, text, FONT_BODY, FONT_SZ['body'], bold=is_list_item)

    pf = p.paragraph_format
    pf.first_line_indent = INDENT_2CHAR  # 列表项也用首行缩进2字符
    pf.space_after = Pt(0)
    # ⭐ v4.1 关键升级：正文使用固定28磅行距（非倍数行距）
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)

    return p


def add_table(doc, rows_data, caption=None):
    """
    添加表格（v4.1 四号仿宋格式）
    
    表题（可选）：四号(14pt) 仿宋 加粗 居中 单倍行距
    表头：四号(14pt) 仿宋 加粗 单倍行距
    内容：四号(14pt) 仿宋 不加粗 单倍行距
    """
    # 添加表题（如有）
    if caption:
        cap_p = doc.add_paragraph()
        _render_text_with_superscript(cap_p, caption, FONT_TABLE, FONT_SZ['table'], bold=True)
        cap_pf = cap_p.paragraph_format
        cap_pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_pf.space_before = Pt(12)
        cap_pf.space_after = Pt(4)
        cap_pf.line_spacing_rule = WD_LINE_SPACING.SINGLE

    if not rows_data or len(rows_data) == 0:
        return None

    ncols = max(len(row) for row in rows_data)
    table = doc.add_table(rows=len(rows_data), cols=ncols)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # 自适应窗口宽度（v4.1 要求）
    try:
        from docx.oxml import OxmlElement
        tbl = table._tbl
        tblPr = tbl.tblPr if hasattr(tbl, 'tblPr') else tbl.find(qn('w:tblPr'))
        if tblPr is not None:
            tblW = OxmlElement('w:tblW')
            tblW.set(qn('w:w'), '5000')  # 100% 宽度 (5000 half-points)
            tblW.set(qn('w:type'), 'pct')
            tblPr.append(tblW)
    except Exception:
        pass

    for i, row_data in enumerate(rows_data):
        row = table.rows[i]
        for j, cell_text in enumerate(row_data):
            cell = row.cells[j]
            # ⭐ v4.3i: 表格单元格垂直居中
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # ⭐ v4.3: 表格单元格也支持 [n] 上标 + CJK 去空格
            is_header = (i == 0)
            _render_text_with_superscript(p, str(cell_text), FONT_TABLE, FONT_SZ['table'], bold=is_header)
            # 表格内单倍行距
            pf = p.paragraph_format
            pf.line_spacing_rule = WD_LINE_SPACING.SINGLE

    return table


def add_figure(doc, image_path, fig_caption=None):
    """添加图片（v4.1新增）：图片居中 + 四号仿宋图题"""
    import os
    if not os.path.exists(image_path):
        print(f'Warning: Image not found: {image_path}')
        return None

    # 添加图片并居中
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.add_picture(image_path, width=Inches(5))  # 默认5英寸宽

    # 图题
    if fig_caption:
        cap_p = doc.add_paragraph()
        _render_text_with_superscript(cap_p, fig_caption, FONT_TABLE, FONT_SZ['table'], bold=True)
        cap_pf = cap_p.paragraph_format
        cap_pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_pf.space_before = Pt(4)
        cap_pf.space_after = Pt(8)
        cap_pf.line_spacing_rule = WD_LINE_SPACING.SINGLE

    return p


def add_reference_entry(doc, text, index=None):
    """
    添加参考文献条目（五号字，首行无缩进，悬挂缩进）
    
    v4.1: 五号(10.5pt) 宋体
    v4.3: CJK 去空格
    """
    p = doc.add_paragraph()
    _render_text_with_superscript(p, text, FONT_REF, FONT_SZ['ref'])

    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)   # ⭐v4.2b：首行不缩进
    pf.left_indent = Cm(0)         # 左缩进也取消
    pf.space_after = Pt(2)
    pf.space_before = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE

    return p


def setup_footnote_style(doc):
    """设置脚注/尾注样式为五号宋体（v4.1）"""
    try:
        for style_name in ['FootnoteReference', 'Footnote Text']:
            try:
                fn_style = doc.styles[style_name]
                fn_style.font.name = FONT_ASCII
                fn_style.font.size = Pt(FONT_SZ['ref'])
                fn_style._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_REF)
            except Exception:
                pass

        from lxml import etree
        settings_el = doc.settings.element
        fnt_pr = settings_el.find(qn('w:footnotePr'))
        if fnt_pr is None:
            fnt_pr = etree.SubElement(settings_el, qn('w:footnotePr'))
    except Exception as e:
        print(f'Warning: Could not setup footnote style: {e}')


def _convert_code_block_to_table(code_lines):
    """
    v4.3 重写：智能代码块→表格转换器
    
    ⭐ 核心改进：识别"父-子"层级关系，将子项聚合到父行，而非每行独立拆分
    
    支持的模式：
    
    模式A — 产品演进路线图（├── 父子树形图）：
        输入：
          S2000 系列（第一代）
          ├── 多轨道扁平面板天线
          └── 支持 GEO/MEO 卫星切换
          
          Hydra 4（第三代）
          ├── 四路同时收发链路
          └── 兼容 Starlink
        输出：[产品/代际 | 关键特征（分号合并）] 两列表格

    模式B — 金字塔/层次结构图（ASCII art 含 │ ← 分隔符）：
        输入：
                  │  政府机构     │  ← 国防部/海岸警卫队
                 ┌┴──────────────┴┐
                 │   军事部门      │  ← 海军/陆军/空军
        输出：[层次/优先级 | 名称 | 说明] 三列表格

    模式C — 缩进列表（空格缩进 + ←/: 分隔符）：
        输入：
          第一层  政府机构  ← 定制化解决方案
            第二层  军事部门  ← TRL验证项目
        输出：[层级, 项目, 描述] 三列表格
    
    返回：(table_caption, rows_data) 或 None（无法转换时返回None）
    """
    if not code_lines:
        return None
    
    # 跳过首尾空行
    while code_lines and not code_lines[0].strip():
        code_lines.pop(0)
    while code_lines and not code_lines[-1].strip():
        code_lines.pop()
    
    if not code_lines:
        return None
    
    first_line = code_lines[0].strip()
    
    # ====== Step 1: 提取表题 ======
    caption = None
    title_keywords = ['路线', 'roadmap', '演进', 'evolution', '金字塔', 'pyramid',
                      '结构', 'structure', '对比', 'compare', '架构', 'architecture',
                      '客户', 'customer', '目标', 'target', '层次', 'hierarchy',
                      '体系', 'system', '流程', 'flow', 'timeline', '时间线']
    if any(kw in first_line.lower() for kw in title_keywords) \
       and not any(c in first_line for c in ['├', '└', '│', '─', '┌', '┐', '┘', '┴', '┬']):
        caption = first_line.rstrip(':').rstrip('：')
        code_lines = code_lines[1:]
        if not code_lines:
            return None
    
    # ====== Step 2: 检测模式 ======
    has_tree_chars = any('├' in line or '└' in line for line in code_lines)
    has_pyramid_chars = any('│' in line and '←' in line for line in code_lines)
    has_indent = any(len(line) - len(line.lstrip()) >= 2 for line in code_lines if line.strip())
    
    if not (has_tree_chars or has_pyramid_chars or has_indent):
        return None
    
    # ====== Step 3: 选择转换策略 ======
    
    # --- 模式A: 产品路线图（有├/└父子关系）---
    if has_tree_chars and not has_pyramid_chars:
        return _convert_roadmap_to_table(code_lines, caption)
    
    # --- 模式B: 金字塔结构图（含│和←分隔符的ASCII art）---
    elif has_pyramid_chars:
        return _convert_pyramid_to_table(code_lines, caption)
    
    # --- 模式C: 缩进列表 ---
    elif has_indent:
        return _convert_indented_list_to_table(code_lines, caption)
    
    return None


def _convert_roadmap_to_table(lines, default_caption):
    """
    模式A：将产品演进路线图的父子树形图转为两列表格。
    
    核心逻辑：
      - 无 ├/└ 符号的文本行 = 父行（产品名称/代际）
      - 以 ├── 或 └── 开头的行 = 子行（特征），聚合到当前父行下
      - 空行 = 产品组分隔符
    """
    rows = []
    current_parent = None      # 当前父行（产品名）
    current_children = []      # 当前父行的子项列表
    
    def flush_parent():
        """将当前的父+子组合为一行表格数据"""
        nonlocal current_parent, current_children
        if current_parent:
            # 将多个子项用分号+空格合并为一个单元格内容
            features = '；'.join(current_children) if current_children else ''
            rows.append([current_parent, features])
            current_parent = None
            current_children = []
    
    for raw_line in lines:
        stripped = raw_line.strip()
        
        # 跳过纯装饰行（只包含画线字符）
        if not stripped or re.match(r'^[─┌┐┘┴┬┼▕▏│]+$', stripped):
            continue
        
        # 判断是否为子行（以├或└开头）
        is_child = stripped.startswith('├') or stripped.startswith('└')
        
        if is_child:
            # 子行 → 清理符号后加入当前父行的children
            clean = re.sub(r'^[├└┤─▕▏\s]+', '', stripped).strip()
            clean = re.sub(r'[★☆●○■□►◀▶◁]+', '', clean).strip()
            if clean and current_parent is not None:
                current_children.append(clean)
        else:
            # 非子行 → 先flush之前的父行，再开始新父行
            flush_parent()
            
            # 新父行（可能是空行分隔或下一个产品名）
            if stripped:
                current_parent = stripped
    
    # flush最后一组
    flush_parent()
    
    if not rows:
        return None
    
    caption = default_caption or "产品/技术演进"
    return (caption, [['产品/代际', '关键特征']] + rows)


def _convert_pyramid_to_table(lines, default_caption):
    """
    模式B：将金字塔/层次结构的ASCII art转为三列表格。
    
    核心逻辑：
      - 从每一行中提取 `名称` 和 `← 描述` 对
      - 跳过纯装饰行（只含 ─┌┐┘┴┬ 等）
      - 自动按出现顺序编号层次（顶层=第一层，底层=最末层）
    """
    entries = []  # [(name, description), ...]
    
    for raw_line in lines:
        stripped = raw_line.strip()
        if not stripped:
            continue
        
        # 跳过纯装饰行
        if re.match(r'^[─┌┐┘┴┬┼▕▏│├└]+$', stripped):
            continue
        
        # 尝试提取 name ← description 模式
        # 格式多变：可能包含在 │ ... │ 框内，也可能没有框
        if '←' in stripped:
            # 分离箭头左右两部分
            parts = stripped.split('←', 1)
            left = parts[0].strip()
            desc = parts[1].strip() if len(parts) > 1 else ''
            
            # 从左侧部分提取名称（去掉所有ASCII画框字符）
            name = re.sub(r'[│├└─┌┐┘┴┬┼▕▏\s]+', ' ', left).strip()
            name = re.sub(r'\s+', ' ', name)  # 合并多余空格
            
            # 去掉描述中的尾部框字符
            desc = re.sub(r'[│├└─┌┐┘┴┬┼▕▏\s]+$', '', desc).strip()
            
            if name:
                entries.append((name, desc))
    
    if not entries:
        return None
    
    # 构建表格：按顺序编号层次
    total = len(entries)
    level_names = ['第一层（顶层）', '第二层', '第三层', '第四层（底层）', 
                   '第五层', '第六层']
    
    rows = []
    for idx, (name, desc) in enumerate(entries):
        level_idx = min(idx, len(level_names) - 1)
        level_label = level_names[level_idx] if idx < len(level_names) else f"第{idx+1}层"
        rows.append([level_label, name, desc])
    
    caption = default_caption or "层次/金字塔结构"
    return (caption, [['层次/优先级', '名称', '说明']] + rows)


def _convert_indented_list_to_table(lines, default_caption):
    """
    模式C：普通缩进列表转三列表格。
    
    用空格/Tab缩进表示层级，用 ← 或 : 分离名称与描述。
    """
    rows = []
    
    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        
        indent = len(line) - len(line.lstrip())
        level = indent // 2
        prefix = '  ' * level
        
        if '←' in stripped:
            parts = stripped.split('←', 1)
            name = parts[0].strip()
            desc = parts[1].strip() if len(parts) > 1 else ''
            rows.append([prefix, name, desc])
        elif ':' in stripped and len(stripped.split(':', 1)[0]) < 30:
            parts = stripped.split(':', 1)
            name = parts[0].strip()
            desc = parts[1].strip() if len(parts) > 1 else ''
            rows.append([prefix, name, desc])
        else:
            rows.append([prefix, stripped, ''])
    
    if not rows:
        return None
    
    caption = default_caption or "结构化信息"
    return (caption, [['层级', '项目', '描述']] + rows)


def parse_markdown(md_text):
    """
    解析Markdown文件，返回结构化数据：
    [(type, content), ...]
    type: 'doc_title', 'heading', 'paragraph', 'table', 'list', 'separator', 'reference', 'table_caption'
    
    v4.1 新增：
      - 'doc_title': 文章标题（第一个 # 标题，用二号方正小标宋简体渲染）
      - 支持4级标题 ####
      - 'table_caption': 表格标题
    """
    lines = md_text.split('\n')
    elements = []
    current_para_lines = []
    table_rows = []
    code_block_lines = []  # v4.2: 代码块内容收集
    in_table = False
    in_code_block = False  # v4.2: 是否在代码块内
    in_references = False
    first_heading_done = False  # 用于标记第一个#是否已被处理为文章标题

    def flush_paragraph():
        nonlocal current_para_lines
        if current_para_lines:
            text = ''.join(current_para_lines).strip()
            if text:
                if in_references:
                    elements.append(('reference', text))
                else:
                    elements.append(('paragraph', text))
            current_para_lines = []

    def flush_table():
        nonlocal table_rows
        if table_rows:
            elements.append(('table', [r for r in table_rows]))
            table_rows = []

    def flush_code_block():
        """v4.2: 将收集的代码块尝试转换为表格"""
        nonlocal code_block_lines
        if code_block_lines:
            result = _convert_code_block_to_table(code_block_lines)
            if result is not None:
                caption, rows = result
                elements.append(('table_with_caption', (rows, caption)))
            else:
                # 无法转换为表格，作为普通段落保留
                text = '\n'.join(code_block_lines).strip()
                if text:
                    elements.append(('code_block', text))
            code_block_lines = []

    for i, line in enumerate(lines):
        stripped = line.strip()

        # ===== v4.2: 代码块检测（``` 开关）=====
        if stripped.startswith('```'):
            if not in_code_block:
                # 进入代码块
                flush_paragraph()
                in_code_block = True
                code_block_lines = []
            else:
                # 退出代码块 → 尝试转为表格
                in_code_block = False
                flush_code_block()
            continue
        
        # 如果在代码块内，收集行
        if in_code_block:
            code_block_lines.append(line)
            continue

        # 空行 - 段落结束
        if not stripped:
            if in_table:
                flush_table()
                in_table = False
            else:
                flush_paragraph()
            continue

        # 分隔线
        if re.match(r'^-{3,}$', stripped):
            if in_references:
                in_references = False
            flush_paragraph()
            continue

        # 标题 - 支持1-4级
        heading_match = re.match(r'^(#{1,4})\s+(.+)$', line)
        if heading_match:
            flush_paragraph()
            level = len(heading_match.group(1))
            text = heading_match.group(2).replace('**', '')

            # 检测是否进入参考文献章节
            ref_keywords = ['参考', '文献', '资料来源', '引用', '脚注', '注释',
                           'references', 'bibliography', 'sources', 'notes']
            is_ref_heading = any(kw in text.lower() for kw in ref_keywords)
            if is_ref_heading and level >= 2:
                in_references = True

            # v4.1: 第一个 # 一级标题 → 作为文章标题(doc_title)，不再作为普通heading
            if level == 1 and not first_heading_done:
                elements.append(('doc_title', text))
                first_heading_done = True
            else:
                elements.append(('heading', (text, level)))
            continue

        # 表格行
        if stripped.startswith('|'):
            flush_paragraph()
            in_table = True
            if re.match(r'^[\|:\s\-]+$', stripped):
                continue
            cells = [c.strip().replace('**', '') for c in stripped.split('|')[1:-1]]
            table_rows.append(cells)
            if i + 1 >= len(lines) or not lines[i + 1].strip().startswith('|'):
                flush_table()
                in_table = False
            continue

        # 列表项
        list_match = re.match(r'^\s*[-*]\s+(.+)$', line)
        if list_match:
            flush_paragraph()
            item_text = list_match.group(1).replace('**', '')
            if in_references:
                elements.append(('reference', item_text))
            else:
                elements.append(('list', item_text))
            continue

        # 普通文本行
        clean_line = line.replace('**', '')
        current_para_lines.append(clean_line + ' ')

        if i + 1 < len(lines):
            next_stripped = lines[i + 1].strip()
            if (not next_stripped or
                next_stripped.startswith('#') or
                next_stripped.startswith('|') or
                next_stripped.startswith('-') or
                next_stripped.startswith('*') or
                re.match(r'^-{3,}$', next_stripped)):
                flush_paragraph()
        else:
            flush_paragraph()

    flush_paragraph()
    flush_table()
    flush_code_block()  # v4.2: 处理未关闭的代码块
    return elements


def build_docx(elements):
    """根据解析结果构建Word文档（v4.1 中文公文格式）"""
    doc = Document()

    # ===== 页面设置 =====
    section = doc.sections[0]
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(2.54)

    # ===== 全局字体设置 =====
    setup_document_fonts(doc)

    # ===== 脚注/尾注样式设置 =====
    setup_footnote_style(doc)

    # ===== 构建内容 =====
    for elem_type, content in elements:
        if elem_type == 'doc_title':
            # v4.1: 文章标题 → 二号方正小标宋简体 居中
            add_doc_title(doc, content)

        elif elem_type == 'heading':
            text, level = content
            add_heading(doc, text, level)

        elif elem_type == 'paragraph':
            # v4.2: 使用带脚注上标检测的段落函数
            add_paragraph_with_footnotes(doc, content)

        elif elem_type == 'list':
            add_paragraph(doc, content, is_list_item=True)

        elif elem_type == 'table':
            add_table(doc, content)  # 无表题的表格

        elif elem_type == 'table_with_caption':
            # v4.2: 带表题的表格（代码块转换而来）
            rows_data, caption = content
            add_table(doc, rows_data, caption=caption)

        elif elem_type == 'code_block':
            # v4.2: 无法转为表格的代码块 → 作为等宽格式段落保留
            p = doc.add_paragraph()
            run = p.add_run(content)
            set_cjk_font(run, font_name=FONT_BODY, size_pt=FONT_SZ['body'] - 1)
            pf = p.paragraph_format
            pf.left_indent = Cm(1)
            pf.line_spacing_rule = WD_LINE_SPACING.SINGLE

        elif elem_type == 'reference':
            add_reference_entry(doc, content)

    return doc


def main():
    print(f'Reading markdown: {MD_FILE}')
    with open(MD_FILE, 'r', encoding='utf-8') as f:
        md_content = f.read()
    print(f'Markdown size: {len(md_content)} chars')

    print('Parsing markdown...')
    elements = parse_markdown(md_content)
    print(f'Parsed {len(elements)} elements')

    print('Building DOCX...')
    doc = build_docx(elements)

    out_path = OUT_FILE
    doc.save(out_path)

    import os
    size_kb = os.path.getsize(out_path) / 1024
    print(f'\n[OK] DOCX v4.3 created successfully!')
    print(f'File: {out_path}')
    print(f'Size: {size_kb:.1f} KB')
    print(f'Engine: python-docx v1.2.0')
    print(f'Font System: 中文公文格式 (方正小标宋/黑/楷/仿宋)')
    print(f'  Title: 二号(22pt) {FONT_TITLE}')
    print(f'  H1-H4: 三号(16pt) 黑/楷/仿宋')
    print(f'  Body: 三号(16pt) {FONT_BODY}, 固定28磅行距, 首行缩进2字符')
    print(f'  Table/Fig: 四号(14pt) {FONT_TABLE}')
    print(f'  Ref: 五号(10.5pt) {FONT_REF}')


if __name__ == '__main__':
    main()
