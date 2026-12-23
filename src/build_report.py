# -*- coding: utf-8 -*-
"""
build_report.py
生成重庆理工大学《综合课程设计II》规范 Word 报告（约 40 页正文）
文风：严谨学术，自然本科生口吻；去 AI 模板套话；图用学术低饱和配色；代码以 PyCharm 截图形式插入。
"""

import json
import os
import copy
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Twips, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
import pandas as pd

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG = os.path.join(BASE, "figures")
RES = os.path.join(BASE, "results")
REPORT_DIR = os.path.join(BASE, "report")
COVER_SRC = os.path.join(REPORT_DIR, "附件2《综合课程设计II》封面.docx")
OUT_DOCX = os.path.join(REPORT_DIR, "基于多维体检数据的心血管疾病风险预测与可解释性分析.docx")

TITLE = "基于多维体检数据的心血管疾病风险预测与可解释性分析"
HEADER_TITLE = f"综合课程设计II  {TITLE}"

eda = json.load(open(os.path.join(RES, "eda_summary.json"), encoding="utf-8"))
tune = json.load(open(os.path.join(RES, "tuning_details.json"), encoding="utf-8"))
shap_s = json.load(open(os.path.join(RES, "shap_summary.json"), encoding="utf-8"))
comp = pd.read_csv(os.path.join(RES, "model_comparison.csv"))
clean = pd.read_csv(os.path.join(RES, "cleaning_summary.csv"))
shap_imp = pd.read_csv(os.path.join(RES, "shap_importance.csv"))

# -----------------------------
# 低层 OOXML 工具
# -----------------------------
def set_run_font(run, name_cn="宋体", name_en="Times New Roman", size=12, bold=False, italic=False, color=None):
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    run.font.name = name_en
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), name_en)
    rFonts.set(qn("w:hAnsi"), name_en)
    rFonts.set(qn("w:eastAsia"), name_cn)
    rFonts.set(qn("w:cs"), name_en)
    if color:
        run.font.color.rgb = RGBColor(*color)

def set_paragraph_format(p, align="left", first_indent_chars=0, line_spacing=1.5,
                         space_before=0, space_after=0, keep_with_next=False):
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if keep_with_next:
        pf.keep_with_next = True
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "justify":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if first_indent_chars:
        # 小四号字约 12pt，两字符 ≈ 24pt
        pf.first_line_indent = Pt(12 * first_indent_chars)

def add_text(p, text, name_cn="宋体", name_en="Times New Roman", size=12, bold=False, italic=False, color=None, superscript=False):
    run = p.add_run(text)
    set_run_font(run, name_cn, name_en, size, bold, italic, color)
    if superscript:
        run.font.superscript = True
    return run

def add_body(doc, text, first_indent=2, size=12, space_after=0):
    """正文段落：小四宋体，1.5 倍行距，首行缩进两字符"""
    p = doc.add_paragraph()
    set_paragraph_format(p, align="justify", first_indent_chars=first_indent, line_spacing=1.5, space_after=space_after)
    add_text(p, text, "宋体", "Times New Roman", size)
    return p

def add_body_with_cites(doc, parts, first_indent=2, size=12, space_after=0):
    """parts: list of (text, is_cite) 其中 is_cite 为 True 时按上标 [n] 渲染"""
    p = doc.add_paragraph()
    set_paragraph_format(p, align="justify", first_indent_chars=first_indent, line_spacing=1.5, space_after=space_after)
    for text, is_cite in parts:
        add_text(p, text, "宋体", "Times New Roman", size, superscript=is_cite)
    return p

def add_h1(doc, text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="center", line_spacing=1.5, space_before=18, space_after=12, keep_with_next=True)
    p.paragraph_format.keep_together = True
    if text != "1  绪论":
        p.paragraph_format.page_break_before = True
    add_text(p, text, "黑体", "Times New Roman", 16, bold=True)  # 三号≈16pt
    return p

def add_h2(doc, text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="left", line_spacing=1.5, space_before=6, space_after=3, first_indent_chars=0, keep_with_next=True)
    add_text(p, text, "黑体", "Times New Roman", 15, bold=True)  # 小三≈15pt
    return p

def add_h3(doc, text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="left", line_spacing=1.5, space_before=5, space_after=2, keep_with_next=True)
    add_text(p, text, "黑体", "Times New Roman", 14, bold=True)  # 四号≈14pt
    return p

def add_caption(doc, text, kind="图", keep_with_next=False):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="center", line_spacing=1.2, space_before=3, space_after=6, keep_with_next=keep_with_next)
    add_text(p, text, "宋体", "Times New Roman", 10.5)  # 五号偏小，用小五/五号之间
    return p

FIG_SCALE = 0.62

def add_figure(doc, path, caption, width_in=5.6, max_height_in=6.6):
    from PIL import Image as _PILImage
    w_px, h_px = _PILImage.open(path).size
    width_in = width_in * FIG_SCALE
    if width_in * h_px / w_px > max_height_in:
        width_in = max_height_in * w_px / h_px
    p = doc.add_paragraph()
    set_paragraph_format(p, align="center", line_spacing=1.0, space_before=6, space_after=2, keep_with_next=True)
    run = p.add_run()
    run.add_picture(path, width=Inches(width_in))
    add_caption(doc, caption)


def _border_el(edge, sz):
    el = OxmlElement(f"w:{edge}")
    if sz:
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), str(sz)); el.set(qn("w:color"), "000000")
    else:
        el.set(qn("w:val"), "nil")
    el.set(qn("w:space"), "0")
    return el

def style_three_line_table(table):
    """标准三线表：顶线/底线 1.5pt（sz=12），表头下栏目线 0.75pt（sz=6），无竖线；表头跨页重复。"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    # 去掉样式带来的网格线
    for tag in ("w:tblStyle", "w:tblBorders"):
        for el in tblPr.findall(qn(tag)):
            tblPr.remove(el)
    tb = OxmlElement("w:tblBorders")
    for edge, sz in (("top", 12), ("bottom", 12), ("left", 0), ("right", 0), ("insideH", 0), ("insideV", 0)):
        tb.append(_border_el(edge, sz))
    tblPr.append(tb)
    n = len(table.rows)
    for ri, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        if ri == 0:
            h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)
        cs = OxmlElement("w:cantSplit"); trPr.append(cs)
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            for el in tcPr.findall(qn("w:tcBorders")):
                tcPr.remove(el)
            b = OxmlElement("w:tcBorders")
            top = 12 if ri == 0 else 0
            bottom = 6 if ri == 0 else (12 if ri == n - 1 else 0)
            for edge, sz in (("top", top), ("bottom", bottom), ("left", 0), ("right", 0), ("start", 0), ("end", 0)):
                b.append(_border_el(edge, sz))
            tcPr.append(b)
            va = OxmlElement("w:vAlign"); va.set(qn("w:val"), "center"); tcPr.append(va)

def _is_number(s):
    s = str(s).strip().replace(",", "").replace("%", "").replace("−", "-")
    try:
        float(s); return True
    except ValueError:
        return bool(re.fullmatch(r"[<>≤≥]?\s*-?\d+(\.\d+)?(\s*[（(].*[）)])?", s))

def fill_table(table, data, header=True, font_size=10.5, left_cols=()):
    for ri, row_data in enumerate(data):
        for ci, val in enumerate(row_data):
            cell = table.cell(ri, ci)
            cell.text = ""
            p = cell.paragraphs[0]
            align = "center"
            if ri > 0 and ci in left_cols:
                align = "left"
            set_paragraph_format(p, align=align, line_spacing=1.15, space_before=2, space_after=2)
            add_text(p, str(val), "宋体", "Times New Roman", font_size, bold=(header and ri == 0))

def add_table(doc, data, caption, font_size=10.5, widths=None, left_cols=(), page_break_before=False):
    cap_p = add_caption(doc, caption, "表", keep_with_next=True)
    if page_break_before:
        cap_p.paragraph_format.page_break_before = True
    table = doc.add_table(rows=len(data), cols=len(data[0]))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    fill_table(table, data, font_size=font_size, left_cols=left_cols)
    style_three_line_table(table)
    if widths:
        table.autofit = False
        tblPr = table._tbl.tblPr
        for el in tblPr.findall(qn("w:tblLayout")):
            tblPr.remove(el)
        layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed"); tblPr.append(layout)
        total_dxa = int(round(sum(widths) * 566.929))
        for el in tblPr.findall(qn("w:tblW")):
            tblPr.remove(el)
        tblW = OxmlElement("w:tblW"); tblW.set(qn("w:w"), str(total_dxa)); tblW.set(qn("w:type"), "dxa"); tblPr.append(tblW)
        for row in table.rows:
            for ci, w in enumerate(widths):
                row.cells[ci].width = Cm(w)
        for ci, w in enumerate(widths):
            table.columns[ci].width = Cm(w)
    sp = doc.add_paragraph()
    set_paragraph_format(sp, line_spacing=1.0, space_after=0)
    sp.paragraph_format.line_spacing = Pt(6)
    return table

def add_page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    run.add_break(WD_BREAK.PAGE)

def set_section_margins(section, top=2.5, bottom=2.5, left=2.5, right=2.0):
    section.top_margin = Cm(top)
    section.bottom_margin = Cm(bottom)
    section.left_margin = Cm(left)
    section.right_margin = Cm(right)
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)

def add_header(section, text):
    header = section.header
    header.is_linked_to_previous = False
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    p.clear()
    set_paragraph_format(p, align="center", line_spacing=1.0)
    add_text(p, text, "宋体", "Times New Roman", 9)  # 小五
    # 下划线分隔
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    pBdr.append(bottom)
    pPr.append(pBdr)

def add_page_number(section, start_num=None, fmt="decimal"):
    """在页脚居中插入 PAGE 域；fmt: decimal / lowerRoman / upperRoman"""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.clear()
    set_paragraph_format(p, align="center", line_spacing=1.0)

    # 设置节起始页码与编号格式
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), fmt)
    if start_num is not None:
        pgNumType.set(qn("w:start"), str(start_num))

    run1 = p.add_run()
    fldChar1 = OxmlElement("w:fldChar"); fldChar1.set(qn("w:fldCharType"), "begin")
    run1._r.append(fldChar1)

    run2 = p.add_run()
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run2._r.append(instr)

    run3 = p.add_run()
    fldChar2 = OxmlElement("w:fldChar"); fldChar2.set(qn("w:fldCharType"), "end")
    run3._r.append(fldChar2)
    set_run_font(run1, "宋体", "Times New Roman", 10.5)
    set_run_font(run2, "宋体", "Times New Roman", 10.5)
    set_run_font(run3, "宋体", "Times New Roman", 10.5)

# -----------------------------
# 构建封面（基于官方模板填空）
# -----------------------------
print("[1/6] 填充封面信息...")
doc = Document(COVER_SRC)
# 官方封面段落结构（已核对）：
# P7: 综合课程设计II
# P9: 题    目：
# P10: 班    级：
# P11: 学    号：
# P12: 姓    名：
# P13: 指导老师：  李唯唯、程勇军、尹静
# P14: 时    间：        2027年 1 月
cover_fills = {
    9: f"题    目：{TITLE}",
    10: "班    级：124030301",
    11: "学    号：12408060102",
    12: "姓    名：陈泓伍",
    13: "指导老师：  李唯唯、程勇军、尹静",
    14: "时    间：        2027年 1 月",
}
for idx, text in cover_fills.items():
    p = doc.paragraphs[idx]
    # 清空并重写
    for r in p.runs:
        r.text = ""
    if p.runs:
        p.runs[0].text = text
        set_run_font(p.runs[0], "宋体", "Times New Roman", 12, bold=False)
    else:
        add_text(p, text, "宋体", "Times New Roman", 12)

# 封面节页边距
set_section_margins(doc.sections[0])
# 封面不显示页眉页脚
doc.sections[0].header.is_linked_to_previous = False
doc.sections[0].footer.is_linked_to_previous = False
for p in doc.sections[0].header.paragraphs:
    p.clear()
for p in doc.sections[0].footer.paragraphs:
    p.clear()

# -----------------------------
# 前言节：目录 / 中英文摘要（罗马数字页码）
# -----------------------------
print("[2/6] 写入目录与中英文摘要...")
# 新节：前言
new_sec = doc.add_section(WD_SECTION.NEW_PAGE)
set_section_margins(new_sec)
add_header(new_sec, HEADER_TITLE)
add_page_number(new_sec, start_num=1, fmt="upperRoman")

# ---- 目录 ----
import json as _json
_toc_file = os.path.join(REPORT_DIR, "toc_pages.json")
TOC_PAGES = _json.load(open(_toc_file, encoding="utf-8")) if os.path.exists(_toc_file) else {}
p = doc.add_paragraph()
set_paragraph_format(p, align="center", line_spacing=1.5, space_after=12)
add_text(p, "目  录", "黑体", "Times New Roman", 16, bold=True)

toc_items = [
    ("摘  要", TOC_PAGES.get("摘  要", "0"), True),
    ("Abstract", TOC_PAGES.get("Abstract", "0"), True),
    ("1  绪论", TOC_PAGES.get("1  绪论", "0"), True),
    ("1.1  课题背景与研究意义", TOC_PAGES.get("1.1  课题背景与研究意义", "0"), False),
    ("1.2  国内外研究现状", TOC_PAGES.get("1.2  国内外研究现状", "0"), False),
    ("1.3  主要研究内容与技术路线", TOC_PAGES.get("1.3  主要研究内容与技术路线", "0"), False),
    ("1.4  论文组织结构", TOC_PAGES.get("1.4  论文组织结构", "0"), False),
    ("2  数据采集及预处理", TOC_PAGES.get("2  数据采集及预处理", "0"), True),
    ("2.1  数据来源与字段说明", TOC_PAGES.get("2.1  数据来源与字段说明", "0"), False),
    ("2.2  数据质量核查与采集实施", TOC_PAGES.get("2.2  数据质量核查与采集实施", "0"), False),
    ("2.3  数据预处理与特征工程", TOC_PAGES.get("2.3  数据预处理与特征工程", "0"), False),
    ("2.4  探索性数据分析", TOC_PAGES.get("2.4  探索性数据分析", "0"), False),
    ("3  模型构建", TOC_PAGES.get("3  模型构建", "0"), True),
    ("3.1  模型原理介绍", TOC_PAGES.get("3.1  模型原理介绍", "0"), False),
    ("3.2  实验设计与调参方案", TOC_PAGES.get("3.2  实验设计与调参方案", "0"), False),
    ("3.3  多模型对比实验结果", TOC_PAGES.get("3.3  多模型对比实验结果", "0"), False),
    ("3.4  亚组稳健性分析", TOC_PAGES.get("3.4  亚组稳健性分析", "0"), False),
    ("3.5  SHAP 可解释性分析", TOC_PAGES.get("3.5  SHAP 可解释性分析", "0"), False),
    ("3.6  分类阈值与临床筛查决策分析", TOC_PAGES.get("3.6  分类阈值与临床筛查决策分析", "0"), False),
    ("4  结语", TOC_PAGES.get("4  结语", "0"), True),
    ("参考文献", TOC_PAGES.get("参考文献", "0"), True),
]
for title, page, is_bold in toc_items:
    p = doc.add_paragraph()
    set_paragraph_format(p, align="left", line_spacing=1.25, space_before=1, space_after=1)
    # 用点线连接标题与页码
    dots = "." * max(4, 56 - len(title) - len(page))
    name_cn = "黑体" if is_bold else "宋体"
    size = 12
    add_text(p, title, name_cn, "Times New Roman", size, bold=is_bold)
    add_text(p, "  " + dots + "  ", "宋体", "Times New Roman", size)
    add_text(p, page, "宋体", "Times New Roman", size, bold=is_bold)

add_page_break(doc)

# ---- 中文摘要 ----
p = doc.add_paragraph()
set_paragraph_format(p, align="center", line_spacing=1.5, space_after=12)
add_text(p, "摘  要", "黑体", "Times New Roman", 16, bold=True)

abstract_cn = (
    f"心血管疾病是威胁我国居民健康的首要疾病负担之一。国家心血管病中心发布的《中国心血管健康与疾病报告2023》显示，"
    f"推算我国心血管病现患人数约 3.3 亿，城乡居民死因构成中心血管病仍居首位。面向大规模体检场景，如何利用常规可及的"
    f"生理与生活习惯指标开展早期风险分层，是基层筛查与健康管理中的现实需求。"
    f"本文以 Kaggle 公开的心血管疾病体检数据集为研究对象，共包含 70,000 条样本与 12 个原始特征。经过重复记录剔除、"
    f"身高体重与血压生理合理性过滤以及血压逻辑一致性校验，最终保留有效样本 {eda['cleaned_rows']:,} 条（保留率 {eda['retained_pct']}%）。"
    f"在此基础上构造身体质量指数（BMI）、脉压差、平均动脉压（MAP）、血压分级与代谢风险复合分等衍生特征，并开展多维探索性分析。"
    f"随后按 8:2 分层划分训练集与测试集，系统对比逻辑回归、决策树、随机森林、XGBoost 与 LightGBM 五类经典模型；"
    f"针对核心超参数实施 5 折分层交叉验证网格搜索，并以准确率、精确率、召回率、F1 分数、ROC-AUC 与 PR-AUC 综合评价。"
    f"实验结果表明，调参后的 XGBoost 模型在测试集上取得最优 ROC-AUC={tune['XGBoost']['test_metrics']['ROC_AUC']:.4f}、"
    f"准确率={tune['XGBoost']['test_metrics']['Accuracy']:.4f}。进一步采用 TreeSHAP 进行全局与局部解释，"
    f"识别出收缩压、年龄、胆固醇等级、代谢风险复合分与平均动脉压为贡献最大的前五项风险因素；"
    f"结合阈值灵敏度分析，将判定阈值由 0.50 下调至 0.42 可将召回率由 "
    f"{tune['_meta']['threshold_default_050']['Recall']:.4f} 提升至 "
    f"{tune['_meta']['threshold_screen_042']['Recall']:.4f}，更契合体检初筛“宁可多查、少漏诊”的业务偏好。"
    f"本文形成了从数据采集、预处理、模型对比到可解释性分析的完整实验闭环，并提供可复现的 Python 代码与规范课程设计报告。"
)
add_body(doc, abstract_cn, first_indent=2, size=12, space_after=10)

p = doc.add_paragraph()
set_paragraph_format(p, align="justify", first_indent_chars=0, line_spacing=1.5, space_after=6)
add_text(p, "关键词：", "宋体", "Times New Roman", 12, bold=True)
add_text(p, "心血管疾病；风险预测；机器学习；XGBoost；SHAP；可解释性分析", "宋体", "Times New Roman", 12)

add_page_break(doc)

# ---- 英文摘要 ----
p = doc.add_paragraph()
set_paragraph_format(p, align="center", line_spacing=1.5, space_after=12)
add_text(p, "Abstract", "Times New Roman", "Times New Roman", 16, bold=True)

abstract_en = (
    "Cardiovascular disease (CVD) remains a leading cause of death and disability in China. "
    "According to the Report on Cardiovascular Health and Diseases in China 2023, approximately "
    "330 million people are living with CVD, and CVD still ranks first among causes of death in both "
    "urban and rural residents. Using routinely collected physical-examination indicators for early "
    "risk stratification is therefore of practical value for community screening and health management. "
    f"This study analyzes the public Kaggle cardiovascular disease dataset containing 70,000 records "
    f"and 12 raw features. After removing duplicates and physiologically implausible blood-pressure, "
    f"height and weight values, {eda['cleaned_rows']:,} valid samples ({eda['retained_pct']}%) were retained. "
    "Derived clinical features—including BMI, pulse pressure, mean arterial pressure (MAP), blood-pressure "
    "category and a metabolic risk score—were constructed, followed by multi-dimensional exploratory data analysis. "
    "Five classical models (logistic regression, decision tree, random forest, XGBoost and LightGBM) were trained "
    "on an 8:2 stratified train–test split. Key hyperparameters were tuned by 5-fold stratified cross-validation, "
    "and performance was assessed by Accuracy, Precision, Recall, F1-score, ROC-AUC and PR-AUC. "
    f"The tuned XGBoost model achieved the best test ROC-AUC of {tune['XGBoost']['test_metrics']['ROC_AUC']:.4f} "
    f"with Accuracy {tune['XGBoost']['test_metrics']['Accuracy']:.4f}. TreeSHAP further ranked systolic blood pressure, "
    "age, cholesterol level, the metabolic risk score and MAP as the top five contributors. Lowering the decision "
    f"threshold from 0.50 to 0.42 increased Recall from {tune['_meta']['threshold_default_050']['Recall']:.4f} "
    f"to {tune['_meta']['threshold_screen_042']['Recall']:.4f}, which better matches a screening preference that "
    "prioritizes sensitivity. The project delivers a reproducible end-to-end pipeline from data cleaning and modeling "
    "to explainable analysis, together with a standards-compliant course-design report."
)
p = doc.add_paragraph()
set_paragraph_format(p, align="justify", first_indent_chars=0, line_spacing=1.5, space_after=10)
add_text(p, abstract_en, "Times New Roman", "Times New Roman", 12)

p = doc.add_paragraph()
set_paragraph_format(p, align="justify", first_indent_chars=0, line_spacing=1.5)
add_text(p, "Key words: ", "Times New Roman", "Times New Roman", 12, bold=True)
add_text(p, "cardiovascular disease; risk prediction; machine learning; XGBoost; SHAP; explainable AI", "Times New Roman", "Times New Roman", 12)

# -----------------------------
# -----------------------------
# 正文节（阿拉伯数字页码从 1 起）
# -----------------------------
import re as _re

gs_tab = pd.read_csv(os.path.join(RES, "group_stats_test.csv"), dtype=str).fillna("")
sg_tab = pd.read_csv(os.path.join(RES, "subgroup_metrics.csv"))
th_tab = pd.read_csv(os.path.join(RES, "threshold_detail.csv"))
cases = pd.read_csv(os.path.join(RES, "typical_cases.csv"))
extra = json.load(open(os.path.join(RES, "extra_stats.json"), encoding="utf-8"))
cal = pd.read_csv(os.path.join(RES, "calibration_deciles.csv"))

def P(text, **kw):
    """正文段落；文本中的 [n]、[n][m] 自动渲染为上标引用。"""
    parts = _re.split(r"(\[\d+\](?:\[\d+\])*)", text)
    if len(parts) == 1:
        return add_body(doc, text, **kw)
    return add_body_with_cites(doc, [(t, bool(_re.fullmatch(r"\[\d+\](?:\[\d+\])*", t))) for t in parts if t], **kw)

def EQ(text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="center", line_spacing=1.5, space_before=2, space_after=4)
    add_text(p, text, "宋体", "Times New Roman", 12)
    return p

def F(name):
    return os.path.join(FIG, name)

def f4(x):
    return f"{x:.4f}"

print("[3/6] 写入第 1 章 绪论...")
body_sec = doc.add_section(WD_SECTION.NEW_PAGE)
set_section_margins(body_sec)
add_header(body_sec, HEADER_TITLE)
add_page_number(body_sec, start_num=1, fmt="decimal")

# =====================================================================
# 第 1 章
# =====================================================================
add_h1(doc, "1  绪论")

add_h2(doc, "1.1  课题背景与研究意义")
add_h3(doc, "1.1.1  心血管疾病的疾病负担")
P("心血管疾病（Cardiovascular Disease，CVD）是一组累及心脏和血管的疾病的总称，包括冠心病、脑卒中、心力衰竭等，是全球导致死亡和伤残的首要原因。世界卫生组织的资料显示，2019 年全球约有 1790 万人死于心血管疾病，占全部死亡人数的 32%。[18]《中国心血管健康与疾病报告2023》推算，我国心血管病现患人数约为 3.3 亿；2021 年农村和城市居民死因中心血管病分别占 48.98% 和 47.35%，约每 5 例死亡中就有 2 例归因于心血管病。[1][2]")
P("动脉粥样硬化在出现临床症状之前往往已持续多年，高血压、血脂异常、肥胖、吸烟和缺乏运动等危险因素长期作用，等到急性事件发生时治疗成本高、预后较差，因此尽早识别高风险个体是降低疾病负担的重要途径。[1]健康体检项目大多包含年龄、身高、体重、血压、胆固醇、血糖以及吸烟、饮酒、运动等常规指标，为大规模风险分层提供了数据基础。")

add_h3(doc, "1.1.2  体检筛查中的临床痛点")
P("目前基层体检对心血管风险的判断，多停留在逐项对照参考范围，例如血压是否超过 140/90 mmHg。单项指标只能反映风险的一个侧面，多个处于“临界”水平的指标叠加后风险可能明显升高，指标与风险之间也并非简单的线性关系；“正常/异常”式的反馈缺少可比较、可排序的风险概率，不利于在复查资源有限时确定优先人群。机器学习能够同时考虑多个指标及其交互并输出连续的患病概率，在多个数据集上表现出优于传统评分的区分能力。[6][8][9]不过，模型如果只能给出结论而不能说明依据，医生和受检者都很难据此采取行动。")

add_h3(doc, "1.1.3  可解释性需求与本课题意义")
P("医疗场景对可解释性的要求较高：医生需要知道模型依据哪些指标做出判断，以便核对结果是否符合医学常识；受检者更关心“我为什么被判为高风险”“哪些指标可以改变”。已有研究指出，将预测性能与解释能力结合起来，是机器学习进入临床决策支持的必要条件。[3][4]SHAP 以合作博弈中的 Shapley 值为基础，把一次预测分解为各特征贡献之和，既能给出全局特征重要性排序，也能解释单个样本。[15]")
P("基于以上背景，本课题选取公开的心血管疾病体检数据集，围绕“数据获取与清洗—特征工程—探索性分析—多模型对比与调参—亚组稳健性评估—可解释性分析—阈值决策”的完整流程开展实验，力求在方法上理解模型复杂度与泛化能力的关系，在应用上把模型输出转化为可以讨论的筛查建议。")

add_h2(doc, "1.2  国内外研究现状")
add_h3(doc, "1.2.1  传统心血管风险评分方法")
P("传统的心血管风险评估主要依赖基于队列研究建立的评分工具，如 Framingham 风险评分、SCORE 评分以及我国的 ASCVD 风险评估模型。这类工具选取年龄、性别、血压、血脂、吸烟等少量变量，采用 Cox 比例风险模型或 Logistic 回归建立线性组合，优点是变量少、计算简单、系数含义清楚；不足在于对变量交互和非线性关系刻画有限，且多针对特定地区和年代的人群建立，用于其他人群时可能出现高估或低估。[6]Fan 等在中国一般人群中比较了多种机器学习模型与传统 ASCVD 模型，发现部分机器学习模型区分能力更好，但模型之间差异并不悬殊，模型选择和外部验证仍需谨慎；[6]Li 等利用不规则重复测量的电子健康记录建模，发现纳入纵向变化信息后预测性能有所改善。[7]")

add_h3(doc, "1.2.2  机器学习与集成学习在 CVD 预测中的应用")
P("在公开数据集和临床队列上，逻辑回归、决策树、随机森林、支持向量机、XGBoost 和 LightGBM 等算法都被用于心血管风险预测。[8][9]Bhatt 等在约 7 万条记录的 Kaggle 心血管疾病数据集上比较了多种算法，验证了集成学习在该数据集上的可行性。[8]XGBoost 在目标函数中引入二阶泰勒展开和正则项；[16]LightGBM 采用直方图算法和按叶生长策略，在保持精度的同时提高训练效率。[17]Zhang 等基于极端梯度提升构建冠心病预测模型并进行验证；[10]Peng 等分析了主要贡献特征与模型性能之间的联系；[9]Deng 等提出可解释的 LightGBM 冠心病预测方案；[4]Wang 等在中国稳定型心绞痛合并冠心病患者中建立复合心血管事件风险模型并完成内部验证。[11]总体来看，集成树模型在表格型体检数据上通常优于单一线性模型或未约束的决策树，但不同研究的特征集合、结局定义和评估方案并不一致，直接比较文献报告的 AUC 需要谨慎。")

add_h3(doc, "1.2.3  可解释机器学习研究进展")
P("随着模型复杂度提高，LIME、SHAP、部分依赖图和特征置换重要性等解释方法相继出现。SHAP 由 Lundberg 和 Lee 提出，统一了多种加性特征归因方法，并给出针对树模型的高效算法 TreeSHAP。[15]Salah 与 Srinivas 构建了面向青少年长期心血管风险的可解释机器学习框架；[5]El-Sofany 等将多种机器学习算法与可解释人工智能方法结合用于心脏病预测。[3]国内方面，陈小昆等提出融合 XGBoost 与 SHAP 的冠心病预测及特征分析模型；[13]Ji 等针对 2 型糖尿病合并冠心病风险构建机器学习模型，并基于 SHAP 识别出若干与代谢相关的重要变量。[12]不过，已有研究多关注全局重要性，对模型在不同亚组中的表现是否稳定、阈值变化对筛查结果的影响讨论相对较少，本文在“建模—解释”流程的基础上补充了亚组稳健性分析和阈值敏感性分析。")

add_h3(doc, "1.2.4  现有研究的不足与本文切入点")
P("已有研究仍有三点值得进一步讨论：部分研究只报告准确率或 AUC，缺少对召回率、特异度和阳性预测值的联合分析；模型整体指标较好，并不代表在不同年龄、性别或血压水平的人群中同样可靠；数据清洗规则往往一笔带过，而公开体检数据中普遍存在录入错误。本文针对这三点，分别给出逐条记录的清洗审计、多指标对比与亚组评估，以及不同阈值下的筛查指标明细。")
add_h2(doc, "1.3  主要研究内容与技术路线")
P("围绕课程设计对数据采集、预处理、数据分析、可视化与结论分析的完整要求，本文主要完成以下工作：")
P("（1）数据获取与质量核查：下载 Kaggle 公开的心血管疾病体检数据集，检查缺失值、重复记录、生理异常值和血压逻辑冲突，形成逐步记录的清洗审计表。")
P("（2）特征工程与探索性分析：构造 BMI、脉压差、平均动脉压、血压分级和代谢风险复合分等衍生变量，从人口学、血压、体型、血脂血糖和生活习惯等角度分析患病率差异，并对患病组与未患病组进行描述统计和显著性检验。")
P("（3）多模型构建与调参：对比逻辑回归、决策树、随机森林、XGBoost 和 LightGBM，采用 5 折分层交叉验证进行网格搜索，报告调参前后各项指标的变化。")
P("（4）亚组稳健性与阈值分析：在测试集上按性别、年龄段、血压分级和 BMI 分级评估最优模型，比较不同判定阈值下的筛查指标，给出适合体检初筛的阈值建议。")
P("（5）SHAP 可解释性分析：对最优模型计算 TreeSHAP 值，分析全局贡献和非线性作用，并选取高危、临界和低危三个真实个体讨论模型给出的风险概率。")
P("整体技术路线如图 1-1 所示，依次经过数据层、特征与分析层、建模评估层和解释决策层四个阶段，每一阶段的输出都作为下一阶段的输入，并保存为可复核的中间文件。")
add_figure(doc, F("flow01_research_roadmap.png"), "图 1-1  本课题整体研究技术路线图", width_in=5.9)

add_h2(doc, "1.4  论文组织结构")
P("全文共分四章，各章内容安排如下：")
P("第 1 章 绪论。介绍课题背景、研究现状、研究内容与技术路线以及论文组织结构。第 2 章 数据采集及预处理。说明数据来源与字段含义，给出数据质量核查、清洗规则与衍生特征构造，并通过描述统计、显著性检验和可视化图表开展探索性分析。第 3 章 模型构建。介绍五类模型原理和调参方案，报告对比结果，开展亚组稳健性评估、SHAP 解释和阈值分析。第 4 章 结语。总结工作与结论，分析局限性，提出改进方向并记录体会。")

# =====================================================================
# 第 2 章
# =====================================================================
print("[4/6] 写入第 2 章 数据采集及预处理...")
add_h1(doc, "2  数据采集及预处理")
doc.paragraphs[-1].paragraph_format.page_break_before = False

add_h2(doc, "2.1  数据来源与字段说明")
add_h3(doc, "2.1.1  数据来源")
P("本课题使用 Kaggle 平台公开的 Cardiovascular Disease Dataset（上传者 sulianova），原始文件为 cardio_train.csv。该数据集记录了体检者的基本信息、血压测量值、实验室检查等级和自报生活习惯，以及是否患有心血管疾病的标签，样本量较大、字段含义明确，已被多项心脏病机器学习研究所使用。[8]由于原始采集机构和抽样方式在公开页面中没有详细说明，本文将其定位为方法学层面的课程实验数据，结论不直接用于临床推断。")
add_h3(doc, "2.1.2  字段说明与数据字典")
P("原始数据共 70,000 条记录、13 列，其中包括样本编号 id。除 id 外的 12 个字段可分为四类：人口学信息（年龄、性别）、人体测量指标（身高、体重）、临床检查指标（收缩压、舒张压、胆固醇等级、血糖等级）和生活行为指标（吸烟、饮酒、规律运动），标签 cardio 表示是否患有心血管疾病。各字段的含义、单位、取值范围和本文的处理方式如表 2-1 所示。")
dict_rows = [
    ["字段名", "含义", "单位/取值", "原始范围", "处理方式"],
    ["id", "样本编号", "整数", "—", "不参与建模"],
    ["age", "年龄", "天", "10,798–23,713", "换算为岁"],
    ["gender", "性别", "1=女，2=男", "1，2", "编码为 is_male"],
    ["height", "身高", "cm", "55–250", "范围过滤"],
    ["weight", "体重", "kg", "10–200", "范围过滤"],
    ["ap_hi", "收缩压", "mmHg", "−150–16,020", "范围过滤、逻辑校验"],
    ["ap_lo", "舒张压", "mmHg", "−70–11,000", "范围过滤、逻辑校验"],
    ["cholesterol", "胆固醇等级", "1 正常；2 偏高；3 显著偏高", "1–3", "保留有序编码"],
    ["gluc", "血糖等级", "1 正常；2 偏高；3 显著偏高", "1–3", "保留有序编码"],
    ["smoke", "是否吸烟", "0=否，1=是", "0，1", "保留"],
    ["alco", "是否饮酒", "0=否，1=是", "0，1", "保留"],
    ["active", "是否规律运动", "0=否，1=是", "0，1", "保留"],
    ["cardio", "心血管疾病（标签）", "0=未患病，1=患病", "0，1", "目标变量"],
]
add_table(doc, dict_rows, "表 2-1  原始数据集字段说明（数据字典）", font_size=10, widths=[2.4, 3.2, 4.2, 3.0, 3.4])
P("从表 2-1 的原始范围可以看出，身高、体重和血压都存在明显超出生理常识的取值：身高最小 55 cm、最大 250 cm，体重最小 10 kg，收缩压最小 −150 mmHg、最大 16,020 mmHg，舒张压最小 −70 mmHg、最大 11,000 mmHg。血压出现负值和上万的数值只能是录入错误，会严重扭曲均值、方差和相关系数。年龄以天为单位存储，换算后约为 29.6 岁至 64.9 岁，缺少青年和 65 岁以上人群。原始数据中未患病 35,021 例、患病 34,979 例，类别基本均衡。")

add_h2(doc, "2.2  数据质量核查与采集实施")
add_h3(doc, "2.2.1  数据采集过程")
P("数据采集采用公开数据集下载的方式完成：使用 kagglehub 库下载数据集并保存到 data/raw 目录，核对文件大小、行数和列数，确认得到完整的 70,000 行、13 列数据；读取时确认文件以分号分隔。原始文件保留不做修改，清洗和特征构造都在副本上进行；涉及随机划分的步骤统一设置随机种子 42。")
add_h3(doc, "2.2.2  数据质量核查")
P("正式清洗之前，本文从四个方面核查了原始数据。（1）完整性：全部字段缺失值为 0，不需要插补。（2）唯一性：忽略 id 后，存在 24 条完全重复的记录。（3）合理性：身高、体重、收缩压和舒张压均存在超出成人正常生理范围的取值，其中收缩压或舒张压为负值的记录共 8 条。（4）一致性：共有 1,236 条记录的舒张压不低于收缩压，与血压的生理定义相矛盾；性别字段只给出 1 和 2 两个编码，需要借助身高均值核验。")
P("针对上述问题，本文采用规则明确、逐步记录的过滤方式，而不是按统计分位数截断：医学数据中的极端值有时是真实的重症病例，按分位数删除可能误删有价值的样本，而基于生理范围的规则可以逐条说明删除理由。")

add_h2(doc, "2.3  数据预处理与特征工程")
add_h3(doc, "2.3.1  生理异常值清洗规则与医学依据")
P("清洗流程按照“先去重、再范围过滤、后逻辑校验、最后 BMI 复核”的顺序执行，前一步的输出作为后一步的输入，因此各步骤剔除的样本数互不重叠。具体规则及依据如下。")
P("① 删除完全重复记录；将年龄由天换算为年：age_years = round(age / 365.25, 1)，其中 365.25 考虑了闰年的影响。")
P("② 身高保留 130–220 cm，体重保留 35–180 kg。超出这一范围的记录在普通体检人群中极为罕见，更可能是录入错误。")
P("③ 收缩压保留 70–240 mmHg，舒张压保留 40–150 mmHg。《中国高血压防治指南（2018 年修订版）》将收缩压 ≥140 mmHg 和/或舒张压 ≥90 mmHg 定义为高血压；[14]收缩压低于 70 mmHg 多提示休克等危重状态，高于 240 mmHg 属于高血压急症范围，常规体检中出现这类数值更可能是录入错误。")
P("④ 要求收缩压大于舒张压，且两者之差不小于 10 mmHg。收缩压是心脏收缩时动脉内的最高压力，必然高于舒张压；脉压差过小也与正常的血流动力学不符，多由录入颠倒或测量错误造成。")
P("⑤ 计算 BMI 后剔除 BMI < 14 或 BMI > 60 kg/m² 的样本。这一步用于发现身高和体重分别在合理范围内、但组合起来明显不合理的记录，例如身高偏高而体重极低的情况。")

add_h3(doc, "2.3.2  清洗审计结果")
P("为了让每一步清洗的影响都可以核对，本文将各步骤剔除的样本数、剩余样本数和累计保留比例整理为审计表，并在最后一列补充该规则的主要依据，如表 2-2 所示。")
audit = [["步骤", "剔除数", "剩余数", "保留比例(%)", "规则依据"]]
basis = ["原始文件完整读取", "避免重复样本跨集合出现", "排除非成人体格的异常记录", "排除录入错误与极端非生理值", "符合收缩压高于舒张压的定义", "排除身高体重组合不合理记录"]
for i, r in clean.iterrows():
    audit.append([r["步骤"], int(r["剔除样本数"]), f"{int(r['剩余样本数']):,}", f"{r['保留比例(%)']:.2f}", basis[i]])
add_table(doc, audit, "表 2-2  数据清洗审计结果及规则依据", font_size=9.5, widths=[5.6, 1.5, 1.7, 2.2, 5.2], left_cols=(0, 4))
P(f"由表 2-2 可见，最终保留 {eda['cleaned_rows']:,} 条有效样本，共剔除 {eda['removed_rows']:,} 条，保留率为 {eda['retained_pct']}%。剔除主要集中在血压范围过滤（1,239 条，占 {1239/1489*100:.1f}%），血压逻辑一致性过滤又剔除 90 条，两者合计占剔除总量的 {(1239+90)/1489*100:.1f}%，说明血压录入异常是最突出的质量问题。重复记录、身高体重异常和极端 BMI 合计仅 160 条。")
P(f"清洗后患病率为 {eda['cardio_rate_pct']}%，与原始数据相比变化很小，说明清洗规则没有明显偏向某一类别。图 2-1 左侧统计了原始数据中各类异常记录的数量，右侧对比了清洗前后的血压分布：清洗前存在远离主体的离群点，清洗后收缩压呈以 120 mmHg 为中心的右偏分布，舒张压集中在 60–90 mmHg 之间，符合一般体检人群的血压分布特征。")
add_figure(doc, F("fig02_bp_cleaning_comparison.png"), "图 2-1  原始数据异常统计与清洗后血压分布对比", width_in=5.8)

add_h3(doc, "2.3.3  临床衍生特征构造")
P("原始字段中，收缩压和舒张压分别描述血压的两个侧面，身高和体重需要结合才能反映体型。为了更充分地表达血压负荷和代谢风险，本文参考临床常用指标构造了若干衍生特征，其定义和临床意义如下。")
P("（1）身体质量指数 BMI。BMI 用体重除以身高的平方得到，消除了身高对体重的影响，是评价超重和肥胖的常用指标：")
EQ("BMI = weight / (height / 100)²        （1）")
P("按照中国成人标准，BMI < 18.5 为偏瘦，18.5 ≤ BMI < 24.0 为正常，24.0 ≤ BMI < 28.0 为超重，BMI ≥ 28.0 为肥胖，据此生成 BMI 分级 bmi_category。")
P("（2）脉压差 PP。脉压差是收缩压与舒张压之差，反映心脏每次搏动引起的动脉压力波动，与大动脉弹性有关，中老年人动脉僵硬度增加时脉压差往往增大：")
EQ("PP = ap_hi − ap_lo        （2）")
P("（3）平均动脉压 MAP。平均动脉压是一个心动周期中动脉血压的平均值，反映外周器官的平均灌注压力。由于舒张期长于收缩期，估算时舒张压的权重更大：")
EQ("MAP = ap_lo + (ap_hi − ap_lo) / 3        （3）")
P("（4）血压分级 bp_category。参照《中国高血压防治指南（2018 年修订版）》的血压水平分类，[14]本文将血压划分为四档：收缩压 < 120 mmHg 且舒张压 < 80 mmHg 为正常血压（0）；收缩压 120–139 mmHg 或舒张压 80–89 mmHg 为正常高值（1）；收缩压 140–159 mmHg 或舒张压 90–99 mmHg 为 1 级高血压（2）；收缩压 ≥ 160 mmHg 或舒张压 ≥ 100 mmHg 为 2 级及以上高血压（3）。收缩压和舒张压分属不同级别时，按较高的一级归类。体检单次测得的血压达到高血压水平并不等于临床诊断，本文仅将其作为分层变量。")
P("（5）代谢风险复合分 metabolic_risk_score。高血压、血脂异常和血糖异常是心血管病的三项主要代谢危险因素。本文将“血压达到高血压水平（bp_category ≥ 2）”“胆固醇偏高（cholesterol > 1）”“血糖偏高（gluc > 1）”三项各记 1 分并求和，得到取值 0–3 的复合分：")
EQ("MRS = I(bp_category ≥ 2) + I(cholesterol > 1) + I(gluc > 1)        （4）")
P("式中 I(·) 为指示函数，条件成立时取 1，否则取 0。该复合分把三项指标的异常情况合并为一个计数，便于观察危险因素聚集程度与患病率的关系。")
P("（6）性别编码与年龄分段。原始性别字段中 1 和 2 的含义未注明，按性别分组计算平均身高，得到 1 组约 161.5 cm、2 组约 170.0 cm，因此将 gender = 2 编码为 is_male = 1。年龄按 < 45 岁、45–49 岁、50–54 岁、55–59 岁和 ≥ 60 岁分为五段，用于分层描述和亚组评估，不直接作为模型输入。")

add_h3(doc, "2.3.4  处理后的数据结构")
P("经过清洗和特征工程，数据集共 21 列，其中用于建模的特征为 16 个：age_years、is_male、height、weight、bmi、ap_hi、ap_lo、pulse_pressure、map、bp_category、cholesterol、gluc、smoke、alco、active 和 metabolic_risk_score，目标变量为 cardio。gender、age、bmi_category 和 age_group 仅用于描述和分层。处理后的数据保存为 data/processed/cardio_cleaned.csv，整个预处理与建模评估流程如图 2-2 所示。")
add_figure(doc, F("flow02_preprocessing_modeling.png"), "图 2-2  数据预处理与多模型建模评估流程图", width_in=5.9)
P("图 2-2 中，数据在清洗后分为两条路径：一条用于探索性分析；另一条进入建模，先按 8:2 分层划分，再在训练集上交叉验证调参，最后在测试集上评估并进行 SHAP 解释，以保证评估结果不受调参过程影响。")

add_h2(doc, "2.4  探索性数据分析")
add_h3(doc, "2.4.1  目标分布与人口学特征")
g = extra["gender"]
P(f"清洗后样本中未患病 {eda['cardio_0']:,} 例、患病 {eda['cardio_1']:,} 例，患病率为 {eda['cardio_rate_pct']}%，两类样本数量接近，使用准确率评价模型不会因多数类占优而产生误导。按性别统计，女性 {g['女']['n']:,} 人，患病率为 {g['女']['rate']}%；男性 {g['男']['n']:,} 人，患病率为 {g['男']['rate']}%，男性仅比女性高 {g['男']['rate']-g['女']['rate']:.2f} 个百分点。图 2-3 左侧为标签的类别分布，右侧为分性别患病率。性别与患病之间的关联较弱，提示性别本身不是区分患病与否的主要依据。")
add_figure(doc, F("fig01_target_and_gender.png"), "图 2-3  目标变量类别分布与分性别患病率", width_in=5.7)

ag = eda["age_group_rates"]; abg = extra["age_by_gender"]
P(f"清洗后样本年龄均值为 {eda['age_mean']} 岁，标准差为 {eda['age_std']} 岁。图 2-4 左侧为年龄分布，样本主要集中在 50–60 岁；右侧为各年龄段患病率：< 45 岁组 {ag['<45岁']}%，45–49 岁组 {ag['45-49岁']}%，50–54 岁组 {ag['50-54岁']}%，55–59 岁组 {ag['55-59岁']}%，≥ 60 岁组 {ag['≥60岁']}%。从最低到最高年龄段，患病率上升了 {ag['≥60岁']-ag['<45岁']:.2f} 个百分点，增加了一倍多。")
add_figure(doc, F("fig03_age_distribution_and_risk.png"), "图 2-4  年龄分布及各年龄段患病率趋势", width_in=5.7)
P(f"进一步按性别拆分，< 45 岁组男性患病率为 {abg['<45岁|男']}%、女性为 {abg['<45岁|女']}%，男性略高；≥ 60 岁组女性为 {abg['≥60岁|女']}%、男性为 {abg['≥60岁|男']}%，女性反而略高。这种变化与女性绝经后心血管风险上升的认识方向一致，但数据缺少绝经状态等信息，本文不做进一步推断。")

add_h3(doc, "2.4.2  血压、BMI 与代谢指标")
bp = eda["bp_cat_rates"]; bpn_ = extra["bp_cat_n"]
P(f"血压是本数据中与患病关系最密切的一类指标。按四级血压划分，正常血压、正常高值、1 级高血压和 2 级及以上高血压人群的患病率依次为 {bp['0']}%、{bp['1']}%、{bp['2']}% 和 {bp['3']}%。从正常高值到 1 级高血压，患病率跃升了 {float(bp['2'])-float(bp['1']):.2f} 个百分点，是相邻等级之间差距最大的一段，说明 140/90 mmHg 这一临床阈值在本数据中同样对应着患病率的明显变化。图 2-5 左侧为各血压分级的患病率，右侧按收缩压分段展示患病率的变化。")
add_figure(doc, F("fig04_bp_vs_cvd.png"), "图 2-5  血压分级及收缩压分段与患病率关系", width_in=5.7)
pp = extra["pp_groups"]
P(f"脉压差同样呈现明显的梯度。按脉压差 < 30、30–39、40–49、50–59 和 ≥ 60 mmHg 分组，各组患病率依次为 {pp['[0, 30)']}%、{pp['[30, 40)']}%、{pp['[40, 50)']}%、{pp['[50, 60)']}% 和 {pp['[60, 200)']}%。脉压差增大可能与年龄相关的动脉弹性下降有关，它与收缩压相关性较强，建模时需要注意二者的信息重叠。")
bm = extra["bmi_cat"]
P(f"按中国成人 BMI 标准分组，偏瘦、正常、超重和肥胖人群的患病率依次为 {bm['0']['rate']}%、{bm['1']['rate']}%、{bm['2']['rate']}% 和 {bm['3']['rate']}%。超重和肥胖者合计 {bm['2']['n']+bm['3']['n']:,} 人，占全部样本的 {(bm['2']['n']+bm['3']['n'])/68511*100:.2f}%，肥胖组患病率比正常组高 {bm['3']['rate']-bm['1']['rate']:.2f} 个百分点。图 2-6 左侧为 BMI 分级患病率，右侧为平均动脉压不同区间的患病率。")
add_figure(doc, F("fig05_bmi_and_map_vs_cvd.png"), "图 2-6  BMI 分级与平均动脉压区间的患病率对比", width_in=5.8)
P("平均动脉压的分组结果与收缩压类似，患病率随 MAP 升高逐级上升，在 MAP 超过约 100 mmHg 后上升更为明显。")
ch = eda["chol_rates"]; gl = eda["gluc_rates"]; cg = extra["chol_gluc_joint"]
P(f"胆固醇等级从正常、偏高到显著偏高，患病率依次为 {ch['1']}%、{ch['2']}% 和 {ch['3']}%，显著偏高组比正常组高 {float(ch['3'])-float(ch['1']):.2f} 个百分点；血糖等级对应的患病率依次为 {gl['1']}%、{gl['2']}% 和 {gl['3']}%，上升幅度小于胆固醇。图 2-7 左侧为两个指标各等级的患病率，右侧为二者联合分层的患病率热力图。")
add_figure(doc, F("fig06_chol_gluc_vs_cvd.png"), "图 2-7  胆固醇/血糖等级患病率及联合热力图", width_in=5.7)
P(f"联合分层显示，胆固醇正常且血糖正常的 {cg['1-1']['n']:,} 人患病率为 {cg['1-1']['rate']}%；胆固醇显著偏高且血糖正常者为 {cg['3-1']['rate']}%，而胆固醇和血糖均显著偏高的 {cg['3-3']['n']:,} 人患病率为 {cg['3-3']['rate']}%，反而更低。这说明二者对患病率的影响不是简单相加，在胆固醇已显著偏高的人群中，血糖等级进一步升高没有带来患病率的同步上升，原因可能与该组的年龄构成或用药情况有关，数据中无法确定。这种非线性关系提示，能自动学习交互作用的树模型可能更适合本数据。")
mrs = extra["mrs"]
P(f"代谢风险复合分为 0、1、2、3 的人群患病率依次为 {mrs['0']['rate']}%、{mrs['1']['rate']}%、{mrs['2']['rate']}% 和 {mrs['3']['rate']}%。从 0 分到 1 分患病率上升了 {mrs['1']['rate']-mrs['0']['rate']:.2f} 个百分点，之后每增加 1 分仍继续上升但增幅减小。只要出现一项异常，患病率就超过 65%，体现出危险因素聚集的叠加作用。")

add_h3(doc, "2.4.3  生活习惯与患病的关系")
sm, al, ac = extra["smoke"], extra["alco"], extra["active"]
P(f"吸烟、饮酒和规律运动三个行为变量在本数据中与患病的关系相对较弱，而且方向与一般认识不完全一致。不吸烟者患病率为 {sm['0']}%，吸烟者为 {sm['1']}%；不饮酒者为 {al['0']}%，饮酒者为 {al['1']}%；不规律运动者为 {ac['0']}%，规律运动者为 {ac['1']}%。规律运动者患病率比不规律运动者低 {ac['0']-ac['1']:.2f} 个百分点，方向符合预期；但吸烟者和饮酒者的患病率反而略低于不吸烟、不饮酒者。图 2-8 对比了三种行为不同取值下的患病率。")
add_figure(doc, F("fig07_lifestyle_vs_cvd.png"), "图 2-8  吸烟、饮酒与规律运动的患病率对比", width_in=5.7)
P("这一反常现象不宜解释为吸烟或饮酒具有保护作用。三个行为变量都是自报的二元标签，没有记录数量和持续时间；吸烟、饮酒与性别、年龄密切相关，未调整混杂因素的粗患病率可能出现方向逆转；已患病者可能遵医嘱戒烟戒酒。因此本文保留这三个变量，但只讨论统计关联，不作因果推断。")

add_h3(doc, "2.4.4  患病组与未患病组的统计检验")
P("为定量比较患病组与未患病组的分布差别，本文进一步进行组间统计检验。连续变量和有序变量多呈偏态或取值离散，因此采用 Mann-Whitney U 检验，报告均值 ± 标准差、中位数（四分位距）以及秩二列相关系数作为效应量；分类变量采用 χ² 检验，效应量报告 Cramér's V。样本量接近 7 万时，很小的差异也可能得到极小的 P 值，效应量可以反映差异的实际大小。连续特征的结果如表 2-3 所示。")
rows = [["变量", "未患病组 均值±SD", "未患病组 中位数（IQR）", "患病组 均值±SD", "患病组 中位数（IQR）", "P 值", "效应量"]]
for _, r in gs_tab.iterrows():
    if r["类型"] == "连续":
        rows.append([r["变量"], r["未患病组_均值±SD"], r["未患病组_中位数(IQR)"].replace("（", "（").replace("–", "～"), r["患病组_均值±SD"], r["患病组_中位数(IQR)"].replace("–", "～"), r["P值"], r["效应量"]])
add_table(doc, rows, "表 2-3  连续及计数型特征在未患病组与患病组的描述统计与 Mann-Whitney U 检验", font_size=9,
          widths=[2.7, 2.3, 2.9, 2.3, 2.9, 1.3, 1.3])
P("表 2-3 显示，除身高外，其余连续特征在两组之间的差异都具有统计学意义（P < 0.001），且患病组的均值和中位数均高于未患病组。按效应量绝对值排序，收缩压最大（0.503），其次是平均动脉压（0.489）、代谢风险复合分（0.409）、脉压差（0.384）和舒张压（0.382），年龄（0.273）、BMI（0.228）和体重（0.209）次之。收缩压在未患病组的均值为 119.61 mmHg，患病组为 133.89 mmHg，相差 14.28 mmHg；患病组收缩压中位数为 130 mmHg，说明患病者中有相当一部分人的收缩压已处于正常高值或高血压范围。")
P("身高的效应量仅为 −0.015，虽然 P < 0.001，但两组中位数同为 165 cm，均值相差仅 0.20 cm，实际差异可以忽略。这一结果说明，在大样本条件下不能只看 P 值是否显著，还需要结合效应量和实际差值判断差异是否有意义。年龄方面，患病组平均年龄为 54.93 岁，未患病组为 51.69 岁，相差 3.24 岁，与图 2-4 中患病率随年龄上升的趋势一致。")
rows2 = [["变量", "未患病组 n（%）或占比", "患病组 n（%）或占比", "χ² 值", "P 值", "Cramér's V"]]
for _, r in gs_tab.iterrows():
    if r["类型"] != "连续":
        rows2.append([r["变量"], r["未患病组_均值±SD"], r["患病组_均值±SD"], r["统计量"], r["P值"], r["效应量"]])
add_table(doc, rows2, "表 2-4  分类特征在未患病组与患病组的分布及 χ² 检验", font_size=9, widths=[3.2, 3.6, 3.6, 2.0, 1.6, 2.0])
P("表 2-4 中，血压分级的 Cramér's V 为 0.428，是分类特征中最大的：患病组中 1 级和 2 级及以上高血压合计占 54.08%，未患病组仅为 14.93%。胆固醇等级的效应量为 0.221，患病组中胆固醇显著偏高者占 17.67%，约为未患病组（5.39%）的 3.3 倍。BMI 分级的效应量为 0.181，患病组中肥胖者占 45.44%，未患病组为 29.58%。血糖等级的效应量为 0.092，关联强度弱于胆固醇。")
P("性别的 χ² 检验 P 值为 0.068，未达到 0.05 的显著性水平，效应量仅 0.007，与图 2-3 中男女患病率接近的结果一致。吸烟、饮酒和规律运动的效应量分别为 0.016、0.009 和 0.038，关联都很弱，其中吸烟、饮酒的方向还与常识相反，进一步说明自报行为变量不宜单独作为风险判断依据。")

add_h3(doc, "2.4.5  特征相关性与分布差异")
cp = extra["corr_pairs"]; ts = eda["top_spearman_with_cardio"]
P(f"为考察特征之间以及特征与标签之间的单调关系，本文计算了 Spearman 等级相关系数。与 cardio 相关最密切的依次为收缩压（{ts['ap_hi']}）、平均动脉压（{ts['map']}）、血压分级（{ts['bp_category']}）、代谢风险复合分（{ts['metabolic_risk_score']}）、脉压差（{ts['pulse_pressure']}）和舒张压（{ts['ap_lo']}）。特征之间，收缩压与平均动脉压的相关系数为 {cp['ap_hi~map']}，平均动脉压与舒张压为 {cp['map~ap_lo']}，体重与 BMI 为 {cp['weight~bmi']}。图 2-9 为相关系数热力图。")
add_figure(doc, F("fig08_correlation_heatmap.png"), "图 2-9  特征 Spearman 相关性热力图", width_in=5.3)
P("血压相关特征之间相关系数普遍在 0.7 以上，因为它们都由收缩压和舒张压计算或划分而来。对逻辑回归而言，高度共线性会使系数估计不稳定；对树模型而言，共线性主要影响特征重要性在相关特征之间的分配。因此本文保留这些衍生特征，但在解释 SHAP 结果时把血压相关特征作为一个整体看待。")
P("图 2-10 给出了六个连续特征在患病与未患病人群中的核密度分布。患病人群的曲线整体向右移动，收缩压和平均动脉压的分离最明显：未患病人群的收缩压密度峰位于 120 mmHg 附近，患病人群在 120–140 mmHg 之间形成更宽的分布；年龄分布的峰值向 55–60 岁移动。BMI 和舒张压的两条曲线重叠较多，单靠这两个指标难以区分两类人群。")
add_figure(doc, F("fig09_feature_distributions_by_cardio.png"), "图 2-10  核心连续特征在患病与未患病人群中的核密度分布", width_in=5.8)

add_h3(doc, "2.4.6  探索性分析小结")
P("本章探索性分析表明：患病率随年龄、血压水平、胆固醇等级、BMI 和代谢风险复合分升高而上升，血压从正常高值到 1 级高血压的变化最为突出；收缩压、平均动脉压、血压分级和代谢风险复合分的组间效应量最大，性别和生活行为变量区分能力很弱；胆固醇与血糖的联合分层显示特征之间存在交互；血压类衍生特征之间高度相关，解释时需合并考虑。这些发现为第 3 章的模型对比和解释分析提供了依据。")

# =====================================================================
# 第 3 章
# =====================================================================
print("[5/6] 写入第 3 章 模型构建...")
add_h1(doc, "3  模型构建")
doc.paragraphs[-1].paragraph_format.page_break_before = False

add_h2(doc, "3.1  模型原理介绍")
P("本章选择逻辑回归、决策树、随机森林、XGBoost 和 LightGBM 五类模型进行对比。它们分别代表线性分类、单棵决策树、Bagging 集成和 Boosting 集成四种建模思路，都能输出患病概率，便于绘制 ROC/PR 曲线和进行阈值分析。")

add_h3(doc, "3.1.1  逻辑回归")
P("逻辑回归是二分类问题中最常用的线性模型。它先对特征做线性组合，再通过 Sigmoid 函数把结果映射到 (0, 1) 区间，作为样本属于正类的概率：")
EQ("P(y = 1 | x) = 1 / (1 + exp(−(wᵀx + b)))        （5）")
P("参数通过最大化对数似然估计。为防止过拟合，通常加入正则项，scikit-learn 中用 C 表示正则化强度的倒数，C 越小惩罚越强。由于损失函数对特征尺度敏感，本文在逻辑回归前加入标准化步骤，并封装在 Pipeline 中，保证标准化参数只由训练数据估计。逻辑回归训练快、系数含义直观，但决策边界为线性，难以刻画非线性关系和交互作用，因此作为基线模型。")

add_h3(doc, "3.1.2  决策树")
P("决策树通过递归地选择特征和切分点，把样本空间划分成若干区域，每个叶节点根据其中样本的类别比例给出预测。分类树常用基尼不纯度或信息熵衡量节点的类别混杂程度，每次分裂选择使不纯度下降最多的特征和切分点。以基尼不纯度为例，节点 t 的基尼不纯度为：")
EQ("Gini(t) = 1 − Σₖ pₖ²        （6）")
P("其中 pₖ 为节点 t 中第 k 类样本的比例。决策树能自然处理非线性关系和特征交互，但如果不加限制地生长，会把训练数据中的噪声也学进去，导致过拟合。控制复杂度的常用参数包括最大深度 max_depth 和叶节点最少样本数 min_samples_leaf。本文通过网格搜索确定这些参数，并绘制不同深度下训练和验证 AUC 的变化曲线。")

add_h3(doc, "3.1.3  随机森林")
P("随机森林是一种基于 Bagging 思想的集成方法。它从训练集中有放回地抽取多个 Bootstrap 样本，在每个样本上训练一棵决策树；同时，在每个节点分裂时只从随机选取的一部分特征中寻找最优切分，从而降低树与树之间的相关性。最终预测由所有树的输出平均得到：")
EQ("P(y = 1 | x) = (1 / T) Σₜ fₜ(x)        （7）")
P("其中 T 为树的数量，fₜ(x) 为第 t 棵树输出的正类概率。多棵差异较大的树取平均后方差明显降低，因此随机森林通常比单棵树更稳定。max_features 控制每次分裂考虑的特征数量，分类问题中常取特征总数的平方根。随机森林对特征尺度和共线性不敏感，适合处理血压类特征高度相关的情况，缺点是整体结构不易直接阅读。")

add_h3(doc, "3.1.4  XGBoost")
P("XGBoost 属于梯度提升树方法，与随机森林并行训练多棵树不同，提升方法按顺序逐棵加入新树，每棵新树拟合当前模型的残差方向。设模型在第 t 轮的预测为 ŷ⁽ᵗ⁾，XGBoost 的目标函数由损失项和正则项组成：[16]")
EQ("Obj⁽ᵗ⁾ = Σᵢ l(yᵢ, ŷᵢ⁽ᵗ⁻¹⁾ + fₜ(xᵢ)) + Ω(fₜ)，  Ω(f) = γT + (1/2) λ Σⱼ wⱼ²        （8）")
P("XGBoost 对损失项做二阶泰勒展开，利用一阶梯度 gᵢ 和二阶梯度 hᵢ 计算叶节点的最优权重和分裂增益：")
EQ("wⱼ* = − Gⱼ / (Hⱼ + λ)，  Obj* = −(1/2) Σⱼ Gⱼ² / (Hⱼ + λ) + γT        （9）")
P("其中 Gⱼ 和 Hⱼ 为叶节点 j 中样本的一阶、二阶梯度之和。只有分裂增益为正时才执行分裂；λ 和 γ 分别惩罚叶节点权重和数量。min_child_weight 限制子节点的二阶梯度之和，learning_rate 缩放每棵树的输出，subsample 和 colsample_bytree 分别对样本和特征随机采样，以降低过拟合风险。")

add_h3(doc, "3.1.5  LightGBM")
P("LightGBM 同样属于梯度提升树，主要有两项改进。[17]一是基于直方图的分裂算法，先把连续特征离散为若干个箱，再在箱的粒度上寻找最优切分点，减少计算量和内存占用；二是按叶生长策略，每次选择分裂增益最大的叶节点分裂，在相同分裂次数下通常损失更低，但也更容易生成不平衡的深树，因此需要用 num_leaves 限制最大叶节点数，并结合 max_depth 和 min_child_samples 控制复杂度。")

add_h2(doc, "3.2  实验设计与调参方案")
add_h3(doc, "3.2.1  数据划分与评价指标")
meta = tune["_meta"]
P(f"清洗后的 {eda['cleaned_rows']:,} 条样本按目标变量分层、以 8:2 的比例划分为训练集和测试集，随机种子设为 42，得到训练集 {meta['train_size']:,} 条、测试集 {meta['test_size']:,} 条。分层划分保证两个集合中的患病比例与总体一致；所有模型使用相同的 16 个特征和相同的划分结果。测试集在训练和调参过程中始终不参与，只用于最终评估。")
P("评价指标包括准确率（Accuracy）、精确率（Precision）、召回率（Recall）、F1 值、ROC-AUC 和 PR-AUC。设 TP、FP、FN、TN 分别表示真正例、假正例、假负例和真负例，各指标定义为：")
EQ("Accuracy = (TP + TN) / (TP + FP + FN + TN)        （10）")
EQ("Precision = TP / (TP + FP)，  Recall = TP / (TP + FN)        （11）")
EQ("F1 = 2 × Precision × Recall / (Precision + Recall)        （12）")
P("ROC-AUC 表示随机抽取一个正样本和一个负样本时，模型给正样本的预测概率高于负样本的概率，衡量排序能力，不受判定阈值影响。PR-AUC 是精确率—召回率曲线下的面积，在关注正类识别效果时更为敏感。本文在默认阈值 0.5 下报告分类指标，以 ROC-AUC 作为模型选择和调参的主要依据，并在 3.6 节单独讨论阈值的影响。")

add_h3(doc, "3.2.2  交叉验证与超参数搜索空间")
P("各模型的搜索空间根据其原理和数据规模设定：逻辑回归搜索正则化强度和求解器；决策树搜索深度、叶节点最少样本数和分裂准则；随机森林固定树的数量为 150，搜索深度、叶节点最少样本数和特征采样方式；XGBoost 和 LightGBM 重点搜索树的数量和复杂度参数，学习率和采样比例固定在常用取值。考虑到计算时间，部分参数的搜索范围做了适当压缩。搜索空间和各模型得到的最优参数如表 3-1 所示。")
grid_rows = [
    ["模型", "超参数搜索空间", "组合数", "最优超参数", "CV ROC-AUC"],
    ["逻辑回归", "C ∈ {0.01, 0.1, 1, 10}；solver ∈ {lbfgs, liblinear}", "8", "C=0.01，solver=lbfgs", f"{tune['逻辑回归 (LR)']['cv_best_roc_auc']:.4f}"],
    ["决策树", "max_depth ∈ {5, 7, 9}；min_samples_leaf ∈ {30, 80}；criterion ∈ {gini, entropy}", "12", "max_depth=9，min_samples_leaf=80，criterion=gini", f"{tune['决策树 (DT)']['cv_best_roc_auc']:.4f}"],
    ["随机森林", "max_depth ∈ {10, 14}；min_samples_leaf ∈ {15, 30}；max_features ∈ {sqrt}", "4", "max_depth=14，min_samples_leaf=30，max_features=sqrt", f"{tune['随机森林 (RF)']['cv_best_roc_auc']:.4f}"],
    ["XGBoost", "n_estimators ∈ {180, 250}；max_depth ∈ {3, 4, 5}；learning_rate=0.05；subsample=0.8；colsample_bytree=0.8；min_child_weight=10", "6", "n_estimators=180，max_depth=4，learning_rate=0.05，min_child_weight=10", f"{tune['XGBoost']['cv_best_roc_auc']:.4f}"],
    ["LightGBM", "n_estimators ∈ {180, 260}；num_leaves ∈ {15, 31}；max_depth ∈ {5, 7}；learning_rate=0.04；min_child_samples=40；subsample=0.8", "8", "n_estimators=180，num_leaves=15，max_depth=5，learning_rate=0.04", f"{tune['LightGBM']['cv_best_roc_auc']:.4f}"],
]
add_table(doc, grid_rows, "表 3-1  五类模型的超参数搜索空间与 5 折交叉验证最优参数", font_size=8.5,
          widths=[1.8, 6.2, 1.3, 4.6, 2.0], left_cols=(1, 3))
P(f"从表 3-1 可以看出，交叉验证 ROC-AUC 最高的是 XGBoost（{tune['XGBoost']['cv_best_roc_auc']:.4f}），其次为 LightGBM（{tune['LightGBM']['cv_best_roc_auc']:.4f}）和随机森林（{tune['随机森林 (RF)']['cv_best_roc_auc']:.4f}），决策树为 {tune['决策树 (DT)']['cv_best_roc_auc']:.4f}，逻辑回归为 {tune['逻辑回归 (LR)']['cv_best_roc_auc']:.4f}。五个模型差距不大，最大差距约为 {(tune['XGBoost']['cv_best_roc_auc']-tune['逻辑回归 (LR)']['cv_best_roc_auc']):.4f}，说明合理约束复杂度后，单棵决策树也能达到与线性模型相近的排序能力。")
P("从最优参数看，树模型普遍选择了中等复杂度的配置。决策树的最优深度为 9，叶节点最少样本数为 80，避免了针对少数样本形成的细碎规则；XGBoost 的最优深度为 4，树的数量为 180，单棵树规模较小，依靠多轮叠加逐步逼近；LightGBM 的最优叶节点数为 15，小于默认值 31，说明限制单棵树的复杂度对本数据更有利。逻辑回归选择了最小的 C = 0.01，较强的正则化可以抑制血压类特征共线性带来的系数波动。")

add_h3(doc, "3.2.3  超参数敏感性分析")
add_figure(doc, F("fig12_hyperparam_sensitivity.png"), "图 3-1  决策树深度与 LightGBM 叶子数/学习率敏感性曲线", width_in=5.8)
P("左图中，随着决策树深度增加，训练集 AUC 持续上升并接近 1，验证集 AUC 则先上升，在深度 9 附近达到最高后逐渐下降，两条曲线的差距不断扩大，是典型的过拟合现象。这也解释了默认决策树在测试集上表现很差，而限制深度和叶节点样本数后性能大幅提升。右图中，LightGBM 在叶节点数较少时验证 AUC 较高，继续增加后趋于平缓甚至略有下降。对提升树而言，控制单棵树的复杂度比单纯增加树的规模更重要。")

add_h2(doc, "3.3  多模型对比实验结果")
add_h3(doc, "3.3.1  调参前后指标对比")
cmp_rows = [["模型", "阶段", "Accuracy", "Precision", "Recall", "F1", "ROC-AUC", "PR-AUC"]]
for _, r in comp.iterrows():
    cmp_rows.append([r["模型"].replace(" ", ""), "调参前" if "前" in r["阶段"] else "调参后"] + [f"{r[c]:.4f}" for c in ["Accuracy", "Precision", "Recall", "F1", "ROC_AUC", "PR_AUC"]])
add_table(doc, cmp_rows, "表 3-2  五类模型调参前后测试集指标对比（阈值 0.50）", font_size=9.5)
add_figure(doc, F("fig11_tuning_before_after.png"), "图 3-2  调参前后 ROC-AUC 与准确率对比", width_in=5.7)
add_figure(doc, F("fig10_model_comparison_bar.png"), "图 3-3  调优后五类模型多维性能柱状对比", width_in=5.7)
c = comp.set_index(["模型", "阶段"])
def cv_(m, s, k):
    return c.loc[(m, s), k]
P(f"调参带来的变化在不同模型之间差别很大。决策树最为明显：默认参数下其测试 ROC-AUC 仅为 {cv_('决策树 (DT)','调参前(默认)','ROC_AUC'):.4f}，调参后提高到 {cv_('决策树 (DT)','调参后(CV最优)','ROC_AUC'):.4f}。原因在于决策树默认不限制深度，会一直生长到叶节点纯净，把训练噪声也学进去；限制深度和叶节点样本数后，其表现与其他模型接近。随机森林调参后 ROC-AUC 由 {cv_('随机森林 (RF)','调参前(默认)','ROC_AUC'):.4f} 提高到 {cv_('随机森林 (RF)','调参后(CV最优)','ROC_AUC'):.4f}，同样得益于对单棵树复杂度的约束。")
P(f"逻辑回归调参前后几乎没有变化，ROC-AUC 均为 {cv_('逻辑回归 (LR)','调参后(CV最优)','ROC_AUC'):.4f}，说明在样本量较大、特征数较少时，正则化强度对线性模型的影响有限。XGBoost 调参后 ROC-AUC 由 {cv_('XGBoost','调参前(默认)','ROC_AUC'):.4f} 提高到 {cv_('XGBoost','调参后(CV最优)','ROC_AUC'):.4f}；LightGBM 则由 {cv_('LightGBM','调参前(默认)','ROC_AUC'):.4f} 变为 {cv_('LightGBM','调参后(CV最优)','ROC_AUC'):.4f}，略有下降，可能与其默认参数已较适合本数据、搜索空间较小有关。")
P(f"调参后，XGBoost 的测试 ROC-AUC 为 {cv_('XGBoost','调参后(CV最优)','ROC_AUC'):.4f}，在五个模型中最高，PR-AUC 为 {cv_('XGBoost','调参后(CV最优)','PR_AUC'):.4f}；LightGBM 为 {cv_('LightGBM','调参后(CV最优)','ROC_AUC'):.4f}，随机森林为 {cv_('随机森林 (RF)','调参后(CV最优)','ROC_AUC'):.4f}。从准确率看，随机森林最高（{cv_('随机森林 (RF)','调参后(CV最优)','Accuracy'):.4f}）。考虑到 ROC-AUC 不受阈值影响，更能反映整体排序能力，且 XGBoost 的交叉验证得分也最高，本文选择调参后的 XGBoost 作为后续亚组分析、阈值分析和 SHAP 解释的主模型。")

add_h3(doc, "3.3.2  ROC 曲线、PR 曲线与混淆矩阵")
add_figure(doc, F("fig13_roc_pr_curves.png"), "图 3-4  五类调优模型 ROC 与 PR 曲线对比", width_in=5.7)
P("图 3-4 中，XGBoost、LightGBM 和随机森林的 ROC 曲线几乎重合，位于逻辑回归曲线上方，决策树曲线略低；各曲线在假正例率较低的左下区域差距较小，在中间区域差距相对明显，说明模型之间的差别主要体现在风险处于中间水平的样本上。PR 曲线呈现相同格局。逻辑回归与集成模型的差距有限，说明本数据中患病风险的大部分信息可由特征的线性组合捕捉。")
o50 = meta["threshold_default_050"]; o42 = meta["threshold_screen_042"]
m0 = sg_tab[sg_tab.dim == "总体"].iloc[0]
P(f"图 3-5 给出了 XGBoost 在阈值 0.50 和 0.42 下的混淆矩阵。在阈值 0.50 下，测试集 {meta['test_size']:,} 条样本中，真正例 {int(th_tab[th_tab.threshold==0.5]['TP'].iloc[0]):,} 例，真负例 {int(th_tab[th_tab.threshold==0.5]['TN'].iloc[0]):,} 例，假正例 {int(th_tab[th_tab.threshold==0.5]['FP'].iloc[0]):,} 例，假负例 {int(th_tab[th_tab.threshold==0.5]['FN'].iloc[0]):,} 例。")
add_figure(doc, F("fig14_confusion_matrix_best.png"), "图 3-5  最优 XGBoost 在阈值 0.50 与 0.42 下的混淆矩阵", width_in=5.5)
t50 = th_tab[th_tab.threshold == 0.5].iloc[0]; t42 = th_tab[th_tab.threshold == 0.42].iloc[0]
P(f"两类错误的后果并不相同：假负例是实际患病却被判为未患病的人，可能延误干预；假正例的主要代价是增加复查。阈值 0.50 下假负例有 {int(t50['FN']):,} 例，占全部患病者的 {(1-t50['Sensitivity'])*100:.2f}%，对以早发现为目的的初筛而言偏高。阈值下调到 0.42 后，假负例减少 {int(t50['FN']-t42['FN']):,} 例，假正例增加 {int(t42['FP']-t50['FP']):,} 例，即每多发现 1 名患病者约需多承担 {(t42['FP']-t50['FP'])/(t50['FN']-t42['FN']):.2f} 例假正例。若复查只是成本较低的血压复测或血脂检查，这样的交换通常可以接受。")

add_h2(doc, "3.4  亚组稳健性分析")
add_h3(doc, "3.4.1  亚组划分与评价方法")
P("整体测试集上的指标是所有样本的平均表现，不能反映模型在不同人群中是否同样可靠。为此，本文将测试集按性别、年龄段、血压分级和 BMI 分级划分为若干亚组，在每个亚组内分别计算 ROC-AUC、召回率、精确率、特异度和 F1 值，判定阈值统一取 3.6 节确定的 0.42，ROC-AUC 的 95% 置信区间采用 Hanley-McNeil 方法估计。亚组内部的 ROC-AUC 衡量的是模型在该亚组内部的区分能力，由于亚组内样本在分层变量上比较接近，区分难度通常高于整体，因此亚组 AUC 低于总体 AUC 并不一定意味着模型失效。")
sg_rows = [["分层维度", "亚组", "样本数", "患病率", "ROC-AUC（95% CI）", "准确率", "召回率", "精确率", "特异度", "F1"]]
for _, r in sg_tab.iterrows():
    sg_rows.append([r["dim"] if r["dim"] != "总体" else "—", r["subgroup"], f"{int(r['n']):,}", f"{r['pos_rate']*100:.2f}%",
                    f"{r['auc']:.3f}（{r['auc_lo']:.3f}～{r['auc_hi']:.3f}）", f"{r['accuracy']:.4f}", f"{r['recall']:.4f}",
                    f"{r['precision']:.4f}", f"{r['specificity']:.4f}", f"{r['f1']:.4f}"])
add_table(doc, sg_rows, "表 3-3  XGBoost 在不同亚组中的测试集表现（阈值 0.42）", font_size=8,
          widths=[1.5, 2.3, 1.25, 1.35, 3.0, 1.3, 1.3, 1.3, 1.3, 1.3], page_break_before=True)
add_figure(doc, F("fig20_subgroup_robustness.png"), "图 3-6  XGBoost 在性别、年龄和血压分级亚组中的指标对比", width_in=6.2)
S = sg_tab.set_index("subgroup")
add_h3(doc, "3.4.2  性别与 BMI 亚组")
P(f"按性别划分，女性亚组 ROC-AUC 为 {S.loc['女性','auc']:.4f}（95% CI {S.loc['女性','auc_lo']:.3f}–{S.loc['女性','auc_hi']:.3f}），男性亚组为 {S.loc['男性','auc']:.4f}（95% CI {S.loc['男性','auc_lo']:.3f}–{S.loc['男性','auc_hi']:.3f}），两个置信区间没有重叠。男女患病率接近（{S.loc['男性','pos_rate']*100:.2f}% 与 {S.loc['女性','pos_rate']*100:.2f}%），差距并非来自类别比例。可能的原因是男性风险更多受吸烟、饮酒等行为因素影响，而这些变量在本数据中只是粗糙的二元标签；这一解释仍属于推测。")
P(f"按 BMI 分级划分，正常、超重和肥胖三个亚组的 ROC-AUC 分别为 {S.loc['正常','auc']:.4f}、{S.loc['超重','auc']:.4f} 和 {S.loc['肥胖','auc']:.4f}，较为稳定；偏瘦亚组只有 {int(S.loc['偏瘦','n'])} 人，置信区间很宽（{S.loc['偏瘦','auc_lo']:.3f}–{S.loc['偏瘦','auc_hi']:.3f}），不宜单独解读。召回率随 BMI 升高而上升，正常组为 {S.loc['正常','recall']:.4f}，肥胖组为 {S.loc['肥胖','recall']:.4f}，与肥胖组患病率较高、预测概率整体偏高有关。")

add_h3(doc, "3.4.3  年龄与血压分级亚组")
P(f"年龄亚组呈现出清楚的规律：ROC-AUC 随年龄升高而下降，五个年龄段依次为 {S.loc['<45岁','auc']:.4f}、{S.loc['45-49岁','auc']:.4f}、{S.loc['50-54岁','auc']:.4f}、{S.loc['55-59岁','auc']:.4f} 和 {S.loc['≥60岁','auc']:.4f}。与此同时，召回率由 < 45 岁组的 {S.loc['<45岁','recall']:.4f} 上升到 ≥ 60 岁组的 {S.loc['≥60岁','recall']:.4f}，特异度则由 {S.loc['<45岁','specificity']:.4f} 下降到 {S.loc['≥60岁','specificity']:.4f}。")
P(f"年龄越大，患病率越高，≥ 60 岁组患病率达到 {S.loc['≥60岁','pos_rate']*100:.2f}%，模型对这一年龄段的人普遍给出较高的预测概率（均值 {S.loc['≥60岁','mean_prob']:.4f}），在 0.42 的阈值下绝大多数人被判为阳性，患病者很少被漏掉，但未患病者也大多被判为阳性。相反，< 45 岁组患病率仅为 {S.loc['<45岁','pos_rate']*100:.2f}%，预测概率整体偏低，特异度较高而召回率较低。统一阈值在不同年龄段产生的筛查效果并不相同：对年轻人群可能漏掉较多患病者，对老年人群则会产生较多需要复查的假阳性。如果将模型用于实际筛查，可以考虑按年龄段设置不同的阈值。")
P(f"血压分级亚组的差异更为明显。正常血压、正常高值、1 级高血压和 2 级及以上高血压组的 ROC-AUC 依次为 {S.loc['正常血压','auc']:.4f}、{S.loc['正常高值','auc']:.4f}、{S.loc['1级高血压','auc']:.4f} 和 {S.loc['2级及以上高血压','auc']:.4f}，最后一组的置信区间为 {S.loc['2级及以上高血压','auc_lo']:.3f}–{S.loc['2级及以上高血压','auc_hi']:.3f}，接近随机判断。该亚组患病率为 {S.loc['2级及以上高血压','pos_rate']*100:.2f}%，召回率 {S.loc['2级及以上高血压','recall']:.4f}，特异度仅 {S.loc['2级及以上高血压','specificity']:.4f}，即模型几乎把该组所有人都判为阳性。")
P("血压分级是模型最重要的判别依据之一，在同一血压级别内部收缩压差异已经不大，模型只能依靠年龄、胆固醇等区分能力相对有限的特征。对于 2 级及以上高血压人群，临床上本身就建议进一步评估和干预，模型把他们几乎全部判为高风险并不会造成漏诊；但在这一人群内部，预测概率的高低已难以反映实际患病风险的差别，不宜用于进一步排序。正常高值组样本最多，AUC 为 0.7074，这部分人群血压尚未达到高血压标准，却有 37.86% 患病，是模型最需要发挥作用、同时也最难判断的人群。")
P(f"此外，本文按预测概率将测试集等分为 10 组，比较每组的平均预测概率与实际患病率。各组最大差值为 {extra['cal_max_gap']:.4f}，多数组在 0.02 以内；模型的 Brier 分数为 {extra['test']['brier']:.4f}，低于按总体患病率常数预测时的 {extra['test']['brier_base']:.4f}。总体上预测概率与实际患病率比较接近，但部分中间概率区间仍有偏差。")

add_h2(doc, "3.5  SHAP 可解释性分析")
add_h3(doc, "3.5.1  SHAP 方法与计算设置")
P("SHAP 方法把模型对单个样本的预测表示为基准值与各特征贡献之和：[15]")
EQ("f(x) = φ₀ + Σⱼ φⱼ        （13）")

add_h3(doc, "3.5.2  全局特征贡献")
sh_rows = [["排名", "特征", "平均 |SHAP|", "占比（%）", "累计占比（%）"]]
cum = 0
for i, r in shap_imp.iterrows():
    cum += r["share_pct"]
    sh_rows.append([i + 1, r["feature_cn"], f"{r['mean_abs_shap']:.4f}", f"{r['share_pct']:.2f}", f"{cum:.2f}"])
add_table(doc, sh_rows, "表 3-4  XGBoost 模型 SHAP 全局特征重要性", font_size=9.5)
add_figure(doc, F("fig16_shap_importance_bar.png"), "图 3-7  SHAP 全局特征重要性条形图", width_in=5.4)
si = shap_imp.set_index("feature")
bp_share = shap_imp[shap_imp.feature.isin(["ap_hi", "map", "bp_category", "pulse_pressure", "ap_lo"])]["share_pct"].sum()
P(f"表 3-4 按平均绝对 SHAP 值列出了全部 16 个特征的贡献。排名前五的依次是收缩压（{si.loc['ap_hi','share_pct']:.2f}%）、年龄（{si.loc['age_years','share_pct']:.2f}%）、胆固醇等级（{si.loc['cholesterol','share_pct']:.2f}%）、代谢风险复合分（{si.loc['metabolic_risk_score','share_pct']:.2f}%）和平均动脉压（{si.loc['map','share_pct']:.2f}%），前五项合计占 {shap_imp['share_pct'].head(5).sum():.2f}%。收缩压一项的占比超过三分之一，其平均绝对 SHAP 值约为第二位年龄的 {si.loc['ap_hi','mean_abs_shap']/si.loc['age_years','mean_abs_shap']:.2f} 倍，说明模型的判断在很大程度上依赖收缩压。")
P(f"如果把收缩压、舒张压、平均动脉压、脉压差和血压分级这五个血压相关特征合并计算，其占比合计为 {bp_share:.2f}%，超过全部贡献的一半。这些特征之间高度相关，因此单项排名靠后并不代表该指标不重要。例如舒张压的占比仅为 {si.loc['ap_lo','share_pct']:.2f}%，排在最后一位，但表 2-3 中舒张压的组间效应量为 0.382，仅次于收缩压和平均动脉压。更合理的解释是，舒张压携带的信息大部分已经包含在收缩压、平均动脉压和血压分级中。体重和 BMI 之间也存在类似的信息重叠。")
P(f"与第 2 章的统计结果对照，SHAP 排名与组间效应量的排序基本一致：收缩压、平均动脉压、代谢风险复合分在两种分析中都位于前列，性别、饮酒、吸烟和身高都排在末位，说明模型学到的规律与数据本身的统计特征相符。规律运动的占比为 {si.loc['active','share_pct']:.2f}%，高于吸烟和饮酒，与第 2 章中规律运动者患病率较低的观察一致。")

add_h3(doc, "3.5.3  蜂群图与非线性依赖关系")
P("蜂群图把每个样本在每个特征上的 SHAP 值表示为一个点，横轴为 SHAP 值，颜色表示特征取值的高低，可以同时观察特征贡献的大小、方向和分布形态。图 3-8 为解释样本的 SHAP 蜂群图。")
add_figure(doc, F("fig17_shap_beeswarm.png"), "图 3-8  SHAP 特征贡献蜂群分布图", width_in=5.6)
P("从图 3-8 可以看到，收缩压一行中红色点（高值）集中在右侧，蓝色点（低值）集中在左侧，且右侧延伸更远，说明高收缩压的推高作用强于低收缩压的拉低作用。年龄一行同样是红色在右、蓝色在左，但范围小于收缩压；胆固醇等级的点呈对应三个等级的分簇。性别、饮酒和吸烟三行的点几乎都集中在 0 附近，对大多数样本的预测影响很小。")
P("依赖图以某个特征的取值为横轴、该特征的 SHAP 值为纵轴，用于观察特征取值与其贡献之间的关系，点的颜色表示与之交互最明显的另一个特征。图 3-9 给出了收缩压、年龄和胆固醇三个特征的依赖图。")
add_figure(doc, F("fig18_shap_dependence_top3.png"), "图 3-9  收缩压、年龄与胆固醇的 SHAP 依赖图", width_in=5.8)
P("收缩压的依赖图呈阶梯状上升，这是树模型分段判别的特点。收缩压在 120 mmHg 以下时 SHAP 值主要为负，在 120–130 mmHg 附近接近 0，超过约 140 mmHg 后转为明显的正值并继续上升。这一拐点与临床高血压诊断阈值以及第 2 章中患病率在 1 级高血压处跃升的现象一致，说明模型学到了与医学认识相符的阈值效应。年龄的依赖图中，SHAP 值随年龄增加总体上升，在 55 岁左右由负转正；胆固醇的依赖图呈三个分离的点簇，等级越高 SHAP 值越大。")
P("依赖图中点的纵向分散反映了特征之间的交互作用：同一收缩压取值对应的 SHAP 值并不完全相同，而是随其他特征的不同上下分散。例如在收缩压处于临界水平的样本中，年龄较大或胆固醇偏高者的收缩压贡献往往更高。这种交互作用是线性模型难以直接表达的，也是提升树在本数据上略优于逻辑回归的原因之一。")

add_h3(doc, "3.5.4  典型个体案例分析")
P("为了说明模型在个体层面的判断依据，本文从测试集中选取三个典型样本：一个预测概率较高且实际患病的高危真阳性样本，一个预测概率接近 0.42 阈值的临界灰区样本，以及一个预测概率较低且实际未患病的低危真阴性样本。三个样本的体检指标和预测概率如表 3-5 所示。")
case_rows = [["指标", "高危真阳性", "临界灰区", "低危真阴性"]]
cc = cases.set_index("case")
labels = [("age_years", "年龄（岁）", "{:.1f}"), ("is_male", "性别", None), ("height", "身高（cm）", "{:.0f}"), ("weight", "体重（kg）", "{:.1f}"),
          ("bmi", "BMI（kg/m²）", "{:.2f}"), ("ap_hi", "收缩压（mmHg）", "{:.0f}"), ("ap_lo", "舒张压（mmHg）", "{:.0f}"),
          ("pulse_pressure", "脉压差（mmHg）", "{:.0f}"), ("map", "平均动脉压（mmHg）", "{:.2f}"), ("bp_category", "血压分级", None),
          ("cholesterol", "胆固醇等级", "{:.0f}"), ("gluc", "血糖等级", "{:.0f}"), ("smoke", "吸烟", None), ("alco", "饮酒", None),
          ("active", "规律运动", None), ("metabolic_risk_score", "代谢风险复合分", "{:.0f}"), ("cardio", "实际标签", None), ("pred_prob", "预测概率", "{:.4f}")]
bpmap = {0: "正常血压", 1: "正常高值", 2: "1 级高血压", 3: "2 级及以上"}
for k, cn, fmt in labels:
    row = [cn]
    for cs in ["高危真阳性", "临界灰区", "低危真阴性"]:
        v = cc.loc[cs, k]
        if k == "is_male": row.append("男" if v == 1 else "女")
        elif k == "bp_category": row.append(bpmap[int(v)])
        elif k in ("smoke", "alco", "active"): row.append("是" if v == 1 else "否")
        elif k == "cardio": row.append("患病" if v == 1 else "未患病")
        else: row.append(fmt.format(v))
    case_rows.append(row)
add_table(doc, case_rows, "表 3-5  三个典型个体的体检指标与 XGBoost 预测概率", font_size=9.5, widths=[4.2, 3.8, 3.8, 3.8])
H, B, L = cc.loc["高危真阳性"], cc.loc["临界灰区"], cc.loc["低危真阴性"]
P(f"高危真阳性样本为一名 {H['age_years']:.1f} 岁女性，BMI 为 {H['bmi']:.2f} kg/m²，属于肥胖；血压 {H['ap_hi']:.0f}/{H['ap_lo']:.0f} mmHg，属于 2 级及以上高血压，脉压差 {H['pulse_pressure']:.0f} mmHg，平均动脉压 {H['map']:.2f} mmHg；胆固醇和血糖正常，不吸烟、不饮酒，规律运动。模型给出的患病概率为 {H['pred_prob']:.4f}，实际患病，判断正确。该样本的风险主要来自明显升高的血压、较大的脉压差和肥胖，说明在模型中血压的作用可以超过其他指标的正常表现。")
P(f"临界灰区样本为一名 {B['age_years']:.1f} 岁女性，BMI 为 {B['bmi']:.2f} kg/m²，属于肥胖；血压 {B['ap_hi']:.0f}/{B['ap_lo']:.0f} mmHg，处于正常高值；胆固醇和血糖均正常；有吸烟习惯，不规律运动。模型预测概率为 {B['pred_prob']:.4f}，恰好位于 0.42 阈值附近，实际未患病。该样本各项指标大多处于中间水平，预测概率对阈值非常敏感，单次分类结果参考价值有限，更适合结合血压复测和生活方式评估综合判断。")
P(f"低危真阴性样本为一名 {L['age_years']:.1f} 岁女性，BMI 为 {L['bmi']:.2f} kg/m²，属于肥胖；血压 {L['ap_hi']:.0f}/{L['ap_lo']:.0f} mmHg，属于正常血压；胆固醇和血糖正常，不吸烟、不饮酒，规律运动。模型预测概率为 {L['pred_prob']:.4f}，实际未患病。该样本虽然 BMI 达到肥胖标准，但年龄较小、血压和代谢指标正常，模型仍给出很低的概率，说明模型没有把 BMI 作为决定性因素，与 SHAP 全局排名中 BMI 占比不高一致。")
P("图 3-10 为另一组高风险与低风险个体的 SHAP 局部归因瀑布图。高风险个体（57.8 岁男性，收缩压 170 mmHg，预测概率 0.8797）中收缩压一项的 SHAP 贡献约为 +1.255；低风险个体（52.4 岁女性，收缩压 100 mmHg，预测概率 0.1166）的收缩压、体重、BMI 等特征共同给出负向贡献。")
add_figure(doc, F("fig19_shap_waterfall_cases.png"), "图 3-10  典型高风险与低风险个体的 SHAP 局部归因对比", width_in=5.8)
P("个体层面的解释可为高风险受检者提供有针对性的建议，例如收缩压贡献突出时建议规范监测血压。但 SHAP 值反映的是特征对模型预测的贡献，而不是因果关系，不能把“降低某项指标的贡献”直接等同于“降低发病风险”。")

add_h2(doc, "3.6  分类阈值与临床筛查决策分析")
add_h3(doc, "3.6.1  阈值对分类结果的影响")
P("模型输出的是患病概率，要转化为“高风险/低风险”的判定结果，需要设定一个阈值。默认阈值 0.50 并不一定适合所有应用场景。图 3-11 展示了阈值从 0.20 到 0.80 变化时，精确率、召回率、F1 值和特异度的变化趋势。")
add_figure(doc, F("fig15_threshold_tradeoff.png"), "图 3-11  XGBoost 分类阈值对 Precision、Recall、F1 与 Specificity 的影响", width_in=5.5)
P("随着阈值升高，被判为阳性的样本减少，召回率持续下降，精确率和特异度持续上升，F1 值先升后降。在筛查场景中，除了上述指标，还需要关注阳性预测值（PPV，即被判为阳性者中实际患病的比例，等于精确率）、阴性预测值（NPV，即被判为阴性者中实际未患病的比例）和约登指数（Youden 指数，等于灵敏度与特异度之和减 1）。表 3-6 列出了阈值在 0.30–0.65 之间各取值下的详细结果，并补充了默认阈值 0.50 和本文选取的 0.42。")
th_rows = [["阈值", "TP", "FP", "FN", "TN", "灵敏度", "特异度", "PPV", "NPV", "F1", "约登指数", "阳性比例"]]
for _, r in th_tab.iterrows():
    th_rows.append([f"{r['threshold']:.2f}", int(r["TP"]), int(r["FP"]), int(r["FN"]), int(r["TN"]), f"{r['Sensitivity']:.4f}", f"{r['Specificity']:.4f}",
                    f"{r['PPV']:.4f}", f"{r['NPV']:.4f}", f"{r['F1']:.4f}", f"{r['YoudenJ']:.4f}", f"{r['positive_rate']*100:.2f}%"])
add_table(doc, th_rows, "表 3-6  不同判定阈值下 XGBoost 测试集筛查指标对比", font_size=8.5)
T = th_tab.set_index(th_tab.threshold.round(2))
best_f1 = th_tab.loc[th_tab.F1.idxmax()]; best_j = th_tab.loc[th_tab.YoudenJ.idxmax()]
P(f"从表 3-6 可以看出，阈值从 0.30 升高到 0.65，灵敏度由 {T.loc[0.30,'Sensitivity']:.4f} 下降到 {T.loc[0.65,'Sensitivity']:.4f}，特异度由 {T.loc[0.30,'Specificity']:.4f} 上升到 {T.loc[0.65,'Specificity']:.4f}，PPV 上升而 NPV 下降。F1 值在阈值 {best_f1['threshold']:.2f} 时最大（{best_f1['F1']:.4f}），约登指数在阈值 {best_j['threshold']:.2f} 时最大（{best_j['YoudenJ']:.4f}）。约登指数对灵敏度和特异度给予相同权重，更适合一般分类任务，而不一定适合强调减少漏诊的筛查任务。")

add_h3(doc, "3.6.2  面向体检初筛的阈值选择")
P(f"体检初筛的目的是从大量受检者中找出需要进一步检查的人，漏掉真正的患病者比多安排一些人复查的代价更大，因此在灵敏度与特异度之间应适当偏向灵敏度。表 3-6 中，F1 值在阈值 0.35 附近最高，约登指数在 0.50 附近最高，但二者都把漏判和误报视为同等代价。若以灵敏度不低于 0.75 且特异度尽量高为筛查要求，阈值 0.42 是较合适的选择：此时灵敏度为 {T.loc[0.42,'Sensitivity']:.4f}，特异度为 {T.loc[0.42,'Specificity']:.4f}，阳性预测值为 {T.loc[0.42,'PPV']:.4f}，阴性预测值为 {T.loc[0.42,'NPV']:.4f}。")
P(f"从筛查工作量看，阈值 0.42 下测试集 {meta['test_size']:,} 人中有 {int(T.loc[0.42,'TP']+T.loc[0.42,'FP']):,} 人被判为阳性，其中实际患病 {int(T.loc[0.42,'TP']):,} 人，被判为阴性者中仍有 {int(T.loc[0.42,'FN']):,} 名患病者。阈值 0.50 下需复查 {int(T.loc[0.50,'TP']+T.loc[0.50,'FP']):,} 人，漏判 {int(T.loc[0.50,'FN']):,} 名患病者。阈值从 0.50 降到 0.42，多安排了 {int(T.loc[0.42,'TP']+T.loc[0.42,'FP']-T.loc[0.50,'TP']-T.loc[0.50,'FP']):,} 人复查，少漏判了 {int(T.loc[0.50,'FN']-T.loc[0.42,'FN']):,} 名患病者。")
P("需要指出，阈值的选择属于模型训练之外的决策问题，取决于漏诊和误报的相对代价以及可用的复查资源。本文的阈值是在测试集上比较得到的演示性结果，如果直接用于新的人群，应当在独立的验证数据上重新确定，并结合 3.4 节的亚组结果考虑是否按年龄段分别设置阈值。")
P(f"综合第 3 章的实验，调参后的 XGBoost 在测试集上取得最高的 ROC-AUC（{cv_('XGBoost','调参后(CV最优)','ROC_AUC'):.4f}），在性别和 BMI 亚组中表现较为稳定，但在高龄和高血压亚组内部的区分能力下降；TreeSHAP 分析表明收缩压、年龄和胆固醇等级是模型判断的主要依据，与第 2 章的统计分析一致；在体检初筛演示场景下，将判定阈值设为 0.42 可以提高灵敏度，减少漏判。")

# =====================================================================
# 第 4 章
# =====================================================================
print("[6/6] 写入第 4 章与参考文献...")
add_h1(doc, "4  结语")
doc.paragraphs[-1].paragraph_format.page_break_before = False
add_h2(doc, "4.1  工作总结")
P(f"本文以公开的心血管疾病体检数据集为研究对象，完成了从数据获取、清洗、特征工程、探索性分析到多模型建模、亚组评估、可解释性分析和阈值讨论的完整流程。原始 70,000 条记录经过去重、生理范围过滤、血压逻辑校验和 BMI 复核后，保留 {eda['cleaned_rows']:,} 条，保留率 {eda['retained_pct']}%，其中血压相关异常是剔除的主要原因。在此基础上构造了 BMI、脉压差、平均动脉压、血压分级和代谢风险复合分等衍生特征。")
P(f"探索性分析和组间检验表明，收缩压、平均动脉压、血压分级和代谢风险复合分的组间差异最大，患病率在血压由正常高值进入 1 级高血压时上升最为明显；性别、吸烟和饮酒的关联很弱。五个模型调参后，XGBoost 的测试集 ROC-AUC 最高，为 {cv_('XGBoost','调参后(CV最优)','ROC_AUC'):.4f}。亚组分析显示，女性和男性的 AUC 分别为 {S.loc['女性','auc']:.4f} 和 {S.loc['男性','auc']:.4f}，AUC 随年龄升高而下降，在 2 级及以上高血压亚组内部几乎不具备区分能力。SHAP 分析表明收缩压是贡献最大的特征，血压相关特征合计贡献超过一半。阈值由 0.50 下调到 0.42 后，灵敏度由 {T.loc[0.50,'Sensitivity']:.4f} 提高到 {T.loc[0.42,'Sensitivity']:.4f}，更符合初筛减少漏判的要求。")

add_h2(doc, "4.2  局限性分析")
P("第一，数据属于横断面数据，标签表示体检时是否患有心血管疾病，而不是未来一段时间内是否发病。因此模型识别的是与当前患病状态相关的模式，不能直接解释为对未来发病风险的预测。 第二，吸烟、饮酒和规律运动三个变量均为自报的二元标签，没有记录数量和持续时间，容易受到回忆偏差和社会期望的影响。")
P("第三，数据缺少多项重要的心血管风险指标，例如低密度和高密度脂蛋白胆固醇、甘油三酯的具体数值，空腹血糖或糖化血红蛋白，以及心电图、家族史和用药情况；胆固醇和血糖仅以三个等级记录，也损失了部分信息。第四，数据集的来源机构和抽样方式缺乏详细说明，样本年龄集中在 30–65 岁，女性多于男性。模型只在同一数据的随机划分上评估，没有经过外部人群验证，其预测概率在其他地区、其他年龄结构的人群中是否仍然准确，目前无法判断。第五，超参数搜索空间相对有限，亚组分析只考虑单一分层变量，阈值在测试集上选定，这些都会使结果带有一定的乐观偏差。")

add_h2(doc, "4.3  后续改进方向")
P("针对上述局限，后续工作可以从以下几个方面改进。一是补充校准曲线和 Hosmer-Lemeshow 检验，必要时采用 Platt 缩放或保序回归进行概率校准。二是在其他体检数据上进行外部验证，检验模型的外推能力。三是开展更细致的分层分析，例如同时按年龄和血压分级划分，或针对正常高值血压人群单独建模。四是开展成本敏感分析，根据漏诊和误报的相对成本确定阈值，并探索按年龄段设置不同阈值。五是补充血脂、血糖的连续测量值和心电图等指标，考察模型性能能否进一步提高。")

add_h2(doc, "4.4  课程设计体会")
P("这次课程设计让我对一个完整的数据分析项目有了比课堂练习更具体的认识。一开始我把注意力主要放在模型上，真正动手后才发现前期的数据检查花费的时间并不少。原始数据里收缩压出现负值和上万的数值，如果直接训练，后面的统计量和模型结果都会受到影响。把每一步剔除的样本数整理成审计表，既方便回头检查，也方便说明数据是怎样处理的。调参部分让我对过拟合有了直观的理解：决策树在默认参数下测试 AUC 只有 0.63 左右，限制深度和叶节点样本数后提高到 0.80 左右。")
P("亚组分析的结果有些出乎我的意料：整体 AUC 约为 0.80 的模型，在 2 级及以上高血压人群内部的 AUC 只有 0.53 左右，这让我意识到只看整体指标可能忽略模型在特定人群中的不足。SHAP 分析中收缩压、年龄和胆固醇排在前面，与第 2 章的统计结果基本一致；舒张压的 SHAP 排名很低，但它与患病的统计关联并不弱，原因在于血压类特征之间的信息重叠，这提醒我解释特征重要性时不能只看单个特征的排名。通过这次课程设计，我把数据处理、建模、解释和报告写作完整地做了一遍，对各环节之间的关系有了更清楚的认识。")

# 参考文献
p = doc.add_paragraph()
set_paragraph_format(p, align="center", line_spacing=1.5, space_before=18, space_after=12, keep_with_next=True)
p.paragraph_format.page_break_before = True
add_text(p, "参考文献", "黑体", "Times New Roman", 16, bold=True)

refs = [
    "[1] 国家心血管病中心. 《中国心血管健康与疾病报告2023》概要[J]. 中国循环杂志, 2024, 39(12): 625-660.",
    "[2] 刘明波, 何新叶, 杨晓红, 等. 《中国心血管健康与疾病报告2023》概要（心血管疾病流行及介入诊疗状况）[J]. 中国介入心脏病学杂志, 2024, 32(10): 541-550.",
    "[3] El-Sofany H, Bouallegue B, El-Latif Y M A. A proposed technique for predicting heart disease using machine learning algorithms and an explainable AI method[J]. Scientific Reports, 2024, 14(1): 23277.",
    "[4] Deng L, Lu K, Hu H. An interpretable LightGBM model for predicting coronary heart disease: Enhancing clinical decision-making with machine learning[J]. PLoS ONE, 2025, 20(9): e0330377.",
    "[5] Salah H, Srinivas S. Explainable machine learning framework for predicting long-term cardiovascular disease risk among adolescents[J]. Scientific Reports, 2022, 12(1): 21905.",
    "[6] Fan Z, Du Z, Fu J, et al. Comparing the performance of machine learning and conventional models for predicting atherosclerotic cardiovascular disease in a general Chinese population[J]. BMC Medical Informatics and Decision Making, 2023, 23(1): 134.",
    "[7] Li C, Liu X, Shen P, et al. Improving cardiovascular risk prediction through machine learning modelling of irregularly repeated electronic health records[J]. European Heart Journal - Digital Health, 2024, 5(1): 30-40.",
    "[8] Bhatt C M, Patel P, Ghetia T, et al. Effective heart disease prediction using machine learning techniques[J]. Algorithms, 2023, 16(2): 88.",
    "[9] Peng M, Hou F, Cheng Z, et al. Prediction of cardiovascular disease risk based on major contributing features[J]. Scientific Reports, 2023, 13(1): 4778.",
    "[10] Zhang Z, Shao B, Liu H, et al. Construction and validation of a predictive model for coronary artery disease using extreme gradient boosting[J]. Journal of Inflammation Research, 2024, 17: 4163-4174.",
    "[11] Wang Z, Sun Z, Yu L, et al. Machine learning-based prediction of composite risk of cardiovascular events in patients with stable angina pectoris combined with coronary heart disease: development and validation of a clinical prediction model for Chinese patients[J]. Frontiers in Pharmacology, 2024, 14: 1334439.",
    "[12] Ji Y, Shang H, Yi J, et al. Machine learning-based models to predict type 2 diabetes combined with coronary heart disease and feature analysis-based on interpretable SHAP[J]. Acta Diabetologica, 2025, 62(10): 1631-1646.",
    "[13] 陈小昆, 左航旭, 廖彬, 等. 融合XGBoost与SHAP的冠心病预测及其特征分析模型[J]. 计算机应用研究, 2022, 39(8). DOI: 10.19734/j.issn.1001-3695.2021.11.0639.",
    "[14] 中国高血压防治指南修订委员会, 高血压联盟（中国）, 中华医学会心血管病学分会中国医师协会高血压专业委员会, 等. 中国高血压防治指南（2018年修订版）[J]. 中国心血管杂志, 2019, 24(1): 24-56.",
    "[15] Lundberg S M, Lee S I. A unified approach to interpreting model predictions[C]//Guyon I, Luxburg U V, Bengio S, et al. Advances in Neural Information Processing Systems 30. Curran Associates, Inc., 2017: 4765-4774.",
    "[16] Chen T, Guestrin C. XGBoost: A scalable tree boosting system[C]//Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining. New York: ACM, 2016: 785-794.",
    "[17] Ke G, Meng Q, Finley T, et al. LightGBM: A highly efficient gradient boosting decision tree[C]//Advances in Neural Information Processing Systems 30. 2017: 3146-3154.",
    "[18] World Health Organization. Cardiovascular diseases (CVDs)[EB/OL]. (2021-06-11)[2026-12-22]. https://www.who.int/news-room/fact-sheets/detail/cardiovascular-diseases-(cvds).",
]
for ref in refs:
    p = doc.add_paragraph()
    set_paragraph_format(p, align="left", first_indent_chars=0, line_spacing=1.5, space_before=0, space_after=3)
    p.paragraph_format.left_indent = Cm(0.74)
    p.paragraph_format.first_line_indent = Cm(-0.74)
    add_text(p, ref, "宋体", "Times New Roman", 12)

os.makedirs(REPORT_DIR, exist_ok=True)
for _sec in doc.sections:
    for _g in _sec._sectPr.findall(qn("w:docGrid")):
        _sec._sectPr.remove(_g)
doc.save(OUT_DOCX)
print("Word 报告已生成:", OUT_DOCX)
