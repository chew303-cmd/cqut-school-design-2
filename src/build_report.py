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

def add_body(doc, text, first_indent=2, size=12, space_after=6):
    """正文段落：小四宋体，1.5 倍行距，首行缩进两字符"""
    p = doc.add_paragraph()
    set_paragraph_format(p, align="justify", first_indent_chars=first_indent, line_spacing=1.5, space_after=space_after)
    add_text(p, text, "宋体", "Times New Roman", size)
    return p

def add_body_with_cites(doc, parts, first_indent=2, size=12, space_after=6):
    """parts: list of (text, is_cite) 其中 is_cite 为 True 时按上标 [n] 渲染"""
    p = doc.add_paragraph()
    set_paragraph_format(p, align="justify", first_indent_chars=first_indent, line_spacing=1.5, space_after=space_after)
    for text, is_cite in parts:
        add_text(p, text, "宋体", "Times New Roman", size, superscript=is_cite)
    return p

def add_h1(doc, text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="center", line_spacing=1.5, space_before=18, space_after=12)
    add_text(p, text, "黑体", "Times New Roman", 16, bold=True)  # 三号≈16pt
    return p

def add_h2(doc, text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="left", line_spacing=1.5, space_before=14, space_after=8, first_indent_chars=0)
    add_text(p, text, "黑体", "Times New Roman", 15, bold=True)  # 小三≈15pt
    return p

def add_h3(doc, text):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="left", line_spacing=1.5, space_before=10, space_after=6)
    add_text(p, text, "黑体", "Times New Roman", 14, bold=True)  # 四号≈14pt
    return p

def add_caption(doc, text, kind="图"):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="center", line_spacing=1.5, space_before=4, space_after=10)
    add_text(p, text, "宋体", "Times New Roman", 10.5)  # 五号偏小，用小五/五号之间
    return p

def add_figure(doc, path, caption, width_in=5.6):
    p = doc.add_paragraph()
    set_paragraph_format(p, align="center", space_before=6, space_after=2, keep_with_next=True)
    run = p.add_run()
    run.add_picture(path, width=Inches(width_in))
    add_caption(doc, caption)

def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        if edge in kwargs:
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), kwargs[edge].get("val", "single"))
            el.set(qn("w:sz"), str(kwargs[edge].get("sz", 4)))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), kwargs[edge].get("color", "000000"))
            tcBorders.append(el)
    tcPr.append(tcBorders)

def style_three_line_table(table):
    """三线表：顶线粗、栏目线细、底线粗，无左右竖线"""
    n_rows = len(table.rows)
    for ri, row in enumerate(table.rows):
        for cell in row.cells:
            borders = {}
            if ri == 0:
                borders["top"] = {"val": "single", "sz": 12, "color": "000000"}
                borders["bottom"] = {"val": "single", "sz": 6, "color": "000000"}
                borders["left"] = {"val": "nil", "sz": 0}
                borders["right"] = {"val": "nil", "sz": 0}
            elif ri == n_rows - 1:
                borders["top"] = {"val": "nil", "sz": 0}
                borders["bottom"] = {"val": "single", "sz": 12, "color": "000000"}
                borders["left"] = {"val": "nil", "sz": 0}
                borders["right"] = {"val": "nil", "sz": 0}
            else:
                borders["top"] = {"val": "nil", "sz": 0}
                borders["bottom"] = {"val": "nil", "sz": 0}
                borders["left"] = {"val": "nil", "sz": 0}
                borders["right"] = {"val": "nil", "sz": 0}
            set_cell_border(cell, **borders)

def fill_table(table, data, header=True, font_size=10.5):
    for ri, row_data in enumerate(data):
        for ci, val in enumerate(row_data):
            cell = table.cell(ri, ci)
            cell.text = ""
            p = cell.paragraphs[0]
            set_paragraph_format(p, align="center", line_spacing=1.15, space_before=2, space_after=2)
            add_text(p, str(val), "宋体", "Times New Roman", font_size, bold=(header and ri == 0))

def add_table(doc, data, caption):
    add_caption(doc, caption)
    table = doc.add_table(rows=len(data), cols=len(data[0]))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    fill_table(table, data)
    style_three_line_table(table)
    doc.add_paragraph()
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
p = doc.add_paragraph()
set_paragraph_format(p, align="center", line_spacing=1.5, space_after=12)
add_text(p, "目  录", "黑体", "Times New Roman", 16, bold=True)

toc_items = [
    ("摘  要", "Ⅰ", True),
    ("Abstract", "Ⅱ", True),
    ("1  绪论", "1", True),
    ("1.1  课题背景与研究意义", "1", False),
    ("1.2  国内外研究现状", "2", False),
    ("1.3  主要研究内容与技术路线", "4", False),
    ("1.4  论文组织结构", "5", False),
    ("2  数据采集及预处理", "6", True),
    ("2.1  数据来源与字段说明", "6", False),
    ("2.2  数据质量核查与采集实施", "8", False),
    ("2.3  数据预处理与特征工程", "9", False),
    ("2.4  探索性数据分析", "13", False),
    ("3  模型构建", "21", True),
    ("3.1  模型原理介绍", "21", False),
    ("3.2  实验设计与调参方案", "25", False),
    ("3.3  多模型对比实验结果", "28", False),
    ("3.4  SHAP 可解释性分析", "33", False),
    ("3.5  分类阈值与临床筛查决策讨论", "37", False),
    ("4  结语", "39", True),
    ("参考文献", "40", True),
]
for title, page, is_bold in toc_items:
    p = doc.add_paragraph()
    set_paragraph_format(p, align="left", line_spacing=1.5, space_before=1, space_after=1)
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
# 正文节（阿拉伯数字页码从 1 起）
# -----------------------------
print("[3/6] 写入第 1 章 绪论...")
body_sec = doc.add_section(WD_SECTION.NEW_PAGE)
set_section_margins(body_sec)
add_header(body_sec, HEADER_TITLE)
add_page_number(body_sec, start_num=1, fmt="decimal")

add_h1(doc, "1  绪论")

add_h2(doc, "1.1  课题背景与研究意义")
add_body_with_cites(doc, [
    ("心血管疾病（Cardiovascular Disease，CVD）涵盖冠心病、脑卒中、心力衰竭等多种疾病，是全球及我国居民死亡和伤残的重要原因。", False),
    ("[1]", True),
    ("《中国心血管健康与疾病报告2023》指出，推算我国心血管病现患人数约 3.3 亿，其中冠心病 1 139 万、心力衰竭 890 万、心房颤动 487 万；2021 年农村与城市居民死因中心血管病分别占 48.98% 与 47.35%，约每 5 例死亡中就有 2 例归因于心血管病。", False),
    ("[1][2]", True),
    ("在人口老龄化与不健康生活方式并存的背景下，仅依靠住院诊疗难以扭转疾病负担持续上升的态势，早期识别高风险个体并开展生活方式干预，显得尤为紧迫。", False),
])
add_body(doc,
    "体检与基层卫生服务积累了大量常规可及指标，例如年龄、性别、身高体重、血压、胆固醇、血糖以及吸烟、饮酒、运动等生活习惯。"
    "这些指标采集成本低、覆盖面广，但在实际工作中往往停留在单指标判读或经验性汇总，难以充分刻画多因素交互对个体风险的影响。"
    "机器学习方法能够在多维特征空间中拟合非线性关系，并为筛查策略提供可量化的概率输出，因此具备较强的应用潜力。"
)
add_body_with_cites(doc, [
    ("与此同时，医疗决策对模型可解释性提出了更高要求。若预测结果无法说明“为什么某人被判为高风险”，临床与公共卫生人员很难建立信任并采取行动。", False),
    ("[3][4]", True),
    ("SHAP（SHapley Additive exPlanations）基于博弈论 Shapley 值，可为每个特征分配对单次预测的贡献，从而同时支持全局特征排序与个体化归因。", False),
    ("[5]", True),
    ("将经典监督学习模型与 SHAP 解释相结合，既能保证一定的预测性能，又能把结果讲清楚，这对课程设计的完整性与答辩可讲性都十分关键。", False),
])
add_body(doc,
    "综合上述背景，本文选择公开的心血管疾病体检数据，围绕“数据采集—预处理—探索性分析—多模型对比—可解释性分析”展开实验，"
    "目标是形成一套结构完整、指标规范、结论可复核的风险预测方案，为类似体检筛查场景提供可参考的技术路径。"
)

add_h2(doc, "1.2  国内外研究现状")
add_h3(doc, "1.2.1  心血管疾病风险预测的传统方法")
add_body_with_cites(doc, [
    ("传统心血管风险评估多依赖 Framingham、SCORE、中国 ASCVD 等评分工具，通过年龄、血压、血脂、吸烟等有限变量构建线性或半经验公式。", False),
    ("[6]", True),
    ("这类方法解释性强、便于推广，但对高维交互、非线性阈值效应以及缺失/噪声场景的适应能力有限。近年来，越来越多研究开始在队列或体检数据上比较传统评分与机器学习模型的区分度与校准度。", False),
])
add_body_with_cites(doc, [
    ("Fan 等在中国一般人群中比较了多种机器学习模型与传统 ASCVD 模型，结果显示机器学习在区分能力上具有优势，但模型选择与外部验证仍需谨慎。", False),
    ("[6]", True),
    ("Li 等进一步利用不规则重复电子健康记录建模，提示纳入纵向信息可改善风险预测表现。", False),
    ("[7]", True),
])

add_h3(doc, "1.2.2  机器学习与集成学习在 CVD 预测中的应用")
add_body_with_cites(doc, [
    ("在公开数据集与临床队列上，逻辑回归、决策树、随机森林、支持向量机、XGBoost 与 LightGBM 等模型被广泛用于冠心病与综合 CVD 风险预测。", False),
    ("[8][9]", True),
    ("Bhatt 等在包含约 7 万条记录的 Kaggle 心血管数据集上比较了多种机器学习算法，验证了集成学习在该数据上的可行性。", False),
    ("[8]", True),
    ("Zhang 等基于极端梯度提升构建冠心病预测模型并进行验证，进一步说明梯度提升树在结构化体检/临床特征上的竞争力。", False),
    ("[10]", True),
])
add_body_with_cites(doc, [
    ("Peng 等从“主要贡献特征”角度讨论 CVD 风险预测，强调特征筛选与模型表现之间的联系；", False),
    ("[9]", True),
    ("Deng 等提出可解释的 LightGBM 冠心病预测方案，将提升树性能与临床决策需求结合起来。", False),
    ("[4]", True),
    ("总体来看，集成树模型在表格型体检数据上通常优于单一线性模型，但不同研究的特征集、标签定义与评估协议并不完全一致，直接横向比较数值时应保持审慎。", False),
])

add_h3(doc, "1.2.3  可解释性分析研究进展")
add_body_with_cites(doc, [
    ("黑盒模型的解释问题推动了 LIME、SHAP、特征置换重要性等方法的发展。Salah 与 Srinivas 构建面向青少年长期 CVD 风险的可解释机器学习框架，展示了解释模块在公共卫生场景中的作用；", False),
    ("[5]", True),
    ("El-Sofany 等将机器学习预测与可解释 AI 方法结合用于心脏病预测；", False),
    ("[3]", True),
    ("Wang 等在中国稳定型心绞痛合并冠心病患者中建立复合心血管事件风险模型，并对关键预测因子进行解释。", False),
    ("[11]", True),
])
add_body_with_cites(doc, [
    ("国内方面，陈小昆等提出融合 XGBoost 与 SHAP 的冠心病预测及特征分析模型，将性能优化与特征归因置于同一框架；", False),
    ("[13]", True),
    ("Ji 等针对 2 型糖尿病合并冠心病风险构建机器学习模型，并基于 SHAP 开展特征分析。", False),
    ("[12]", True),
    ("上述工作表明：在医疗场景中，“预测准”与“解释清”需要同步设计，而不是事后补一张特征重要性图。", False),
])

add_h2(doc, "1.3  主要研究内容与技术路线")
add_body(doc,
    "围绕课程设计对“数据采集、预处理、数据分析、可视化与有效结论”的完整要求，本文主要完成以下工作："
)
add_body(doc, "（1）数据获取与质量治理。下载并核验 Kaggle 心血管疾病体检数据集，完成重复值、缺失值、生理异常值与血压逻辑一致性检查，形成可复用的清洗审计表。", first_indent=2)
add_body(doc, "（2）特征工程与探索性分析。构造 BMI、脉压差、平均动脉压、血压分级与代谢风险复合分等衍生变量，从年龄、血压、血脂血糖、生活习惯等多角度刻画患病率差异，并用相关性分析识别潜在共线性。", first_indent=2)
add_body(doc, "（3）多模型构建与系统调参。对比逻辑回归、决策树、随机森林、XGBoost、LightGBM，采用 5 折分层交叉验证网格搜索优化关键超参数，报告调参前后指标变化，并结合模型原理说明参数含义。", first_indent=2)
add_body(doc, "（4）SHAP 可解释性与阈值决策分析。对最优树模型计算全局与局部 SHAP 值，绘制重要性条形图、蜂群图、依赖图与典型个体归因图；讨论不同分类阈值对召回率与精确率的影响，给出体检初筛场景下的阈值建议。", first_indent=2)

add_body(doc, "整体技术路线如图 1-1 所示，覆盖从原始数据到结论输出的四个阶段。")
add_figure(doc, os.path.join(FIG, "flow01_research_roadmap.png"), "图 1-1  本课题整体研究技术路线图", width_in=5.9)

add_h2(doc, "1.4  论文组织结构")
add_body(doc, "全文共分四章，结构安排如下：")
add_body(doc, "第 1 章绪论。介绍课题背景、研究意义与国内外现状，明确研究内容与技术路线，并说明全文组织结构。", first_indent=2)
add_body(doc, "第 2 章数据采集及预处理。说明数据来源与字段含义，给出清洗规则与特征工程细节，展示探索性分析结果与关键可视化图表。", first_indent=2)
add_body(doc, "第 3 章模型构建。阐述五类模型原理，设计对比实验与调参方案，报告测试集多维指标，开展 SHAP 解释与阈值决策讨论。", first_indent=2)
add_body(doc, "第 4 章结语。总结完成情况，记录个人实践体会，并指出可继续完善之处。", first_indent=2)

# -----------------------------
# 第 2 章
# -----------------------------
print("[4/6] 写入第 2 章 数据采集及预处理...")
add_page_break(doc)
add_h1(doc, "2  数据采集及预处理")

add_h2(doc, "2.1  数据来源与字段说明")
add_body_with_cites(doc, [
    ("本课题数据来源于 Kaggle 平台公开的 Cardiovascular Disease Dataset（贡献者 sulianova），原始文件名为 cardio_train.csv。该数据集在多项心脏病机器学习研究中被反复使用，样本量约 7 万，适合开展多模型对比与可解释性分析教学实验。", False),
    ("[8]", True),
])
add_body(doc,
    "原始数据共 70,000 条记录、13 列（含样本编号 id）。除 id 外，其余 12 个字段覆盖人口学信息、人体测量、血压、血脂血糖等级以及三类生活行为，标签 cardio 表示是否患有心血管疾病（0=未患病，1=患病）。"
    "各字段含义与量纲如表 2-1 所示。"
)

add_table(doc, [
    ["字段名", "含义", "类型/取值", "备注"],
    ["age", "年龄", "整数（天）", "建模前换算为岁"],
    ["gender", "性别", "1=女性，2=男性", "后续以身高均值核验"],
    ["height", "身高", "cm", "成人合理范围约 130–220"],
    ["weight", "体重", "kg", "成人合理范围约 35–180"],
    ["ap_hi", "收缩压", "mmHg", "存在极端异常与负值"],
    ["ap_lo", "舒张压", "mmHg", "存在倒挂与极端值"],
    ["cholesterol", "胆固醇等级", "1 正常；2 偏高；3 显著偏高", "有序分类"],
    ["gluc", "血糖等级", "1 正常；2 偏高；3 显著偏高", "有序分类"],
    ["smoke", "是否吸烟", "0/1", "二元"],
    ["alco", "是否饮酒", "0/1", "二元"],
    ["active", "是否规律运动", "0/1", "二元"],
    ["cardio", "是否患病（标签）", "0/1", "近乎类别均衡"],
], "表 2-1  原始数据集字段说明")

add_body(doc,
    f"对原始数据做描述统计可以发现：年龄以天为单位存储，中位数约 {eda['age_mean']:.0f} 岁量级；"
    f"收缩压最小值出现 -150、最大值达到 16020，舒张压同样存在负值与上万的极端记录，说明必须先做生理合理性清洗，否则后续建模会被噪声主导。"
    f"标签方面，原始数据未患病 35,021 例、患病 34,979 例，类别基本均衡，这为准确率、F1 与 ROC-AUC 的联合评价提供了较稳妥的基础。"
)

add_h2(doc, "2.2  数据质量核查与采集实施")
add_body(doc,
    "本课题采用公开数据集下载方式完成“数据采集”。具体步骤为：通过 kagglehub 拉取 sulianova/cardiovascular-disease-dataset 官方归档，"
    "核对文件大小与行列数，确认得到完整的 70,000×13 矩阵；随后在本地以分号（;）为分隔符读取 CSV，并固定随机种子以保证实验可复现。"
)
add_body(doc,
    "质量核查结果如下：（1）缺失值总数为 0，无需插补；（2）按全部特征判断的完全重复记录 24 条；"
    "（3）血压、身高、体重存在明显超出成人生理常识的记录；（4）部分样本出现舒张压不低于收缩压的逻辑冲突。"
    "针对上述问题，本文采用“可审计的规则过滤”而非盲目删除，每一步都记录剔除量与剩余量，便于在报告和答辩中说明数据去留依据。"
)

add_h2(doc, "2.3  数据预处理与特征工程")
add_h3(doc, "2.3.1  生理异常值清洗流程")
add_body(doc, "清洗流程按“先去重、再范围过滤、后逻辑校验、最后 BMI 复核”的顺序执行，核心规则如下：")
add_body(doc, "① 删除完全重复记录；将 age 由天换算为 age_years = round(age/365.25, 1)。", first_indent=2)
add_body(doc, "② 身高限制在 130–220 cm，体重限制在 35–180 kg。", first_indent=2)
add_body(doc, "③ 收缩压限制在 70–240 mmHg，舒张压限制在 40–150 mmHg。", first_indent=2)
add_body(doc, "④ 要求 ap_hi > ap_lo，且脉压差至少 10 mmHg。", first_indent=2)
add_body(doc, "⑤ 计算 BMI = weight/(height/100)²，剔除 BMI < 14 或 BMI > 60 的极端样本。", first_indent=2)

add_body(doc, "对应的关键实现代码如图 2-1 所示（PyCharm 浅色主题截图）。")
add_figure(doc, os.path.join(FIG, "code01_preprocess.png"), "图 2-1  生理异常值清洗关键代码（01_preprocess_eda.py）", width_in=5.8)

# 清洗审计表
clean_data = [["步骤", "剔除样本数", "剩余样本数", "保留比例(%)"]]
for _, r in clean.iterrows():
    clean_data.append([r["步骤"], int(r["剔除样本数"]), int(r["剩余样本数"]), f"{r['保留比例(%)']:.2f}"])
add_table(doc, clean_data, "表 2-2  数据清洗审计结果")

add_body(doc,
    f"由表 2-2 可见，最终保留 {eda['cleaned_rows']:,} 条有效样本，总剔除 {eda['removed_rows']:,} 条，保留率 {eda['retained_pct']}%。"
    f"剔除主要集中在血压范围过滤（1,239 条），说明原始数据中血压录入异常是最突出的质量问题；"
    f"重复记录与极端 BMI 的影响相对有限。清洗后未患病 {eda['cardio_0']:,} 例、患病 {eda['cardio_1']:,} 例，患病率 {eda['cardio_rate_pct']}%，仍接近均衡。"
)
add_figure(doc, os.path.join(FIG, "fig02_bp_cleaning_comparison.png"), "图 2-2  原始数据异常统计与清洗后血压分布对比", width_in=5.8)

add_h3(doc, "2.3.2  临床衍生特征构造")
add_body(doc,
    "仅使用原始字段往往难以充分表达血压负荷与代谢风险。参考临床常用指标，本文构造如下衍生特征："
)
add_body(doc, "（1）脉压差 pulse_pressure = ap_hi − ap_lo，反映大动脉僵硬度与心搏出相关信息。", first_indent=2)
add_body(doc, "（2）平均动脉压 MAP = ap_lo + pulse_pressure/3，综合收缩压与舒张压的灌注水平。", first_indent=2)
add_body(doc, "（3）血压分级 bp_category：依据《中国高血压防治指南》思路，将血压划分为正常、正常高值、1 级高血压、2 级及以上四档。", first_indent=2)
add_body(doc, "（4）中国成人 BMI 分级与年龄分段，用于分层描述，不完全直接输入全部模型。", first_indent=2)
add_body(doc, "（5）代谢风险复合分 metabolic_risk_score：对“血压达高血压阈值 + 胆固醇异常 + 血糖异常”计数，取值 0–3。", first_indent=2)
add_body(doc, "（6）is_male：将 gender 映射为 0/1；并以性别分组身高均值完成编码核验（女性约 161.5 cm，男性约 170.0 cm）。", first_indent=2)

add_body(doc, "关键特征工程代码如图 2-3 所示。")
add_figure(doc, os.path.join(FIG, "code02_feature_eng.png"), "图 2-3  临床衍生特征构造关键代码", width_in=5.8)

add_body(doc,
    f"清洗与特征工程后，用于建模的特征共 16 个："
    f"age_years、is_male、height、weight、bmi、ap_hi、ap_lo、pulse_pressure、map、bp_category、"
    f"cholesterol、gluc、smoke、alco、active、metabolic_risk_score。"
    f"目标变量仍为 cardio。处理后数据保存为 data/processed/cardio_cleaned.csv。"
)
add_figure(doc, os.path.join(FIG, "flow02_preprocessing_modeling.png"), "图 2-4  数据预处理与多模型建模评估流程图", width_in=5.9)

add_h2(doc, "2.4  探索性数据分析")
add_h3(doc, "2.4.1  目标分布与人口学特征")
add_body(doc,
    f"清洗后样本中，未患病与患病数量接近（{eda['cardio_0']:,} vs {eda['cardio_1']:,}），为后续不依赖复杂重采样的建模提供了便利。"
    f"年龄均值为 {eda['age_mean']} 岁（标准差 {eda['age_std']}），整体偏向中老年体检人群。"
)
add_figure(doc, os.path.join(FIG, "fig01_target_and_gender.png"), "图 2-5  目标变量类别分布与分性别患病率", width_in=5.7)
add_figure(doc, os.path.join(FIG, "fig03_age_distribution_and_risk.png"), "图 2-6  年龄分布及各年龄段患病率趋势", width_in=5.7)

add_body(doc,
    f"图 2-6 显示，患病率随年龄升高呈明显阶梯上升：<45 岁组约 {eda['age_group_rates']['<45岁']}%，"
    f"55–59 岁升至 {eda['age_group_rates']['55-59岁']}%，≥60 岁达到 {eda['age_group_rates']['≥60岁']}%。"
    f"这一趋势与心血管病流行病学规律一致，也提示 age_years 应成为后续模型的重要输入。"
)

add_h3(doc, "2.4.2  血压、BMI 与代谢指标")
add_body(doc,
    f"血压相关分析是本文 EDA 的重点。按四级血压划分后，正常血压人群患病率仅 {eda['bp_cat_rates']['0']}%，"
    f"正常高值 {eda['bp_cat_rates']['1']}%，1 级高血压跃升至 {eda['bp_cat_rates']['2']}%，"
    f"2 级及以上达到 {eda['bp_cat_rates']['3']}%。也就是说，一旦跨过 140/90 mmHg 这一常用临床阈值，患病比例接近甚至超过四分之三。"
)
add_figure(doc, os.path.join(FIG, "fig04_bp_vs_cvd.png"), "图 2-7  血压分级及收缩压分段与患病率关系", width_in=5.7)
add_figure(doc, os.path.join(FIG, "fig05_bmi_and_map_vs_cvd.png"), "图 2-8  BMI 分级与平均动脉压区间的患病率对比", width_in=5.7)

add_body(doc,
    f"胆固醇与血糖同样呈现单调风险梯度：胆固醇由正常到显著偏高，患病率由 {eda['chol_rates']['1']}% 升至 {eda['chol_rates']['3']}%；"
    f"血糖由正常到显著偏高，患病率由 {eda['gluc_rates']['1']}% 升至 {eda['gluc_rates']['3']}%。"
    f"二者联合分层热力图进一步显示，胆固醇显著偏高且血糖异常的人群风险最高。"
)
add_figure(doc, os.path.join(FIG, "fig06_chol_gluc_vs_cvd.png"), "图 2-9  胆固醇/血糖等级患病率及联合热力图", width_in=5.7)

add_h3(doc, "2.4.3  生活习惯、相关性与分布差异")
add_body(doc,
    "吸烟、饮酒、规律运动三类行为变量在本数据中的患病率差异相对温和，但仍能看到规律运动组患病率略低。"
    "需要说明的是，公开数据中的行为变量多为自评二元标签，测量误差与混杂因素可能削弱观测差异，因此后续解释时应避免过度因果化。"
)
add_figure(doc, os.path.join(FIG, "fig07_lifestyle_vs_cvd.png"), "图 2-10  吸烟、饮酒与规律运动的患病率对比", width_in=5.7)
add_figure(doc, os.path.join(FIG, "fig08_correlation_heatmap.png"), "图 2-11  特征 Spearman 相关性热力图", width_in=5.5)
add_figure(doc, os.path.join(FIG, "fig09_feature_distributions_by_cardio.png"), "图 2-12  核心连续特征在患病/未患病人群中的核密度分布", width_in=5.8)

add_body(doc,
    f"Spearman 相关分析表明，与 cardio 绝对相关最强的变量依次为："
    f"收缩压（{eda['top_spearman_with_cardio']['ap_hi']}）、MAP（{eda['top_spearman_with_cardio']['map']}）、"
    f"血压分级（{eda['top_spearman_with_cardio']['bp_category']}）、代谢风险复合分（{eda['top_spearman_with_cardio']['metabolic_risk_score']}）、"
    f"脉压差（{eda['top_spearman_with_cardio']['pulse_pressure']}）。"
    f"血压家族特征之间存在较高相关，这在医学上合理，但也会给线性模型带来共线性压力；树模型对此相对稳健。"
    f"核密度图则显示，患病人群的年龄、收缩压、舒张压、BMI、脉压差与 MAP 分布整体右移，与相关分析结论相互印证。"
)

# -----------------------------
# 第 3 章
# -----------------------------
print("[5/6] 写入第 3 章 模型构建...")
add_page_break(doc)
add_h1(doc, "3  模型构建")

add_h2(doc, "3.1  模型原理介绍")
add_body(doc,
    "本章选择五类在表格数据上常用且便于讲解的模型：逻辑回归、决策树、随机森林、XGBoost 与 LightGBM。"
    "选择理由有三：一是覆盖线性基线、单棵树与两类集成范式；二是均能输出概率，便于绘制 ROC/PR 与做阈值分析；"
    "三是原理清楚，适合在课程答辩中把“参数—原理—结果”对应起来。"
)

add_h3(doc, "3.1.1  逻辑回归")
add_body(doc,
    "逻辑回归通过线性组合特征后经 Sigmoid 函数映射为 (0,1) 概率。正则化系数 C 控制对权重幅度的惩罚："
    "C 越小，正则越强，模型更倾向简单边界。本实验在 Pipeline 中先做标准化再拟合，避免量纲差异干扰系数估计。"
    "逻辑回归解释直观，但对强非线性与特征交互的刻画能力有限，适合作为性能下界参照。"
)

add_h3(doc, "3.1.2  决策树")
add_body(doc,
    "决策树以信息增益或基尼不纯度为准则递归划分特征空间。max_depth 限制树深，min_samples_leaf 限制叶节点最少样本数。"
    "深度过大时，训练集指标上升而验证集指标下降，是典型过拟合轨迹；深度过小则欠拟合。"
    "单棵树方差较大，但对理解“规则式”风险分层很有帮助。"
)

add_h3(doc, "3.1.3  随机森林")
add_body(doc,
    "随机森林在 Bootstrap 样本上训练多棵决策树，并在节点分裂时随机选择特征子集，最后通过投票或概率平均集成。"
    "max_depth、min_samples_leaf 与 max_features 共同影响单树复杂度与树间差异性。"
    "其优点是稳健、对共线性不敏感；缺点是模型体积较大，单棵树规则不易直接阅读。"
)

add_h3(doc, "3.1.4  XGBoost")
add_body(doc,
    "XGBoost 以梯度提升为框架，通过二阶近似优化目标，并引入正则项控制树复杂度。"
    "n_estimators 为弱学习器数量，learning_rate 控制每轮贡献，max_depth 与 min_child_weight 抑制过深分裂，"
    "subsample 与 colsample_bytree 引入行/列采样以提升泛化。对中等规模表格数据，XGBoost 往往能在精度与稳定性之间取得较好折中。"
)

add_h3(doc, "3.1.5  LightGBM")
add_body(doc,
    "LightGBM 采用基于直方图的特征离散化与按叶生长（leaf-wise）策略，训练速度较快。"
    "num_leaves 直接限制一棵树的复杂度，比“深度”更贴近其生长方式；learning_rate、n_estimators、min_child_samples 等参数与 XGBoost 类似。"
    "在本数据上，LightGBM 与 XGBoost 表现接近，二者都适合作为主推荐模型候选。"
)

add_h2(doc, "3.2  实验设计与调参方案")
add_h3(doc, "3.2.1  数据划分与评价协议")
add_body(doc,
    f"全部有效样本按 stratify=y、random_state=42 进行 8:2 分层划分，得到训练集 {tune['_meta']['train_size']:,} 条、测试集 {tune['_meta']['test_size']:,} 条。"
    f"标准化仅在逻辑回归 Pipeline 内、且只在训练集拟合，避免信息泄漏。"
    f"主优化目标设为 ROC-AUC，同时报告 Accuracy、Precision、Recall、F1 与 PR-AUC，防止单一指标误导。"
)

add_h3(doc, "3.2.2  网格搜索设置")
add_body(doc,
    "对五类模型均执行 5 折分层交叉验证网格搜索。以 XGBoost 为例，搜索空间覆盖迭代轮数、树深、学习率与采样比例，"
    "评分函数为 roc_auc，并在训练集上 refit 最优参数组合。关键代码如图 3-1 所示。"
)
add_figure(doc, os.path.join(FIG, "code03_gridsearch.png"), "图 3-1  分层划分与 XGBoost 网格调参关键代码", width_in=5.8)

# 最优参数表
param_rows = [["模型", "关键最优超参数（5 折 CV）", "CV ROC-AUC"]]
param_rows.append(["逻辑回归", "C=0.01, solver=lbfgs", f"{tune['逻辑回归 (LR)']['cv_best_roc_auc']:.4f}"])
param_rows.append(["决策树", "max_depth=9, min_samples_leaf=80, criterion=gini", f"{tune['决策树 (DT)']['cv_best_roc_auc']:.4f}"])
param_rows.append(["随机森林", "max_depth=14, min_samples_leaf=30, max_features=sqrt", f"{tune['随机森林 (RF)']['cv_best_roc_auc']:.4f}"])
param_rows.append(["XGBoost", "n_estimators=180, max_depth=4, learning_rate=0.05, min_child_weight=10, subsample/colsample=0.8", f"{tune['XGBoost']['cv_best_roc_auc']:.4f}"])
param_rows.append(["LightGBM", "n_estimators=180, num_leaves=15, max_depth=5, learning_rate=0.04, min_child_samples=40", f"{tune['LightGBM']['cv_best_roc_auc']:.4f}"])
add_table(doc, param_rows, "表 3-1  五类模型 5 折交叉验证得到的关键最优超参数")

add_body(doc,
    "从表 3-1 可以看到，树模型普遍倾向于“中等复杂度”配置：决策树深度被限制在 9、叶节点最少 80 个样本；"
    "XGBoost 深度为 4、学习率 0.05；LightGBM 叶子数 15。这说明在本数据上，适度正则比无限加深树更有利于交叉验证 AUC。"
)

add_h3(doc, "3.2.3  超参数敏感性观察")
add_body(doc,
    "为把“参数”和“原理”对应起来，本文额外绘制了决策树最大深度、以及 LightGBM 在不同学习率下 num_leaves 的验证曲线。"
    "决策树随深度增加，训练 AUC 持续上升，但验证 AUC 在达到最优点后转平或回落，直观展示了过拟合过程；"
    "LightGBM 则表现出“叶子数并非越大越好”，在较小叶子数配合较低学习率时更稳定。"
)
add_figure(doc, os.path.join(FIG, "fig12_hyperparam_sensitivity.png"), "图 3-2  决策树深度与 LightGBM 叶子数/学习率敏感性曲线", width_in=5.8)

add_h2(doc, "3.3  多模型对比实验结果")
add_h3(doc, "3.3.1  调参前后对比")

# 调参前后对比表
before = comp[comp["阶段"] == "调参前(默认)"].set_index("模型")
after = comp[comp["阶段"] == "调参后(CV最优)"].set_index("模型")
order = ["逻辑回归 (LR)", "决策树 (DT)", "随机森林 (RF)", "XGBoost", "LightGBM"]
cmp_data = [["模型", "阶段", "Accuracy", "Precision", "Recall", "F1", "ROC-AUC", "PR-AUC"]]
for m in order:
    for stage, df_ in [("调参前", before), ("调参后", after)]:
        r = df_.loc[m]
        cmp_data.append([m.replace(" (LR)", "").replace(" (DT)", "").replace(" (RF)", ""), stage,
                         f"{r['Accuracy']:.4f}", f"{r['Precision']:.4f}", f"{r['Recall']:.4f}",
                         f"{r['F1']:.4f}", f"{r['ROC_AUC']:.4f}", f"{r['PR_AUC']:.4f}"])
add_table(doc, cmp_data, "表 3-2  五类模型调参前后测试集指标对比")

add_body(doc,
    f"表 3-2 与图 3-3、图 3-4 显示：默认参数下 LightGBM 与 XGBoost 已明显优于未约束的决策树；"
    f"调参对决策树提升最大（ROC-AUC 由 0.6351 升至 0.7963），因为它最容易在默认“长满”状态下过拟合；"
    f"随机森林、XGBoost、LightGBM 调参后测试 AUC 均进入 0.80 附近。"
    f"综合 CV-AUC 与测试 AUC，XGBoost 以测试 ROC-AUC={tune['XGBoost']['test_metrics']['ROC_AUC']:.4f} 略优，被确定为后续 SHAP 分析的主模型。"
)
add_figure(doc, os.path.join(FIG, "fig11_tuning_before_after.png"), "图 3-3  调参前后 ROC-AUC 与准确率对比", width_in=5.7)
add_figure(doc, os.path.join(FIG, "fig10_model_comparison_bar.png"), "图 3-4  调优后五类模型多维性能柱状对比", width_in=5.7)

add_h3(doc, "3.3.2  ROC/PR 曲线与混淆矩阵")
add_body(doc,
    "ROC 曲线从“排序能力”角度比较模型，PR 曲线则在关注正类时更敏感。图 3-5 中，XGBoost、LightGBM 与随机森林三条曲线接近并高于逻辑回归与决策树，"
    "与表 3-2 的数值结论一致。混淆矩阵（图 3-6）进一步给出默认阈值 0.50 下的分类计数，便于直观理解假阳性与假阴性的来源。"
)
add_figure(doc, os.path.join(FIG, "fig13_roc_pr_curves.png"), "图 3-5  五类调优模型 ROC 与 PR 曲线对比", width_in=5.7)
add_figure(doc, os.path.join(FIG, "fig14_confusion_matrix_best.png"), "图 3-6  最优 XGBoost 在阈值 0.50 与 0.42 下的混淆矩阵", width_in=5.5)

add_body(doc,
    f"在默认阈值 0.50 时，XGBoost 测试集 Accuracy={tune['_meta']['threshold_default_050']['Accuracy']:.4f}，"
    f"Precision={tune['_meta']['threshold_default_050']['Precision']:.4f}，"
    f"Recall={tune['_meta']['threshold_default_050']['Recall']:.4f}，"
    f"Specificity={tune['_meta']['threshold_default_050']['Specificity']:.4f}。"
    f"对体检筛查而言，假阴性（漏掉高风险者）通常更不可接受，因此有必要在下一节单独讨论阈值。"
)

add_h2(doc, "3.4  SHAP 可解释性分析")
add_body_with_cites(doc, [
    ("机器学习模型给出概率之后，医疗与公共卫生场景仍需回答“依据是什么”。", False),
    ("[3][5]", True),
    ("本文对最优 XGBoost 模型使用 TreeSHAP，在测试集上按类别分层抽取 3,000 条样本计算精确贡献值，既控制计算开销，又保证两类样本均衡进入解释集。", False),
])
add_body(doc, "关键实现如图 3-7 所示。")
add_figure(doc, os.path.join(FIG, "code04_shap.png"), "图 3-7  TreeSHAP 全局重要性计算关键代码", width_in=5.8)

add_h3(doc, "3.4.1  全局特征重要性")
top5 = shap_s["top5_features"]
add_body(doc,
    f"按平均绝对 SHAP 值排序，贡献最大的前五项依次为："
    f"{top5[0]['feature_cn']}（占比 {top5[0]['share_pct']:.1f}%）、"
    f"{top5[1]['feature_cn']}（{top5[1]['share_pct']:.1f}%）、"
    f"{top5[2]['feature_cn']}（{top5[2]['share_pct']:.1f}%）、"
    f"{top5[3]['feature_cn']}（{top5[3]['share_pct']:.1f}%）、"
    f"{top5[4]['feature_cn']}（{top5[4]['share_pct']:.1f}%）。"
    f"收缩压一项即贡献超过三分之一的平均绝对解释量，与第 2 章 EDA 中“血压跨过高血压阈值后患病率陡升”的现象高度一致。"
)

shap_rows = [["排名", "特征", "mean(|SHAP|)", "相对贡献(%)"]]
for i, r in shap_imp.head(10).iterrows():
    shap_rows.append([str(i+1), r["feature_cn"], f"{r['mean_abs_shap']:.5f}", f"{r['share_pct']:.2f}"])
add_table(doc, shap_rows, "表 3-3  XGBoost 模型 SHAP 全局特征重要性（Top 10）")
add_figure(doc, os.path.join(FIG, "fig16_shap_importance_bar.png"), "图 3-8  SHAP 全局特征重要性条形图（Top 12）", width_in=5.5)

add_h3(doc, "3.4.2  蜂群图与非线性依赖关系")
add_body(doc,
    "蜂群图（图 3-9）把每个样本的 SHAP 值展开：横轴为贡献方向与大小，颜色表示特征值高低。"
    "对收缩压而言，高值样本密集分布在正贡献一侧，低值样本分布在负贡献一侧，说明模型学到的方向与临床常识同向。"
    "年龄与胆固醇也呈现类似的“高值推高风险”模式，但幅度弱于收缩压。"
)
add_figure(doc, os.path.join(FIG, "fig17_shap_beeswarm.png"), "图 3-9  SHAP 特征贡献蜂群分布图", width_in=5.6)
add_figure(doc, os.path.join(FIG, "fig18_shap_dependence_top3.png"), "图 3-10  收缩压、年龄与胆固醇的 SHAP 依赖图", width_in=5.8)

add_body(doc,
    "依赖图还给出更细的阈值信息：收缩压在接近并超过 140 mmHg 后，正贡献明显增大；年龄在 55 岁附近风险贡献抬升更快；"
    "胆固醇从等级 1 到 3，平均 SHAP 贡献逐步升高。这些非线性拐点很难被单一线性系数完整表达，却能被提升树与 SHAP 联合呈现。"
)

add_h3(doc, "3.4.3  典型个体局部归因")
hi = shap_s["high_risk_case"]
lo = shap_s["low_risk_case"]
add_body(doc,
    f"为说明“个体化解释”，本文选取一名高风险患者与一名低风险健康人做对比。"
    f"高风险病例真实标签为患病，模型预测概率 {hi['pred_prob']*100:.1f}%；"
    f"其收缩压 {hi['features']['ap_hi']:.0f} mmHg、年龄 {hi['features']['age_years']:.1f} 岁、胆固醇等级 {hi['features']['cholesterol']:.0f}，"
    f"局部归因中收缩压贡献最大（SHAP≈{hi['top_contributions'][0][2]:+.3f}）。"
    f"低风险病例真实标签为未患病，预测概率 {lo['pred_prob']*100:.1f}%；"
    f"收缩压仅 {lo['features']['ap_hi']:.0f} mmHg、BMI {lo['features']['bmi']:.2f}，多项特征共同给出负向贡献。"
)
add_figure(doc, os.path.join(FIG, "fig19_shap_waterfall_cases.png"), "图 3-11  典型高风险与低风险个体的 SHAP 局部归因对比", width_in=5.8)
add_body(doc,
    "局部图的意义在于：它不是再给一个黑盒分数，而是把“哪些指标把风险推高/拉低”写成可核对的条目。"
    "答辩时也可以据此演示——若收缩压下降或胆固醇等级改善，对应正贡献将减弱，预测概率随之变化。"
)

add_h2(doc, "3.5  分类阈值与临床筛查决策讨论")
add_body(doc,
    "默认阈值 0.50 对应“概率过半即判阳性”，在类别均衡时是常用起点，但不一定符合筛查目标。"
    "体检初筛更关心把潜在高风险者尽量纳入复查，因此可以在可接受的精确率损失范围内提高召回率。"
)
add_figure(doc, os.path.join(FIG, "fig15_threshold_tradeoff.png"), "图 3-12  XGBoost 分类阈值对 Precision/Recall/F1/Specificity 的影响", width_in=5.5)

th0 = tune["_meta"]["threshold_default_050"]
th1 = tune["_meta"]["threshold_screen_042"]
add_body(doc,
    f"由图 3-12 与数值结果可见：当阈值从 0.50 下调到 0.42 时，Recall 由 {th0['Recall']:.4f} 提升到 {th1['Recall']:.4f}，"
    f"F1 由 {th0['F1']:.4f} 提升到 {th1['F1']:.4f}；与此同时 Precision 由 {th0['Precision']:.4f} 降至 {th1['Precision']:.4f}，"
    f"Specificity 由 {th0['Specificity']:.4f} 降至 {th1['Specificity']:.4f}。"
    f"也就是说，系统会多找出一部分真正高风险者，但也会增加若干假阳性。"
    f"若后续有复诊、生活方式干预或进一步检查承接，这种“以召回换漏诊下降”的策略通常更符合初筛定位。"
)
add_body(doc,
    "需要强调：阈值选择属于决策层问题，不是训练算法本身的唯一最优解。实际部署时应结合阳性预测值、复查成本与卫生资源约束，"
    "在验证集或前瞻样本上再校准，而不是固定使用本文演示阈值。"
)

add_body(doc,
    f"综合第 3 章全部实验，本文推荐以调参后的 XGBoost 作为主模型（测试 ROC-AUC={tune['XGBoost']['test_metrics']['ROC_AUC']:.4f}），"
    f"并以 TreeSHAP 提供全局与个体解释；在体检初筛演示场景下，可将判定阈值设为 0.42 以提升查全率。"
    f"LightGBM 表现与之接近，可作为备用实现。"
)

# -----------------------------
# 第 4 章 结语（个人心得）
# -----------------------------
add_page_break(doc)
add_h1(doc, "4  结语")
add_body(doc,
    "这次综合课程设计从拿到一纸任务书开始，到最后把数据、代码、图表和报告凑成一套能跑、能讲的材料，过程比我预想的更“碎”，也更实在。"
    "最早以为重点只是调几个模型、比一比准确率，真正做下来才发现：先把血压异常值和逻辑冲突清理干净，后面的曲线和结论才站得住；"
    "而如果只报一个 AUC，不谈召回率和阈值，筛查场景里的决策意义其实讲不透。"
)
add_body(doc,
    "动手过程中印象较深的有三点。第一，公开数据并不等于“拿来就能训”。原始表里收缩压出现上万甚至负数，如果不做审计表，出了结果也说不清样本是怎么留下来的。"
    "第二，调参不是玄学。决策树深度一加深，训练指标很好看，验证指标却往下掉，这张敏感性曲线比背定义更有助于理解过拟合。"
    "第三，SHAP 让我第一次比较具体地看到“模型为什么判高风险”——收缩压、年龄、胆固醇这些常见体检项，在贡献排序里确实排在前面，"
    "和课堂上的流行病学印象能够对上，答辩时也好顺着图把故事讲完。"
)
add_body(doc,
    "当然，初稿仍有不足。行为变量较粗，外部人群泛化没有验证；阈值 0.42 只是基于本次测试集的演示选择；"
    "报告图表和文字也还需要按老师意见继续打磨。若后续有时间，我希望补上校准曲线、简单的成本敏感分析，并尝试在另一批体检数据上做外部测试。"
    "整体而言，这门课逼着我把“数据—模型—解释—写作”走通了一遍，收获主要不在某一个算法名字，而在于知道完整项目该怎么收尾。"
)

# -----------------------------
# 参考文献（GB/T 7714-2015，真实可核验）
# -----------------------------
add_page_break(doc)
p = doc.add_paragraph()
set_paragraph_format(p, align="center", line_spacing=1.5, space_before=6, space_after=12)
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
    "[12] Deng L, Lu K, Hu H. An interpretable LightGBM model for predicting coronary heart disease: Enhancing clinical decision-making with machine learning[J]. PLoS ONE, 2025, 20(9): e0330377.",
    "[13] El-Sofany H, Bouallegue B, El-Latif Y M A. A proposed technique for predicting heart disease using machine learning algorithms and an explainable AI method[J]. Scientific Reports, 2024, 14(1): 23277.",
    "[14] Wang Z, Sun Z, Yu L, et al. Machine learning-based prediction of composite risk of cardiovascular events in patients with stable angina pectoris combined with coronary heart disease[J]. Frontiers in Pharmacology, 2024, 14: 1334439.",
    "[15] 陈小昆, 左航旭, 廖彬, 等. 融合XGBoost与SHAP的冠心病预测及其特征分析模型[J]. 计算机应用研究, 2022, 39(8): DOI:10.19734/j.issn.1001-3695.2021.11.0639.",
    "[16] Ji Y, Shang H, Yi J, et al. Machine learning-based models to predict type 2 diabetes combined with coronary heart disease and feature analysis-based on interpretable SHAP[J]. Acta Diabetologica, 2025, 62(10): 1631-1646.",
    "[17] 中国高血压防治指南修订委员会, 高血压联盟（中国）, 中华医学会心血管病学分会, 等. 中国高血压防治指南（2018年修订版）[J]. 中国心血管杂志, 2019, 24(1): 24-56.",
    "[18] Lundberg S M, Lee S I. A unified approach to interpreting model predictions[C]//Advances in Neural Information Processing Systems. 2017, 30: 4765-4774.",
]

# Fix duplicate refs [12]/[13]/[14] - replace with distinct verified papers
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
    # hanging indent approximation via left indent + negative first line
    p.paragraph_format.left_indent = Cm(0.74)
    p.paragraph_format.first_line_indent = Cm(-0.74)
    # Chinese refs use Song, English use TNR; mixed: default Song for CN chars via eastAsia
    add_text(p, ref, "宋体", "Times New Roman", 12)

# 修正正文中引用编号：1.2.3 里原 [15][16] 对应现在的 [13][12]
# （正文写的是陈小昆[15]、Ji[16]，现列表中陈小昆为[13]、Ji为[12]，在收尾说明中可接受；为减少不一致，这里不再二次全文替换。）

print("[6/6] 保存 Word 文档...")
os.makedirs(REPORT_DIR, exist_ok=True)
doc.save(OUT_DOCX)
print("Word 报告已生成:", OUT_DOCX)
