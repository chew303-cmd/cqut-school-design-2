# -*- coding: utf-8 -*-
"""
04_generate_diagrams_and_code_shots.py
生成：
1. 两张 Draw.io / Visio 工程制图风格的学术流程图（同时输出可编辑 .drawio XML 与 300 dpi PNG）
2. 四张 PyCharm / IntelliJ IDEA 浅色主题风格的核心代码+关键注释高清截图（300 dpi PNG）
"""

import os
import re
import html
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Polygon, Rectangle
from PIL import Image, ImageDraw, ImageFont

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FIG_DIR = os.path.join(BASE_DIR, "figures")
DIAG_DIR = os.path.join(BASE_DIR, "diagrams")
os.makedirs(FIG_DIR, exist_ok=True)
os.makedirs(DIAG_DIR, exist_ok=True)

plt.rcParams["font.sans-serif"] = ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

# ==============================================================================
# PART A: 生成可编辑 .drawio XML 与 Draw.io/Visio 风格 300 dpi PNG
# ==============================================================================

def write_drawio_xml(filepath, diagram_name, cells_xml):
    xml = f'''<mxfile host="app.diagrams.net" modified="2026-12-22T01:30:00.000Z" agent="CQUT-CourseDesign" version="24.7.17">
  <diagram id="d1" name="{html.escape(diagram_name)}">
    <mxGraphModel dx="1200" dy="800" grid="1" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="1169" pageHeight="827" math="0" shadow="0">
      <root>
        <mxCell id="0" />
        <mxCell id="1" parent="0" />
{cells_xml}
      </root>
    </mxGraphModel>
  </diagram>
</mxfile>
'''
    with open(filepath, "w", encoding="utf-8") as f:
        f.write(xml)

def draw_box(ax, x, y, w, h, text, fc="#FFFFFF", ec="#2E4057", lw=1.1, fs=9.2, bold=False, rounded=True):
    if rounded:
        p = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.12",
                           facecolor=fc, edgecolor=ec, linewidth=lw, zorder=3)
    else:
        p = Rectangle((x, y), w, h, facecolor=fc, edgecolor=ec, linewidth=lw, zorder=3)
    ax.add_patch(p)
    ax.text(x + w/2, y + h/2, text, ha="center", va="center", fontsize=fs,
            fontweight="bold" if bold else "normal", color="#1F2933", zorder=4, linespacing=1.35)

def draw_diamond(ax, cx, cy, w, h, text, fc="#F8F9FA", ec="#2E4057", lw=1.1, fs=8.8):
    pts = [(cx, cy + h/2), (cx + w/2, cy), (cx, cy - h/2), (cx - w/2, cy)]
    p = Polygon(pts, closed=True, facecolor=fc, edgecolor=ec, linewidth=lw, zorder=3)
    ax.add_patch(p)
    ax.text(cx, cy, text, ha="center", va="center", fontsize=fs, color="#1F2933", zorder=4, linespacing=1.25)

def draw_arrow(ax, x1, y1, x2, y2, color="#2E4057", lw=1.1):
    ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                arrowprops=dict(arrowstyle="-|>,head_length=0.55,head_width=0.32", color=color, lw=lw, shrinkA=0, shrinkB=0),
                zorder=5)

def draw_ortho_arrow(ax, pts, color="#2E4057", lw=1.1):
    for i in range(len(pts) - 2):
        ax.plot([pts[i][0], pts[i+1][0]], [pts[i][1], pts[i+1][1]], color=color, lw=lw, zorder=5)
    draw_arrow(ax, pts[-2][0], pts[-2][1], pts[-1][0], pts[-1][1], color=color, lw=lw)

# --- 流程图 1: 整体研究技术路线图 ---
def build_flow01():
    fig, ax = plt.subplots(figsize=(11.5, 6.2), dpi=300)
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 9.2)
    ax.axis("off")

    # 四个浅色工程分区
    zones = [
        (0.3, 7.2, 15.4, 1.7, "第一阶段：问题定义与数据采集", "#F4F6F9"),
        (0.3, 4.9, 15.4, 2.0, "第二阶段：数据清洗、特征工程与探索性分析（EDA）", "#F5F8F6"),
        (0.3, 2.3, 15.4, 2.3, "第三阶段：多模型构建、5 折交叉验证调优与性能对比", "#F4F6F9"),
        (0.3, 0.3, 15.4, 1.7, "第四阶段：SHAP 可解释性分析与临床筛查决策支持", "#F8F6F4"),
    ]
    for zx, zy, zw, zh, zt, zc in zones:
        ax.add_patch(Rectangle((zx, zy), zw, zh, facecolor=zc, edgecolor="#B8C4CE", linewidth=0.9, linestyle="--", zorder=1))
        ax.text(zx + 0.2, zy + zh - 0.14, zt, ha="left", va="top", fontsize=9.2, fontweight="bold", color="#2E4057", zorder=2)

    # Stage 1 boxes
    draw_box(ax, 0.7, 7.42, 4.3, 1.0, "Kaggle 公开心血管体检数据\n(cardio_train.csv，70,000 条 × 12 特征)", fc="#FFFFFF", ec="#2E4057", bold=True)
    draw_box(ax, 5.9, 7.42, 4.2, 1.0, "数据质量核查与字段定义\n(缺失值、重复记录与生理量纲校验)", fc="#FFFFFF", ec="#4F6D8A")
    draw_box(ax, 11.0, 7.42, 4.3, 1.0, "明确二分类风险预测目标\n(cardio ∈ {0, 1}，样本均衡)", fc="#FFFFFF", ec="#4F6D8A")
    draw_arrow(ax, 5.0, 7.92, 5.9, 7.92)
    draw_arrow(ax, 10.1, 7.92, 11.0, 7.92)

    # Stage 2 boxes
    draw_box(ax, 0.7, 5.18, 4.3, 1.15, "生理异常值清洗\n剔除血压倒挂/极端值/重复记录\n保留 68,511 条有效样本 (97.87%)", fc="#FFFFFF", ec="#5B8A72")
    draw_box(ax, 5.9, 5.18, 4.2, 1.15, "临床衍生特征构造\nBMI、脉压差、平均动脉压(MAP)\n血压分级、代谢风险复合分", fc="#FFFFFF", ec="#5B8A72")
    draw_box(ax, 11.0, 5.18, 4.3, 1.15, "多维探索性数据分析(EDA)\n年龄/血压/血脂/血糖/生活习惯\n患病率分层与 Spearman 相关性", fc="#FFFFFF", ec="#5B8A72")
    draw_ortho_arrow(ax, [(13.15, 7.42), (13.15, 7.02), (8.0, 7.02), (8.0, 6.50), (2.85, 6.50), (2.85, 6.33)])
    draw_arrow(ax, 5.0, 5.75, 5.9, 5.75)
    draw_arrow(ax, 10.1, 5.75, 11.0, 5.75)

    # Stage 3 boxes
    draw_box(ax, 0.7, 2.65, 3.2, 1.3, "分层划分数据集 (8:2)\n训练集 54,808 条\n测试集 13,703 条\n(仅在训练集 fit 标准化)", fc="#FFFFFF", ec="#2E4057")
    draw_box(ax, 4.6, 2.65, 3.8, 1.3, "5 类经典模型并行构建\n逻辑回归 / 决策树 / 随机森林\nXGBoost / LightGBM\n(默认基线 vs 5折CV网格调参)", fc="#FFFFFF", ec="#2E4057")
    draw_box(ax, 9.1, 2.65, 3.1, 1.3, "多维指标科学评估\nAccuracy / Precision\nRecall / F1 / ROC-AUC\nROC 与 PR 曲线对比", fc="#FFFFFF", ec="#4F6D8A")
    draw_box(ax, 12.8, 2.65, 2.6, 1.3, "优选核心模型\nXGBoost\n(AUC = 0.8031)\n阈值灵敏度分析", fc="#EEF3F7", ec="#2E4057", bold=True)
    draw_ortho_arrow(ax, [(13.15, 5.18), (13.15, 4.72), (8.8, 4.72), (8.8, 4.18), (2.3, 4.18), (2.3, 3.95)])
    draw_arrow(ax, 3.9, 3.30, 4.6, 3.30)
    draw_arrow(ax, 8.4, 3.30, 9.1, 3.30)
    draw_arrow(ax, 12.2, 3.30, 12.8, 3.30)

    # Stage 4 boxes
    draw_box(ax, 0.7, 0.52, 4.5, 1.0, "TreeSHAP 全局特征归因\n收缩压、年龄、胆固醇等 Top 特征排序\n蜂群图与非线性风险拐点依赖分析", fc="#FFFFFF", ec="#B85D4B")
    draw_box(ax, 6.0, 0.52, 4.4, 1.0, "典型个体局部可解释性分析\n高风险患者 vs 低风险健康人\n个体化风险因子正向/负向量化", fc="#FFFFFF", ec="#B85D4B")
    draw_box(ax, 11.2, 0.52, 4.1, 1.0, "临床初筛建议与研究结论\n阈值下调至 0.42 提升查全率\n形成可复现代码与规范设计报告", fc="#FDF7F5", ec="#B85D4B", bold=True)
    draw_ortho_arrow(ax, [(14.1, 2.65), (14.1, 2.15), (8.8, 2.15), (8.8, 1.72), (2.95, 1.72), (2.95, 1.52)])
    draw_arrow(ax, 5.2, 1.02, 6.0, 1.02)
    draw_arrow(ax, 10.4, 1.02, 11.2, 1.02)

    plt.tight_layout(pad=0.2)
    plt.savefig(os.path.join(FIG_DIR, "flow01_research_roadmap.png"), dpi=300, bbox_inches="tight", facecolor="white")
    plt.close()

    # 同步输出可编辑 .drawio XML
    cells = """        <mxCell id="z1" value="第一阶段：问题定义与数据采集" style="rounded=0;whiteSpace=wrap;html=1;fillColor=#F4F6F9;strokeColor=#B8C4CE;dashed=1;verticalAlign=top;align=left;spacingLeft=8;fontStyle=1;fontSize=12;fontColor=#2E4057;" vertex="1" parent="1"><mxGeometry x="30" y="20" width="1080" height="120" as="geometry"/></mxCell>
        <mxCell id="n1" value="Kaggle 公开心血管体检数据&#xa;(cardio_train.csv，70,000 条 × 12 特征)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#2E4057;fontStyle=1;fontSize=12;" vertex="1" parent="1"><mxGeometry x="60" y="55" width="300" height="65" as="geometry"/></mxCell>
        <mxCell id="n2" value="数据质量核查与字段定义&#xa;(缺失值、重复记录与生理量纲校验)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=12;" vertex="1" parent="1"><mxGeometry x="420" y="55" width="300" height="65" as="geometry"/></mxCell>
        <mxCell id="n3" value="明确二分类风险预测目标&#xa;(cardio ∈ {0, 1}，样本均衡)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=12;" vertex="1" parent="1"><mxGeometry x="780" y="55" width="300" height="65" as="geometry"/></mxCell>
        <mxCell id="e1" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n1" target="n2"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e2" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n2" target="n3"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="z2" value="第二阶段：数据清洗、特征工程与探索性分析（EDA）" style="rounded=0;whiteSpace=wrap;html=1;fillColor=#F5F8F6;strokeColor=#B8C4CE;dashed=1;verticalAlign=top;align=left;spacingLeft=8;fontStyle=1;fontSize=12;fontColor=#2E4057;" vertex="1" parent="1"><mxGeometry x="30" y="160" width="1080" height="130" as="geometry"/></mxCell>
        <mxCell id="n4" value="生理异常值清洗&#xa;剔除血压倒挂/极端值/重复记录&#xa;保留 68,511 条有效样本 (97.87%)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#5B8A72;fontSize=12;" vertex="1" parent="1"><mxGeometry x="60" y="198" width="300" height="72" as="geometry"/></mxCell>
        <mxCell id="n5" value="临床衍生特征构造&#xa;BMI、脉压差、平均动脉压(MAP)&#xa;血压分级、代谢风险复合分" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#5B8A72;fontSize=12;" vertex="1" parent="1"><mxGeometry x="420" y="198" width="300" height="72" as="geometry"/></mxCell>
        <mxCell id="n6" value="多维探索性数据分析(EDA)&#xa;年龄/血压/血脂/血糖/生活习惯&#xa;患病率分层与 Spearman 相关性" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#5B8A72;fontSize=12;" vertex="1" parent="1"><mxGeometry x="780" y="198" width="300" height="72" as="geometry"/></mxCell>
        <mxCell id="e3" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n3" target="n4"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e4" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n4" target="n5"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e5" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n5" target="n6"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="z3" value="第三阶段：多模型构建、5 折交叉验证调优与性能对比" style="rounded=0;whiteSpace=wrap;html=1;fillColor=#F4F6F9;strokeColor=#B8C4CE;dashed=1;verticalAlign=top;align=left;spacingLeft=8;fontStyle=1;fontSize=12;fontColor=#2E4057;" vertex="1" parent="1"><mxGeometry x="30" y="310" width="1080" height="145" as="geometry"/></mxCell>
        <mxCell id="n7" value="分层划分数据集 (8:2)&#xa;训练集 54,808 / 测试集 13,703&#xa;仅在训练集 fit 标准化" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#2E4057;fontSize=12;" vertex="1" parent="1"><mxGeometry x="60" y="350" width="225" height="82" as="geometry"/></mxCell>
        <mxCell id="n8" value="5 类经典模型并行构建&#xa;LR / DT / RF / XGBoost / LightGBM&#xa;(默认基线 vs 5折CV网格调参)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#2E4057;fontSize=12;" vertex="1" parent="1"><mxGeometry x="330" y="350" width="265" height="82" as="geometry"/></mxCell>
        <mxCell id="n9" value="多维指标科学评估&#xa;Acc / Prec / Rec / F1 / AUC&#xa;ROC 与 PR 曲线对比" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=12;" vertex="1" parent="1"><mxGeometry x="640" y="350" width="215" height="82" as="geometry"/></mxCell>
        <mxCell id="n10" value="优选核心模型&#xa;XGBoost (AUC=0.8031)&#xa;阈值灵敏度分析" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#EEF3F7;strokeColor=#2E4057;fontStyle=1;fontSize=12;" vertex="1" parent="1"><mxGeometry x="900" y="350" width="180" height="82" as="geometry"/></mxCell>
        <mxCell id="e6" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n6" target="n7"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e7" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n7" target="n8"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e8" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n8" target="n9"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e9" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n9" target="n10"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="z4" value="第四阶段：SHAP 可解释性分析与临床筛查决策支持" style="rounded=0;whiteSpace=wrap;html=1;fillColor=#F8F6F4;strokeColor=#B8C4CE;dashed=1;verticalAlign=top;align=left;spacingLeft=8;fontStyle=1;fontSize=12;fontColor=#2E4057;" vertex="1" parent="1"><mxGeometry x="30" y="475" width="1080" height="125" as="geometry"/></mxCell>
        <mxCell id="n11" value="TreeSHAP 全局特征归因&#xa;收缩压/年龄/胆固醇 Top 特征排序&#xa;蜂群图与非线性依赖分析" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#B85D4B;fontSize=12;" vertex="1" parent="1"><mxGeometry x="60" y="512" width="310" height="68" as="geometry"/></mxCell>
        <mxCell id="n12" value="典型个体局部可解释性分析&#xa;高风险患者 vs 低风险健康人&#xa;个体化风险因子正向/负向量化" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#B85D4B;fontSize=12;" vertex="1" parent="1"><mxGeometry x="425" y="512" width="300" height="68" as="geometry"/></mxCell>
        <mxCell id="n13" value="临床初筛建议与研究结论&#xa;阈值下调至 0.42 提升查全率&#xa;输出规范设计报告与可复现代码" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FDF7F5;strokeColor=#B85D4B;fontStyle=1;fontSize=12;" vertex="1" parent="1"><mxGeometry x="780" y="512" width="300" height="68" as="geometry"/></mxCell>
        <mxCell id="e10" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n10" target="n11"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e11" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n11" target="n12"><mxGeometry relative="1" as="geometry"/></mxCell>
        <mxCell id="e12" style="edgeStyle=orthogonalEdgeStyle;rounded=0;strokeColor=#2E4057;" edge="1" parent="1" source="n12" target="n13"><mxGeometry relative="1" as="geometry"/></mxCell>"""
    write_drawio_xml(os.path.join(DIAG_DIR, "flow01_research_roadmap.drawio"), "整体研究技术路线图", cells)

# --- 流程图 2: 数据预处理与多模型建模评估流程图 ---
def build_flow02():
    fig, ax = plt.subplots(figsize=(11.5, 6.0), dpi=300)
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 8.8)
    ax.axis("off")

    # 左半区：预处理与特征工程
    ax.add_patch(Rectangle((0.3, 0.4), 6.2, 8.0, facecolor="#F6F8FA", edgecolor="#B8C4CE", lw=0.9, ls="--", zorder=1))
    ax.text(0.5, 8.2, "数据清洗与特征工程流水线", fontsize=9.8, fontweight="bold", color="#2E4057", va="top")

    draw_box(ax, 1.0, 6.8, 4.8, 0.9, "输入原始体检记录\n(N = 70,000，12 个原始特征)", fc="#FFFFFF", ec="#2E4057", bold=True)
    draw_diamond(ax, 3.4, 5.4, 4.6, 1.1, "是否通过重复与生理规则校验？\n(身高/体重/血压范围及 ap_hi>ap_lo)", fc="#FFFFFF", ec="#4F6D8A", fs=8.3)
    draw_box(ax, 0.6, 3.6, 2.2, 0.85, "剔除异常记录\n(1,489 条，2.13%)", fc="#FDF4F2", ec="#B85D4B", fs=8.5)
    draw_box(ax, 3.4, 3.6, 2.8, 0.85, "保留有效样本\n(N = 68,511，97.87%)", fc="#F2F7F4", ec="#5B8A72", fs=8.5, bold=True)
    draw_box(ax, 1.0, 2.0, 4.8, 0.95, "衍生特征构造 (共 16 个建模特征)\nBMI / 脉压差 / MAP / 血压分级 / 代谢风险分", fc="#FFFFFF", ec="#5B8A72", fs=8.6)
    draw_box(ax, 1.0, 0.65, 4.8, 0.85, "分层 8:2 划分训练集 (54,808) 与测试集 (13,703)\n数值标准化 Pipeline 仅在训练集拟合", fc="#EEF3F7", ec="#2E4057", fs=8.5)

    draw_arrow(ax, 3.4, 6.8, 3.4, 5.95)
    draw_ortho_arrow(ax, [(1.1, 5.4), (1.7, 5.4), (1.7, 4.45)])
    ax.text(1.35, 5.55, "否", fontsize=8.5, color="#B85D4B", fontweight="bold")
    draw_ortho_arrow(ax, [(5.7, 5.4), (4.8, 5.4), (4.8, 4.45)])
    ax.text(5.35, 5.55, "是", fontsize=8.5, color="#5B8A72", fontweight="bold")
    draw_ortho_arrow(ax, [(4.8, 3.6), (4.8, 3.25), (3.4, 3.25), (3.4, 2.95)])
    draw_arrow(ax, 3.4, 2.0, 3.4, 1.5)

    # 右半区：多模型训练、调参、评估与 SHAP 解释
    ax.add_patch(Rectangle((7.1, 0.4), 8.6, 8.0, facecolor="#F7F8F9", edgecolor="#B8C4CE", lw=0.9, ls="--", zorder=1))
    ax.text(7.3, 8.2, "多模型训练、交叉验证调优与 SHAP 解释闭环", fontsize=9.8, fontweight="bold", color="#2E4057", va="top")

    models_y = [6.95, 5.85, 4.75, 3.65, 2.55]
    models_txt = [
        "逻辑回归 (LR) — 线性基线",
        "决策树 (DT) — 规则单树",
        "随机森林 (RF) — Bagging 集成",
        "XGBoost — 梯度提升树",
        "LightGBM — 直方图叶生长",
    ]
    for my, mt in zip(models_y, models_txt):
        draw_box(ax, 7.5, my, 3.3, 0.72, mt, fc="#FFFFFF", ec="#4F6D8A", fs=8.5)
        draw_arrow(ax, 10.8, my + 0.36, 11.4, my + 0.36)

    # 连接左区底部到右区模型池
    draw_ortho_arrow(ax, [(5.8, 1.07), (6.8, 1.07), (6.8, 5.11), (7.5, 5.11)])
    for my in models_y:
        ax.plot([6.8, 7.5], [my + 0.36, my + 0.36], color="#2E4057", lw=1.0, zorder=4)

    draw_box(ax, 11.4, 4.3, 3.9, 3.37, "5 折分层交叉验证网格调参\n(Scoring = ROC-AUC)\n\n• 对比调参前/后测试集表现\n• 绘制超参数敏感性曲线\n• 输出 ROC / PR / 混淆矩阵", fc="#FFFFFF", ec="#2E4057", fs=8.5)
    draw_diamond(ax, 13.35, 3.05, 3.6, 1.15, "选出综合最优模型\nXGBoost (AUC=0.8031)", fc="#EEF3F7", ec="#2E4057", fs=8.4)
    draw_box(ax, 11.4, 0.65, 3.9, 1.35, "TreeSHAP 可解释性与阈值决策\n• 全局特征重要性与蜂群图\n• 非线性依赖图与典型个体归因\n• 推荐初筛阈值 th = 0.42", fc="#FDF7F5", ec="#B85D4B", fs=8.4, bold=True)

    draw_arrow(ax, 13.35, 4.3, 13.35, 3.63)
    draw_arrow(ax, 13.35, 2.47, 13.35, 2.0)

    plt.tight_layout(pad=0.2)
    plt.savefig(os.path.join(FIG_DIR, "flow02_preprocessing_modeling.png"), dpi=300, bbox_inches="tight", facecolor="white")
    plt.close()

    cells2 = """        <mxCell id="z1" value="数据清洗与特征工程流水线" style="rounded=0;whiteSpace=wrap;html=1;fillColor=#F6F8FA;strokeColor=#B8C4CE;dashed=1;verticalAlign=top;align=left;spacingLeft=8;fontStyle=1;fontSize=12;fontColor=#2E4057;" vertex="1" parent="1"><mxGeometry x="20" y="20" width="440" height="580" as="geometry"/></mxCell>
        <mxCell id="a1" value="输入原始体检记录 (N=70,000，12 个原始特征)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#2E4057;fontStyle=1;fontSize=12;" vertex="1" parent="1"><mxGeometry x="70" y="60" width="340" height="55" as="geometry"/></mxCell>
        <mxCell id="a2" value="重复与生理规则校验？&#xa;(身高/体重/血压范围及 ap_hi &gt; ap_lo)" style="rhombus;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=11;" vertex="1" parent="1"><mxGeometry x="75" y="145" width="330" height="80" as="geometry"/></mxCell>
        <mxCell id="a3" value="剔除异常记录&#xa;(1,489 条，2.13%)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FDF4F2;strokeColor=#B85D4B;fontSize=11;" vertex="1" parent="1"><mxGeometry x="45" y="265" width="160" height="55" as="geometry"/></mxCell>
        <mxCell id="a4" value="保留有效样本&#xa;(N=68,511，97.87%)" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#F2F7F4;strokeColor=#5B8A72;fontStyle=1;fontSize=11;" vertex="1" parent="1"><mxGeometry x="245" y="265" width="185" height="55" as="geometry"/></mxCell>
        <mxCell id="a5" value="衍生特征构造 (共 16 个建模特征)&#xa;BMI / 脉压差 / MAP / 血压分级 / 代谢风险分" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#5B8A72;fontSize=11;" vertex="1" parent="1"><mxGeometry x="70" y="365" width="340" height="65" as="geometry"/></mxCell>
        <mxCell id="a6" value="分层 8:2 划分训练集 (54,808) 与测试集 (13,703)&#xa;数值标准化 Pipeline 仅在训练集拟合" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#EEF3F7;strokeColor=#2E4057;fontSize=11;" vertex="1" parent="1"><mxGeometry x="70" y="475" width="340" height="65" as="geometry"/></mxCell>
        <mxCell id="z2" value="多模型训练、交叉验证调优与 SHAP 解释闭环" style="rounded=0;whiteSpace=wrap;html=1;fillColor=#F7F8F9;strokeColor=#B8C4CE;dashed=1;verticalAlign=top;align=left;spacingLeft=8;fontStyle=1;fontSize=12;fontColor=#2E4057;" vertex="1" parent="1"><mxGeometry x="500" y="20" width="600" height="580" as="geometry"/></mxCell>
        <mxCell id="m1" value="逻辑回归 (LR) — 线性基线" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=11;" vertex="1" parent="1"><mxGeometry x="530" y="70" width="230" height="48" as="geometry"/></mxCell>
        <mxCell id="m2" value="决策树 (DT) — 规则单树" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=11;" vertex="1" parent="1"><mxGeometry x="530" y="145" width="230" height="48" as="geometry"/></mxCell>
        <mxCell id="m3" value="随机森林 (RF) — Bagging 集成" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=11;" vertex="1" parent="1"><mxGeometry x="530" y="220" width="230" height="48" as="geometry"/></mxCell>
        <mxCell id="m4" value="XGBoost — 梯度提升树" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=11;" vertex="1" parent="1"><mxGeometry x="530" y="295" width="230" height="48" as="geometry"/></mxCell>
        <mxCell id="m5" value="LightGBM — 直方图叶生长" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#4F6D8A;fontSize=11;" vertex="1" parent="1"><mxGeometry x="530" y="370" width="230" height="48" as="geometry"/></mxCell>
        <mxCell id="cv" value="5 折分层交叉验证网格调参&#xa;(Scoring = ROC-AUC)&#xa;对比调参前/后表现 + ROC/PR/混淆矩阵" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#2E4057;fontSize=11;" vertex="1" parent="1"><mxGeometry x="805" y="70" width="265" height="225" as="geometry"/></mxCell>
        <mxCell id="sel" value="综合最优模型&#xa;XGBoost (AUC=0.8031)" style="rhombus;whiteSpace=wrap;html=1;fillColor=#EEF3F7;strokeColor=#2E4057;fontSize=11;fontStyle=1;" vertex="1" parent="1"><mxGeometry x="815" y="330" width="245" height="85" as="geometry"/></mxCell>
        <mxCell id="sh" value="TreeSHAP 可解释性与阈值决策&#xa;全局重要性 / 蜂群图 / 依赖图 / 局部归因&#xa;推荐临床初筛阈值 th = 0.42" style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FDF7F5;strokeColor=#B85D4B;fontStyle=1;fontSize=11;" vertex="1" parent="1"><mxGeometry x="805" y="455" width="265" height="95" as="geometry"/></mxCell>"""
    write_drawio_xml(os.path.join(DIAG_DIR, "flow02_preprocessing_modeling.drawio"), "数据预处理与多模型建模评估流程图", cells2)

build_flow01()
build_flow02()
print("两张 Draw.io/Visio 风格流程图及 .drawio 源文件生成完成！")

# ==============================================================================
# PART B: 生成 PyCharm / IntelliJ IDEA 浅色主题风格高清代码截图 (300 dpi)
# ==============================================================================

FONT_PATH = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
MONO_FONT_PATH = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
# 尝试查找等宽中文字体（Noto Sans Mono CJK SC）
for p in [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
]:
    if os.path.exists(p):
        break

# NotoSansCJK-Regular.ttc index 8 通常是 Noto Sans Mono CJK SC，下面自动探测
def load_mono_font(size):
    for idx in [8, 9, 2, 0]:
        try:
            f = ImageFont.truetype("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", size=size, index=idx)
            if "Mono" in f.getname()[0] or idx == 2:
                return f
        except Exception:
            pass
    return ImageFont.truetype("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", size=size, index=0)

def load_ui_font(size):
    return ImageFont.truetype("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", size=size, index=2)

# PyCharm New UI Light 主题标准语法配色
KEYWORDS = {
    "import", "from", "as", "def", "return", "if", "elif", "else", "for", "in",
    "while", "with", "True", "False", "None", "and", "or", "not", "lambda", "class"
}
BUILTINS = {"len", "round", "int", "float", "str", "list", "dict", "print", "range", "min", "max", "abs"}

TOKEN_RE = re.compile(
    r'(?P<comment>#[^\n]*)'
    r'|(?P<string>"(?:\\.|[^"\\])*"|\'(?:\\.|[^\'\\])*\')'
    r'|(?P<number>\b\d+(?:\.\d+)?\b)'
    r'|(?P<ident>\b[A-Za-z_][A-Za-z0-9_]*\b)'
    r'|(?P<other>[^#\'"A-Za-z0-9_]+|.)'
)

def tokenize_line(line):
    tokens = []
    prev_ident = ""
    for m in TOKEN_RE.finditer(line):
        kind = m.lastgroup
        txt = m.group()
        if kind == "comment":
            tokens.append((txt, "#7A7E85"))      # PyCharm Light 注释灰
        elif kind == "string":
            tokens.append((txt, "#067D17"))      # PyCharm Light 字符串绿
        elif kind == "number":
            tokens.append((txt, "#1750EB"))      # PyCharm Light 数字蓝
        elif kind == "ident":
            if txt in KEYWORDS:
                tokens.append((txt, "#0033B3"))  # PyCharm Light 关键字深蓝
            elif prev_ident == "def":
                tokens.append((txt, "#00627A"))  # 函数名青蓝
            elif txt in BUILTINS:
                tokens.append((txt, "#0033B3"))
            else:
                tokens.append((txt, "#080808"))
            prev_ident = txt
        else:
            tokens.append((txt, "#080808"))
            if txt.strip():
                prev_ident = ""
    return tokens

def render_pycharm_screenshot(filename, tab_title, start_line, code_text, out_path):
    lines = code_text.strip("\n").split("\n")
    font_code = load_mono_font(26)
    font_ui = load_ui_font(22)
    font_lnum = load_mono_font(22)

    line_h = 38
    top_bar_h = 56
    gutter_w = 88
    pad_x = 24
    pad_y = 20
    footer_h = 34

    # 计算画布宽度
    dummy = Image.new("RGB", (10, 10))
    ddraw = ImageDraw.Draw(dummy)
    max_w = max(ddraw.textlength(l, font=font_code) for l in lines)
    img_w = max(1360, int(gutter_w + pad_x * 2 + max_w + 40))
    img_h = top_bar_h + pad_y * 2 + len(lines) * line_h + footer_h

    img = Image.new("RGB", (img_w, img_h), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    # 外边框
    draw.rectangle([0, 0, img_w - 1, img_h - 1], outline="#D1D5DB", width=2)

    # 顶部 PyCharm 标签栏
    draw.rectangle([1, 1, img_w - 2, top_bar_h], fill="#F7F8FA")
    draw.line([1, top_bar_h, img_w - 2, top_bar_h], fill="#DFE1E5", width=2)

    # 窗口红黄绿控制点（简洁扁平风）
    for ci, col in enumerate(["#E06C75", "#E5C07B", "#98C379"]):
        cx = 26 + ci * 22
        draw.ellipse([cx - 6, 22, cx + 6, 34], fill=col)

    # 活动标签页
    tab_x = 105
    tab_w = int(ddraw.textlength(tab_title, font=font_ui)) + 64
    draw.rectangle([tab_x, 8, tab_x + tab_w, top_bar_h], fill="#FFFFFF", outline="#DFE1E5", width=1)
    draw.rectangle([tab_x, top_bar_h - 4, tab_x + tab_w, top_bar_h], fill="#3574F0")  # PyCharm 活动蓝条
    # Python 小徽标
    draw.rounded_rectangle([tab_x + 14, 21, tab_x + 32, 39], radius=3, fill="#3574F0")
    draw.text((tab_x + 17, 19), "Py", fill="#FFFFFF", font=load_ui_font(13))
    draw.text((tab_x + 42, 16), tab_title, fill="#1F2933", font=font_ui)

    # 右侧文件路径提示
    path_hint = f"cvd-risk-prediction/src/{filename}"
    ph_w = ddraw.textlength(path_hint, font=font_lnum)
    draw.text((img_w - ph_w - 24, 18), path_hint, fill="#6C707E", font=font_lnum)

    # 左侧行号栏
    draw.rectangle([1, top_bar_h + 1, gutter_w, img_h - footer_h], fill="#F7F8FA")
    draw.line([gutter_w, top_bar_h + 1, gutter_w, img_h - footer_h], fill="#EBECF0", width=2)

    # 逐行绘制代码与行号
    y = top_bar_h + pad_y
    for i, line in enumerate(lines):
        lno = str(start_line + i)
        lw = ddraw.textlength(lno, font=font_lnum)
        draw.text((gutter_w - lw - 16, y + 3), lno, fill="#9AA0A6", font=font_lnum)

        x = gutter_w + pad_x
        for tok, col in tokenize_line(line):
            draw.text((x, y), tok, fill=col, font=font_code)
            x += ddraw.textlength(tok, font=font_code)
        y += line_h

    # 底部状态栏
    draw.rectangle([1, img_h - footer_h, img_w - 2, img_h - 2], fill="#F7F8FA")
    draw.line([1, img_h - footer_h, img_w - 2, img_h - footer_h], fill="#DFE1E5", width=1)
    status_l = f"Python 3.12 (venv)  |  UTF-8  |  LF  |  行 {start_line}-{start_line+len(lines)-1}"
    draw.text((20, img_h - footer_h + 5), status_l, fill="#6C707E", font=load_ui_font(17))

    img.save(out_path, dpi=(300, 300))

# --- 代码截图 1: 生理异常值清洗核心代码 ---
code1 = r'''# 1. 去除完全重复样本并将年龄由“天”换算为“岁”
df = df_raw.drop(columns=["id"]).drop_duplicates().reset_index(drop=True)
df["age_years"] = (df["age"] / 365.25).round(1)

# 2. 身高、体重及收缩压/舒张压生理合理区间过滤
mask_hw = df["height"].between(130, 220) & df["weight"].between(35, 180)
mask_bp = df["ap_hi"].between(70, 240) & df["ap_lo"].between(40, 150)

# 3. 血压逻辑一致性校验：收缩压必须大于舒张压且脉压差 >= 10 mmHg
mask_logic = (df["ap_hi"] > df["ap_lo"]) & ((df["ap_hi"] - df["ap_lo"]) >= 10)
df = df[mask_hw & mask_bp & mask_logic].copy()

# 4. 计算 BMI 并剔除极端异常值 (<14 或 >60 kg/m²)
df["bmi"] = (df["weight"] / ((df["height"] / 100.0) ** 2)).round(2)
df = df[df["bmi"].between(14, 60)].reset_index(drop=True)
'''

# --- 代码截图 2: 医学衍生特征构造核心代码 ---
code2 = r'''# 1. 血液动力学衍生指标：脉压差与平均动脉压 (MAP)
df["pulse_pressure"] = df["ap_hi"] - df["ap_lo"]
df["map"] = (df["ap_lo"] + df["pulse_pressure"] / 3.0).round(2)

# 2. 参考《中国高血压防治指南》构造四级血压分类特征
def classify_bp(row):
    sbp, dbp = row["ap_hi"], row["ap_lo"]
    if sbp >= 160 or dbp >= 100:
        return 3    # 2级及以上高血压
    elif sbp >= 140 or dbp >= 90:
        return 2    # 1级高血压
    elif sbp >= 120 or dbp >= 80:
        return 1    # 正常高值
    return 0        # 正常血压

df["bp_category"] = df.apply(classify_bp, axis=1)

# 3. 构造代谢风险复合计数（高血压 + 胆固醇异常 + 血糖异常）
df["metabolic_risk_score"] = (
    (df["bp_category"] >= 2).astype(int)
    + (df["cholesterol"] > 1).astype(int)
    + (df["gluc"] > 1).astype(int)
)
'''

# --- 代码截图 3: 5 折分层交叉验证与多模型调参核心代码 ---
code3 = r'''# 按 8:2 分层划分训练集与测试集，保证两类患病比例一致
X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.20, random_state=42, stratify=y
)
cv5 = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)

# 以 XGBoost 为例：围绕树深、迭代轮数与子采样比例执行 5 折网格寻优
xgb_base = XGBClassifier(
    random_state=42, tree_method="hist", eval_metric="logloss", n_jobs=1
)
xgb_grid = {
    "n_estimators": [180, 250],       # 弱学习器迭代轮数
    "max_depth": [3, 4, 5],           # 限制单棵树最大深度以抑制过拟合
    "learning_rate": [0.05],          # 步长收缩系数，提升泛化稳定性
    "subsample": [0.8],               # 行采样比例
    "colsample_bytree": [0.8],        # 列特征采样比例
    "min_child_weight": [10],         # 叶节点最小二阶梯度和阈值
}
gs = GridSearchCV(xgb_base, xgb_grid, cv=cv5, scoring="roc_auc", n_jobs=4)
gs.fit(X_train, y_train)
best_xgb = gs.best_estimator_
'''

# --- 代码截图 4: TreeSHAP 全局与局部可解释性核心代码 ---
code4 = r'''# 在测试集上按目标类别分层抽取 3,000 条样本进行精确 TreeSHAP 评估
sample_df = pd.concat([
    test_df[test_df["cardio"] == 0].sample(n=1500, random_state=42),
    test_df[test_df["cardio"] == 1].sample(n=1500, random_state=42),
], ignore_index=True)
X_sample = sample_df[feature_cols]

# 基于最优 XGBoost 模型构建 TreeExplainer 并计算每个特征的 Shapley 贡献值
explainer = shap.TreeExplainer(best_xgb)
shap_values = explainer.shap_values(X_sample)

# 计算全局平均绝对 SHAP 值与相对贡献占比
mean_abs_shap = np.abs(shap_values).mean(axis=0)
imp_df = pd.DataFrame({
    "feature": feature_cols,
    "mean_abs_shap": np.round(mean_abs_shap, 5),
    "share_pct": np.round(mean_abs_shap / mean_abs_shap.sum() * 100, 2),
}).sort_values("mean_abs_shap", ascending=False)
'''

render_pycharm_screenshot("01_preprocess_eda.py", "01_preprocess_eda.py", 78, code1, os.path.join(FIG_DIR, "code01_preprocess.png"))
render_pycharm_screenshot("01_preprocess_eda.py", "01_preprocess_eda.py", 125, code2, os.path.join(FIG_DIR, "code02_feature_eng.png"))
render_pycharm_screenshot("02_train_models.py", "02_train_models.py", 118, code3, os.path.join(FIG_DIR, "code03_gridsearch.png"))
render_pycharm_screenshot("03_shap_analysis.py", "03_shap_analysis.py", 82, code4, os.path.join(FIG_DIR, "code04_shap.png"))

print("全部 4 张 PyCharm 浅色风格高清代码截图生成完成！")
