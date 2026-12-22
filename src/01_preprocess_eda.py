# -*- coding: utf-8 -*-
"""
01_preprocess_eda.py
重庆理工大学《综合课程设计II》——基于多维体检数据的心血管疾病风险预测与可解释性分析
阶段一：数据读取、生理异常值清洗、衍生特征构造与探索性数据分析（EDA）
"""

import json
import os
import warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

warnings.filterwarnings("ignore")

# -----------------------------
# 1. 路径与全局绘图风格配置
# -----------------------------
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RAW_PATH = os.path.join(BASE_DIR, "data", "raw", "cardio_train.csv")
PROCESSED_PATH = os.path.join(BASE_DIR, "data", "processed", "cardio_cleaned.csv")
FIG_DIR = os.path.join(BASE_DIR, "figures")
RES_DIR = os.path.join(BASE_DIR, "results")

os.makedirs(os.path.dirname(PROCESSED_PATH), exist_ok=True)
os.makedirs(FIG_DIR, exist_ok=True)
os.makedirs(RES_DIR, exist_ok=True)

# 医疗科研蓝绿统一配色体系
PALETTE = {
    "deep_blue": "#2E4057",   # 深石板蓝
    "lake_blue": "#4F6D8A",   # 钢蓝
    "teal": "#5B8A72",        # 灰青
    "mint": "#8FB2A1",        # 淡灰青
    "orange": "#C28D4E",      # 暖赭
    "coral": "#B85D4B",       # 砖红/陶土
    "gray": "#7D8590",        # 中性暖灰
    "light_gray": "#DCE2E8",  # 极淡辅助灰
    "bg": "#FFFFFF",
}

def setup_plot_style():
    """配置中文字体与清爽科研绘图风格"""
    plt.rcParams["font.sans-serif"] = [
        "Noto Sans CJK SC", "Noto Serif CJK SC", "WenQuanYi Zen Hei", "SimHei", "DejaVu Sans"
    ]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.dpi"] = 300
    plt.rcParams["savefig.dpi"] = 300
    plt.rcParams["axes.edgecolor"] = "#5A6570"
    plt.rcParams["axes.linewidth"] = 0.75
    plt.rcParams["axes.spines.top"] = False
    plt.rcParams["axes.spines.right"] = False
    plt.rcParams["grid.color"] = "#EAECEF"
    plt.rcParams["grid.linestyle"] = "--"
    plt.rcParams["grid.linewidth"] = 0.55
    plt.rcParams["axes.facecolor"] = "#FFFFFF"
    plt.rcParams["figure.facecolor"] = "#FFFFFF"

setup_plot_style()

# -----------------------------
# 2. 读取原始数据与清洗审计
# -----------------------------
print("[1/4] 读取原始数据集...")
df_raw = pd.read_csv(RAW_PATH, sep=";")
n_raw = len(df_raw)
print(f"原始数据维度: {df_raw.shape}, 缺失值总数: {int(df_raw.isnull().sum().sum())}")

# 保存清洗前原始描述统计
raw_stats = df_raw.drop(columns=["id"]).describe().T[["count", "mean", "std", "min", "25%", "50%", "75%", "max"]]

audit_steps = [
    {"步骤": "原始数据读取", "剔除样本数": 0, "剩余样本数": n_raw, "保留比例(%)": 100.0}
]

df = df_raw.drop(columns=["id"]).copy()

# 步骤1：去除完全重复样本
n_before = len(df)
df = df.drop_duplicates().reset_index(drop=True)
audit_steps.append({
    "步骤": "去除完全重复记录",
    "剔除样本数": n_before - len(df),
    "剩余样本数": len(df),
    "保留比例(%)": round(len(df) / n_raw * 100, 2)
})

# 步骤2：将年龄由天转换为岁
df["age_years"] = (df["age"] / 365.25).round(1)

# 步骤3：身高与体重生理合理性过滤（成人常规生理范围）
n_before = len(df)
mask_hw = (df["height"].between(130, 220)) & (df["weight"].between(35, 180))
df = df[mask_hw].copy()
audit_steps.append({
    "步骤": "身高(130-220cm)与体重(35-180kg)异常过滤",
    "剔除样本数": n_before - len(df),
    "剩余样本数": len(df),
    "保留比例(%)": round(len(df) / n_raw * 100, 2)
})

# 步骤4：收缩压与舒张压数值范围过滤
n_before = len(df)
mask_bp_range = (df["ap_hi"].between(70, 240)) & (df["ap_lo"].between(40, 150))
df = df[mask_bp_range].copy()
audit_steps.append({
    "步骤": "收缩压(70-240mmHg)与舒张压(40-150mmHg)范围过滤",
    "剔除样本数": n_before - len(df),
    "剩余样本数": len(df),
    "保留比例(%)": round(len(df) / n_raw * 100, 2)
})

# 步骤5：血压逻辑一致性过滤（收缩压必须高于舒张压且脉压差>=10mmHg）
n_before = len(df)
mask_bp_logic = (df["ap_hi"] > df["ap_lo"]) & ((df["ap_hi"] - df["ap_lo"]) >= 10)
df = df[mask_bp_logic].copy()
audit_steps.append({
    "步骤": "血压逻辑一致性过滤(ap_hi > ap_lo 且脉压差>=10)",
    "剔除样本数": n_before - len(df),
    "剩余样本数": len(df),
    "保留比例(%)": round(len(df) / n_raw * 100, 2)
})

# 步骤6：构造 BMI 并过滤极端 BMI (<14 或 >60)
df["bmi"] = (df["weight"] / ((df["height"] / 100.0) ** 2)).round(2)
n_before = len(df)
df = df[df["bmi"].between(14, 60)].copy().reset_index(drop=True)
audit_steps.append({
    "步骤": "极端BMI(<14或>60 kg/m²)过滤",
    "剔除样本数": n_before - len(df),
    "剩余样本数": len(df),
    "保留比例(%)": round(len(df) / n_raw * 100, 2)
})

audit_df = pd.DataFrame(audit_steps)
audit_df.to_csv(os.path.join(RES_DIR, "cleaning_summary.csv"), index=False, encoding="utf-8-sig")
print("\n数据清洗审计表:")
print(audit_df.to_string(index=False))

# -----------------------------
# 3. 医学衍生特征工程
# -----------------------------
print("\n[2/4] 构造临床衍生特征...")
# 脉压差 (Pulse Pressure)
df["pulse_pressure"] = df["ap_hi"] - df["ap_lo"]
# 平均动脉压 (Mean Arterial Pressure)
df["map"] = (df["ap_lo"] + df["pulse_pressure"] / 3.0).round(2)

# 血压分级（参考《中国高血压防治指南》标准：0正常, 1正常高值, 2一级高血压, 3二级及以上高血压）
def classify_bp(row):
    sbp, dbp = row["ap_hi"], row["ap_lo"]
    if sbp >= 160 or dbp >= 100:
        return 3
    elif sbp >= 140 or dbp >= 90:
        return 2
    elif sbp >= 120 or dbp >= 80:
        return 1
    else:
        return 0

df["bp_category"] = df.apply(classify_bp, axis=1)

# 中国成人 BMI 分级（0偏瘦<18.5, 1正常18.5-24, 2超重24-28, 3肥胖>=28）
def classify_bmi(val):
    if val < 18.5:
        return 0
    elif val < 24.0:
        return 1
    elif val < 28.0:
        return 2
    else:
        return 3

df["bmi_category"] = df["bmi"].apply(classify_bmi)

# 年龄分段
df["age_group"] = pd.cut(
    df["age_years"],
    bins=[0, 45, 50, 55, 60, 100],
    labels=["<45岁", "45-49岁", "50-54岁", "55-59岁", "≥60岁"],
    right=False
)

# 性别重新编码为易读的二元特征 male (原始数据中 1=女性, 2=男性，通过身高均值可二次核验)
mean_h_by_g = df.groupby("gender")["height"].mean().to_dict()
print(f"性别编码身高核验: gender=1均值={mean_h_by_g[1]:.2f}cm(女性), gender=2均值={mean_h_by_g[2]:.2f}cm(男性)")
df["is_male"] = (df["gender"] == 2).astype(int)

# 代谢风险复合计数（高血压>=2级 + 胆固醇异常 + 血糖异常）
df["metabolic_risk_score"] = (
    (df["bp_category"] >= 2).astype(int)
    + (df["cholesterol"] > 1).astype(int)
    + (df["gluc"] > 1).astype(int)
)

# 保存清洗与特征工程后的数据集
df.to_csv(PROCESSED_PATH, index=False, encoding="utf-8-sig")
print(f"清洗后数据已保存: {PROCESSED_PATH}, 维度: {df.shape}")

# 保存清洗前后统计对比
clean_stats = df[["age_years", "height", "weight", "ap_hi", "ap_lo", "bmi", "pulse_pressure", "map", "cholesterol", "gluc", "cardio"]].describe().T[["count", "mean", "std", "min", "25%", "50%", "75%", "max"]]
raw_stats.to_csv(os.path.join(RES_DIR, "stats_raw.csv"), encoding="utf-8-sig")
clean_stats.to_csv(os.path.join(RES_DIR, "stats_cleaned.csv"), encoding="utf-8-sig")

# -----------------------------
# 4. 探索性数据分析（EDA）与 9 张高清中文图表
# -----------------------------
print("\n[3/4] 绘制 EDA 高清图表 (300 dpi)...")

# --- 图 1: 目标变量分布与按性别患病率对比 ---
fig, axes = plt.subplots(1, 2, figsize=(11, 4.4))
counts = df["cardio"].value_counts().sort_index()
labels_t = ["未患病 (cardio=0)", "患病 (cardio=1)"]
bars = axes[0].bar(labels_t, counts.values, color=[PALETTE["teal"], PALETTE["coral"]], width=0.52, edgecolor="white")
axes[0].set_title("(a) 清洗后样本类别分布", fontsize=12, fontweight="bold", pad=10)
axes[0].set_ylabel("样本量（人）", fontsize=10.5)
axes[0].set_ylim(0, max(counts.values) * 1.18)
axes[0].grid(axis="y")
for bar, val in zip(bars, counts.values):
    pct = val / len(df) * 100
    axes[0].text(bar.get_x() + bar.get_width()/2, val + 600, f"{val:,}\n({pct:.2f}%)",
                 ha="center", va="bottom", fontsize=10, fontweight="bold", color="#2C3E50")

g_stats = df.groupby("is_male")["cardio"].agg(["count", "mean"]).reset_index()
g_labels = ["女性 (gender=1)", "男性 (gender=2)"]
bars2 = axes[1].bar(g_labels, g_stats["mean"] * 100, color=[PALETTE["lake_blue"], PALETTE["deep_blue"]], width=0.52, edgecolor="white")
axes[1].set_title("(b) 不同性别人群心血管疾病患病率对比", fontsize=12, fontweight="bold", pad=10)
axes[1].set_ylabel("患病率（%）", fontsize=10.5)
axes[1].set_ylim(0, 65)
axes[1].grid(axis="y")
for bar, (_, row) in zip(bars2, g_stats.iterrows()):
    axes[1].text(bar.get_x() + bar.get_width()/2, row["mean"]*100 + 1.2,
                 f"{row['mean']*100:.2f}%\n(n={int(row['count']):,})",
                 ha="center", va="bottom", fontsize=10, fontweight="bold", color="#2C3E50")
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig01_target_and_gender.png"), bbox_inches="tight")
plt.close()

# --- 图 2: 收缩压与舒张压清洗前后分布对比 ---
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.5))
# 左图：原始数据异常值分布示意（对数/截断范围展示极端值比例）
raw_bp = df_raw[["ap_hi", "ap_lo"]]
bp_issues = {
    "收缩压<70\n或>240": int((~df_raw["ap_hi"].between(70, 240)).sum()),
    "舒张压<40\n或>150": int((~df_raw["ap_lo"].between(40, 150)).sum()),
    "舒张压≥收缩压\n(倒挂异常)": int((df_raw["ap_lo"] >= df_raw["ap_hi"]).sum()),
    "身高/体重\n生理异常": int((~(df_raw["height"].between(130, 220) & df_raw["weight"].between(35, 180))).sum()),
}
b_iss = axes[0].bar(list(bp_issues.keys()), list(bp_issues.values()),
                    color=[PALETTE["coral"], PALETTE["orange"], PALETTE["deep_blue"], PALETTE["gray"]], width=0.55)
axes[0].set_title("(a) 原始数据各类生理异常记录统计", fontsize=12, fontweight="bold", pad=10)
axes[0].set_ylabel("异常样本数（条）", fontsize=10.5)
axes[0].set_ylim(0, max(bp_issues.values()) * 1.22)
axes[0].grid(axis="y")
for bar, val in zip(b_iss, bp_issues.values()):
    axes[0].text(bar.get_x() + bar.get_width()/2, val + 25, f"{val:,}\n({val/n_raw*100:.2f}%)",
                 ha="center", va="bottom", fontsize=9.5, fontweight="bold", color="#2C3E50")

# 右图：清洗后收缩压与舒张压分布箱线图+核密度
bp_clean_melt = df[["ap_hi", "ap_lo"]].rename(columns={"ap_hi": "收缩压 (ap_hi)", "ap_lo": "舒张压 (ap_lo)"}).melt(var_name="指标", value_name="血压值 (mmHg)")
sns.violinplot(data=bp_clean_melt, x="指标", y="血压值 (mmHg)", ax=axes[1],
               palette=[PALETTE["lake_blue"], PALETTE["teal"]], inner="box", linewidth=1.1, cut=0)
axes[1].set_title("(b) 清洗后收缩压与舒张压分布（小提琴+箱线图）", fontsize=12, fontweight="bold", pad=10)
axes[1].set_xlabel("")
axes[1].set_ylabel("血压值（mmHg）", fontsize=10.5)
axes[1].grid(axis="y")
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig02_bp_cleaning_comparison.png"), bbox_inches="tight")
plt.close()

# --- 图 3: 年龄分布与各年龄段患病率趋势 ---
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.5))
sns.histplot(data=df, x="age_years", hue="cardio", bins=28, kde=True, stat="count",
             palette={0: PALETTE["teal"], 1: PALETTE["coral"]}, alpha=0.45, ax=axes[0])
axes[0].set_title("(a) 患病与未患病人群年龄分布对比", fontsize=12, fontweight="bold", pad=10)
axes[0].set_xlabel("年龄（岁）", fontsize=10.5)
axes[0].set_ylabel("样本量（人）", fontsize=10.5)
axes[0].legend(title="心血管疾病", labels=["患病 (1)", "未患病 (0)"], frameon=True)
axes[0].grid(axis="y")

age_grp_stats = df.groupby("age_group", observed=False)["cardio"].agg(["count", "mean"]).reset_index()
x_pos = np.arange(len(age_grp_stats))
ax2 = axes[1]
bars_a = ax2.bar(x_pos, age_grp_stats["count"], color=PALETTE["light_gray"], width=0.55, label="样本量")
ax2.set_ylabel("样本量（人）", fontsize=10.5, color=PALETTE["gray"])
ax2.set_xticks(x_pos)
ax2.set_xticklabels(age_grp_stats["age_group"], fontsize=10)
ax2.set_title("(b) 各年龄段样本规模与心血管疾病患病率趋势", fontsize=12, fontweight="bold", pad=10)
ax2.grid(axis="y")

ax2_twin = ax2.twinx()
ax2_twin.plot(x_pos, age_grp_stats["mean"] * 100, color=PALETTE["coral"], marker="o", linewidth=2.4, markersize=7, label="患病率(%)")
ax2_twin.set_ylabel("患病率（%）", fontsize=10.5, color=PALETTE["coral"])
ax2_twin.set_ylim(10, 85)
for x, y in zip(x_pos, age_grp_stats["mean"] * 100):
    ax2_twin.text(x, y + 2.5, f"{y:.1f}%", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=PALETTE["coral"])
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig03_age_distribution_and_risk.png"), bbox_inches="tight")
plt.close()

# --- 图 4: 血压分级与患病率关系 + 收缩压分箱患病率 ---
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.5))
bp_names = {0: "正常血压\n(<120/80)", 1: "正常高值\n(120-139/80-89)", 2: "1级高血压\n(140-159/90-99)", 3: "2级及以上\n(≥160/100)"}
bp_stats = df.groupby("bp_category")["cardio"].agg(["count", "mean"]).reset_index()
bp_colors = [PALETTE["teal"], PALETTE["lake_blue"], PALETTE["orange"], PALETTE["coral"]]
bars_bp = axes[0].bar([bp_names[k] for k in bp_stats["bp_category"]], bp_stats["mean"] * 100, color=bp_colors, width=0.56)
axes[0].set_title("(a) 不同血压分级人群的心血管疾病患病率", fontsize=12, fontweight="bold", pad=10)
axes[0].set_ylabel("患病率（%）", fontsize=10.5)
axes[0].set_ylim(0, 102)
axes[0].grid(axis="y")
for bar, (_, row) in zip(bars_bp, bp_stats.iterrows()):
    axes[0].text(bar.get_x() + bar.get_width()/2, row["mean"]*100 + 1.8,
                 f"{row['mean']*100:.1f}%\n(n={int(row['count']):,})",
                 ha="center", va="bottom", fontsize=9, fontweight="bold", color="#2C3E50")

# 收缩压分箱趋势
df["sbp_bin"] = pd.cut(df["ap_hi"], bins=[69, 109, 119, 129, 139, 149, 159, 240],
                       labels=["<110", "110-119", "120-129", "130-139", "140-149", "150-159", "≥160"])
sbp_s = df.groupby("sbp_bin", observed=False)["cardio"].mean() * 100
axes[1].plot(sbp_s.index.astype(str), sbp_s.values, color=PALETTE["deep_blue"], marker="s", linewidth=2.4, markersize=7)
axes[1].fill_between(range(len(sbp_s)), sbp_s.values, color=PALETTE["lake_blue"], alpha=0.14)
axes[1].set_title("(b) 收缩压分段与心血管疾病患病率阶梯跃升趋势", fontsize=12, fontweight="bold", pad=10)
axes[1].set_xlabel("收缩压区间（mmHg）", fontsize=10.5)
axes[1].set_ylabel("患病率（%）", fontsize=10.5)
axes[1].set_ylim(0, 100)
axes[1].grid(True)
for i, v in enumerate(sbp_s.values):
    axes[1].text(i, v + 2.5, f"{v:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color=PALETTE["deep_blue"])
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig04_bp_vs_cvd.png"), bbox_inches="tight")
plt.close()

# --- 图 5: BMI 分组与平均动脉压（MAP）四分位组患病率对比 ---
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.5))
bmi_names = {0: "偏瘦\n(<18.5)", 1: "正常\n(18.5-24)", 2: "超重\n(24-28)", 3: "肥胖\n(≥28)"}
bmi_s = df.groupby("bmi_category")["cardio"].agg(["count", "mean"]).reset_index()
b_bmi = axes[0].bar([bmi_names[k] for k in bmi_s["bmi_category"]], bmi_s["mean"] * 100,
                    color=[PALETTE["mint"], PALETTE["teal"], PALETTE["orange"], PALETTE["coral"]], width=0.55)
axes[0].set_title("(a) 中国成人BMI分级下的心血管疾病患病率", fontsize=12, fontweight="bold", pad=10)
axes[0].set_ylabel("患病率（%）", fontsize=10.5)
axes[0].set_ylim(0, 75)
axes[0].grid(axis="y")
for bar, (_, row) in zip(b_bmi, bmi_s.iterrows()):
    axes[0].text(bar.get_x() + bar.get_width()/2, row["mean"]*100 + 1.5,
                 f"{row['mean']*100:.1f}%\n(n={int(row['count']):,})",
                 ha="center", va="bottom", fontsize=9.2, fontweight="bold", color="#2C3E50")

df["map_q"] = pd.cut(df["map"], bins=[0, 90, 100, 110, 300], labels=["<90\n(偏低/正常)", "90-99.9\n(正常高值)", "100-109.9\n(偏高)", "≥110\n(显著偏高)"], right=False)
map_s = df.groupby("map_q", observed=False)["cardio"].agg(["count", "mean"]).reset_index()
b_map = axes[1].bar(map_s["map_q"].astype(str), map_s["mean"] * 100,
                    color=[PALETTE["teal"], PALETTE["lake_blue"], PALETTE["deep_blue"], PALETTE["coral"]], width=0.55)
axes[1].set_title("(b) 不同平均动脉压（MAP）区间患病率对比", fontsize=12, fontweight="bold", pad=10)
axes[1].set_ylabel("患病率（%）", fontsize=10.5)
axes[1].set_ylim(0, 95)
axes[1].grid(axis="y")
for bar, (_, row) in zip(b_map, map_s.iterrows()):
    axes[1].text(bar.get_x() + bar.get_width()/2, row["mean"]*100 + 1.8,
                 f"{row['mean']*100:.1f}%\n(n={int(row['count']):,})",
                 ha="center", va="bottom", fontsize=9.2, fontweight="bold", color="#2C3E50")
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig05_bmi_and_map_vs_cvd.png"), bbox_inches="tight")
plt.close()

# --- 图 6: 胆固醇与血糖水平对患病率的影响及联合热力图 ---
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.5))
lvl_labels = ["正常 (1)", "偏高 (2)", "显著偏高 (3)"]
chol_r = df.groupby("cholesterol")["cardio"].mean() * 100
gluc_r = df.groupby("gluc")["cardio"].mean() * 100
x = np.arange(3)
w = 0.34
b1 = axes[0].bar(x - w/2, chol_r.values, width=w, color=PALETTE["deep_blue"], label="胆固醇 (cholesterol)")
b2 = axes[0].bar(x + w/2, gluc_r.values, width=w, color=PALETTE["teal"], label="血糖 (gluc)")
axes[0].set_xticks(x)
axes[0].set_xticklabels(lvl_labels, fontsize=10)
axes[0].set_ylabel("患病率（%）", fontsize=10.5)
axes[0].set_ylim(0, 95)
axes[0].set_title("(a) 胆固醇与血糖各等级患病率对比", fontsize=12, fontweight="bold", pad=10)
axes[0].legend(frameon=True)
axes[0].grid(axis="y")
for bars_g in [b1, b2]:
    for bar in bars_g:
        h = bar.get_height()
        axes[0].text(bar.get_x() + bar.get_width()/2, h + 1.5, f"{h:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold")

piv = df.pivot_table(index="cholesterol", columns="gluc", values="cardio", aggfunc="mean") * 100
piv.index = ["胆固醇:正常", "胆固醇:偏高", "胆固醇:显著偏高"]
piv.columns = ["血糖:正常", "血糖:偏高", "血糖:显著偏高"]
sns.heatmap(piv, annot=True, fmt=".1f", cmap="PuBuGn", ax=axes[1], cbar_kws={"label": "患病率 (%)"}, linewidths=0.8)
axes[1].set_title("(b) 胆固醇与血糖联合分层患病率热力图（%）", fontsize=12, fontweight="bold", pad=10)
axes[1].set_xlabel("")
axes[1].set_ylabel("")
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig06_chol_gluc_vs_cvd.png"), bbox_inches="tight")
plt.close()

# --- 图 7: 吸烟、饮酒与规律运动三种生活习惯对比 ---
fig, axes = plt.subplots(1, 3, figsize=(12, 4.2))
habits = [
    ("smoke", "吸烟习惯", ["不吸烟 (0)", "吸烟 (1)"]),
    ("alco", "饮酒习惯", ["不饮酒 (0)", "饮酒 (1)"]),
    ("active", "规律体育锻炼", ["缺乏运动 (0)", "规律运动 (1)"]),
]
for ax, (col, title, lbls) in zip(axes, habits):
    st = df.groupby(col)["cardio"].agg(["count", "mean"]).reset_index()
    bars = ax.bar(lbls, st["mean"] * 100, color=[PALETTE["lake_blue"], PALETTE["teal"]], width=0.52)
    ax.set_title(title, fontsize=11.5, fontweight="bold", pad=8)
    ax.set_ylabel("患病率（%）", fontsize=10)
    ax.set_ylim(0, 68)
    ax.grid(axis="y")
    for bar, (_, row) in zip(bars, st.iterrows()):
        pct_n = row["count"] / len(df) * 100
        ax.text(bar.get_x() + bar.get_width()/2, row["mean"]*100 + 1.2,
                f"{row['mean']*100:.2f}%\n(占{pct_n:.1f}%)",
                ha="center", va="bottom", fontsize=9.2, fontweight="bold", color="#2C3E50")
plt.suptitle("三种日常行为习惯与心血管疾病患病率对比分析", fontsize=13, fontweight="bold", y=1.02)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig07_lifestyle_vs_cvd.png"), bbox_inches="tight")
plt.close()

# --- 图 8: 特征相关性热力图 ---
corr_cols = [
    "age_years", "is_male", "height", "weight", "bmi",
    "ap_hi", "ap_lo", "pulse_pressure", "map", "bp_category",
    "cholesterol", "gluc", "smoke", "alco", "active", "metabolic_risk_score", "cardio"
]
cn_map = {
    "age_years": "年龄(岁)", "is_male": "男性", "height": "身高", "weight": "体重", "bmi": "BMI",
    "ap_hi": "收缩压", "ap_lo": "舒张压", "pulse_pressure": "脉压差", "map": "平均动脉压",
    "bp_category": "血压分级", "cholesterol": "胆固醇", "gluc": "血糖",
    "smoke": "吸烟", "alco": "饮酒", "active": "规律运动", "metabolic_risk_score": "代谢风险分", "cardio": "患病(目标)"
}
corr_mat = df[corr_cols].corr(method="spearman")
corr_mat.index = [cn_map[c] for c in corr_cols]
corr_mat.columns = [cn_map[c] for c in corr_cols]

fig, ax = plt.subplots(figsize=(11, 9.2))
mask = np.triu(np.ones_like(corr_mat, dtype=bool), k=1)
sns.heatmap(corr_mat, mask=mask, annot=True, fmt=".2f", cmap="coolwarm", center=0,
            vmin=-0.5, vmax=1.0, linewidths=0.5, annot_kws={"size": 7.8},
            cbar_kws={"shrink": 0.8, "label": "Spearman 相关系数"}, ax=ax)
ax.set_title("原始特征与衍生特征 Spearman 相关性热力图", fontsize=13, fontweight="bold", pad=12)
plt.xticks(rotation=38, ha="right", fontsize=9)
plt.yticks(rotation=0, fontsize=9)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig08_correlation_heatmap.png"), bbox_inches="tight")
plt.close()

# --- 图 9: 核心连续特征在患病/未患病人群中的核密度分布 ---
cont_feats = [
    ("age_years", "年龄（岁）"),
    ("ap_hi", "收缩压（mmHg）"),
    ("ap_lo", "舒张压（mmHg）"),
    ("bmi", "身体质量指数 BMI（kg/m²）"),
    ("pulse_pressure", "脉压差（mmHg）"),
    ("map", "平均动脉压 MAP（mmHg）"),
]
fig, axes = plt.subplots(2, 3, figsize=(12.5, 7.2))
for ax, (col, label) in zip(axes.flat, cont_feats):
    sns.kdeplot(data=df[df["cardio"] == 0], x=col, color=PALETTE["teal"], fill=True, alpha=0.30, linewidth=1.8, label="未患病 (0)", ax=ax)
    sns.kdeplot(data=df[df["cardio"] == 1], x=col, color=PALETTE["coral"], fill=True, alpha=0.30, linewidth=1.8, label="患病 (1)", ax=ax)
    ax.set_title(label, fontsize=11, fontweight="bold")
    ax.set_xlabel("")
    ax.set_ylabel("核密度", fontsize=9.5)
    ax.grid(True)
    ax.legend(fontsize=8.5, frameon=True)
plt.suptitle("核心连续生理指标在患病与未患病人群中的分布差异", fontsize=13, fontweight="bold", y=1.01)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig09_feature_distributions_by_cardio.png"), bbox_inches="tight")
plt.close()

# -----------------------------
# 5. 输出关键 EDA 汇总 JSON 供报告自动引用
# -----------------------------
eda_summary = {
    "raw_rows": int(n_raw),
    "cleaned_rows": int(len(df)),
    "removed_rows": int(n_raw - len(df)),
    "retained_pct": round(len(df) / n_raw * 100, 2),
    "cardio_0": int((df["cardio"] == 0).sum()),
    "cardio_1": int((df["cardio"] == 1).sum()),
    "cardio_rate_pct": round(df["cardio"].mean() * 100, 2),
    "age_mean": round(df["age_years"].mean(), 2),
    "age_std": round(df["age_years"].std(), 2),
    "ap_hi_mean": round(df["ap_hi"].mean(), 2),
    "ap_lo_mean": round(df["ap_lo"].mean(), 2),
    "bmi_mean": round(df["bmi"].mean(), 2),
    "bp_cat_rates": {int(k): round(v * 100, 2) for k, v in df.groupby("bp_category")["cardio"].mean().items()},
    "chol_rates": {int(k): round(v * 100, 2) for k, v in df.groupby("cholesterol")["cardio"].mean().items()},
    "gluc_rates": {int(k): round(v * 100, 2) for k, v in df.groupby("gluc")["cardio"].mean().items()},
    "age_group_rates": {str(k): round(v * 100, 2) for k, v in df.groupby("age_group", observed=False)["cardio"].mean().items()},
    "top_spearman_with_cardio": {
        k: round(float(v), 4)
        for k, v in df[corr_cols].corr(method="spearman")["cardio"].drop("cardio").abs().sort_values(ascending=False).head(8).items()
    },
    "raw_spearman_signed": {
        k: round(float(v), 4)
        for k, v in df[corr_cols].corr(method="spearman")["cardio"].drop("cardio").sort_values(ascending=False).items()
    }
}
with open(os.path.join(RES_DIR, "eda_summary.json"), "w", encoding="utf-8") as f:
    json.dump(eda_summary, f, ensure_ascii=False, indent=2)

print("\n[4/4] EDA 汇总:")
print(json.dumps(eda_summary, ensure_ascii=False, indent=2))
print("全部 9 张 EDA 图表绘制完成！")
