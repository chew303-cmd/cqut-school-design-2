# -*- coding: utf-8 -*-
"""
03_shap_analysis.py
重庆理工大学《综合课程设计II》——基于多维体检数据的心血管疾病风险预测与可解释性分析
阶段三：基于最优树模型的 SHAP 全局与局部可解释性分析
"""

import json
import os
import pickle
import warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
import shap

warnings.filterwarnings("ignore")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IN_DIR = os.path.join(BASE_DIR, "data", "02")
OUT_DIR = os.path.join(BASE_DIR, "data", "03")
FIG_DIR = OUT_DIR
RES_DIR = OUT_DIR
os.makedirs(OUT_DIR, exist_ok=True)

PALETTE = {
    "deep_blue": "#2E4057",
    "lake_blue": "#4F6D8A",
    "teal": "#5B8A72",
    "orange": "#C28D4E",
    "coral": "#B85D4B",
    "gray": "#7D8590",
}

ACADEMIC_CMAP = LinearSegmentedColormap.from_list(
    "academic_blue_red", ["#2E4057", "#6D8EA0", "#D9D9D9", "#D18D72", "#A94438"]
)

def setup_plot_style():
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

setup_plot_style()

CN_LABELS = {
    "age_years": "年龄 (age_years)",
    "is_male": "性别-男性 (is_male)",
    "height": "身高 (height)",
    "weight": "体重 (weight)",
    "bmi": "身体质量指数 (BMI)",
    "ap_hi": "收缩压 (ap_hi)",
    "ap_lo": "舒张压 (ap_lo)",
    "pulse_pressure": "脉压差 (pulse_pressure)",
    "map": "平均动脉压 (MAP)",
    "bp_category": "血压分级 (bp_category)",
    "cholesterol": "胆固醇等级 (cholesterol)",
    "gluc": "血糖等级 (gluc)",
    "smoke": "吸烟习惯 (smoke)",
    "alco": "饮酒习惯 (alco)",
    "active": "规律运动 (active)",
    "metabolic_risk_score": "代谢风险复合分",
}

# -----------------------------
# 1. 加载最优模型与测试集抽样
# -----------------------------
print("[1/4] 加载最优模型与测试集...")
with open(os.path.join(IN_DIR, "best_model.pkl"), "rb") as f:
    bundle = pickle.load(f)
best_model_name = bundle["best_model_name"]
model = bundle["model"]
feature_cols = bundle["feature_cols"]

test_df = pd.read_csv(os.path.join(IN_DIR, "test_predictions.csv"))
# 在测试集上按目标变量分层抽样 3000 条样本计算精确 TreeSHAP
sample_n = min(3000, len(test_df))
sample_df = pd.concat([
    test_df[test_df["cardio"] == 0].sample(n=sample_n // 2, random_state=42),
    test_df[test_df["cardio"] == 1].sample(n=sample_n // 2, random_state=42),
], ignore_index=True)
X_sample = sample_df[feature_cols].copy()
X_sample_cn = X_sample.rename(columns=CN_LABELS)
print(f"最优模型: {best_model_name}, SHAP 评估分层抽样量: {len(X_sample)} 条")

# -----------------------------
# 2. 计算 TreeSHAP 值
# -----------------------------
print("[2/4] 计算 TreeSHAP 值...")
explainer = shap.TreeExplainer(model)
raw_shap = explainer.shap_values(X_sample)
if isinstance(raw_shap, list):
    shap_values = raw_shap[1]
    base_value = float(explainer.expected_value[1])
elif raw_shap.ndim == 3:
    shap_values = raw_shap[:, :, 1]
    base_value = float(explainer.expected_value[1])
else:
    shap_values = raw_shap
    ev = explainer.expected_value
    base_value = float(ev[0]) if np.ndim(ev) > 0 else float(ev)

mean_abs_shap = np.abs(shap_values).mean(axis=0)
imp_df = pd.DataFrame({
    "feature": feature_cols,
    "feature_cn": [CN_LABELS[c] for c in feature_cols],
    "mean_abs_shap": np.round(mean_abs_shap, 5),
    "share_pct": np.round(mean_abs_shap / mean_abs_shap.sum() * 100, 2),
}).sort_values("mean_abs_shap", ascending=False).reset_index(drop=True)
imp_df.to_csv(os.path.join(RES_DIR, "shap_importance.csv"), index=False, encoding="utf-8-sig")
print("\nSHAP 全局特征重要性 Top 10:")
print(imp_df.head(10).to_string(index=False))

# -----------------------------
# 3. 绘制 4 张学术风 SHAP 图表
# -----------------------------
print("\n[3/4] 绘制 4 张 SHAP 可解释性高清图表 (300 dpi)...")

# --- 图 16: SHAP 全局特征重要性条形图 ---
top_k = imp_df.head(12).iloc[::-1]
fig, ax = plt.subplots(figsize=(9.5, 5.4))
colors_bar = [PALETTE["lake_blue"]] * (len(top_k) - 3) + [PALETTE["deep_blue"]] * 3
bars = ax.barh(top_k["feature_cn"], top_k["mean_abs_shap"], color=colors_bar, height=0.62, edgecolor="white")
ax.set_xlabel("平均绝对 SHAP 值 — mean(|SHAP value|)（对数几率尺度）", fontsize=10.5)
ax.set_title(f"{best_model_name} 模型 SHAP 全局特征重要性排序（Top 12）", fontsize=12.5, fontweight="bold", pad=12)
ax.set_xlim(0, top_k["mean_abs_shap"].max() * 1.22)
ax.grid(axis="x")
for bar, (_, row) in zip(bars, top_k.iterrows()):
    ax.text(row["mean_abs_shap"] + 0.008, bar.get_y() + bar.get_height()/2,
            f"{row['mean_abs_shap']:.4f} ({row['share_pct']:.1f}%)",
            va="center", ha="left", fontsize=8.8, color="#2C3E50", fontweight="bold")
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig16_shap_importance_bar.png"), bbox_inches="tight")
plt.close()

# --- 图 17: SHAP 蜂群摘要图 (Beeswarm) ---
plt.figure(figsize=(10.0, 6.2))
shap.summary_plot(
    shap_values, X_sample_cn, max_display=12, show=False,
    cmap=ACADEMIC_CMAP, plot_size=None, alpha=0.72
)
ax = plt.gca()
ax.set_xlabel("SHAP 值（负值降低患病风险，正值推高患病风险）", fontsize=10.5)
ax.set_title(f"{best_model_name} 模型 SHAP 特征贡献蜂群分布图（n={len(X_sample):,}）", fontsize=12.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig17_shap_beeswarm.png"), bbox_inches="tight")
plt.close()

# --- 图 18: Top 3 核心特征 SHAP 依赖图 ---
top3_feats = list(imp_df["feature"].head(3))
# 如果前三含衍生特征，确保展示 ap_hi, age_years, cholesterol 这三项最具临床意义的指标
dep_feats = ["ap_hi", "age_years", "cholesterol"]
dep_titles = [
    "(a) 收缩压 (ap_hi) 与 SHAP 贡献",
    "(b) 年龄 (age_years) 与 SHAP 贡献",
    "(c) 胆固醇等级 (cholesterol) 与 SHAP 贡献",
]
fig, axes = plt.subplots(1, 3, figsize=(13.0, 4.3))
for ax, feat, title in zip(axes, dep_feats, dep_titles):
    idx = feature_cols.index(feat)
    xv = X_sample[feat].values
    yv = shap_values[:, idx]
    if feat == "cholesterol":
        # 对离散等级特征加轻微水平抖动并叠加均值折线
        rng = np.random.default_rng(42)
        xj = xv + rng.normal(0, 0.06, size=len(xv))
        ax.scatter(xj, yv, c=PALETTE["lake_blue"], s=10, alpha=0.35, edgecolors="none")
        grp_m = pd.DataFrame({"x": xv, "y": yv}).groupby("x")["y"].mean()
        ax.plot(grp_m.index, grp_m.values, color=PALETTE["coral"], marker="o", linewidth=2.2, markersize=7, label="各等级均值")
        ax.set_xticks([1, 2, 3])
        ax.set_xticklabels(["正常(1)", "偏高(2)", "显著偏高(3)"])
        ax.legend(frameon=True, fontsize=8.5)
    else:
        sc = ax.scatter(xv, yv, c=X_sample["age_years"] if feat != "age_years" else X_sample["ap_hi"],
                        cmap=ACADEMIC_CMAP, s=11, alpha=0.55, edgecolors="none")
        if feat == "ap_hi":
            ax.axvline(140, color=PALETTE["coral"], linestyle="--", linewidth=1.2, label="高血压界值 140 mmHg")
            ax.legend(frameon=True, fontsize=8.2, loc="lower right")
        elif feat == "age_years":
            ax.axvline(55, color=PALETTE["coral"], linestyle="--", linewidth=1.2, label="中老年拐点 55 岁")
            ax.legend(frameon=True, fontsize=8.2, loc="lower right")
    ax.axhline(0, color="#7D8590", linestyle=":", linewidth=1.0)
    ax.set_title(title, fontsize=11, fontweight="bold", pad=8)
    ax.set_xlabel(CN_LABELS[feat], fontsize=9.8)
    ax.set_ylabel("SHAP 值", fontsize=9.8)
    ax.grid(True)
plt.suptitle("核心临床指标与心血管疾病预测风险的非线性 SHAP 依赖关系", fontsize=12.8, fontweight="bold", y=1.02)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig18_shap_dependence_top3.png"), bbox_inches="tight")
plt.close()

# --- 图 19: 典型高风险与低风险个体 SHAP 局部归因对比图 ---
high_cand = sample_df[(sample_df["cardio"] == 1) & (sample_df["pred_prob"] >= 0.85) & (sample_df["ap_hi"] >= 150) & (sample_df["cholesterol"] >= 2)]
low_cand = sample_df[(sample_df["cardio"] == 0) & (sample_df["pred_prob"] <= 0.16) & (sample_df["ap_hi"] <= 115) & (sample_df["cholesterol"] == 1)]
high_idx = int(high_cand.index[0]) if len(high_cand) else int(sample_df["pred_prob"].idxmax())
low_idx = int(low_cand.index[0]) if len(low_cand) else int(sample_df["pred_prob"].idxmin())

def plot_local_case(ax, idx, case_title):
    sv = shap_values[idx]
    row = X_sample.iloc[idx]
    prob = float(sample_df.loc[idx, "pred_prob"])
    true_y = int(sample_df.loc[idx, "cardio"])
    order = np.argsort(np.abs(sv))[::-1][:8][::-1]
    labels = [f"{CN_LABELS[feature_cols[i]].split(' ')[0]}={row[feature_cols[i]]:.1f}" for i in order]
    vals = [sv[i] for i in order]
    cols = [PALETTE["coral"] if v > 0 else PALETTE["deep_blue"] for v in vals]
    bars = ax.barh(labels, vals, color=cols, height=0.60, edgecolor="white")
    ax.axvline(0, color="#5A6570", linewidth=0.9)
    ax.set_title(f"{case_title}\n真实标签={true_y} | 预测患病概率={prob*100:.1f}%", fontsize=10.8, fontweight="bold", pad=8)
    ax.set_xlabel("各特征 SHAP 贡献值（红推高风险 / 蓝降低风险）", fontsize=9.2)
    ax.grid(axis="x")
    lim = max(abs(min(vals)), abs(max(vals))) * 1.32
    ax.set_xlim(-lim, lim)
    for bar, v in zip(bars, vals):
        offset = 0.02 * lim if v >= 0 else -0.02 * lim
        ax.text(v + offset, bar.get_y() + bar.get_height()/2, f"{v:+.3f}",
                va="center", ha="left" if v >= 0 else "right", fontsize=8.5, fontweight="bold", color="#2C3E50")

fig, axes = plt.subplots(1, 2, figsize=(12.2, 4.8))
plot_local_case(axes[0], high_idx, "(a) 典型高风险患病个体局部归因")
plot_local_case(axes[1], low_idx, "(b) 典型低风险健康个体局部归因")
plt.suptitle("典型个体心血管疾病风险预测的 SHAP 局部可解释性对比", fontsize=12.8, fontweight="bold", y=1.02)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig19_shap_waterfall_cases.png"), bbox_inches="tight")
plt.close()

# 保存 SHAP 摘要信息供报告自动引用
def case_dict(idx):
    sv = shap_values[idx]
    row = X_sample.iloc[idx].to_dict()
    top_contrib = sorted(
        [(feature_cols[i], CN_LABELS[feature_cols[i]], round(float(sv[i]), 4), float(X_sample.iloc[idx, i])) for i in range(len(feature_cols))],
        key=lambda x: abs(x[2]), reverse=True
    )[:6]
    return {
        "true_cardio": int(sample_df.loc[idx, "cardio"]),
        "pred_prob": round(float(sample_df.loc[idx, "pred_prob"]), 4),
        "features": {k: round(float(v), 2) for k, v in row.items()},
        "top_contributions": top_contrib,
    }

shap_summary = {
    "best_model_name": best_model_name,
    "sample_size": int(len(X_sample)),
    "base_value_logit": round(base_value, 4),
    "top5_features": imp_df.head(5).to_dict(orient="records"),
    "high_risk_case": case_dict(high_idx),
    "low_risk_case": case_dict(low_idx),
}
with open(os.path.join(RES_DIR, "shap_summary.json"), "w", encoding="utf-8") as f:
    json.dump(shap_summary, f, ensure_ascii=False, indent=2)

print("[4/4] SHAP 分析完成，4 张高清图表及摘要 JSON 已保存！")
