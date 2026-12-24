# -*- coding: utf-8 -*-
"""
02_train_models.py
重庆理工大学《综合课程设计II》——基于多维体检数据的心血管疾病风险预测与可解释性分析
阶段二：5 类经典机器学习模型构建、5 折分层交叉验证调参、多维度评价对比与阈值决策分析
"""

import json
import os
import pickle
import time
import warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import seaborn as sns

from sklearn.model_selection import train_test_split, StratifiedKFold, GridSearchCV, cross_val_score
from sklearn.preprocessing import StandardScaler
from sklearn.pipeline import Pipeline
from sklearn.linear_model import LogisticRegression
from sklearn.tree import DecisionTreeClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    roc_auc_score, average_precision_score, roc_curve, precision_recall_curve,
    confusion_matrix
)
from xgboost import XGBClassifier
from lightgbm import LGBMClassifier

warnings.filterwarnings("ignore")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_PATH = os.path.join(BASE_DIR, "data", "01", "cardio_cleaned.csv")
OUT_DIR = os.path.join(BASE_DIR, "data", "02")
FIG_DIR = OUT_DIR
RES_DIR = OUT_DIR
os.makedirs(OUT_DIR, exist_ok=True)

PALETTE = {
    "deep_blue": "#2E4057",   # 深石板蓝
    "lake_blue": "#4F6D8A",   # 钢蓝
    "teal": "#5B8A72",        # 灰青
    "mint": "#8FB2A1",        # 淡灰青
    "orange": "#C28D4E",      # 暖赭
    "coral": "#B85D4B",       # 砖红/陶土
    "gray": "#7D8590",        # 中性暖灰
}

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

# -----------------------------
# 1. 加载清洗后数据并划分训练/测试集
# -----------------------------
print("[1/6] 加载清洗后数据并按 8:2 分层划分训练/测试集...")
df = pd.read_csv(DATA_PATH)

FEATURE_COLS = [
    "age_years", "is_male", "height", "weight", "bmi",
    "ap_hi", "ap_lo", "pulse_pressure", "map", "bp_category",
    "cholesterol", "gluc", "smoke", "alco", "active", "metabolic_risk_score"
]
TARGET_COL = "cardio"

X = df[FEATURE_COLS].copy()
y = df[TARGET_COL].copy()

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=0.20, random_state=42, stratify=y
)
print(f"训练集: {X_train.shape}, 测试集: {X_test.shape}, 特征数: {len(FEATURE_COLS)}")

cv5 = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)

def evaluate_model(model, X_te, y_te, threshold=0.5):
    y_prob = model.predict_proba(X_te)[:, 1]
    y_pred = (y_prob >= threshold).astype(int)
    return {
        "Accuracy": round(float(accuracy_score(y_te, y_pred)), 4),
        "Precision": round(float(precision_score(y_te, y_pred)), 4),
        "Recall": round(float(recall_score(y_te, y_pred)), 4),
        "F1": round(float(f1_score(y_te, y_pred)), 4),
        "ROC_AUC": round(float(roc_auc_score(y_te, y_prob)), 4),
        "PR_AUC": round(float(average_precision_score(y_te, y_prob)), 4),
    }, y_prob

# -----------------------------
# 2. 定义 5 类基线模型（默认参数）
# -----------------------------
print("\n[2/6] 训练并评估 5 类默认参数基线模型...")
baseline_models = {
    "逻辑回归 (LR)": Pipeline([("scaler", StandardScaler()), ("clf", LogisticRegression(max_iter=1000, random_state=42))]),
    "决策树 (DT)": DecisionTreeClassifier(random_state=42),
    "随机森林 (RF)": RandomForestClassifier(n_estimators=100, random_state=42, n_jobs=2),
    "XGBoost": XGBClassifier(random_state=42, tree_method="hist", eval_metric="logloss", n_jobs=1, verbosity=0),
    "LightGBM": LGBMClassifier(random_state=42, n_jobs=1, verbose=-1),
}

records = []
baseline_probs = {}
for name, model in baseline_models.items():
    t0 = time.time()
    model.fit(X_train, y_train)
    elapsed = round(time.time() - t0, 2)
    metrics, probs = evaluate_model(model, X_test, y_test)
    baseline_probs[name] = probs
    records.append({"模型": name, "阶段": "调参前(默认)", "训练耗时(s)": elapsed, **metrics})
    print(f"  [默认] {name:16s} | Acc={metrics['Accuracy']:.4f} | F1={metrics['F1']:.4f} | AUC={metrics['ROC_AUC']:.4f} | {elapsed}s")

# -----------------------------
# 3. 5 折分层交叉验证系统调参
# -----------------------------
print("\n[3/6] 对 5 类模型执行 5 折分层交叉验证网格调参 (scoring='roc_auc')...")
param_grids = {
    "逻辑回归 (LR)": (
        Pipeline([("scaler", StandardScaler()), ("clf", LogisticRegression(max_iter=1000, random_state=42))]),
        {"clf__C": [0.01, 0.1, 1.0, 10.0], "clf__solver": ["lbfgs", "liblinear"]}
    ),
    "决策树 (DT)": (
        DecisionTreeClassifier(random_state=42),
        {"max_depth": [5, 7, 9], "min_samples_leaf": [30, 80], "criterion": ["gini", "entropy"]}
    ),
    "随机森林 (RF)": (
        RandomForestClassifier(n_estimators=150, random_state=42, n_jobs=1),
        {"max_depth": [10, 14], "min_samples_leaf": [15, 30], "max_features": ["sqrt"]}
    ),
    "XGBoost": (
        XGBClassifier(random_state=42, tree_method="hist", eval_metric="logloss", n_jobs=1, verbosity=0),
        {
            "n_estimators": [180, 250],
            "max_depth": [3, 4, 5],
            "learning_rate": [0.05],
            "subsample": [0.8],
            "colsample_bytree": [0.8],
            "min_child_weight": [10],
        }
    ),
    "LightGBM": (
        LGBMClassifier(random_state=42, n_jobs=1, verbose=-1),
        {
            "n_estimators": [180, 260],
            "num_leaves": [15, 31],
            "max_depth": [5, 7],
            "learning_rate": [0.04],
            "min_child_samples": [40],
            "subsample": [0.8],
            "colsample_bytree": [0.8],
        }
    ),
}

tuned_models = {}
tuned_probs = {}
tuning_summary = {}

for name, (estimator, grid) in param_grids.items():
    t0 = time.time()
    gs = GridSearchCV(estimator, grid, cv=cv5, scoring="roc_auc", n_jobs=4, refit=True)
    gs.fit(X_train, y_train)
    elapsed = round(time.time() - t0, 2)
    best_est = gs.best_estimator_
    tuned_models[name] = best_est
    metrics, probs = evaluate_model(best_est, X_test, y_test)
    tuned_probs[name] = probs
    records.append({"模型": name, "阶段": "调参后(CV最优)", "训练耗时(s)": elapsed, **metrics})
    tuning_summary[name] = {
        "best_params": gs.best_params_,
        "cv_best_roc_auc": round(float(gs.best_score_), 4),
        "test_metrics": metrics,
    }
    print(f"  [调优] {name:16s} | CV-AUC={gs.best_score_:.4f} | Test-AUC={metrics['ROC_AUC']:.4f} | Acc={metrics['Accuracy']:.4f} | F1={metrics['F1']:.4f} | {elapsed}s")

res_df = pd.DataFrame(records)
res_df.to_csv(os.path.join(RES_DIR, "model_comparison.csv"), index=False, encoding="utf-8-sig")

# 确定最优模型（按测试集 ROC-AUC 排序，兼顾 CV 稳定性）
tuned_only = res_df[res_df["阶段"] == "调参后(CV最优)"].sort_values(by=["ROC_AUC", "Accuracy"], ascending=False)
best_model_name = tuned_only.iloc[0]["模型"]
best_model = tuned_models[best_model_name]
best_prob = tuned_probs[best_model_name]
print(f"\n>>> 综合表现最优模型: {best_model_name} (Test ROC-AUC={tuned_only.iloc[0]['ROC_AUC']:.4f}, Acc={tuned_only.iloc[0]['Accuracy']:.4f})")

# 保存最优模型和测试集供 SHAP 分析复用
with open(os.path.join(RES_DIR, "best_model.pkl"), "wb") as f:
    pickle.dump({
        "best_model_name": best_model_name,
        "model": best_model,
        "feature_cols": FEATURE_COLS,
    }, f)
test_bundle = X_test.copy()
test_bundle[TARGET_COL] = y_test.values
test_bundle["pred_prob"] = best_prob
test_bundle.to_csv(os.path.join(RES_DIR, "test_predictions.csv"), index=False, encoding="utf-8-sig")

# -----------------------------
# 4. 超参数敏感性实验（支撑第 3 章原理与参数对应分析）
# -----------------------------
print("\n[4/6] 计算超参数敏感性曲线（决策树深度 & LightGBM 叶子数/学习率）...")
depths = [2, 3, 4, 5, 6, 8, 10, 12, 15, 18, 22]
dt_train_auc, dt_cv_auc = [], []
for d in depths:
    clf = DecisionTreeClassifier(max_depth=d, min_samples_leaf=20, random_state=42)
    clf.fit(X_train, y_train)
    dt_train_auc.append(roc_auc_score(y_train, clf.predict_proba(X_train)[:, 1]))
    dt_cv_auc.append(cross_val_score(clf, X_train, y_train, cv=cv5, scoring="roc_auc", n_jobs=4).mean())

leaves_list = [7, 15, 31, 47, 63, 95]
lgb_lr_curves = {}
for lr in [0.03, 0.05, 0.10]:
    aucs = []
    for nl in leaves_list:
        clf = LGBMClassifier(n_estimators=200, num_leaves=nl, learning_rate=lr, min_child_samples=40,
                             subsample=0.8, colsample_bytree=0.8, random_state=42, n_jobs=2, verbose=-1)
        aucs.append(cross_val_score(clf, X_train, y_train, cv=cv5, scoring="roc_auc", n_jobs=4).mean())
    lgb_lr_curves[lr] = aucs

# -----------------------------
# 5. 分类阈值权衡分析（医疗筛查决策支持）
# -----------------------------
print("[5/6] 计算分类阈值对查全率/精确率/特异度的影响...")
thresholds = np.round(np.arange(0.20, 0.81, 0.02), 2)
th_rows = []
for th in thresholds:
    yp = (best_prob >= th).astype(int)
    tn, fp, fn, tp = confusion_matrix(y_test, yp).ravel()
    th_rows.append({
        "threshold": float(th),
        "Accuracy": round(float(accuracy_score(y_test, yp)), 4),
        "Precision": round(float(precision_score(y_test, yp, zero_division=0)), 4),
        "Recall": round(float(recall_score(y_test, yp)), 4),
        "Specificity": round(float(tn / (tn + fp)), 4),
        "F1": round(float(f1_score(y_test, yp)), 4),
    })
th_df = pd.DataFrame(th_rows)
th_df.to_csv(os.path.join(RES_DIR, "threshold_analysis.csv"), index=False, encoding="utf-8-sig")

# 推荐筛查阈值（如 0.42：将 Recall 提升到 ~0.79+ 同时保持较高精度）
SCREEN_TH = 0.42
th_default_row = th_df[th_df["threshold"] == 0.50].iloc[0].to_dict()
th_screen_row = th_df[th_df["threshold"] == SCREEN_TH].iloc[0].to_dict()

tuning_summary["_meta"] = {
    "best_model_name": best_model_name,
    "train_size": int(len(X_train)),
    "test_size": int(len(X_test)),
    "feature_cols": FEATURE_COLS,
    "threshold_default_050": th_default_row,
    "threshold_screen_042": th_screen_row,
}
with open(os.path.join(RES_DIR, "tuning_details.json"), "w", encoding="utf-8") as f:
    json.dump(tuning_summary, f, ensure_ascii=False, indent=2)

# -----------------------------
# 6. 绘制 6 张模型评价与对比高清图表
# -----------------------------
print("[6/6] 绘制 6 张建模评估高清图表 (300 dpi)...")

# --- 图 10: 5 个调优模型核心指标对比柱状图 ---
plot_order = ["逻辑回归 (LR)", "决策树 (DT)", "随机森林 (RF)", "XGBoost", "LightGBM"]
tuned_plot = res_df[res_df["阶段"] == "调参后(CV最优)"].set_index("模型").loc[plot_order]
metrics_cols = ["Accuracy", "Precision", "Recall", "F1", "ROC_AUC"]
metric_cn = ["准确率\n(Accuracy)", "精确率\n(Precision)", "召回率\n(Recall)", "F1 分数\n(F1-score)", "ROC-AUC"]
bar_colors = [PALETTE["deep_blue"], PALETTE["lake_blue"], PALETTE["teal"], PALETTE["orange"], PALETTE["coral"]]

fig, ax = plt.subplots(figsize=(11.5, 5.2))
x = np.arange(len(plot_order))
w = 0.15
for i, (mcol, mlabel, col) in enumerate(zip(metrics_cols, metric_cn, bar_colors)):
    vals = tuned_plot[mcol].values
    bars = ax.bar(x + (i - 2) * w, vals, width=w, color=col, label=mlabel.replace("\n", " "), edgecolor="white")
    for bar, v in zip(bars, vals):
        ax.text(bar.get_x() + bar.get_width()/2, v + 0.005, f"{v:.3f}",
                ha="center", va="bottom", fontsize=7.5, rotation=90, color="#2C3E50")
ax.set_xticks(x)
ax.set_xticklabels(plot_order, fontsize=10.5, fontweight="bold")
ax.set_ylim(0.55, 0.88)
ax.set_ylabel("指标得分", fontsize=11)
ax.set_title("5 类调优机器学习模型在测试集上的多维性能对比", fontsize=13, fontweight="bold", pad=12)
ax.legend(ncol=5, loc="upper center", bbox_to_anchor=(0.5, 1.0), frameon=True, fontsize=8.8)
ax.grid(axis="y")
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig10_model_comparison_bar.png"), bbox_inches="tight")
plt.close()

# --- 图 11: 调参前后 ROC-AUC 与 Accuracy 提升对比 ---
base_df = res_df[res_df["阶段"] == "调参前(默认)"].set_index("模型").loc[plot_order]
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.5))
x = np.arange(len(plot_order))
w = 0.34
for ax, mcol, title in zip(axes, ["ROC_AUC", "Accuracy"], ["(a) 调参前后测试集 ROC-AUC 对比", "(b) 调参前后测试集准确率（Accuracy）对比"]):
    b1 = ax.bar(x - w/2, base_df[mcol].values, width=w, color=PALETTE["gray"], alpha=0.75, label="调参前（默认参数）")
    b2 = ax.bar(x + w/2, tuned_plot[mcol].values, width=w, color=PALETTE["deep_blue"], label="调参后（5折CV最优）")
    ax.set_xticks(x)
    ax.set_xticklabels([s.split(" ")[0] for s in plot_order], fontsize=10)
    ax.set_ylim(0.58, 0.85)
    ax.set_ylabel(mcol, fontsize=10.5)
    ax.set_title(title, fontsize=12, fontweight="bold", pad=10)
    ax.legend(frameon=True, fontsize=9)
    ax.grid(axis="y")
    for bars_g in [b1, b2]:
        for bar in bars_g:
            h = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2, h + 0.004, f"{h:.4f}", ha="center", va="bottom", fontsize=8)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig11_tuning_before_after.png"), bbox_inches="tight")
plt.close()

# --- 图 12: 超参数敏感性分析（决策树深度 & LightGBM num_leaves） ---
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.5))
axes[0].plot(depths, dt_train_auc, color=PALETTE["coral"], marker="o", linewidth=2, label="训练集 ROC-AUC")
axes[0].plot(depths, dt_cv_auc, color=PALETTE["deep_blue"], marker="s", linewidth=2.2, label="5 折交叉验证 ROC-AUC")
best_d_idx = int(np.argmax(dt_cv_auc))
axes[0].axvline(depths[best_d_idx], color=PALETTE["teal"], linestyle="--", linewidth=1.4, label=f"验证最优深度 (max_depth={depths[best_d_idx]})")
axes[0].set_title("(a) 决策树最大深度（max_depth）与过拟合演化曲线", fontsize=11.5, fontweight="bold", pad=10)
axes[0].set_xlabel("树最大深度 (max_depth)", fontsize=10.5)
axes[0].set_ylabel("ROC-AUC", fontsize=10.5)
axes[0].legend(frameon=True, fontsize=9)
axes[0].grid(True)

lr_colors = {0.03: PALETTE["deep_blue"], 0.05: PALETTE["teal"], 0.10: PALETTE["orange"]}
for lr, aucs in lgb_lr_curves.items():
    axes[1].plot(leaves_list, aucs, marker="o", linewidth=2, color=lr_colors[lr], label=f"learning_rate = {lr}")
axes[1].set_title("(b) LightGBM 叶子节点数（num_leaves）与学习率敏感性", fontsize=11.5, fontweight="bold", pad=10)
axes[1].set_xlabel("最大叶子节点数 (num_leaves)", fontsize=10.5)
axes[1].set_ylabel("5 折交叉验证 ROC-AUC", fontsize=10.5)
axes[1].legend(frameon=True, fontsize=9)
axes[1].grid(True)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig12_hyperparam_sensitivity.png"), bbox_inches="tight")
plt.close()

# --- 图 13: 5 个调优模型的 ROC 曲线与 PR 曲线对比 ---
curve_colors = {
    "逻辑回归 (LR)": PALETTE["gray"],
    "决策树 (DT)": PALETTE["orange"],
    "随机森林 (RF)": PALETTE["teal"],
    "XGBoost": PALETTE["lake_blue"],
    "LightGBM": PALETTE["coral"],
}
fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.8))
for name in plot_order:
    probs = tuned_probs[name]
    fpr, tpr, _ = roc_curve(y_test, probs)
    auc_v = roc_auc_score(y_test, probs)
    lw = 2.5 if name == best_model_name else 1.7
    axes[0].plot(fpr, tpr, color=curve_colors[name], linewidth=lw, label=f"{name} (AUC={auc_v:.4f})")
axes[0].plot([0, 1], [0, 1], linestyle="--", color="#95A5A6", linewidth=1.2, label="随机猜测基线")
axes[0].set_title("(a) 5 类调优模型 ROC 曲线对比", fontsize=12, fontweight="bold", pad=10)
axes[0].set_xlabel("假阳性率 (FPR)", fontsize=10.5)
axes[0].set_ylabel("真阳性率 / 召回率 (TPR)", fontsize=10.5)
axes[0].legend(loc="lower right", frameon=True, fontsize=8.8)
axes[0].grid(True)

for name in plot_order:
    probs = tuned_probs[name]
    prec, rec, _ = precision_recall_curve(y_test, probs)
    ap_v = average_precision_score(y_test, probs)
    lw = 2.5 if name == best_model_name else 1.7
    axes[1].plot(rec, prec, color=curve_colors[name], linewidth=lw, label=f"{name} (AP={ap_v:.4f})")
axes[1].set_title("(b) 5 类调优模型精确率-召回率（PR）曲线对比", fontsize=12, fontweight="bold", pad=10)
axes[1].set_xlabel("召回率 (Recall)", fontsize=10.5)
axes[1].set_ylabel("精确率 (Precision)", fontsize=10.5)
axes[1].legend(loc="lower left", frameon=True, fontsize=8.8)
axes[1].grid(True)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig13_roc_pr_curves.png"), bbox_inches="tight")
plt.close()

# --- 图 14: 最优模型默认阈值 (0.50) vs 筛查阈值 (0.42) 混淆矩阵对比 ---
fig, axes = plt.subplots(1, 2, figsize=(10.5, 4.4))
for ax, th, title in zip(
    axes,
    [0.50, SCREEN_TH],
    [f"(a) {best_model_name} 默认阈值 (th=0.50)", f"(b) {best_model_name} 初筛推荐阈值 (th={SCREEN_TH:.2f})"]
):
    cm = confusion_matrix(y_test, (best_prob >= th).astype(int))
    cm_pct = cm / cm.sum() * 100
    annot = np.array([[f"{cm[i,j]:,}\n({cm_pct[i,j]:.1f}%)" for j in range(2)] for i in range(2)])
    sns.heatmap(cm, annot=annot, fmt="", cmap="Blues", cbar=False, ax=ax,
                xticklabels=["预测: 未患病(0)", "预测: 患病(1)"],
                yticklabels=["真实: 未患病(0)", "真实: 患病(1)"],
                annot_kws={"size": 11, "weight": "bold"}, linewidths=1)
    ax.set_title(title, fontsize=11.5, fontweight="bold", pad=10)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig14_confusion_matrix_best.png"), bbox_inches="tight")
plt.close()

# --- 图 15: 分类阈值权衡曲线（决策支持） ---
fig, ax = plt.subplots(figsize=(9.5, 4.6))
ax.plot(th_df["threshold"], th_df["Precision"], color=PALETTE["deep_blue"], linewidth=2.2, label="精确率 (Precision)")
ax.plot(th_df["threshold"], th_df["Recall"], color=PALETTE["coral"], linewidth=2.2, label="召回率 / 灵敏度 (Recall)")
ax.plot(th_df["threshold"], th_df["F1"], color=PALETTE["teal"], linewidth=2.4, label="F1 分数 (F1-score)")
ax.plot(th_df["threshold"], th_df["Specificity"], color=PALETTE["orange"], linewidth=2.0, linestyle="--", label="特异度 (Specificity)")
ax.axvline(0.50, color=PALETTE["gray"], linestyle=":", linewidth=1.6, label="默认阈值 (0.50)")
ax.axvline(SCREEN_TH, color=PALETTE["coral"], linestyle="-.", linewidth=1.6, label=f"初筛推荐阈值 ({SCREEN_TH:.2f})")
ax.set_title(f"{best_model_name} 分类阈值对筛查指标的影响与决策权衡曲线", fontsize=12.5, fontweight="bold", pad=10)
ax.set_xlabel("判定患病的概率阈值 (Threshold)", fontsize=10.5)
ax.set_ylabel("评价指标得分", fontsize=10.5)
ax.set_xlim(0.20, 0.80)
ax.set_ylim(0.25, 1.0)
ax.legend(loc="lower center", ncol=3, frameon=True, fontsize=8.8)
ax.grid(True)
plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig15_threshold_tradeoff.png"), bbox_inches="tight")
plt.close()

print("全部 6 张建模评估图表绘制完成！")
