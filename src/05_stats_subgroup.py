# -*- coding: utf-8 -*-
"""
05_stats_subgroup.py
轻量补充分析：不重新训练模型、不重算 SHAP，只复用清洗后数据与测试集预测概率。
输出（均写入 data/05/）：
  group_stats_test.csv          患病组/未患病组描述统计与显著性检验
  subgroup_metrics.csv          XGBoost 亚组稳健性指标（性别/年龄/血压/BMI）
  threshold_detail.csv          阈值 0.30–0.65 的筛查指标明细
  typical_cases.csv             3 个典型个体
  extra_stats.json              供报告引用的补充统计量
  calibration_deciles.csv       预测概率十分位校准表
  fig20_subgroup_robustness.png 亚组稳健性对比图
"""
import json, os
import numpy as np
import pandas as pd
from scipy import stats
from sklearn.metrics import roc_auc_score, confusion_matrix
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_01 = os.path.join(BASE, "data", "01")
DATA_02 = os.path.join(BASE, "data", "02")
OUT_DIR = os.path.join(BASE, "data", "05")
os.makedirs(OUT_DIR, exist_ok=True)
RES = OUT_DIR
FIG = OUT_DIR
df = pd.read_csv(os.path.join(DATA_01, "cardio_cleaned.csv"))
te = pd.read_csv(os.path.join(DATA_02, "test_predictions.csv"))

def fp(p):
    return "<0.001" if p < 0.001 else f"{p:.3f}"

# ---------- 1. 组间描述统计与检验 ----------
cont = [("age_years","年龄（岁）"),("height","身高（cm）"),("weight","体重（kg）"),("bmi","BMI（kg/m²）"),
        ("ap_hi","收缩压（mmHg）"),("ap_lo","舒张压（mmHg）"),("pulse_pressure","脉压差（mmHg）"),
        ("map","平均动脉压（mmHg）"),("metabolic_risk_score","代谢风险复合分")]
cat = [("is_male","男性"),("cholesterol","胆固醇等级"),("gluc","血糖等级"),("smoke","吸烟"),("alco","饮酒"),
       ("active","规律运动"),("bp_category","血压分级"),("bmi_category","BMI 分级")]
g0, g1 = df[df.cardio == 0], df[df.cardio == 1]
rows = []
def desc(s):
    q1, q3 = s.quantile([0.25, 0.75])
    return f"{s.mean():.2f}±{s.std():.2f}", f"{s.median():.2f}（{q1:.2f}–{q3:.2f}）"
for c, cn in cont:
    m0, d0 = desc(g0[c]); m1, d1 = desc(g1[c])
    u, p = stats.mannwhitneyu(g1[c], g0[c], alternative="two-sided")
    # rank-biserial 效应量
    rb = 2 * u / (len(g0) * len(g1)) - 1
    rows.append([cn, "连续", m0, d0, m1, d1, "Mann-Whitney U", f"{u:.3e}", fp(p), f"{rb:.3f}"])
for c, cn in cat:
    ct = pd.crosstab(df[c], df.cardio)
    chi2, p, dof, _ = stats.chi2_contingency(ct)
    v = np.sqrt(chi2 / (ct.values.sum() * (min(ct.shape) - 1)))
    if c in ("is_male", "smoke", "alco", "active"):
        lv_desc = lambda g: f"{g[c].mean()*100:.2f}%"
        rows.append([cn + "（占比）", "二分类", lv_desc(g0), "—", lv_desc(g1), "—", "χ²", f"{chi2:.2f}", fp(p), f"{v:.3f}"])
    else:
        for lv in sorted(df[c].unique()):
            f = lambda g: f"{(g[c]==lv).sum()}（{(g[c]==lv).mean()*100:.2f}%）"
            first = lv == sorted(df[c].unique())[0]
            rows.append([f"{cn}={lv}", "分类", f(g0), "—", f(g1), "—", "χ²" if first else "", f"{chi2:.2f}" if first else "", fp(p) if first else "", f"{v:.3f}" if first else ""])
gs = pd.DataFrame(rows, columns=["变量","类型","未患病组_均值±SD","未患病组_中位数(IQR)","患病组_均值±SD","患病组_中位数(IQR)","检验方法","统计量","P值","效应量"])
gs.to_csv(os.path.join(RES, "group_stats_test.csv"), index=False, encoding="utf-8-sig")

# ---------- 2. 亚组稳健性 ----------
TH = 0.42
def metrics(sub, th=TH):
    y = sub.cardio.values; pr = sub.pred_prob.values; yh = (pr >= th).astype(int)
    tn, fpn, fn, tp = confusion_matrix(y, yh, labels=[0, 1]).ravel()
    rec = tp / (tp + fn) if tp + fn else np.nan
    prec = tp / (tp + fpn) if tp + fpn else np.nan
    spec = tn / (tn + fpn) if tn + fpn else np.nan
    f1 = 2 * prec * rec / (prec + rec) if prec + rec else np.nan
    auc = roc_auc_score(y, pr) if len(set(y)) == 2 else np.nan
    # AUC 95% CI（Hanley-McNeil 近似）
    n1, n0 = y.sum(), len(y) - y.sum()
    q1 = auc / (2 - auc); q2 = 2 * auc * auc / (1 + auc)
    se = np.sqrt((auc * (1 - auc) + (n1 - 1) * (q1 - auc ** 2) + (n0 - 1) * (q2 - auc ** 2)) / (n1 * n0))
    brier = np.mean((pr - y) ** 2)
    return dict(n=len(sub), pos_rate=y.mean(), auc=auc, auc_lo=auc - 1.96 * se, auc_hi=auc + 1.96 * se,
                recall=rec, precision=prec, specificity=spec, f1=f1, accuracy=(tp + tn) / len(y),
                mean_prob=pr.mean(), brier=brier, tp=tp, fp=fpn, fn=fn, tn=tn)

te["age_grp"] = pd.cut(te.age_years, [0, 45, 50, 55, 60, 100], right=False, labels=["<45岁","45-49岁","50-54岁","55-59岁","≥60岁"])
te["bmi_grp"] = te.bmi.map(lambda b: 0 if b < 18.5 else 1 if b < 24 else 2 if b < 28 else 3)
subs = [("总体", "全部测试样本", te)]
subs += [("性别", "女性", te[te.is_male == 0]), ("性别", "男性", te[te.is_male == 1])]
subs += [("年龄", a, te[te.age_grp == a]) for a in ["<45岁","45-49岁","50-54岁","55-59岁","≥60岁"]]
bpn = {0: "正常血压", 1: "正常高值", 2: "1级高血压", 3: "2级及以上高血压"}
subs += [("血压分级", bpn[b], te[te.bp_category == b]) for b in range(4)]
bn = {0: "偏瘦", 1: "正常", 2: "超重", 3: "肥胖"}
subs += [("BMI 分级", bn[b], te[te.bmi_grp == b]) for b in range(4)]
out = []
for dim, name, sub in subs:
    m = metrics(sub); m.update(dim=dim, subgroup=name); out.append(m)
sg = pd.DataFrame(out)[["dim","subgroup","n","pos_rate","auc","auc_lo","auc_hi","accuracy","recall","precision","specificity","f1","mean_prob","brier","tp","fp","fn","tn"]]
sg.to_csv(os.path.join(RES, "subgroup_metrics.csv"), index=False, encoding="utf-8-sig")

# 校准：按预测概率十分位
te["bin"] = pd.qcut(te.pred_prob, 10, labels=False)
cal = te.groupby("bin").agg(mean_pred=("pred_prob", "mean"), obs_rate=("cardio", "mean"), n=("cardio", "size")).reset_index()
cal.to_csv(os.path.join(RES, "calibration_deciles.csv"), index=False, encoding="utf-8-sig")

# ---------- 3. 阈值明细 ----------
y = te.cardio.values; pr = te.pred_prob.values
ths = sorted(set([round(0.30 + 0.05 * i, 2) for i in range(8)] + [0.42, 0.50]))
rows = []
for th in ths:
    yh = (pr >= th).astype(int)
    tn, fpn, fn, tp = confusion_matrix(y, yh, labels=[0, 1]).ravel()
    sens = tp / (tp + fn); spec = tn / (tn + fpn); ppv = tp / (tp + fpn); npv = tn / (tn + fn)
    f1 = 2 * ppv * sens / (ppv + sens)
    rows.append([f"{th:.2f}", tp, fpn, fn, tn, sens, spec, ppv, npv, f1, sens + spec - 1, (tp + fpn) / len(y), (tp + tn) / len(y)])
td = pd.DataFrame(rows, columns=["threshold","TP","FP","FN","TN","Sensitivity","Specificity","PPV","NPV","F1","YoudenJ","positive_rate","Accuracy"])
for c in td.columns[5:]: td[c] = td[c].round(4)
td.to_csv(os.path.join(RES, "threshold_detail.csv"), index=False, encoding="utf-8-sig")

# ---------- 4. 典型个体 ----------
cols = ["age_years","is_male","height","weight","bmi","ap_hi","ap_lo","pulse_pressure","map","bp_category","cholesterol","gluc","smoke","alco","active","metabolic_risk_score","cardio","pred_prob"]
hi = te[(te.cardio == 1) & (te.pred_prob > 0.85)].sort_values("pred_prob")
hi = hi.iloc[[len(hi) // 2]]
bd = te[(te.pred_prob >= 0.40) & (te.pred_prob <= 0.45)].copy()
bd["dist"] = (bd.pred_prob - 0.42).abs()
bd = bd.sort_values("dist").head(1)
lo = te[(te.cardio == 0) & (te.pred_prob < 0.12)].sort_values("pred_prob", ascending=False)
lo = lo.iloc[[len(lo) // 2]]
cases = pd.concat([hi.assign(case="高危真阳性"), bd.assign(case="临界灰区"), lo.assign(case="低危真阴性")])
cases[["case"] + cols].to_csv(os.path.join(RES, "typical_cases.csv"), index=False, encoding="utf-8-sig")

# ---------- 5. 补充统计量 ----------
extra = {}
extra["gender"] = {("男" if k else "女"): dict(n=int(len(s)), rate=round(s.cardio.mean() * 100, 2)) for k, s in df.groupby("is_male")}
extra["smoke"] = {int(k): round(s.cardio.mean() * 100, 2) for k, s in df.groupby("smoke")}
extra["alco"] = {int(k): round(s.cardio.mean() * 100, 2) for k, s in df.groupby("alco")}
extra["active"] = {int(k): round(s.cardio.mean() * 100, 2) for k, s in df.groupby("active")}
extra["bmi_cat"] = {int(k): dict(n=int(len(s)), rate=round(s.cardio.mean() * 100, 2)) for k, s in df.groupby("bmi_category")}
extra["bp_cat_n"] = {int(k): int(len(s)) for k, s in df.groupby("bp_category")}
extra["mrs"] = {int(k): dict(n=int(len(s)), rate=round(s.cardio.mean() * 100, 2)) for k, s in df.groupby("metabolic_risk_score")}
extra["pp_groups"] = {str(k): round(s.cardio.mean() * 100, 2) for k, s in df.groupby(pd.cut(df.pulse_pressure, [0, 30, 40, 50, 60, 200], right=False), observed=False)}
extra["chol_gluc_joint"] = {f"{a}-{b}": dict(n=int(len(s)), rate=round(s.cardio.mean() * 100, 2)) for (a, b), s in df.groupby(["cholesterol", "gluc"])}
extra["age_by_gender"] = {f"{a}|{'男' if m else '女'}": round(s.cardio.mean() * 100, 2) for (a, m), s in df.groupby(["age_group", "is_male"], observed=False)}
cm = df[["age_years","ap_hi","ap_lo","pulse_pressure","map","bmi","weight","height"]].corr(method="spearman").round(3)
extra["corr_pairs"] = {"ap_hi~map": cm.loc["ap_hi", "map"], "ap_hi~ap_lo": cm.loc["ap_hi", "ap_lo"], "ap_hi~pulse_pressure": cm.loc["ap_hi", "pulse_pressure"],
                       "map~ap_lo": cm.loc["map", "ap_lo"], "weight~bmi": cm.loc["weight", "bmi"], "height~is_male": round(df[["height","is_male"]].corr(method="spearman").iloc[0,1],3)}
extra["test"] = dict(n=len(te), pos=int(te.cardio.sum()), auc=round(roc_auc_score(y, pr), 4), brier=round(float(np.mean((pr - y) ** 2)), 4),
                     brier_base=round(float(np.mean((y.mean() - y) ** 2)), 4))
extra["cal_max_gap"] = round(float((cal.mean_pred - cal.obs_rate).abs().max()), 4)
json.dump(extra, open(os.path.join(RES, "extra_stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# ---------- 6. 图 20 ----------
plt.rcParams["font.sans-serif"] = ["Noto Sans CJK SC", "Noto Serif CJK SC", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["axes.edgecolor"] = "#5A6570"; plt.rcParams["axes.linewidth"] = 0.8
C = {"auc": "#4F6D8A", "rec": "#B85D4B", "prec": "#5B8A72", "f1": "#C28D4E"}
fig, axes = plt.subplots(1, 3, figsize=(12.6, 4.2), gridspec_kw={"width_ratios": [1, 1.9, 1.6]})
panels = [("性别", axes[0]), ("年龄", axes[1]), ("血压分级", axes[2])]
overall_auc = sg[sg.dim == "总体"].auc.iloc[0]
for dim, ax in panels:
    s = sg[sg.dim == dim].reset_index(drop=True)
    x = np.arange(len(s)); w = 0.2
    ax.bar(x - 1.5 * w, s.auc, w, color=C["auc"], label="ROC-AUC", zorder=3)
    ax.bar(x - 0.5 * w, s.recall, w, color=C["rec"], label="Recall", zorder=3)
    ax.bar(x + 0.5 * w, s.precision, w, color=C["prec"], label="Precision", zorder=3)
    ax.bar(x + 1.5 * w, s.f1, w, color=C["f1"], label="F1", zorder=3)
    ax.errorbar(x - 1.5 * w, s.auc, yerr=[s.auc - s.auc_lo, s.auc_hi - s.auc], fmt="none", ecolor="#2E4057", elinewidth=0.8, capsize=2, zorder=4)
    for xi, v in zip(x - 1.5 * w, s.auc):
        ax.text(xi, 0.03, f"{v:.3f}", ha="center", va="bottom", fontsize=7, rotation=90, color="white")
    ax.axhline(overall_auc, color="#7D8590", ls="--", lw=0.8, zorder=2)
    ax.set_xticks(x)
    ax.set_xticklabels([f"{n}\n(n={k})" for n, k in zip(s.subgroup, s.n)], fontsize=8.5)
    ax.set_ylim(0, 1.0); ax.set_title(f"按{dim}分层", fontsize=11, color="#2E4057")
    ax.grid(axis="y", color="#EAECEF", ls="--", lw=0.55, zorder=0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
axes[0].set_ylabel("指标值（阈值 0.42）", fontsize=10)
axes[0].legend(ncol=4, loc="upper center", bbox_to_anchor=(1.75, 1.2), frameon=False, fontsize=9)
fig.text(0.99, 0.01, f"虚线：总体 ROC-AUC = {overall_auc:.4f}", ha="right", fontsize=8, color="#5A6570")
fig.tight_layout(rect=(0, 0.02, 1, 0.95))
fig.savefig(os.path.join(FIG, "fig20_subgroup_robustness.png"), dpi=220)
print(gs.to_string()); print(sg.round(4).to_string()); print(td.to_string()); print(cases[["case"] + cols].to_string()); print(json.dumps(extra, ensure_ascii=False)); print(cal)
