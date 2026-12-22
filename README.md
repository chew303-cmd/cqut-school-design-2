# 基于多维体检数据的心血管疾病风险预测与可解释性分析

重庆理工大学《综合课程设计 II》完整课程设计项目。

| 项目 | 内容 |
|------|------|
| 题目 | 基于多维体检数据的心血管疾病风险预测与可解释性分析 |
| 班级 | 124030301 |
| 学号 | 12408060102 |
| 姓名 | 陈泓伍 |
| 指导老师 | 李唯唯、程勇军、尹静 |
| 时间 | 2027年1月 |

## 项目简介

本项目基于 Kaggle 公开心血管疾病体检数据集（`cardio_train.csv`，70,000 条记录），完成数据清洗、临床衍生特征构造、探索性分析（EDA）、5 类经典机器学习模型对比与 5 折交叉验证调参，以及基于 TreeSHAP 的全局/局部可解释性分析，最终形成规范课程设计报告与可复现代码。

**核心结果一览（测试集，调参后）：**

| 模型 | Accuracy | Precision | Recall | F1 | ROC-AUC |
|------|----------|-----------|--------|----|---------|
| 逻辑回归 (LR) | 0.7279 | 0.7578 | 0.6617 | 0.7065 | 0.7932 |
| 决策树 (DT) | 0.7280 | 0.7375 | 0.6991 | 0.7178 | 0.7963 |
| 随机森林 (RF) | 0.7366 | 0.7572 | 0.6882 | 0.7211 | 0.8010 |
| **XGBoost（最优）** | **0.7347** | **0.7547** | **0.6873** | **0.7194** | **0.8031** |
| LightGBM | 0.7341 | 0.7543 | 0.6861 | 0.7186 | 0.8029 |

**SHAP Top 5 风险因素：** 收缩压 `ap_hi`（37.6%）> 年龄 `age_years`（15.7%）> 胆固醇等级 `cholesterol`（9.7%）> 代谢风险复合分（7.2%）> 平均动脉压 `MAP`（6.2%）。

## 目录结构

```
cvd-risk-prediction/
├── README.md
├── requirements.txt
├── data/
│   ├── raw/cardio_train.csv          # 原始 70,000 条数据
│   └── processed/cardio_cleaned.csv  # 清洗后 68,511 条
├── src/
│   ├── 01_preprocess_eda.py
│   ├── 02_train_models.py
│   ├── 03_shap_analysis.py
│   ├── 04_generate_diagrams_and_code_shots.py
│   └── build_report.py
├── notebooks/cvd_risk_prediction.ipynb
├── figures/                          # 全部 300 dpi 图表与代码截图
├── diagrams/                         # 可编辑 .drawio 流程图源文件
├── results/                          # 模型对比、调参、SHAP 结果
└── report/                           # Word + PDF 课程设计报告
```

## 环境安装与运行

```bash
# 建议使用 Python 3.10+
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\\Scripts\\activate
pip install -r requirements.txt

# 依次运行（也可直接打开 Notebook）
python src/01_preprocess_eda.py
python src/02_train_models.py
python src/03_shap_analysis.py
python src/04_generate_diagrams_and_code_shots.py
python src/build_report.py
```

数据已随仓库提供于 `data/raw/`；如需重新下载：

```bash
pip install kagglehub
python -c "import kagglehub, shutil; p=kagglehub.dataset_download('sulianova/cardiovascular-disease-dataset'); shutil.copy(f'{p}/cardio_train.csv','data/raw/cardio_train.csv')"
```

## 主要图表说明

- `fig01`–`fig09`：探索性分析（目标分布、血压清洗、年龄、BMI、胆固醇/血糖、生活习惯、相关性、核密度）
- `fig10`–`fig15`：模型对比、调参前后、超参数敏感性、ROC/PR、混淆矩阵、阈值权衡
- `fig16`–`fig19`：SHAP 重要性、蜂群图、依赖图、典型个体归因
- `flow01` / `flow02`：整体技术路线图、预处理与建模流程图（配套 `diagrams/*.drawio`）
- `code01`–`code04`：PyCharm 浅色主题风格核心代码截图

## 许可证

本仓库仅用于重庆理工大学课程设计教学与答辩展示。原始数据集版权归 Kaggle/数据贡献者所有。
