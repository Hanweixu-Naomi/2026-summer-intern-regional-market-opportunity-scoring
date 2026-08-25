# -*- coding: utf-8 -*-
"""
成渝算力市场机会评分 —— Raw Data -> Analysis
============================================
分 8 个 STEP，每步都会打印检查点（checkpoint），出问题时能立刻定位是哪一步。

方法论：
    Raw Data → 单城市值(带口径/置信度) → 行业值 → 0-100 Score → 加权 Opportunity Score
规则：
    N/A = 缺失，不是 0，不参与标准化、不参与加权（权重重新归一化）
    只有一个城市有数据 → 用该城市数据
    两个城市都有   → 按 STEP 5 的 COMBINE_RULE 合并
    两个城市都没有 → N/A
"""

import re
import unicodedata
import numpy as np
import pandas as pd

# =====================================================================
# STEP 0 —— 配置（要改口径/权重，只改这一块）
# =====================================================================
INPUT_FILE = "Chengdu_Chongqing_Computing_Market_Analysis.xlsx"
OUTPUT_FILE = "Chengdu_Chongqing_Computing_Market_Analysis_scored.xlsx"
RAW_SHEET = "Raw Data"

VARIABLES = [
    "Market Size",
    "Growth",
    "Industry Scale",
    "Computing Relevance",
    "Local Presence",
]

# 每个指标的目标单位（统一口径后的单位）
TARGET_UNIT = {
    "Market Size": "亿元",
    "Growth": "%",
    "Industry Scale": "家",
    "Computing Relevance": "score",
    "Local Presence": "score",
}

# 两地都有数据时的合并方式
#   sum          = 成都 + 重庆（区域总盘子）
#   mean         = 简单平均
#   weighted_mean= 按 Market Size 加权平均（缺权重时自动退化为简单平均）
COMBINE_RULE = {
    "Market Size": "sum",
    "Industry Scale": "sum",
    "Growth": "weighted_mean",       # 权重 = 各自 Market Size
    "Computing Relevance": "mean",
    "Local Presence": "mean",
}

# 原始权重（缺失指标会按 STEP 7 重新归一化）
WEIGHTS = {
    "Market Size Score": 0.25,
    "Growth Score": 0.20,
    "Industry Scale Score": 0.15,
    "Computing Relevance Score": 0.30,
    "Local Presence Score": 0.10,
}

# 1-5 分制指标的满分（用于换算 0-100）
SCORE_MAX = 5

# 行业名归一化：Raw Data 里的写法 -> 报告里的标准名
INDUSTRY_ALIASES = {
    "电子信息/半导体": "电子信息/半导体",
    "汽车": "汽车",
    "高端装备/制造业": "高端装备/制造业",
    "生物医药": "生物医药",
    "新能源": "新能源",
    "新材料": "新材料",
    "航空航天及运输装备": "航空航天",
    "航空航天": "航空航天",
    "软件/信息技术服务业": "软件/信息技术服务业",
    "金融/软件/AI": "软件/信息技术服务业",
}
INDUSTRY_ORDER = [
    "电子信息/半导体", "汽车", "高端装备/制造业", "生物医药",
    "新能源", "新材料", "航空航天", "软件/信息技术服务业",
]
REGIONS = ["成都", "重庆"]

print("STEP 0 ✅ 配置载入完成")


# =====================================================================
# STEP 1 —— 稳健的数值解析器（核心：不把 >12000 / ～1000 / 1.34万亿 丢成 NaN）
# =====================================================================
# 解析结果：(数值, qualifier)
#   qualifier: "exact"    精确值
#              "at_least" 下限值（>、≥、超过、以上、多）→ 真实值 ≥ 该数，评分偏保守
#              "approx"   近似值（~、～、约、左右、近）
#              None       无法解析 → NaN（保持缺失，绝不填 0）

_CN_NUM = {"零":0,"一":1,"二":2,"两":3-1,"三":3,"四":4,"五":5,"六":6,"七":7,"八":8,"九":9}

# 单位 -> 换算到「亿」的倍数
UNIT_TO_YI = {
    "万亿": 10000.0,
    "千亿": 1000.0,
    "百亿": 100.0,
    "亿": 1.0,
    "万": 1e-4,
    "": 1.0,          # 无量纲，交给列级 Unit 处理
}

_AT_LEAST_TOKENS = [">", "＞", "≥", ">=", "超过", "超", "以上", "突破", "达以上", "多于", "不低于"]
_APPROX_TOKENS = ["~", "～", "∼", "约", "大约", "近", "左右", "上下", "接近"]


def parse_value(raw):
    """把 Excel 的 Value 单元格解析成 (float, qualifier)。无法解析返回 (nan, None)。"""
    if raw is None or (isinstance(raw, float) and np.isnan(raw)):
        return np.nan, None
    if isinstance(raw, (int, float, np.integer, np.floating)):
        return float(raw), "exact"

    s = unicodedata.normalize("NFKC", str(raw)).strip()
    if s == "" or s.upper() in {"NA", "N/A", "NAN", "-", "—", "无", "暂无"}:
        return np.nan, None

    s = s.replace(",", "").replace("，", "").replace(" ", "")

    qualifier = "exact"
    for t in _AT_LEAST_TOKENS:
        if t in s:
            qualifier = "at_least"
            s = s.replace(t, "")
    if qualifier == "exact":
        for t in _APPROX_TOKENS:
            if t in s:
                qualifier = "approx"
                s = s.replace(t, "")

    # 去掉货币/计数单位词，但保留量级词（万亿/亿/万）
    s = re.sub(r"(元人民币|人民币|元|家|个|户|家企业)$", "", s)
    s = s.replace("%", "").replace("％", "")

    m = re.search(r"(-?\d+(?:\.\d+)?)\s*(万亿|千亿|百亿|亿|万)?", s)
    if not m:
        return np.nan, None
    num = float(m.group(1))
    scale_word = m.group(2) or ""
    return num, qualifier, scale_word  # 三元组，见 normalize_to_target


def parse_value_full(raw):
    r = parse_value(raw)
    if len(r) == 2:
        return r[0], r[1], ""
    return r


# --- 解析器自测：跑不过就别往下走 -------------------------------------
def _selftest_parser():
    cases = [
        (13400,      (13400.0, "exact", "")),
        ("13400",    (13400.0, "exact", "")),
        (">12000",   (12000.0, "at_least", "")),
        (">1100",    (1100.0,  "at_least", "")),
        ("～1000",    (1000.0,  "approx", "")),
        ("~1193.32", (1193.32, "approx", "")),
        ("约1193亿元", (1193.0,  "approx", "亿")),
        ("1.34万亿",  (1.34,    "exact", "万亿")),
        (">1.2万亿",  (1.2,     "at_least", "万亿")),
        ("超过5000亿", (5000.0,  "at_least", "亿")),
        ("-6.1",     (-6.1,    "exact", "")),
        ("5,503.41", (5503.41, "exact", "")),
        (np.nan,     (np.nan,  None, "")),
        ("N/A",      (np.nan,  None, "")),
    ]
    for inp, exp in cases:
        got = parse_value_full(inp)
        ok = (np.isnan(exp[0]) and np.isnan(got[0])) or abs(got[0] - exp[0]) < 1e-9
        assert ok and got[1] == exp[1] and got[2] == exp[2], f"解析失败 {inp!r}: got={got} exp={exp}"
    print("STEP 1 ✅ 数值解析器自测通过（14 个用例）")


_selftest_parser()


# =====================================================================
# STEP 2 —— 读取 + 补齐合并单元格 + 单位统一
# =====================================================================
def normalize_to_target(num, scale_word, unit_cell, variable):
    """把 (数值, 值内量级词, 列单位) 统一到 TARGET_UNIT[variable]。"""
    if pd.isna(num):
        return np.nan
    target = TARGET_UNIT[variable]
    unit_cell = "" if pd.isna(unit_cell) else unicodedata.normalize("NFKC", str(unit_cell)).strip()

    if target == "亿元":
        # 优先看值里自带的量级词（如 "1.34万亿"），否则看列单位（如 "万亿元"/"亿元"）
        if scale_word:
            return num * UNIT_TO_YI[scale_word]
        for w in ("万亿", "千亿", "百亿", "亿", "万"):
            if w in unit_cell:
                return num * UNIT_TO_YI[w]
        return num  # 单位缺失，按亿元处理（Raw Data 里 Market Size 全部标注为亿元）
    # %、家、score 直接用原值
    return num


raw = pd.read_excel(INPUT_FILE, sheet_name=RAW_SHEET)

# 合并单元格导致 Industry / Region 有大量 NaN → 向下填充
raw["Industry"] = raw["Industry"].ffill()
raw["Region"] = raw["Region"].ffill()
raw["Industry_std"] = raw["Industry"].astype(str).str.replace(r"\s+", "", regex=True).map(INDUSTRY_ALIASES)

unmapped = raw.loc[raw["Industry_std"].isna(), "Industry"].unique()
assert len(unmapped) == 0, f"有行业名没映射上，请补 INDUSTRY_ALIASES: {unmapped}"

parsed = raw["Value"].apply(parse_value_full)
raw["Value_num_raw"] = [p[0] for p in parsed]
raw["Qualifier"] = [p[1] for p in parsed]
raw["_scale_word"] = [p[2] for p in parsed]
raw["Value_std"] = [
    normalize_to_target(n, sw, u, v) if v in TARGET_UNIT else np.nan
    for n, sw, u, v in zip(raw["Value_num_raw"], raw["_scale_word"], raw["Unit"], raw["Variable"])
]

n_rescued = ((raw["Value"].notna()) & (pd.to_numeric(raw["Value"], errors="coerce").isna())
             & (raw["Value_std"].notna())).sum()
print(f"STEP 2 ✅ 读取 {len(raw)} 行；旧代码会丢成 NaN 但本版成功救回的模糊值：{n_rescued} 条")
print(raw.loc[raw["Qualifier"].isin(["at_least", "approx"]),
              ["Industry_std", "Region", "Variable", "Value", "Value_std", "Qualifier"]].to_string(index=False))


# =====================================================================
# STEP 3 —— 长表转宽表：每行 = 一个行业，列 = 成都/重庆 × 指标
# =====================================================================
analysis = pd.DataFrame({"Industry": INDUSTRY_ORDER})

for var in VARIABLES:
    sub = raw[raw["Variable"] == var]
    for region in REGIONS:
        s = (sub[sub["Region"] == region]
             .dropna(subset=["Value_std"])
             .groupby("Industry_std")["Value_std"].first())
        q = (sub[sub["Region"] == region]
             .dropna(subset=["Value_std"])
             .groupby("Industry_std")["Qualifier"].first())
        analysis[f"{region} {var}"] = analysis["Industry"].map(s)
        analysis[f"{region} {var} Qual"] = analysis["Industry"].map(q)

print("STEP 3 ✅ 已按行业整理成都/重庆双列")


# =====================================================================
# STEP 4 —— 合并成行业值（N/A 保持缺失）
# =====================================================================
def combine(row, var):
    cd = row[f"成都 {var}"]
    cq = row[f"重庆 {var}"]
    have_cd, have_cq = pd.notna(cd), pd.notna(cq)

    if not have_cd and not have_cq:
        return np.nan, "N/A"
    if have_cd and not have_cq:
        return cd, "仅成都"
    if have_cq and not have_cd:
        return cq, "仅重庆"

    rule = COMBINE_RULE[var]
    if rule == "sum":
        return cd + cq, "成都+重庆(求和)"
    if rule == "mean":
        return (cd + cq) / 2, "成都/重庆(平均)"
    if rule == "weighted_mean":
        w_cd, w_cq = row["成都 Market Size"], row["重庆 Market Size"]
        if pd.notna(w_cd) and pd.notna(w_cq) and (w_cd + w_cq) > 0:
            return (cd * w_cd + cq * w_cq) / (w_cd + w_cq), "按Market Size加权平均"
        return (cd + cq) / 2, "简单平均(缺权重)"
    raise ValueError(rule)


for var in VARIABLES:
    out = analysis.apply(lambda r: combine(r, var), axis=1)
    analysis[var] = [o[0] for o in out]
    analysis[f"{var} Basis"] = [o[1] for o in out]

print("STEP 4 ✅ 行业值合并完成")
print(analysis[["Industry"] + VARIABLES].round(2).to_string(index=False))


# =====================================================================
# STEP 5 —— 0-100 标准化（NaN 保持 NaN，绝不当 0）
# =====================================================================
def min_max_score(series):
    valid = series.dropna()
    if valid.empty:
        return pd.Series(np.nan, index=series.index)
    lo, hi = valid.min(), valid.max()
    if hi == lo:                      # 全部相等 → 都给 100（差异为零，不产生区分度）
        return series.notna().map({True: 100.0, False: np.nan})
    return (series - lo) / (hi - lo) * 100


analysis["Market Size Score"] = min_max_score(analysis["Market Size"])
analysis["Growth Score"] = min_max_score(analysis["Growth"])
analysis["Industry Scale Score"] = min_max_score(analysis["Industry Scale"])
# 1-5 分制：直接线性映射，不做 min-max（否则会被样本内极值扭曲）
analysis["Computing Relevance Score"] = analysis["Computing Relevance"] / SCORE_MAX * 100
analysis["Local Presence Score"] = analysis["Local Presence"] / SCORE_MAX * 100

for var in ["Market Size", "Growth", "Industry Scale"]:
    n = analysis[var].notna().sum()
    print(f"STEP 5 · {var}: {n}/8 个行业参与标准化，缺失 {8 - n} 个（不参与排名）")


# =====================================================================
# STEP 6 —— 权重重新归一化 + Opportunity Score
# =====================================================================
def opportunity(row):
    num = den = 0.0
    used = []
    for col, w in WEIGHTS.items():
        v = row[col]
        if pd.notna(v):
            num += v * w
            den += w
            used.append(col)
    if den == 0:
        return np.nan, "", ""
    eff = "; ".join(f"{c.replace(' Score','')}={WEIGHTS[c]/den*100:.2f}%" for c in used)
    missing = "; ".join(c.replace(" Score", "") for c in WEIGHTS if c not in used) or "无"
    return num / den, eff, missing


res = analysis.apply(opportunity, axis=1)
analysis["Opportunity Score"] = [r[0] for r in res]
analysis["Effective Weights"] = [r[1] for r in res]
analysis["Missing Metrics"] = [r[2] for r in res]
analysis["Data Coverage"] = analysis[VARIABLES].notna().sum(axis=1).astype(str) + "/5"

analysis["Rank"] = analysis["Opportunity Score"].rank(ascending=False, method="min").astype("Int64")
analysis = analysis.sort_values("Rank").reset_index(drop=True)
print("STEP 6 ✅ Opportunity Score 计算完成（缺失指标已重新归一化权重）")


# =====================================================================
# STEP 7 —— 一致性校验（防止静默出错）
# =====================================================================
errors = []
for _, r in analysis.iterrows():
    for var in VARIABLES:
        cd, cq, val = r[f"成都 {var}"], r[f"重庆 {var}"], r[var]
        if pd.isna(cd) and pd.isna(cq):
            if pd.notna(val):
                errors.append(f"{r['Industry']} / {var}: 两地都缺却算出了值")
        elif pd.isna(val):
            errors.append(f"{r['Industry']} / {var}: 有原始数据却丢失了")
    s = r["Opportunity Score"]
    if pd.notna(s) and not (0 <= s <= 100):
        errors.append(f"{r['Industry']}: Opportunity Score 越界 {s}")
assert not errors, "校验失败:\n" + "\n".join(errors)
print("STEP 7 ✅ 一致性校验通过：N/A 未被当成 0，分数均在 0-100")


# =====================================================================
# STEP 8 —— 输出 Excel（4 张表，可追溯）
# =====================================================================
score_cols = list(WEIGHTS.keys())
main_cols = (["Rank", "Industry"]
             + [c for v in VARIABLES for c in (f"成都 {v}", f"重庆 {v}", v, f"{v} Basis")]
             + score_cols + ["Opportunity Score", "Data Coverage", "Missing Metrics", "Effective Weights"])
result = analysis[main_cols].copy()
num_cols = result.select_dtypes(include=[float]).columns
result[num_cols] = result[num_cols].round(2)

summary = analysis[["Rank", "Industry", "成都 Market Size", "重庆 Market Size"]
                   + score_cols + ["Opportunity Score", "Data Coverage"]].copy()
summary[summary.select_dtypes(include=[float]).columns] = \
    summary.select_dtypes(include=[float]).round(2)

audit = raw[["Industry_std", "Region", "Variable", "Value", "Unit", "Value_std",
             "Qualifier", "Year", "Data Definition", "Source", "URL"]].rename(
    columns={"Industry_std": "Industry", "Value_std": "Value (标准化单位)"})

methodology = pd.DataFrame({
    "项目": ["合并规则-Market Size", "合并规则-Industry Scale", "合并规则-Growth",
             "合并规则-Computing Relevance", "合并规则-Local Presence",
             "单城市有数据", "两城市都没有", "标准化方法", "1-5分指标",
             "缺失处理", "权重-Market Size", "权重-Growth", "权重-Industry Scale",
             "权重-Computing Relevance", "权重-Local Presence", "最终公式",
             "模糊值 at_least", "模糊值 approx"],
    "说明": ["成都 + 重庆（区域总量）", "成都 + 重庆（区域总量）",
             "按两地 Market Size 加权平均，缺权重时用简单平均",
             "成都/重庆平均", "成都/重庆平均",
             "直接采用该城市数据", "N/A，不参与该指标标准化",
             "Min-Max：(X - Min) / (Max - Min) × 100，仅在有数据的行业间进行",
             f"Score = 值 / {SCORE_MAX} × 100（线性映射，不做 Min-Max）",
             "N/A ≠ 0：不参与标准化，不参与加权，剩余权重重新归一化",
             "25%", "20%", "15%", "30%", "10%",
             "Opportunity Score = Σ(指标 Score × 调整后 Weight)",
             "如 >12000：取 12000 作为下限值参与计算，结论偏保守（真实值更高）",
             "如 ～1000：取 1000 作为近似值参与计算，报告中标注为估算"],
})

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as w:
    summary.to_excel(w, sheet_name="Analysis", index=False)
    result.to_excel(w, sheet_name="Analysis (Full)", index=False)
    audit.to_excel(w, sheet_name="Raw Data (Parsed)", index=False)
    methodology.to_excel(w, sheet_name="Methodology", index=False)

print("STEP 8 ✅ 已保存：", OUTPUT_FILE)
print(summary.to_string(index=False))
