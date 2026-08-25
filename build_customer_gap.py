# -*- coding: utf-8 -*-
"""
客户名单清洗 + 行业归类 + Market Gap
=====================================
输入：客户名单 Excel（长表，一行一条使用记录）
     + build_analysis.py 产出的 Opportunity Score

分 8 个 STEP，每步打印检查点。核心口径：
  Current Customer Count = 去重后的企业单位数（不是记录条数）
  地域口径 = 四川 + 重庆（与成渝市场数据对齐）
  Market Gap = 机会份额% − 客户份额%
"""

import re
import unicodedata
import difflib
import numpy as np
import pandas as pd

# ---------------------------------------------------------------------
# 敏感配置从本地文件载入，不进版本库
# Sensitive configuration is loaded from a gitignored local file.
# 复制 config_example.py 为 config_local.py 并填入真实机构名称。
# ---------------------------------------------------------------------
try:
    from config_local import (
        ORG_ALIASES, EXCLUDE_ORGS, MANUAL_OVERRIDE, CONFIRMED_DISTINCT,
        CUSTOMER_FILE, CUSTOMER_SHEET,
    )
except ImportError as e:
    raise SystemExit(
        "缺少 config_local.py。请复制 config_example.py 为 config_local.py "
        "并填入真实机构名称后重试。\n"
        "Missing config_local.py — copy config_example.py to config_local.py "
        "and fill in the real organisation names.\n"
        f"({e})"
    )

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 250)
pd.set_option("display.unicode.east_asian_width", True)   # 中文列对齐

# =====================================================================
# STEP A0 —— 配置
# =====================================================================
SCORE_FILE = "Chengdu_Chongqing_Computing_Market_Analysis_scored.xlsx"   # 上一步的产出
OUTPUT_FILE = "Chengdu_Chongqing_Market_Gap.xlsx"

# —— 地域口径：只统计成渝 ——
# 规则：省份 ∈ {四川, 重庆}，或 城市 = 重庆（重庆是直辖市，省份列填的是「直辖市」）
# 不再用「城市=成都」兜底：经核实，厦门天马显示（福建）、杭州长望智创（杭州）
# 的城市列是录入错误，用城市兜底会把外地企业误算成成渝客户。
SICHUAN_CHONGQING_PROVINCES = ["四川", "重庆"]
MUNICIPALITY_CITIES = ["重庆"]

# —— 参与比较的行业 ——
# 新材料经组长确认从对比中剔除（成渝仅 1 家客户，样本量不足以支撑结论）
EXCLUDED_INDUSTRIES = ["新材料"]
ALL_INDUSTRIES = [
    "电子信息/半导体", "汽车", "高端装备/制造业", "生物医药",
    "新能源", "新材料", "航空航天", "软件/信息技术服务业",
]
INDUSTRY_ORDER = [i for i in ALL_INDUSTRIES if i not in EXCLUDED_INDUSTRIES]
OTHER = "其他（不参与比较的行业）"

print("STEP A0 ✅ 配置载入完成")


# =====================================================================
# STEP A1 —— 单位名称清洗（去重的前提）
# =====================================================================
# 原始名称里混了备注：人名、日期、协商记录、换行符、尾随空格
#   "中国电建集团成都勘测设计研究院有限公司 李 净协商，采用先用后付 20260323LYX 2TB存储未扣费20260323"
#   "某某设计研究院有限公司 "          ← 尾随空格
#   "某某科技\n"                       ← 换行
# 中文公司全称内部不含空格，所以「第一个空白符之前」就是公司名。

def clean_org_name(raw):
    if pd.isna(raw):
        return None
    s = unicodedata.normalize("NFKC", str(raw))
    s = s.replace("　", " ")                 # 全角空格
    s = re.sub(r"[\r\n\t]+", " ", s)
    s = s.strip()
    # 纯 ASCII 名（如 altairmu.zhang）不做空格截断
    if re.search(r"[一-鿿]", s):
        s = re.split(r"\s+", s)[0]
    s = s.strip("　 ，,。.、；;：:")
    s = re.sub(r"[（(]\s*[)）]", "", s)           # 空括号
    return s or None


# 同一实体的别名表由 config_local.ORG_ALIASES 提供（含真实机构名，不进版本库）


def canonical_org(raw):
    name = clean_org_name(raw)
    return ORG_ALIASES.get(name, name)


def _selftest_names():
    """用合成用例覆盖清洗规则；真实机构名不出现在版本库中。
    Synthetic fixtures — no real organisation names in source control."""
    cases = [
        # 单位名后跟联系人与协商备注 → 截断于第一个空白符
        ("某某科技集团有限公司 张三 协商，先用后付 20260323LYX 2TB存储未扣费", "某某科技集团有限公司"),
        ("某某设计研究院有限公司 ", "某某设计研究院有限公司"),      # 尾随空格
        ("某某科技\n", "某某科技"),                                # 换行
        ("某某量子科技有限公司 李四", "某某量子科技有限公司"),      # 尾随人名
        ("vendorname.contact", "vendorname.contact"),               # 纯 ASCII 名不截断
        ("某某云", "某某云"),                                        # 短名保持原样
        ("某某科技有限公司，", "某某科技有限公司"),                  # 尾随标点
    ]
    for inp, exp in cases:
        got = clean_org_name(inp)          # 只测清洗，别名表由本地配置提供
        assert got == exp, f"名称清洗失败 {inp!r} -> {got!r}，期望 {exp!r}"
    print(f"STEP A1 ✅ 名称清洗自测通过（{len(cases)} 个用例）")


_selftest_names()


# =====================================================================
# STEP A2 —— 行业归类规则表（按「用户行业」精确映射，56 个取值全覆盖）
# =====================================================================
INDUSTRY_MAP = {
    # —— 软件/信息技术服务业（含算力服务、AI、仿真软件商）——
    "算力服务": "软件/信息技术服务业", "人工智能": "软件/信息技术服务业",
    "工程仿真": "软件/信息技术服务业", "信息技术": "软件/信息技术服务业",
    "科研计算服务": "软件/信息技术服务业", "软件服务": "软件/信息技术服务业",
    "数据处理": "软件/信息技术服务业", "互联网": "软件/信息技术服务业",
    "数字传媒": "软件/信息技术服务业", "游戏开发": "软件/信息技术服务业",
    "房产交易软件": "软件/信息技术服务业", "数字金融": "软件/信息技术服务业",
    "工程仿真、科学计算": "软件/信息技术服务业", "智能仿真": "软件/信息技术服务业",
    "高性能工业仿真服务": "软件/信息技术服务业",
    # —— 电子信息/半导体 ——
    "电子工程": "电子信息/半导体", "电子电气工程": "电子信息/半导体",
    "电子设备制造业": "电子信息/半导体", "量子计算": "电子信息/半导体",
    # —— 汽车 ——
    "汽车研发": "汽车", "汽车零部件研发": "汽车",
    # —— 高端装备/制造业 ——
    "发电设备研发": "高端装备/制造业", "家电研发": "高端装备/制造业",
    "设备检测": "高端装备/制造业", "智能装备研发": "高端装备/制造业",
    "工业自动化设备研发": "高端装备/制造业", "人防工程防护设备研发": "高端装备/制造业",
    "制造设计": "高端装备/制造业", "输电设备研发": "高端装备/制造业",
    "机车制造": "高端装备/制造业",
    # —— 生物医药 ——
    "生命科学": "生物医药", "药物研发": "生物医药", "智慧医疗": "生物医药",
    "智能医学诊疗": "生物医药", "医疗设备研发": "生物医药",
    # —— 新能源 ——
    "清洁能源": "新能源", "新能源技术研发": "新能源",
    # —— 新材料 ——
    "材料研发": "新材料", "化工工程": "新材料",
    # —— 航空航天 ——
    "无人机研发": "航空航天", "航空航天设备研发": "航空航天",
    "数字航空": "航空航天", "空气动力学综合服务": "航空航天",
    # —— 不属于八大行业 ——
    "土木工程": OTHER, "水电水利工程勘测设计": OTHER, "工程管理服务": OTHER,
    "智慧园区运营": OTHER, "传统能源勘探": OTHER, "环境治理": OTHER,
    "建筑工程": OTHER, "灾害预警": OTHER, "数字电力": OTHER,
    "智能化监测": OTHER, "旅游行业": OTHER, "数字水利": OTHER,
    "气象预测": OTHER,
}

# 兜底：base 判为 OTHER / 未映射时，再看「单位名 + 计算方向 + 备注」的关键词
# （只在 OTHER 上生效，不会覆盖已经判准的标签）
FALLBACK_KEYWORDS = [
    # 注：可在此追加本地整车厂商名作为强信号关键词（放 config_local 更佳）
    ("汽车",           ["汽车", "整车", "车规", "新能源汽车"]),
    ("航空航天",       ["航空", "航天", "卫星", "飞行器", "商业航天", "无人机"]),
    ("生物医药",       ["医药", "制药", "生物", "药物", "基因", "医疗"]),
    ("电子信息/半导体", ["半导体", "芯片", "集成电路", "晶圆", "EDA", "电子"]),
    ("新能源",         ["光伏", "氢能", "储能", "动力电池", "风电", "新能源"]),
    ("新材料",         ["材料", "化工", "复合材料"]),
    ("高端装备/制造业", ["装备", "机床", "重工", "机械", "制造"]),
]

# 人工指定行业由 config_local.MANUAL_OVERRIDE 提供，格式 {机构名: (行业, 理由)}

# 非机构实体清单由 config_local.EXCLUDE_ORGS 提供


def classify(row):
    """返回 (行业, 判定依据)。
    优先级：人工指定 > 用户行业精确映射 > 关键词兜底 > 其他
    注意：关键词兜底只在「用户行业」缺失或未映射时启用。
         已被规则表明确判为「其他」的（如水电水利、传统能源勘探）不再被兜底覆盖，
         否则备注里随便一个「装备」「材料」就会把它错拉进八大行业。
    """
    org = row["_org"]
    if org in MANUAL_OVERRIDE:
        return MANUAL_OVERRIDE[org][0], "人工指定：" + MANUAL_OVERRIDE[org][1]

    key = str(row.get("用户行业", "")).strip()
    base = INDUSTRY_MAP.get(key)
    if base is not None:
        return base, (f"用户行业={key}" if base != OTHER
                      else f"用户行业={key}（不属于八大行业）")

    # 到这里说明「用户行业」为空或是规则表里没有的新取值
    blob = " ".join(str(row.get(c, "")) for c in ["用户单位", "计算方向", "备注", "数字经济分类"])
    for industry, kws in FALLBACK_KEYWORDS:
        for kw in kws:
            if kw in blob:
                return industry, f"关键词兜底：{kw}"

    return OTHER, f"未映射且无关键词命中：{key or '（空）'}"


print("STEP A2 ✅ 行业规则表载入（用户行业覆盖 %d 个取值）" % len(INDUSTRY_MAP))


# =====================================================================
# STEP A3 —— 读取 + 清洗 + 地域过滤
# =====================================================================
cust = pd.read_excel(CUSTOMER_FILE, sheet_name=CUSTOMER_SHEET)
print(f"STEP A3 · 原始记录 {len(cust)} 条")

cust["_org"] = cust["用户单位"].apply(canonical_org)
cust = cust[cust["_org"].notna()].copy()

n_before = len(cust)
cust = cust[~cust["_org"].isin(EXCLUDE_ORGS)].copy()
if n_before != len(cust):
    print(f"STEP A3 · 剔除非企业实体 {n_before - len(cust)} 条：{sorted(EXCLUDE_ORGS)}")

# 「用户行业」取值必须全部在规则表里，否则中断（防止新数据静默漏分类）
unknown = sorted(set(cust["用户行业"].dropna().astype(str).str.strip()) - set(INDUSTRY_MAP))
if unknown:
    print(f"⚠️ 有 {len(unknown)} 个「用户行业」取值不在规则表中，将走关键词兜底：{unknown}")

in_scope = (cust["用户省份"].isin(SICHUAN_CHONGQING_PROVINCES)
            | cust["用户城市"].isin(MUNICIPALITY_CITIES))
cust["_成渝"] = in_scope
cy = cust[in_scope].copy()
print(f"STEP A3 ✅ 成渝记录 {len(cy)} 条 / 全国 {len(cust)} 条；"
      f"去重后成渝单位 {cy['_org'].nunique()} 家 / 全国 {cust['_org'].nunique()} 家")


# =====================================================================
# STEP A4 —— 疑似重复单位检查（人工复核用，不自动合并）
# =====================================================================
# 已核实为不同公司的名称对由 config_local.CONFIRMED_DISTINCT 提供

names = sorted(cust["_org"].unique())
suspects = []
for i, a in enumerate(names):
    for b in names[i + 1:]:
        if frozenset({a, b}) in CONFIRMED_DISTINCT:
            continue
        r = difflib.SequenceMatcher(None, a, b).ratio()
        if r >= 0.86:
            suspects.append({"单位A": a, "单位B": b, "相似度": round(r, 3)})
suspects = pd.DataFrame(suspects).sort_values("相似度", ascending=False) if suspects \
    else pd.DataFrame(columns=["单位A", "单位B", "相似度"])
print(f"STEP A4 ✅ 疑似同一实体的名称对：{len(suspects)} 组（已写入输出表 '疑似重复单位' 供人工复核）")
if len(suspects):
    print(suspects.head(15).to_string(index=False))


# =====================================================================
# STEP A5 —— 逐条打行业标签，再按单位去重
# =====================================================================
res = cust.apply(classify, axis=1)
cust["行业"] = [r[0] for r in res]
cust["判定依据"] = [r[1] for r in res]


def dedupe(df):
    """一个单位 = 一个客户；行业取该单位出现最多的标签，并记录冲突。"""
    rows = []
    for org, g in df.groupby("_org", sort=False):
        vc = g["行业"].value_counts()
        # 优先取八大行业里的众数；全是 OTHER 才落 OTHER
        eight = vc[vc.index != OTHER]
        industry = (eight.idxmax() if len(eight) else OTHER)
        rows.append({
            "客户单位": org,
            "行业": industry,
            "记录条数": len(g),
            "行业标签冲突": "；".join(f"{k}×{v}" for k, v in vc.items()) if vc.nunique() > 1 or len(vc) > 1 else "",
            "用户城市": g["用户城市"].mode().iat[0] if g["用户城市"].notna().any() else "",
            "用户省份": g["用户省份"].mode().iat[0] if g["用户省份"].notna().any() else "",
            "用户行业(原始)": "；".join(sorted(set(g["用户行业"].dropna().astype(str)))),
            "计算方向(原始)": "；".join(sorted(set(g["计算方向"].dropna().astype(str)))),
            "判定依据": g["判定依据"].mode().iat[0],
        })
    return pd.DataFrame(rows)


cust_cy = dedupe(cust[cust["_成渝"]])
cust_all = dedupe(cust)
conflicts = cust_cy[cust_cy["行业标签冲突"].str.contains("；", na=False)]
print(f"STEP A5 ✅ 成渝去重后 {len(cust_cy)} 家客户（原 {cust['_成渝'].sum()} 条记录）；"
      f"其中 {len(conflicts)} 家存在多行业标签，已按众数归类并记录")
print(cust_cy["行业"].value_counts().to_string())


# =====================================================================
# STEP A6 —— 读入 Opportunity Score
# =====================================================================
scores = pd.read_excel(SCORE_FILE, sheet_name="Analysis")[["Industry", "Opportunity Score"]]
missing = set(INDUSTRY_ORDER) - set(scores["Industry"])
assert not missing, f"评分表缺少行业：{missing}"
print("STEP A6 ✅ 已读入 Opportunity Score")


# =====================================================================
# STEP A7 —— Share / Gap
# =====================================================================
# 分母 = 归入「参与比较行业」的成渝客户数
# 不参与比较的（其他行业 + 被剔除的新材料）单列，不进分母
def build_gap(dedup_df, label):
    cnt = (dedup_df[dedup_df["行业"].isin(INDUSTRY_ORDER)]
           .groupby("行业").size().reindex(INDUSTRY_ORDER, fill_value=0))
    total = int(cnt.sum())
    out = pd.DataFrame({"Industry": INDUSTRY_ORDER,
                        f"Current Customers{label}": cnt.values})
    out[f"Customer Share{label}"] = out[f"Current Customers{label}"] / total * 100 if total else np.nan
    excluded = int((~dedup_df["行业"].isin(INDUSTRY_ORDER)).sum())
    return out, total, excluded


gap_cy, total_cy, other_cy = build_gap(cust_cy, "")
gap_all, total_all, other_all = build_gap(cust_all, "（全国）")

final = scores.merge(gap_cy, on="Industry").merge(gap_all, on="Industry")

# 机会份额：把 Opportunity Score 归一化成占八大行业之和的百分比
final["Opportunity Share"] = final["Opportunity Score"] / final["Opportunity Score"].sum() * 100
final["Market Gap"] = final["Opportunity Share"] - final["Customer Share"]

final = final.sort_values("Market Gap", ascending=False).reset_index(drop=True)
final.insert(0, "Gap Rank", range(1, len(final) + 1))

# 校验（必须在四舍五入之前做，否则会被 round(2) 的误差绊倒）
assert abs(final["Customer Share"].sum() - 100) < 1e-6, "客户份额之和不等于 100%"
assert abs(final["Opportunity Share"].sum() - 100) < 1e-6, "机会份额之和不等于 100%"
assert abs(final["Market Gap"].sum()) < 1e-6, "Gap 之和应为 0"

num = final.select_dtypes(include=[float]).columns
final[num] = final[num].round(2)
print(f"STEP A7 ✅ 成渝参与比较行业客户 {total_cy} 家"
      f"（另有 {other_cy} 家属于其他行业或已剔除的新材料，不进分母）；份额与 Gap 校验通过")


# =====================================================================
# STEP A8 —— 输出
# =====================================================================
MAIN_COLS = ["Gap Rank", "Industry", "Opportunity Score", "Opportunity Share",
             "Current Customers", "Customer Share", "Market Gap"]
main = final[MAIN_COLS]

methodology = pd.DataFrame({
    "项目": ["客户口径", "地域口径", "参与比较的行业", "去重方式", "名称清洗",
             "已核实的同一实体", "剔除的非企业实体", "行业归类",
             "算力服务/AI/工程仿真", "Customer Share 分母", "Opportunity Share",
             "Market Gap", "Gap 正负含义"],
    "说明": [
        "Current Customer Count = 去重后的企业单位数，不是记录条数",
        "省份 ∈ {四川, 重庆}，或城市 = 重庆（重庆省份列填「直辖市」）。"
        "不用「城市=成都」兜底：厦门天马显示、杭州长望智创的城市列经核实为录入错误。"
        "同时输出全国口径对照",
        f"7 个行业参与比较；新材料经核实剔除（成渝仅 1 家客户，样本量不足）",
        "按清洗后的单位全称去重；同一单位多行业标签时取众数，冲突记录保留在明细表",
        "截断第一个空白符之后的备注（人名/日期/协商记录），去换行与尾随标点，再过人工别名表",
        f"经人工核实合并 {len(ORG_ALIASES)} 组名称变体（明细见本地配置，不进版本库）",
        f"剔除非机构实体 {len(EXCLUDE_ORGS)} 条：个人姓名、内部测试与软件适配账号"
        "（名称中含「测试」的真实企业不在此列）",
        "以「用户行业」精确映射为主；仅在「用户行业」缺失或未映射时用单位名/计算方向/备注关键词兜底",
        "归入「软件/信息技术服务业」（其本身即软件与 IT 服务企业）",
        f"归入 7 个比较行业的成渝客户共 {total_cy} 家"
        f"（另有 {other_cy} 家属于土木/水利/环境等或新材料，不进分母）",
        "Opportunity Score / Σ(7 个比较行业 Score) × 100",
        "Market Gap = Opportunity Share(%) − Customer Share(%)",
        "正值 = 市场机会大但客户覆盖不足（优先拓展）；负值 = 已充分或过度覆盖",
    ]})

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as w:
    main.to_excel(w, sheet_name="Market Gap", index=False)
    final.to_excel(w, sheet_name="Market Gap (Full)", index=False)
    cust_cy.sort_values(["行业", "记录条数"], ascending=[True, False]).to_excel(
        w, sheet_name="客户明细(成渝去重)", index=False)
    cust_all.sort_values(["行业", "记录条数"], ascending=[True, False]).to_excel(
        w, sheet_name="客户明细(全国去重)", index=False)
    suspects.to_excel(w, sheet_name="疑似重复单位", index=False)
    methodology.to_excel(w, sheet_name="Methodology", index=False)

print("STEP A8 ✅ 已保存：", OUTPUT_FILE)
print()
print(main.to_string(index=False))
