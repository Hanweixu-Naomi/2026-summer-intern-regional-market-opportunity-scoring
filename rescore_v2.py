# -*- coding: utf-8 -*-
"""
v2 重打分：Local Presence + Computing Relevance
================================================
Local Presence     ← 成都/重庆五年规划及工信部国家级集群名单（政策地位）
Computing Relevance ← 《算力产业发展方阵2025年科学计算行业发展研究报告》第五章
                      八大典型场景的 2024 年科学计算市场规模

其余数据（Market Size / Growth / Industry Scale）完全不动。
输出新旧并列对照。
"""
import numpy as np
import pandas as pd

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 260)
pd.set_option("display.unicode.east_asian_width", True)

SCORE_FILE = "Chengdu_Chongqing_Computing_Market_Analysis_scored.xlsx"
GAP_FILE = "Chengdu_Chongqing_Market_Gap.xlsx"
OUT = "Chengdu_Chongqing_Scoring_v2.xlsx"

INDUSTRIES = ["电子信息/半导体", "汽车", "高端装备/制造业", "生物医药",
              "新能源", "航空航天", "软件/信息技术服务业"]   # 新材料已剔除

# =====================================================================
# STEP 1 —— Local Presence 重打分（政策地位，1-5）
# =====================================================================
# 标尺：5=国家级先进制造业集群或市级万亿级主导/支柱产业
#      4=市级重点产业/特色优势产业集群/五千亿级支柱，有专项规划和量化目标
#      3=千亿级特色优势集群 或 列入战略性新兴产业目录
#      2=仅在"新星"/未来产业中提及，无独立集群定位
#      1=无明确政策布局
LOCAL_PRESENCE = [
    # 行业, 成都分, 成都依据, 重庆分, 重庆依据
    ("电子信息/半导体", 5,
     "「9+9+10」9大特色优势产业集群之一，目标主营业务收入2万亿元以上；"
     "国家级「成渝地区电子信息先进制造集群」(工信部2022)",
     5,
     "「33618」3大万亿级主导产业集群之一「新一代电子信息制造业」；"
     "国家级「成渝地区电子信息先进制造集群」(工信部2022)"),

    ("汽车", 4,
     "以「智能网联汽车」列入9大战略性新兴产业集群，有专栏专项部署；"
     "目标「打造全国先进汽车制造业产业集群基地」，属努力方向而非既有国家级认定",
     5,
     "「33618」3大万亿级主导产业集群之首「智能网联新能源汽车」；"
     "「打造具有全球影响力的智能网联新能源汽车之都」，产业规模超万亿元"),

    ("高端装备/制造业", 5,
     "9大特色优势产业集群之一，「建成世界级装备制造产业集群」，目标1.2万亿元以上；"
     "国家级「成（都）德（阳）高端能源装备集群」(工信部2021入选/2022启动)",
     4,
     "「33618」3大五千亿级支柱产业集群之一「智能装备及智能制造」，"
     "2027年营业收入目标5000亿元；无独立国家级集群"),

    ("生物医药", 5,
     "9大特色优势产业集群「医药健康」+ 9大战新「生物医药」双重定位；"
     "国家级「成渝地区生物医药集群」(工信部2024)",
     4,
     "「33618」6大千亿级特色优势产业集群之一（市级定位仅3档）；"
     "但为国家级「成渝地区生物医药集群」川渝联合申报方(工信部2024)，取折中4分"),

    ("新能源", 4,
     "9大特色优势产业集群「先进能源」，目标主营业务收入3000亿元；"
     "+ 9大战新「绿色氢能」",
     3,
     "「33618」6大千亿级特色优势产业集群之一「新能源及新型储能」；"
     "「6+3」未来产业中列「氢能核能及新型储能」"),

    ("航空航天", 5,
     "9大战略性新兴产业集群之一；国家级「成德绵自凉航空航天集群」(工信部2024)，成都为核心区",
     2,
     "⚠️「33618」中无航空航天层级，仅18个「新星」产业集群含「卫星互联网」；"
     "「6+3」未来产业含「空天信息」「低空经济」。"
     "注意：重庆原始数据的「铁路、船舶、航空航天和其他运输设备制造业」是合并口径，"
     "主要由轨道交通装备和船舶构成，不能据此赋予高政策层级"),

    ("软件/信息技术服务业", 5,
     "国家级「成都市软件和信息服务集群」(工信部2021先进制造业集群竞赛优胜)；"
     "「中国软件名城」。注意：十五五纲要将其列在生产性服务业，未进9大战新",
     4,
     "「33618」3大五千亿级支柱产业集群之一「软件信息服务」；"
     "「满天星」行动计划2.0，十五五目标主营业务收入8000亿元"),
]

lp = pd.DataFrame(LOCAL_PRESENCE, columns=[
    "Industry", "成都 Local Presence", "成都依据", "重庆 Local Presence", "重庆依据"])
# 行业值 = 两地平均（沿用既定合并规则）
lp["Local Presence"] = (lp["成都 Local Presence"] + lp["重庆 Local Presence"]) / 2
lp["Local Presence Score (v2)"] = lp["Local Presence"] / 5 * 100
print("STEP 1 ✅ Local Presence 重打分完成")
print(lp[["Industry", "成都 Local Presence", "重庆 Local Presence",
          "Local Presence", "Local Presence Score (v2)"]].to_string(index=False))


# =====================================================================
# STEP 2 —— Computing Relevance 重打分（书中 2024 科学计算市场规模）
# =====================================================================
# 归一化方式：Score = 该行业对应场景市场规模 / 最大值 × 100
# 为什么不用 Min-Max：市场规模是比率尺度（有真实零点），
# Min-Max 会把最小的新能源(147.7亿)压成 0 分，等于宣称"新能源毫无算力相关性"，
# 这与书中"新能源科学计算 CAGR 34.3%、2029 年 325.6 亿"的结论直接矛盾。
BOOK_SCENARIO = {
    "电子信息/半导体": ("集成电路", 205.9, "书中独立场景，一一对应"),
    "汽车": ("高端装备", 243.3, "⚠️ 书中「高端装备」场景明确涵盖航空航天、汽车、船舶、半导体，三行业共用此数"),
    "高端装备/制造业": ("高端装备", 243.3, "⚠️ 同上，三行业并列，书中无法进一步区分"),
    "生物医药": ("生物医药", 169.7, "书中独立场景；若并入「合成生物」44.7亿则为 214.4亿"),
    "新能源": ("新能源", 147.7, "书中独立场景，一一对应"),
    "航空航天": ("高端装备", 243.3, "⚠️ 同上；书中「低空经济」场景仅 3.8 亿，量级过小未并入"),
    "软件/信息技术服务业": (None, np.nan,
                            "⚠️ 书中八大场景均为应用侧，不含软件业——软件是科学计算的"
                            "供给侧而非需求侧，书本身无法定义其相关性"),
}

cr = pd.DataFrame([
    {"Industry": k, "书中对应场景": v[0] or "（无对应场景）",
     "2024科学计算市场规模(亿元)": v[1], "口径说明": v[2]}
    for k, v in BOOK_SCENARIO.items()])

max_v = cr["2024科学计算市场规模(亿元)"].max()
cr["Computing Relevance Score (v2)"] = cr["2024科学计算市场规模(亿元)"] / max_v * 100

# 软件业单独定口径：沿用原 Raw Data 的判断依据
# 「软件、AI及信息技术服务涉及大规模数据处理、AI训练/推理、云计算及高性能计算等算力密集型应用」
# 它是算力的直接生产者与最大使用者，相关性取满分，并在报告中注明此格不出自该书。
cr.loc[cr["Industry"] == "软件/信息技术服务业", "Computing Relevance Score (v2)"] = 100.0
cr.loc[cr["Industry"] == "软件/信息技术服务业", "口径说明"] += \
    "。本格取满分 100，依据沿用原 Raw Data 定义，需在报告中注明不出自该书"

print("\nSTEP 2 ✅ Computing Relevance 重打分完成（按 值/最大值×100）")
print(cr[["Industry", "书中对应场景", "2024科学计算市场规模(亿元)",
          "Computing Relevance Score (v2)"]].round(2).to_string(index=False))


# =====================================================================
# STEP 3 —— 合并进原评分表，重算 Opportunity Score
# =====================================================================
old = pd.read_excel(SCORE_FILE, sheet_name="Analysis (Full)")
old = old[old["Industry"].isin(INDUSTRIES)].copy()

new = old[["Industry", "Market Size Score", "Growth Score", "Industry Scale Score",
           "Computing Relevance Score", "Local Presence Score",
           "Opportunity Score"]].rename(columns={
    "Computing Relevance Score": "Computing Relevance Score (v1)",
    "Local Presence Score": "Local Presence Score (v1)",
    "Opportunity Score": "Opportunity Score (v1)"})

new = (new.merge(cr[["Industry", "Computing Relevance Score (v2)", "书中对应场景",
                     "2024科学计算市场规模(亿元)"]], on="Industry")
          .merge(lp[["Industry", "成都 Local Presence", "重庆 Local Presence",
                     "Local Presence Score (v2)"]], on="Industry"))

WEIGHTS = {"Market Size Score": .25, "Growth Score": .20, "Industry Scale Score": .15,
           "Computing Relevance Score": .30, "Local Presence Score": .10}


def opportunity(row, ver):
    num = den = 0.0
    for col, w in WEIGHTS.items():
        v = row[col if col.startswith(("Market", "Growth", "Industry")) else f"{col} ({ver})"]
        if pd.notna(v):
            num += v * w
            den += w
    return num / den if den else np.nan


new["Opportunity Score (v2)"] = new.apply(lambda r: opportunity(r, "v2"), axis=1)
new["Rank (v1)"] = new["Opportunity Score (v1)"].rank(ascending=False, method="min").astype(int)
new["Rank (v2)"] = new["Opportunity Score (v2)"].rank(ascending=False, method="min").astype(int)
new["排名变化"] = new["Rank (v1)"] - new["Rank (v2)"]
new["排名变化"] = new["排名变化"].map(lambda d: "—" if d == 0 else (f"↑{d}" if d > 0 else f"↓{-d}"))

print("\nSTEP 3 ✅ Opportunity Score 重算完成")


# =====================================================================
# STEP 4 —— 重算 Market Gap
# =====================================================================
gap = pd.read_excel(GAP_FILE, sheet_name="Market Gap")[["Industry", "Current Customers"]]
final = new.merge(gap, on="Industry")
# Customer Share 从客户数重算，不要读 Excel 里已四舍五入到两位的那一列，
# 否则份额之和是 99.99 而不是 100，校验会被舍入误差绊倒。
final["Customer Share"] = final["Current Customers"] / final["Current Customers"].sum() * 100

for ver in ["v1", "v2"]:
    s = final[f"Opportunity Score ({ver})"]
    final[f"Opportunity Share ({ver})"] = s / s.sum() * 100
    final[f"Market Gap ({ver})"] = final[f"Opportunity Share ({ver})"] - final["Customer Share"]

for ver in ["v1", "v2"]:
    assert abs(final[f"Market Gap ({ver})"].sum()) < 1e-6, f"{ver} Gap 之和应为 0"
final = final.sort_values("Market Gap (v2)", ascending=False).reset_index(drop=True)
final.insert(0, "Gap Rank (v2)", range(1, len(final) + 1))
print("STEP 4 ✅ Market Gap 重算完成，校验通过")


# =====================================================================
# STEP 5 —— 输出
# =====================================================================
compare = final[["Gap Rank (v2)", "Industry",
                 "Computing Relevance Score (v1)", "Computing Relevance Score (v2)",
                 "Local Presence Score (v1)", "Local Presence Score (v2)",
                 "Opportunity Score (v1)", "Opportunity Score (v2)",
                 "Rank (v1)", "Rank (v2)", "排名变化",
                 "Current Customers", "Customer Share",
                 "Market Gap (v1)", "Market Gap (v2)"]].copy()
numc = compare.select_dtypes(include=[float]).columns
compare[numc] = compare[numc].round(2)

main = final[["Gap Rank (v2)", "Industry", "Opportunity Score (v2)",
              "Opportunity Share (v2)", "Current Customers", "Customer Share",
              "Market Gap (v2)"]].copy()
main.columns = ["Gap Rank", "Industry", "Opportunity Score", "Opportunity Share",
                "Current Customers", "Customer Share", "Market Gap"]
main[main.select_dtypes(include=[float]).columns] = \
    main.select_dtypes(include=[float]).round(2)

with pd.ExcelWriter(OUT, engine="openpyxl") as w:
    main.to_excel(w, sheet_name="Market Gap v2", index=False)
    compare.to_excel(w, sheet_name="v1 vs v2 对照", index=False)
    lp.to_excel(w, sheet_name="Local Presence 打分依据", index=False)
    cr.to_excel(w, sheet_name="Computing Relevance 打分依据", index=False)

print("STEP 5 ✅ 已保存：", OUT)
print()
print(compare[["Industry", "Computing Relevance Score (v1)", "Computing Relevance Score (v2)",
               "Local Presence Score (v1)", "Local Presence Score (v2)",
               "Opportunity Score (v1)", "Opportunity Score (v2)", "排名变化"]].to_string(index=False))
print()
print(main.to_string(index=False))
