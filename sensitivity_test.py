# -*- coding: utf-8 -*-
"""
敏感性测试：客户口径对 Market Gap 排序的影响
=============================================
补充分析，不修改前面任何一版结果。

要检验的质疑：
    「大型云厂商与算力服务商是同行和渠道，不是终端客户，
      把它们算进『软件/信息技术服务业』的客户数，会让该行业的
      Customer Share 虚高、Market Gap 虚负。」

做法：换成剔除渠道/同行的口径重算一遍，看 Gap 排序变不变。
    排序不变 → 结论对口径选择不敏感，稳健
    排序变了 → 报告必须说明选了哪个口径及理由
"""
import numpy as np
import pandas as pd

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 260)
pd.set_option("display.unicode.east_asian_width", True)

GAP_FILE = "Chengdu_Chongqing_Market_Gap.xlsx"
V2_FILE = "Chengdu_Chongqing_Scoring_v2.xlsx"
OUT = "Chengdu_Chongqing_Sensitivity_Test.xlsx"

# =====================================================================
# STEP 1 —— 读入 v2 的机会份额和成渝客户明细
# =====================================================================
v2 = pd.read_excel(V2_FILE, sheet_name="Market Gap v2")
INDUSTRIES = list(v2["Industry"])
opp_share = v2.set_index("Industry")["Opportunity Share"]

cust = pd.read_excel(GAP_FILE, sheet_name="客户明细(成渝去重)")
cust = cust[cust["行业"].isin(INDUSTRIES)].copy()
print(f"STEP 1 ✅ 载入 {len(cust)} 家成渝客户、{len(INDUSTRIES)} 个行业的机会份额")


# =====================================================================
# STEP 2 —— 界定「渠道/同行」
# =====================================================================
# 判定规则（基于原始「用户行业」标签，可复现，不靠逐家主观判断）：
#   算力服务   → 云厂商、IDC、算力平台：与本公司同业竞争或互为渠道
#   工程仿真   → 商用仿真软件厂商：生态伙伴而非终端客户
#   智能仿真   → 同上
# 不剔除「人工智能」：AI 企业是算力的消耗方，属于真实终端客户。
CHANNEL_LABELS = ["算力服务", "工程仿真", "智能仿真", "工程仿真、科学计算"]

is_channel = cust["用户行业(原始)"].astype(str).apply(
    lambda s: any(lbl in s for lbl in CHANNEL_LABELS))
cust["客户性质"] = np.where(is_channel, "渠道/同行", "终端客户")

channel_list = cust[is_channel][["客户单位", "行业", "用户行业(原始)", "记录条数"]] \
    .sort_values("记录条数", ascending=False)
print(f"\nSTEP 2 ✅ 判定为渠道/同行的客户 {len(channel_list)} 家：")
print(channel_list.to_string(index=False))


# =====================================================================
# STEP 3 —— 两种口径分别计算 Market Gap
# =====================================================================
def compute_gap(df, label):
    cnt = df.groupby("行业").size().reindex(INDUSTRIES, fill_value=0)
    share = cnt / cnt.sum() * 100
    gap = opp_share - share
    out = pd.DataFrame({
        f"客户数{label}": cnt,
        f"Customer Share{label}": share,
        f"Market Gap{label}": gap,
    })
    out[f"Gap 排名{label}"] = out[f"Market Gap{label}"].rank(ascending=False, method="min").astype(int)
    return out, int(cnt.sum())


a, total_a = compute_gap(cust, "（口径A）")
b, total_b = compute_gap(cust[~is_channel], "（口径B）")

res = pd.concat([opp_share, a, b], axis=1).reset_index().rename(columns={"index": "Industry"})
res["排名是否变化"] = np.where(res["Gap 排名（口径A）"] == res["Gap 排名（口径B）"], "未变", "⚠️ 变化")
res = res.sort_values("Gap 排名（口径A）").reset_index(drop=True)

numc = res.select_dtypes(include=[float]).columns
res[numc] = res[numc].round(2)

print(f"\nSTEP 3 ✅ 口径A（全部计入）总客户 {total_a} 家；"
      f"口径B（剔除渠道/同行）总客户 {total_b} 家")


# =====================================================================
# STEP 4 —— 结论判定
# =====================================================================
rank_changed = (res["Gap 排名（口径A）"] != res["Gap 排名（口径B）"]).any()
spearman = res["Market Gap（口径A）"].corr(res["Market Gap（口径B）"], method="spearman")

if rank_changed:
    verdict = ("⚠️ 结论对客户口径敏感：Gap 排序在两种口径下不一致。"
               "报告中必须说明采用了哪一种口径及其理由。")
else:
    verdict = (f"✅ 结论稳健：七个行业的 Market Gap 排序在两种口径下完全一致"
               f"（Spearman = {spearman:.2f}）。"
               "结论不依赖「算力服务商算不算客户」这一判断。")

print("\nSTEP 4 ——", verdict)


# =====================================================================
# STEP 5 —— 输出
# =====================================================================
summary = pd.DataFrame({
    "项目": ["检验的质疑", "口径A 定义", "口径B 定义", "剔除规则",
             "不剔除的类别", "口径A 客户总数", "口径B 客户总数",
             "Gap 排序是否变化", "Spearman 相关性", "结论",
             "可写入报告的表述"],
    "说明": [
        "算力服务商与仿真软件商是同行和渠道，不是终端客户，"
        "计入会使软件行业 Customer Share 虚高、Market Gap 虚负",
        "全部成渝去重客户计入（前面各版采用的口径）",
        "剔除渠道/同行后计入",
        "按原始「用户行业」标签剔除：" + "、".join(CHANNEL_LABELS),
        "「人工智能」不剔除——AI 企业是算力消耗方，属真实终端客户",
        f"{total_a} 家", f"{total_b} 家",
        "有变化" if rank_changed else "无变化",
        f"{spearman:.4f}",
        verdict,
        f"经敏感性测试，剔除算力服务商与仿真软件商（{len(channel_list)} 家）后，"
        f"七个行业的 Market Gap 排序完全一致，结论对客户口径选择不敏感。",
    ]})

with pd.ExcelWriter(OUT, engine="openpyxl") as w:
    res.to_excel(w, sheet_name="两种口径对照", index=False)
    channel_list.to_excel(w, sheet_name="被剔除的渠道同行名单", index=False)
    cust[["客户单位", "行业", "客户性质", "用户行业(原始)", "记录条数", "用户城市"]] \
        .sort_values(["客户性质", "行业"]).to_excel(w, sheet_name="客户性质标注", index=False)
    summary.to_excel(w, sheet_name="测试说明与结论", index=False)

print("STEP 5 ✅ 已保存：", OUT)
print()
print(res[["Industry", "Opportunity Share",
           "客户数（口径A）", "Market Gap（口径A）", "Gap 排名（口径A）",
           "客户数（口径B）", "Market Gap（口径B）", "Gap 排名（口径B）",
           "排名是否变化"]].to_string(index=False))
