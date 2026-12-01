#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""zmodel.py —— 事实包 → 判断层（攻击面、战役、价格带、格式化）

xlsx 与 docx 都从这里取「我方视角」的内容，保证两份交付物口径一致。
要改打法，只改这里，不要改渲染脚本。
"""


# ---------- 格式化 ----------
def money(x, nd=0):
    if x is None:
        return "—"
    return ("{:,.%df}" % nd).format(x)


def pct(x, nd=1):
    return "—" if x is None else ("%.*f%%" % (nd, x * 100))


def sgn(x, nd=0):
    return "—" if x is None else ("%+.*f%%" % (nd, x * 100))


def arrow(seq, nd=2):
    return " → ".join(("%.*f" % (nd, v)) for v in seq)


# ---------- 常用派生量 ----------
def basics(F):
    m, c, f, s, e, t, r = (F["meta"], F["concentration"], F["funnel"], F["sizing"],
                           F["expiry"], F["trend"], F["rhythm"])
    pk = {p["name"]: p for p in F["packages"]}
    vip = pk.get(m["vip_name"], {})
    lows = [p for p in F["packages"] if p["name"] != m["vip_name"]]
    low_max = max(lows, key=lambda p: p["per_month"]) if lows else vip
    low_min = min(lows, key=lambda p: p["per_month"]) if lows else vip
    gap = (vip.get("per_month", 0) / low_max["per_month"]) if low_max.get("per_month") else 0
    gap_price = (vip.get("price", 0) / low_max["price"]) if low_max.get("price") else 0
    mid = m["cfg"].get("our_mid_price") or 499
    return {
        "vip": vip, "lows": lows, "low_max": low_max, "low_min": low_min, "gap": gap, "gap_price": gap_price,
        "our_mid": mid, "our_band": m["cfg"].get("our_band") or "399-599",
        "our_mid_months": m["cfg"].get("our_mid_months") or 6,
        "vip_share": c["cr1"], "d90_share": e["d90_share"],
        "vip_lost_1": vip.get("price", 0), "vip_lost_2": vip.get("price", 0) * 2,
        "drop1": vip.get("price", 0) / s["monthly_rev"] if s["monthly_rev"] else 0,
        "drop2": vip.get("price", 0) * 2 / s["monthly_rev"] if s["monthly_rev"] else 0,
        "lift": mid / low_max["price"] if low_max.get("price") else 0,
    }


# ---------- 价格带地图 ----------
def price_bands(F):
    B = basics(F)
    bands = [("≤10 元/月", 0, 10), ("10-50 元/月", 10, 50), ("50-120 元/月", 50, 120), ("120 元/月以上", 120, 10 ** 9)]
    rows = []
    for label, lo, hi in bands:
        inside = [p for p in F["packages"] if lo <= p["per_month"] < hi]
        if inside:
            sku = "、".join("%s（%s 元/月）" % (p["short"], "%.2f" % p["per_month"]) for p in inside)
            orders = sum(p["orders"] for p in inside)
            rev = sum(p["rev"] for p in inside)
            share = rev / F["meta"]["rev"] if F["meta"]["rev"] else 0
        else:
            sku, orders, rev, share = "（空白）", 0, 0, 0
        per_month = max((p["per_month"] for p in inside), default=None)
        our_pm = B["our_mid"] / B["our_mid_months"]
        if lo <= our_pm < hi:
            pos = ("★主攻：%s 元/%d 个月落在此带，%s"
                   % (B["our_band"], B["our_mid_months"], "正卡断层" if not inside else "正面替换"))
        elif hi <= our_pm * 0.55:
            pos = "不进入：此价位无利润空间，用免费试用替代"
        elif hi <= our_pm:
            pos = "可对标但不必更低：以「自动化 + 即时开通」做差异"
        elif lo >= B["vip"]["per_month"] * 0.85:
            pos = "挖客为主：面向团队/企业，用 SLA、发票、多机管理"
        elif not inside:
            pos = "次级机会：价格带空白，可作高位补充 SKU"
        else:
            pos = "可对标但不必更低：以「自动化 + 即时开通」做差异"
        rows.append({"band": label, "sku": sku, "orders": orders, "rev": rev, "share": share, "pos": pos,
                     "per_month": per_month, "empty": not inside})
    # 我方插入价格带
    our_band_lo = B["our_mid"] / B["our_mid_months"]
    for r in rows:
        label, lo, hi = next(b for b in bands if b[0] == r["band"])
        if lo <= our_band_lo < hi and r["empty"]:
            r["pos"] = "★主攻：%s 元/%d 个月，正卡断层" % (B["our_band"], B["our_mid_months"])
    return rows


# ---------- 攻击面矩阵 ----------
def attacks(F):
    B = basics(F)
    m, c, f, e, r, t = F["meta"], F["concentration"], F["funnel"], F["expiry"], F["rhythm"], F["trend"]
    L = lambda n: "、".join("%s 元" % money(n))
    return [
        dict(id=1, name="中间价位空缺",
             evidence="%s 元直接跳到 %s 元（%.0f 倍断层）；%d 位低价用户 %d 人升级"
                      % (money(B["low_max"]["price"]), money(B["vip"]["price"]), B["gap_price"],
                         f["low_users"], f["upgraded"]),
             action="上线 %s 元 / %d 个月档，月单价定在 %s 元区间，正卡其断层"
                    % (B["our_band"], B["our_mid_months"],
                       "%.0f-%.0f" % (int(B["our_band"].split("-")[0]) / B["our_mid_months"],
                                      int(B["our_band"].split("-")[1]) / B["our_mid_months"])),
             feas="高", cycle="2-4 周", pri="P0",
             kpi="上线 4 周内从该档成交 ≥2 单，且 1 单来自竞品迁移"),
        dict(id=2, name="试用不转化",
             evidence="%d 位低价用户 %d 人升级到 %s 元档" % (f["low_users"], f["upgraded"], money(B["vip"]["price"])),
             action="做「7 天免费试用 + 到期自动专属价 + 站内到期倒计时」，把试用变成可运营线索",
             feas="高", cycle="1-2 周", pri="P0",
             kpi="试用→付费转化率 ≥15%%（对手为 %s）" % pct(f["upgrade_rate"], 0)),
        dict(id=3, name="无续费运营",
             evidence="复购率 %s；90 天内 %d 人到期（%s 单）"
                      % (pct(m["repeat_rate"]), e["d90_users"], e["d90_orders"]),
             action="对到期名单做迁移触达：凭任一平台订阅截图享迁移价（不指名对手）",
             feas="高", cycle="立即", pri="P0",
             kpi="到期窗口内迁移 ≥3 人，且全部成交中档"),
        dict(id=4, name="营收单点依赖",
             evidence="%s 营收来自 %d 单高端档（月均 %.1f 单）"
                      % (pct(c["cr1"]), c["vip_orders"], F["sizing"]["vip_monthly_orders"]),
             action="定向挖其高端客群：主打 SLA、发票合同、多机管理、专属客服（小团队弱项）",
             feas="中", cycle="1-2 月", pri="P1",
             kpi="拿下 ≥1 个团队客户（年单）"),
        dict(id=5, name="周末与夜间真空",
             evidence="周末 %d 单（%s）、凌晨 %d 单；%s 订单在工作日"
                      % (r["weekend_orders"], pct(r["weekend_share"]), r["dawn_orders"], pct(r["workday_share"])),
             action="周末与晚间做内容沉淀：机型兼容答疑、调试教程、开发者社群",
             feas="高", cycle="持续", pri="P1",
             kpi="周末自然搜索进站占比提升，社群周活稳定"),
        dict(id=6, name="渠道不精细（推断）",
             evidence="%d 周内无单日尖峰，峰值周 %d 单也分散在多日；未见来源归因能力"
                      % (len(F["weeks"]), max(w["orders"] for w in F["weeks"])),
             action="我方上线「渠道 × 套餐 × 周」归因看板，同预算打更准",
             feas="高", cycle="2 周", pri="P1",
             kpi="每渠道 ROI 可结算，CPA 逐月下降"),
        dict(id=7, name="最新机型接入（防守）",
             evidence="专设「最新机型」套餐，说明其上新速度是相对优势",
             action="监控其新机型上架到出套餐的间隔；我方补齐热门机型覆盖",
             feas="中", cycle="持续", pri="P1",
             kpi="热门新机上架后 7 天内可服务"),
        dict(id=8, name="极低价档（锚点污染）",
             evidence="最低价档折合 %.2f 元/月，却只卖出 %d 单，主要作用是拉低价格锚"
                      % (B["low_min"]["per_month"], B["low_min"]["orders"]),
             action="不跟价。对外统一为「按机型覆盖与服务保障定价」，避免进入无利润价格战",
             feas="高", cycle="立即", pri="P2",
             kpi="客单价不下滑，转化率不因比价流失"),
        dict(id=9, name="假期零成交",
             evidence="零单周 %s；节后反弹 %s"
                      % (("、".join("第%d周" % w for w in r["zero_weeks"]) or "无"),
                         ("%d 单 / %s 元" % (r["rebound"]["orders"], money(r["rebound"]["rev"]))) if r["rebound"] else "无"),
             action="节前推「节后开工包」预售，锁定积压需求",
             feas="中", cycle="下个长假", pri="P2",
             kpi="节前预售 ≥5 单"),
        dict(id=10, name="服务天花板（推断）",
             evidence="月均 %.1f 单的服务量，真机池与并发上限不明" % (m["n"] / m["span_days"] * 30),
             action="对外强调稳定性与并发能力，用压力测试报告做证明",
             feas="中", cycle="1 月", pri="P2",
             kpi="企业客户询单转化率提升"),
    ]


# ---------- 三个战役 ----------
def battles(F):
    B = basics(F)
    e, r = F["expiry"], F["rhythm"]
    near = [k for k in e["by_month"].keys()][:2]
    near_users = sum(e["by_month"][k]["users"] for k in near) if near else 0
    win = "、".join(near) if near else "最近一个到期月"
    return [
        dict(no="一", name="到期截流", pri="P0", window="到期前 45 天启动，到期前 7 天为触达高峰",
             goal="%s 到期名单 %d 人中迁移 ≥3 人，且全部成交中档而非低价档" % (win, near_users),
             plays="① 做「到期迁移」落地页；② 承接「替代 / 迁移」类意图词；③ 凭公开订阅凭证给迁移价；④ 赠 1 对 1 机型适配指导",
             limits="全程不出现对手名称、不做贬损性比较、不接触其非公开数据",
             budget="以内容与落地页为主，投放做测试性小额投入",
             kpi="迁移 ≥3 人，客单价 ≥%s 元，单客获取成本 <100 元" % money(B["our_mid"])),
        dict(no="二", name="中间档卡位", pri="P0", window="本月内上线",
             goal="4 周内新档成交 ≥2 单，其中至少 1 单来自竞品迁移",
             plays="① 6 个月档，月单价落在 %s 元区间；② 明确不含什么（优先队列、专属客服）；③ 做「怎么选套餐」对照表，做教育而非比价"
                   % "%.0f-%.0f" % (int(B["our_band"].split("-")[0]) / B["our_mid_months"],
                                    int(B["our_band"].split("-")[1]) / B["our_mid_months"]),
             limits="不与对手任何 SKU 做同名或同价对标",
             budget="产品与页面改造成本为主",
             kpi="该档占新增订单 ≥20%，且客单价不低于中档定价"),
        dict(no="三", name="周末内容位", pri="P1", window="本月起持续",
             goal="3 个月内，周末与晚间的自然搜索进站占比明显提升，建起可持续开发者社群",
             plays="① 机型兼容清单、常见报错处理、真机调试实战；② 每周固定 2 篇，周末发布；③ 搜索长尾词承接 + 社群沉淀",
             limits="内容不得暗示对比，不点名",
             budget="人力内容为主，低成本",
             kpi="社群周活稳定，内容带来的注册占比可被归因"),
    ]


# ---------- 三条定价方案（按我方主力价分档）----------
def pricing_options(F):
    B = basics(F)
    vpm = B["vip"]["per_month"]
    mo = B["our_mid_months"]
    rep1 = B["our_mid"] if B["our_mid"] < 600 else 499
    rep2 = B["our_mid"] if 600 <= B["our_mid"] < 1000 else 699
    return [
        dict(band="≤599 元",
             action="以 %s 元/%d 个月（%.1f 元/月）插入断层区间" % (money(rep1), mo, rep1 / mo),
             pos="低其一档、高于其试用档", why="以「比年包轻、比试用靠谱」说服迁移用户",
             mine=B["our_mid"] < 600),
        dict(band="600-999 元",
             action="以 %s 元/%d 个月（%.1f 元/月）为主推，年包定在 %s 元"
                    % (money(rep2), mo, rep2 / mo, money(rep2 * 2.6)),
             pos="中段偏上", why="既高于其试用档，又明显低于 %.2f 元/月的年包" % vpm,
             mine=600 <= B["our_mid"] < 1000),
        dict(band="1,000 元以上", action="不比价，改打「团队/企业」端", pos="不做低价 SKU",
             why="它的高端客户正是目标客群，用服务与商务能力取胜",
             mine=B["our_mid"] >= 1000),
    ]


# ---------- 情报缺口清单 ----------
GAPS = [
    ("它的真实退款率与折扣", "公开评价区、社群反馈、试用其退款流程", "2 周", "校准真实收入，判断价格弹性"),
    ("它的新机型接入速度", "记录热门新机上市日 → 其推出尝鲜套餐的间隔", "持续", "决定我方机型覆盖优先级（防守项）"),
    ("它的服务响应与并发能力", "以个人身份购买最低档，测开通时长、客服响应、高峰期稳定性", "1 周", "找到可对外宣称的差异化点"),
    ("它的渠道结构", "观察其内容发布频率、社群规模、搜索结果占位", "2 周", "判断其获客瓶颈，选择进攻位"),
    ("它的客户行业分布", "从公开案例、评价措辞、咨询问题类型反推", "3 周", "确定团队客户的具体行业，指导商务打法"),
]

RISKS = [
    ("对手降价反击", "它发现低价档流失，可能把试用档降到更低", "不跟价，把竞争拉回「覆盖度 + 服务」；用免费试用吃掉其价格优势"),
    ("对手补上升级链路", "它上线到期提醒与升级折扣", "时间窗口收窄，必须抢在窗口内动手；靠中档产品差异化"),
    ("样本偏差", "样本笔数不足，占比类结论不稳", "所有结论按方向使用；每季度重新拉一次数据校准"),
    ("误判其成本", "它可能以极低成本运营（自动化程度高）", "不做价格战假设；以服务与商务能力为壁垒"),
    ("合规风险", "截流动作中出现指名比较或贬损表述", "对外素材统一走法务口径，删除一切对手名称与暗示"),
]
