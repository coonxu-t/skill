#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_xlsx.py —— facts.json → 竞对分析工作簿（8 个 Sheet + 5 张原生图表）

用法：
  python3 build_xlsx.py --facts facts.json --out 泽众竞对分析_20261029.xlsx
"""
import argparse
import datetime as dt
import json
import os

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL

import zmodel as M

WD = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
NAVY = "1F3A5F"; RED = "B01C24"; GREY = "F2F2F2"; BAND = "E8EDF4"; LINE = "D0D7E2"
FONT = "微软雅黑"
thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
H_FONT = Font(name=FONT, size=10, bold=True, color="FFFFFF")
B_FONT = Font(name=FONT, size=10)
BOLD = Font(name=FONT, size=10, bold=True)
TITLE = Font(name=FONT, size=16, bold=True, color=NAVY)
SUB = Font(name=FONT, size=9, color="666666")
SECT = Font(name=FONT, size=11, bold=True, color=NAVY)


def sheet(wb, name, widths, freeze=None, tab=None):
    ws = wb.create_sheet(name)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[CL(i)].width = w
    ws.sheet_view.showGridLines = False
    if freeze:
        ws.freeze_panes = freeze
    if tab:
        ws.sheet_properties.tabColor = tab
    return ws


def head(ws, row, cols):
    for i, t in enumerate(cols, 1):
        c = ws.cell(row=row, column=i, value=t)
        c.font = H_FONT
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX
    ws.row_dimensions[row].height = 32


def sect(ws, row, text, ncol):
    c = ws.cell(row=row, column=1, value=text)
    c.font = SECT
    c.fill = PatternFill("solid", fgColor=BAND)
    c.alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    ws.row_dimensions[row].height = 24


def put(ws, row, vals, fmts=None, bold=False, fill=None, wrap_cols=()):
    for i, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = BOLD if bold else B_FONT
        c.border = BOX
        c.alignment = Alignment(horizontal="left" if isinstance(v, str) else "center",
                                vertical="center", wrap_text=(i in wrap_cols))
        if fmts and i <= len(fmts) and fmts[i - 1]:
            c.number_format = fmts[i - 1]
        if fill:
            c.fill = PatternFill("solid", fgColor=fill)


def build(F, out):
    B = M.basics(F)
    m, c, f, s, e, t, r = (F["meta"], F["concentration"], F["funnel"], F["sizing"],
                           F["expiry"], F["trend"], F["rhythm"])
    comp = m["competitor"]
    asof = m["as_of"] or m["last"]
    wb = Workbook()

    # ================= 00 阅读说明 =================
    ws = sheet(wb, "00_阅读说明", [16, 62, 34], tab="808080")
    ws["A1"] = "%s（竞对）拆解 · 竞对分析工作簿" % comp; ws["A1"].font = TITLE
    ws.merge_cells("A1:C1"); ws.row_dimensions[1].height = 34
    ws["A2"] = ("观测口径：成交记录 %s ~ %s，%d 笔订单    分析视角：我方竞争情报    基准日 %s"
                % (m["first"], m["last"], m["n"], asof))
    ws["A2"].font = SUB; ws.merge_cells("A2:C2"); ws.row_dimensions[2].height = 22

    sect(ws, 4, "一、工作表导航", 3)
    head(ws, 5, ["工作表", "内容", "谁用、怎么用"])
    nav = [
        ("01_对手概览", "对手画像卡 + 结构性弱点 + 体量测算", "决策层 5 分钟对齐判断"),
        ("02_成交明细", "%d 笔成交，附到期日与剩余天数" % m["n"], "按到期时间排抢客优先级"),
        ("03_套餐与定价", "量价结构、价格带断层、我方插入点", "定价会直接对着看"),
        ("04_节奏分析", "月/周/星期/时段/小时，带「我方应对」列", "排投放与内容节奏"),
        ("05_到期日历", "%d 人未来 90 天到期，逐月逐人列出" % e["d90_users"], "抢客战役的作战地图"),
        ("06_攻击面矩阵", "10 个攻击面：证据 → 动作 → 可行性 → 优先级", "派活、排期"),
        ("07_图表", "5 张图：量价、剪刀差、周度、星期、到期分布", "截图进汇报"),
    ]
    rr = 6
    for a, b2, cc in nav:
        put(ws, rr, [a, b2, cc], wrap_cols=(2, 3)); ws.row_dimensions[rr].height = 22; rr += 1

    rr += 1
    sect(ws, rr, "二、情报置信度分级（每个判断都应标注等级）", 3); rr += 1
    head(ws, rr, ["等级", "含义", "证据类型"]); rr += 1
    for a, b2, cc in [("A（高）", "数据直接支撑，且口径清楚", "成交时间、套餐、金额、频率的算术结果"),
                      ("B（中）", "方向明确，但受样本或口径限制", "由成交行为反推（如时段推断用户场景）"),
                      ("C（低）", "属于推断/假设，落地前需验证", "无公开数据支撑的推断（如内部运营能力）")]:
        put(ws, rr, [a, b2, cc], wrap_cols=(2, 3)); ws.row_dimensions[rr].height = 26; rr += 1

    rr += 1
    sect(ws, rr, "三、观测边界与使用限制", 3); rr += 1
    head(ws, rr, ["#", "限制", "处理方式"]); rr += 1
    pp = 100.0 / m["n"]
    lim = [
        (1, "样本仅 %d 笔 / %d 天，单笔即可使占比变动 %.1fpp" % (m["n"], m["span_days"], pp),
         "所有比例只作方向判断，不作预测模型输入"),
        (2, "GMV 为标价口径，对手实际退款与折扣未知", "按「乐观上限」理解其收入，我方测算不宜直接对标"),
        (3, "对手成本结构完全不可见", "不对其毛利做任何定量结论，只做定性推断"),
        (4, "无对手流量数据（UV、来源、曝光）", "渠道结论全部降为 C 级，标注为反推"),
        (5, "用户为掩码手机号，无法识别企业与个人", "客群结构只描述「时段行为」不描述「身份」"),
        (6, "本表不得用于对外比价宣传或指名贬损", "仅作内部决策依据，对外沟通另拟口径（合规要求）"),
    ]
    for a, b2, cc in lim:
        put(ws, rr, [a, b2, cc], wrap_cols=(2, 3)); ws.row_dimensions[rr].height = 30; rr += 1

    # ================= 01 对手概览 =================
    ws = sheet(wb, "01_对手概览", [24, 22, 40, 10], freeze="A4", tab=NAVY)
    ws["A1"] = "对手概览 · %s是一台「%s」的小机器" % (comp, "单发动机" if c["cr1"] >= 0.6 else "多引擎")
    ws["A1"].font = TITLE
    ws.merge_cells("A1:D1"); ws.row_dimensions[1].height = 32
    ws["A2"] = "体量、结构、引擎动能、运营空白——这四条决定了我方该怎么打。"
    ws["A2"].font = SUB; ws.merge_cells("A2:D2")

    head(ws, 4, ["项目", "观测值", "推断 / 竞争含义", "置信度"])
    tops = max(w["orders"] for w in F["weeks"]) if F["weeks"] else 0
    profile = [
        ("产品矩阵", "%d 档：%s" % (len(F["packages"]),
                                   "、".join("%s 元/%s 个月" % (M.money(p["price"]), p["months"])
                                            for p in F["packages"])),
         "价格点是否连续，决定用户有没有台阶可上", "A"),
        ("体量（月营收）", "约 %s 元/月，年化约 %.1f 万元" % (M.money(s["monthly_rev"]), s["annual_rev"] / 10000),
         "小团队或个人产品量级。它不是靠规模赢的，服务能力与并发上限有限", "A"),
        ("客单结构", "%d 单 / %d 人，客单价 %s 元，中位数仅 %s 元"
                    % (m["n"], m["users"], m["aov"], M.money(m["median"])),
         "绝大多数用户只付最低价档，付费深度极浅，靠极少数大单撑收入", "A"),
        ("营收集中度", "CR1 %s（最高档 %s 元 %d 单）、HHI %.2f"
                      % (M.pct(c["cr1"]), M.money(B["vip"]["price"]), c["vip_orders"], c["hhi"]),
         "抢走 2 单高端档/月，其月营收即掉 %s，攻击性价比极高" % M.pct(B["drop2"]), "A"),
        ("获客动能", "低价档日单量 %s（%s）"
                    % (M.arrow([x for x in t["low_daily_orders"]]), M.sgn(t["low_orders_pct"])),
         "进水管在变细还是变粗，这是我们时间窗口的判断依据", "A"),
        ("转化链路", "%d 位低价用户，%d 人升级到高端档" % (f["low_users"], f["upgraded"]),
         "缺少试用→付费的产品化路径，等于把最有价值的一段丢掉", "A"),
        ("留存", "复购率 %s（%d/%d），其中同款重复 %d 人"
                % (M.pct(m["repeat_rate"]), len(m["repeat_users"]), m["users"], len(m["same_pkg_repeat"])),
         "没有续费运营，用户到期即流失，天然适合被截流", "A"),
        ("到期节奏", "%d 人（%s）在未来 90 天内到期，共 %d 单"
                    % (e["d90_users"], M.pct(e["d90_share"]), e["d90_orders"]),
         "低端客群在一个季度内整体换血，抢客窗口可精确计时", "A"),
        ("活跃节奏", "%s 订单在工作日，峰值小时 %s，周末 %d 单"
                    % (M.pct(r["workday_share"]),
                       "、".join("%02d" % h["hour"] for h in r["top_hours"]), r["weekend_orders"]),
         "用户为「工作中遇到问题才搜」的需求触发型，周末与夜间是其真空", "B"),
        ("渠道结构", "%d 周内无单日尖峰，峰值周 %d 单分散在多日" % (len(F["weeks"]), tops),
         "判断其几乎无付费投放，增长靠自然流量/口碑（无投放脉冲）", "C"),
        ("节假日表现", "零单周 %s%s"
                     % (("、".join("第%d周" % w for w in r["zero_weeks"]) or "无"),
                        ("，次周反弹 %d 单 %s 元" % (r["rebound"]["orders"], M.money(r["rebound"]["rev"]))) if r["rebound"] else ""),
         "需求被假期积压而非消失，节前预售可截流", "A"),
        ("定价极值档", "最低折合 %.2f 元/月，最高 %.2f 元/月，价格跨 %.0f 倍"
                     % (B["low_min"]["per_month"], B["vip"]["per_month"], B["gap_price"]),
         "中间价位若为空，说明它不是在做产品阶梯，而是在做两段式收割", "A"),
    ]
    rr = 5
    for a, b2, cc, lv in profile:
        put(ws, rr, [a, b2, cc, lv], wrap_cols=(2, 3))
        ws.row_dimensions[rr].height = 34
        rr += 1

    rr += 1
    sect(ws, rr, "结构性弱点（按对我方的可利用度排序）", 4); rr += 1
    head(ws, rr, ["#", "弱点", "证据", "我方可用性"]); rr += 1
    weak = [
        (1, "营收单点依赖", "%s 营收来自 %d 单高端档，月均仅 %.1f 单"
                          % (M.pct(c["cr1"]), c["vip_orders"], s["vip_monthly_orders"]),
         "极高：抢 2 单/月即击穿其半壁"),
        (2, "试用不转化", "%d 位低价用户 %d 人升级（%s）"
                        % (f["low_users"], f["upgraded"], M.pct(f["upgrade_rate"])),
         "极高：把「试用→付费」链路做顺即可吃下整段价值"),
        (3, "无续费运营", "复购 %s，%d 人 90 天内到期" % (M.pct(m["repeat_rate"]), e["d90_users"]),
         "极高：到期日可精确计时，截流成本最低"),
        (4, "中间价位空缺", "%s 元直接跳到 %s 元，%.0f 倍断层"
                          % (M.money(B["low_max"]["price"]), M.money(B["vip"]["price"]), B["gap_price"]),
         "高：用一档 %s 元产品卡位即可截流" % B["our_band"]),
        (5, "周末与夜间真空", "周末 %d 单、凌晨 %d 单" % (r["weekend_orders"], r["dawn_orders"]),
         "中高：内容与社群可低成本占位"),
    ]
    for a, b2, cc, d4 in weak:
        put(ws, rr, [a, b2, cc, d4], wrap_cols=(3, 4)); ws.row_dimensions[rr].height = 28; rr += 1

    if F.get("baseline"):
        bl = F["baseline"]
        rr += 1
        sect(ws, rr, "与上期对比（基线基准日 %s）" % bl.get("as_of"), 4); rr += 1
        head(ws, rr, ["指标", "上期", "本期", "变化"]); rr += 1
        cmp_rows = [
            ("订单数", bl["n"], m["n"], m["n"] - bl["n"]),
            ("成交额（元）", bl["rev"], m["rev"], m["rev"] - bl["rev"]),
            ("付费人数", bl["users"], m["users"], m["users"] - bl["users"]),
            ("月均营收（元）", bl["monthly_rev"], s["monthly_rev"], s["monthly_rev"] - bl["monthly_rev"]),
            ("高价档单量", bl["vip_orders"], c["vip_orders"], c["vip_orders"] - bl["vip_orders"]),
            ("低价档单量", bl["low_orders"], c["low_orders"], c["low_orders"] - bl["low_orders"]),
            ("90 天到期人数", bl["d90_users"], e["d90_users"], e["d90_users"] - bl["d90_users"]),
        ]
        for a, o, nw, dd in cmp_rows:
            put(ws, rr, [a, o, nw, ("%+d" % dd) if isinstance(dd, int) else "%+.1f" % dd],
                fmts=[None, "#,##0", "#,##0", None], wrap_cols=())
            rr += 1

    # ================= 02 成交明细 =================
    ws = sheet(wb, "02_成交明细", [6, 12, 10, 7, 12, 16, 30, 9, 12, 12, 9, 10, 22],
               freeze="A5", tab="4472C4")
    ws["A1"] = "成交明细 · %d 笔（含到期日，用于排抢客优先级）" % m["n"]; ws["A1"].font = TITLE
    ws.merge_cells("A1:M1")
    ws["A2"] = "剩余天数 < 90 的标黄、< 30 的标红：这些用户正处于「即将做续费决策」的时点。"
    ws["A2"].font = SUB; ws.merge_cells("A2:M2")
    head(ws, 4, ["序号", "购买日期", "时间", "星期", "时段", "用户", "套餐", "时长\n(月)", "金额\n(元)",
                 "到期日", "剩余\n天数", "复购", "截流优先级"])
    rr = 5
    for x in F["orders"]:
        pri = "高（≤30天）" if x["left"] <= 30 else "中（31-90天）" if x["left"] <= 90 else "低（>90天）"
        put(ws, rr, [x["seq"], dt.date.fromisoformat(x["date"]), x["time"], x["wd"], x["seg"], x["user"],
                     x["pkg"], x["months"], x["amt"], dt.date.fromisoformat(x["expiry"]), x["left"],
                     x["user_seq"], pri],
            fmts=[None, "yyyy-mm-dd", None, None, None, None, None, "0", "#,##0", "yyyy-mm-dd", "0", "0", None],
            fill=("FDECEC" if x["left"] <= 30 else "FFF6E5" if x["left"] <= 90 else None))
        rr += 1
    put(ws, rr, ["合计", None, None, None, None, None, "%d 单" % m["n"], None, m["rev"], None, None, None,
                 "90 天内到期 %d 单" % e["d90_orders"]], bold=True, fill=GREY)
    ws.auto_filter.ref = "A4:M%d" % (rr - 1)

    # ================= 03 套餐与定价 =================
    ws = sheet(wb, "03_套餐与定价", [32, 9, 11, 12, 9, 10, 12, 10, 42], tab="C00000")
    ws["A1"] = "套餐与定价 · 它缺的那一档，就是我们的位置"; ws["A1"].font = TITLE
    ws.merge_cells("A1:I1")
    ws["A2"] = ("价格点从 %s 元直接跳到 %s 元（%.0f 倍），中间是空的——这是本表最值钱的一行。"
                % (M.money(B["low_max"]["price"]), M.money(B["vip"]["price"]), B["gap_price"]))
    ws["A2"].font = SUB; ws.merge_cells("A2:I2")

    sect(ws, 4, "一、量价结构（按营收降序）", 9)
    head(ws, 5, ["套餐", "时长\n(月)", "单价\n(元)", "折合月单价\n(元/月)", "订单数", "订单占比",
                 "销售额\n(元)", "营收占比", "它的定价意图 / 我方插入点"])
    rr = 6
    for p in F["packages"]:
        put(ws, rr, [p["name"], p["months"], p["price"], p["per_month"], p["orders"], p["order_share"],
                     p["rev"], p["rev_share"], p["intent"]],
            fmts=[None, "0", "#,##0", "#,##0.00", "0", "0.0%", "#,##0", "0.0%", None], wrap_cols=(9,))
        ws.row_dimensions[rr].height = 46
        rr += 1
    put(ws, rr, ["合计", None, None, None, m["n"], 1, m["rev"], 1, ""],
        fmts=[None, None, None, None, "0", "0.0%", "#,##0", "0.0%", None], bold=True, fill=GREY)

    rr += 2
    sect(ws, rr, "二、价格带地图（在对数尺度上找空位）", 9); rr += 1
    head(ws, rr, ["价格带（折合月单价）", "对手 SKU", "对手折合月单价", "订单数", "营收", "占其营收",
                  "我方定位建议", "", ""]); rr += 1
    for b2 in M.price_bands(F):
        put(ws, rr, [b2["band"], b2["sku"],
                     ("%.2f" % b2["per_month"]) if b2["per_month"] else "—",
                     b2["orders"], b2["rev"], M.pct(b2["share"], 0), b2["pos"]],
            fmts=[None, None, None, "0", "#,##0", None, None],
            wrap_cols=(7,), fill=("FDECEC" if "主攻" in b2["pos"] else None))
        ws.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=9)
        ws.row_dimensions[rr].height = 30
        rr += 1

    rr += 1
    sect(ws, rr, "三、断层测算：我方一档产品能吃多少", 9); rr += 1
    head(ws, rr, ["测算项", "数值", "", "", "", "", "", "", "说明"]); rr += 1
    d90_pool = e["d90_users"]
    cal = [
        ("断层跨度", "%s → %s 元（%.0f 倍）" % (M.money(B["low_max"]["price"]), M.money(B["vip"]["price"]), B["gap_price"]),
         "对手用户在续费时只有「再买低价档」或「跳到高价档」两个选项"),
        ("对手年度续费用户池", "约 %d 人/季度（90 天内到期）" % d90_pool, "其低价客群在一个季度内整体换血"),
        ("我方按 15% 截流测算", "%d 人/季度" % max(round(d90_pool * 0.15), 1),
         "若客单 %s 元，季度新增约 %s 元；年化约 %s 元"
         % (M.money(B["our_mid"]), M.money(round(d90_pool * 0.15) * B["our_mid"]),
            M.money(round(d90_pool * 0.15) * B["our_mid"] * 4))),
        ("我方按 30% 截流测算", "%d 人/季度" % max(round(d90_pool * 0.30), 2),
         "若客单 %s 元，季度新增约 %s 元；年化约 %s 元"
         % (M.money(B["our_mid"]), M.money(round(d90_pool * 0.30) * B["our_mid"]),
            M.money(round(d90_pool * 0.30) * B["our_mid"] * 4))),
        ("对手高端挖客测算", "1 单 = %s 元 = 其月营收的 %s" % (M.money(B["vip"]["price"]), M.pct(B["drop1"])),
         "挖走 2 单/月即让其月营收 %s" % M.sgn(-B["drop2"])),
    ]
    for a, b2, cc in cal:
        put(ws, rr, [a, b2, None, None, None, None, None, None, cc], wrap_cols=(9,))
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=8)
        ws.row_dimensions[rr].height = 26
        rr += 1

    rr += 1
    sect(ws, rr, "四、月度走势（剪刀差：它在丢低端、守高端）", 9); rr += 1
    head(ws, rr, ["月份", "自然天数", "订单数", "营收(元)", "高价单", "低价单", "低价日均营收", "高价日均营收", "结构判断"])
    rr += 1
    judge = ("低价 %s / 高价 %s（%s→%s）" % (M.sgn(t["low_rev_pct"]), M.sgn(t["vip_rev_pct"]), t["from"], t["to"]))
    for k, v in F["months"].items():
        put(ws, rr, [k, v["days"], v["orders"], v["rev"], v["vip"], v["low"], v["low_daily_rev"], v["vip_daily_rev"],
                     judge],
            fmts=[None, "0", "0", "#,##0", "0", "0", "0.0", "0.0", None], wrap_cols=(9,))
        ws.row_dimensions[rr].height = 26
        rr += 1

    # ================= 04 节奏分析 =================
    ws = sheet(wb, "04_节奏分析", [14, 16, 12, 12, 9, 48], tab="70AD47")
    ws["A1"] = "节奏分析 · 它什么时候有生意，什么时候没有"; ws["A1"].font = TITLE
    ws.merge_cells("A1:F1")
    ws["A2"] = "右侧「我方应对」列可直接派活：它在的时间位我们争，它不在的时间位我们占。"
    ws["A2"].font = SUB; ws.merge_cells("A2:F2")

    rr = 4
    sect(ws, rr, "一、按周（自然周）", 6); rr += 1
    head(ws, rr, ["ISO周", "日期", "订单数", "营收(元)", "备注", "我方应对"]); rr += 1
    peak = max((w["orders"] for w in F["weeks"]), default=0)
    for w in F["weeks"]:
        note, act = "", ""
        if w["partial"]:
            note = "窗口未满"
        elif w["orders"] == 0:
            note, act = "零成交", "低成本内容铺量，承接积压需求"
        elif w["orders"] == peak and peak >= 3:
            note, act = "峰值 %d 单" % w["orders"], "高峰期加投，与其正面争抢"
        elif w["orders"] <= 1:
            note, act = "低谷", "低成本内容铺量，承接长尾搜索"
        put(ws, rr, ["第%d周" % w["week"], w["range"], w["orders"], w["rev"], note, act],
            fmts=[None, None, "0", "#,##0", None, None], wrap_cols=(6,))
        rr += 1
    put(ws, rr, ["合计", "%s-%s" % (F["weeks"][0]["range"].split("-")[0], F["weeks"][-1]["range"].split("-")[1]),
                 m["n"], m["rev"], "%d 周中 %d 周 ≤1 单" % (len(F["weeks"]), sum(1 for w in F["weeks"] if w["orders"] <= 1)), ""],
        bold=True, fill=GREY)

    rr += 2
    sect(ws, rr, "二、按星期（决定预算排期）", 6); rr += 1
    head(ws, rr, ["星期", "订单数", "营收(元)", "订单占比", "", "我方应对"]); rr += 1
    for w in WD:
        v = F["weekday"][w]
        act = ("对手真空：只做内容与社群，不投转化" if w in ("周六", "周日")
               else "主力投放日，预算集中" if v["orders"] >= m["n"] / 7 else "常规投放")
        put(ws, rr, [w, v["orders"], v["rev"], v["orders"] / m["n"] if m["n"] else 0, None, act],
            fmts=[None, "0", "#,##0", "0.0%", None, None], wrap_cols=(6,))
        rr += 1
    put(ws, rr, ["合计", m["n"], m["rev"], 1, None,
                 "工作日 %d / 周末 %d" % (r["workday_orders"], r["weekend_orders"])], bold=True, fill=GREY)

    rr += 2
    sect(ws, rr, "三、按时段（决定推送时间）", 6); rr += 1
    head(ws, rr, ["时段", "订单数", "营收(元)", "订单占比", "", "我方应对"]); rr += 1
    acts = {"凌晨 0-6点": "不做转化，仅保留夜间自助开通能力",
            "上午 6-12点": "09:30-11:00 推送主窗口",
            "下午 12-18点": "13:30-16:00 第二主窗口（对手最强时段）",
            "晚上 18-24点": "19:30-21:00 做内容与社群，不做硬广"}
    for sname, v in F["segments"].items():
        put(ws, rr, [sname, v["orders"], v["rev"], v["orders"] / m["n"] if m["n"] else 0, None, acts[sname]],
            fmts=[None, "0", "#,##0", "0.0%", None, None], wrap_cols=(6,))
        rr += 1

    rr += 2
    sect(ws, rr, "四、按小时（仅列有成交小时）", 6); rr += 1
    head(ws, rr, ["小时", "订单数", "营收(元)", "订单占比", "", "判断"]); rr += 1
    hrev = {}
    for x in F["orders"]:
        hrev[x["hour"]] = hrev.get(x["hour"], 0) + x["amt"]
    peak_hours = [h["hour"] for h in r["top_hours"]]
    for h, cnt in F["hours"].items():
        put(ws, rr, ["%02d:00" % int(h), cnt, hrev.get(int(h), 0), cnt / m["n"] if m["n"] else 0, None,
                     "峰值小时，重点争抢" if int(h) in peak_hours else ""],
            fmts=[None, "0", "#,##0", "0.0%", None, None])
        rr += 1

    # ================= 05 到期日历 =================
    ws = sheet(wb, "05_到期日历", [12, 12, 12, 12, 14, 10, 10, 40], freeze="A5", tab="C00000")
    ws["A1"] = "到期日历 · 可精确计时的抢客地图"; ws["A1"].font = TITLE
    ws.merge_cells("A1:H1"); ws.row_dimensions[1].height = 32
    ws["A2"] = ("对手 %d 位付费用户中，%d 位（%s）在未来 90 天内到期。若它没有续费运营——"
                "这是成本最低、时点最准的一次抢客机会。" % (m["users"], e["d90_users"], M.pct(e["d90_share"])))
    ws["A2"].font = SUB; ws.merge_cells("A2:H2")

    sect(ws, 4, "一、按月汇总（我方战役排期依据）", 8)
    head(ws, 5, ["到期月份", "到期订单数", "涉及用户", "到期金额(元)", "其中高价单", "距今天数", "抢客优先级", "建议动作"])
    rr = 6
    for k, v in e["by_month"].items():
        y, mo = k.split("-")
        days = (dt.date(int(y), int(mo), 1) - dt.date.fromisoformat(asof)).days
        pri = "★★★" if days <= 60 else "★★" if days <= 120 else "★"
        act = ("到期前 7 天触达：迁移价 + 机型对照表" if days <= 60
               else "常规准备，到期前 30 天进入名单" if days <= 120 else "远期名单，季度复核")
        put(ws, rr, ["%s 年 %s 月" % (y, mo), v["orders"], v["users"], v["rev"], v["vip"], max(days, 0), pri, act],
            fmts=[None, "0", "0", "#,##0", "0", "0", None, None],
            fill=("FDECEC" if days <= 60 else "FFF6E5" if days <= 120 else None), wrap_cols=(8,))
        ws.row_dimensions[rr].height = 30
        rr += 1

    rr += 2
    sect(ws, rr, "二、逐人明细（按到期日排序，直接当作战名单）", 8); rr += 1
    head(ws, rr, ["用户", "套餐", "购买日", "到期日", "剩余天数", "金额", "复购", "备注"]); rr += 1
    for x in sorted(F["orders"], key=lambda z: z["expiry"]):
        note = ""
        if x["is_vip"]:
            note = "高价客户：挖客价值最高，但决策链更长"
        elif x["left"] <= 30:
            note = "★即将决策：本周即可触达"
        elif x["left"] <= 90:
            note = "本季度内到期"
        if x["user_seq"] > 1:
            note = (note + " / 已复购").strip(" /")
        put(ws, rr, [x["user"], x["pkg"], dt.date.fromisoformat(x["date"]), dt.date.fromisoformat(x["expiry"]),
                     x["left"], x["amt"], x["user_seq"], note],
            fmts=[None, None, "yyyy-mm-dd", "yyyy-mm-dd", "0", "#,##0", "0", None],
            fill=("FDECEC" if x["left"] <= 30 else "FFF6E5" if x["left"] <= 90 else None), wrap_cols=(8,))
        rr += 1

    # ================= 06 攻击面矩阵 =================
    ws = sheet(wb, "06_攻击面矩阵", [5, 22, 34, 40, 9, 10, 9, 12], tab="C00000")
    ws["A1"] = "攻击面矩阵 · 它对哪、我们打哪"; ws["A1"].font = TITLE
    ws.merge_cells("A1:H1")
    ws["A2"] = "按「可利用度 × 见效速度」排序；P0 为四周内必须动手，P1 为本季度，P2 为观察。"
    ws["A2"].font = SUB; ws.merge_cells("A2:H2")
    head(ws, 4, ["#", "攻击面", "对手暴露的证据", "我方动作", "可行性", "见效周期", "优先级", "成功判据"])
    rr = 5
    for a in M.attacks(F):
        put(ws, rr, [a["id"], a["name"], a["evidence"], a["action"], a["feas"], a["cycle"], a["pri"], a["kpi"]],
            fill=("FDECEC" if a["pri"] == "P0" else "FFF6E5" if a["pri"] == "P1" else None),
            wrap_cols=(3, 4, 8))
        ws.cell(row=rr, column=7).font = Font(name=FONT, size=10, bold=True,
                                             color=RED if a["pri"] == "P0" else "B26B00" if a["pri"] == "P1" else "666666")
        ws.row_dimensions[rr].height = 68
        rr += 1

    # ================= 07 图表 =================
    ws = sheet(wb, "07_图表", [2, 12, 12, 12, 12], tab="7030A0")
    ws["A1"] = "图表 · 量价 / 剪刀差 / 周度 / 星期 / 到期分布"; ws["A1"].font = TITLE
    ws.merge_cells("A1:J1")
    ws["A2"] = "源数据在下方数据区，改动后图表联动。"; ws["A2"].font = SUB
    ws.merge_cells("A2:J2")

    npk = len(F["packages"])
    r0 = 62
    ws.cell(row=r0 - 1, column=1, value="↓ 图表源数据区（图表引用此区域，请勿删除）").font = Font(name=FONT, size=9, color="999999")
    for j, tx in enumerate(["套餐", "订单数", "销售额"], 1):
        ws.cell(row=r0, column=j, value=tx).font = BOLD
    for i, p in enumerate(F["packages"], 1):
        ws.cell(row=r0 + i, column=1, value=p["short"])
        ws.cell(row=r0 + i, column=2, value=p["orders"])
        ws.cell(row=r0 + i, column=3, value=p["rev"])

    nmon = len(F["months"])
    r1 = r0 + max(npk, 3) + 4
    for j, tx in enumerate(["月份", "低价日均营收", "高价日均营收"], 1):
        ws.cell(row=r1, column=j, value=tx).font = BOLD
    for i, (k, v) in enumerate(F["months"].items(), 1):
        ws.cell(row=r1 + i, column=1, value=k)
        ws.cell(row=r1 + i, column=2, value=v["low_daily_rev"])
        ws.cell(row=r1 + i, column=3, value=v["vip_daily_rev"])

    nwk = len(F["weeks"])
    r2 = r1 + max(nmon, 3) + 4
    for j, tx in enumerate(["周次", "订单数"], 1):
        ws.cell(row=r2, column=j, value=tx).font = BOLD
    for i, w in enumerate(F["weeks"], 1):
        ws.cell(row=r2 + i, column=1, value="W%d" % w["week"])
        ws.cell(row=r2 + i, column=2, value=w["orders"])

    r3 = r2 + max(nwk, 3) + 4
    for j, tx in enumerate(["星期", "订单数"], 1):
        ws.cell(row=r3, column=j, value=tx).font = BOLD
    for i, w in enumerate(WD, 1):
        ws.cell(row=r3 + i, column=1, value=w)
        ws.cell(row=r3 + i, column=2, value=F["weekday"][w]["orders"])

    nem = len(e["by_month"])
    r4 = r3 + 10
    for j, tx in enumerate(["到期月份", "到期订单数"], 1):
        ws.cell(row=r4, column=j, value=tx).font = BOLD
    for i, (k, v) in enumerate(e["by_month"].items(), 1):
        ws.cell(row=r4 + i, column=1, value=k)
        ws.cell(row=r4 + i, column=2, value=v["orders"])

    c1 = BarChart(); c1.type = "col"; c1.style = 10
    c1.title = "各档位：单量在低价端，营收在高端"
    c1.add_data(Reference(ws, min_col=2, min_row=r0, max_row=r0 + npk), titles_from_data=True)
    c1.set_categories(Reference(ws, min_col=1, min_row=r0 + 1, max_row=r0 + npk))
    c1.y_axis.title = "订单数"; c1.height = 8; c1.width = 17
    c1.series[0].graphicalProperties.solidFill = NAVY
    l1 = LineChart()
    l1.add_data(Reference(ws, min_col=3, min_row=r0, max_row=r0 + npk), titles_from_data=True)
    l1.y_axis.axId = 200; l1.y_axis.title = "销售额（元）"; l1.y_axis.crosses = "max"
    l1.series[0].graphicalProperties.line.solidFill = RED
    l1.series[0].graphicalProperties.line.width = 24000
    c1 += l1
    ws.add_chart(c1, "A4")

    c2 = LineChart(); c2.style = 12
    c2.title = "剪刀差：低价 %s，高价 %s" % (M.sgn(t["low_rev_pct"]), M.sgn(t["vip_rev_pct"]))
    c2.add_data(Reference(ws, min_col=2, max_col=3, min_row=r1, max_row=r1 + nmon), titles_from_data=True)
    c2.set_categories(Reference(ws, min_col=1, min_row=r1 + 1, max_row=r1 + nmon))
    c2.y_axis.title = "日均营收（元）"; c2.height = 8; c2.width = 17
    c2.series[0].graphicalProperties.line.solidFill = "ED7D31"
    c2.series[1].graphicalProperties.line.solidFill = NAVY
    for si in (0, 1):
        c2.series[si].graphicalProperties.line.width = 26000
        c2.series[si].smooth = False
    ws.add_chart(c2, "E4")

    c3 = BarChart(); c3.type = "col"; c3.style = 10
    c3.title = "周度订单：有无投放脉冲，一眼可见"
    c3.add_data(Reference(ws, min_col=2, min_row=r2, max_row=r2 + nwk), titles_from_data=True)
    c3.set_categories(Reference(ws, min_col=1, min_row=r2 + 1, max_row=r2 + nwk))
    c3.y_axis.title = "订单数"; c3.height = 8; c3.width = 17
    c3.series[0].graphicalProperties.solidFill = "4472C4"
    c3.legend = None
    ws.add_chart(c3, "A22")

    c4 = BarChart(); c4.type = "col"; c4.style = 10
    c4.title = "星期分布：周末是它的真空"
    c4.add_data(Reference(ws, min_col=2, min_row=r3, max_row=r3 + 7), titles_from_data=True)
    c4.set_categories(Reference(ws, min_col=1, min_row=r3 + 1, max_row=r3 + 7))
    c4.y_axis.title = "订单数"; c4.height = 8; c4.width = 17
    c4.series[0].graphicalProperties.solidFill = "70AD47"
    c4.legend = None
    ws.add_chart(c4, "E22")

    c5 = BarChart(); c5.type = "col"; c5.style = 10
    c5.title = "到期分布：谁是抢客高峰"
    c5.add_data(Reference(ws, min_col=2, min_row=r4, max_row=r4 + nem), titles_from_data=True)
    c5.set_categories(Reference(ws, min_col=1, min_row=r4 + 1, max_row=r4 + nem))
    c5.y_axis.title = "到期订单数"; c5.height = 8; c5.width = 17
    c5.series[0].graphicalProperties.solidFill = RED
    c5.legend = None
    ws.add_chart(c5, "A40")

    del wb["Sheet"]
    wb.active = 1
    wb.save(out)
    print("已写出 → %s（%d 个 Sheet）" % (os.path.abspath(out), len(wb.sheetnames)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--facts", "-f", default="facts.json")
    ap.add_argument("--out", "-o", required=True)
    a = ap.parse_args()
    F = json.load(open(a.facts, encoding="utf-8"))
    build(F, a.out)


if __name__ == "__main__":
    main()
