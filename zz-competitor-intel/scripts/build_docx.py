#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_docx.py —— facts.json → 竞对拆解报告（十二章 + 附录，A4 版式）

用法：
  python3 build_docx.py --facts facts.json --out 泽众竞对拆解报告_20261029.docx
  python3 build_docx.py --facts facts.json --judgments j.json --out xxx.docx

--judgments（可选）：覆盖四个核心判断与结语，用于数据形状变化时改写叙事。
  {"verdict": "...", "j1": "...", "j2": "...", "j3": "...", "j4": "...", "closing": "..."}
  文本支持 **加粗** 与 ##加粗标红## 两种行内标记。
"""
import argparse
import datetime as dt
import json

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import zmodel as M

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
RED = RGBColor(0xB0, 0x1C, 0x24)
GREY = RGBColor(0x59, 0x59, 0x59)
HEX_NAVY = "1F3A5F"; HEX_BAND = "E8EDF4"; HEX_RED = "B01C24"

F = None
B = None
doc = None


# ============ 版式工具 ============
def init_doc():
    global doc
    doc = Document()
    sec = doc.sections[0]
    sec.page_height = Cm(29.7); sec.page_width = Cm(21.0)
    sec.top_margin = Cm(2.4); sec.bottom_margin = Cm(2.2)
    sec.left_margin = Cm(2.4); sec.right_margin = Cm(2.4)
    st = doc.styles["Normal"]
    st.font.name = "微软雅黑"; st.font.size = Pt(10.5)
    st.font.color.rgb = RGBColor(0x26, 0x26, 0x26)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    st.paragraph_format.line_spacing = 1.5
    st.paragraph_format.space_after = Pt(4)


def _rpr(run, size=None, bold=None, color=None, italic=None):
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = color
    if italic is not None:
        run.italic = italic
    run.font.name = "微软雅黑"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")


def parse_markup(text):
    """**加粗** / ##加粗标红## → [(text, bold, color)]"""
    parts, buf, i = [], "", 0
    while i < len(text):
        if text.startswith("**", i) or text.startswith("##", i):
            mark = text[i:i + 2]
            end = text.find(mark, i + 2)
            if end > 0:
                if buf:
                    parts.append((buf, False, None)); buf = ""
                seg = text[i + 2:end]
                parts.append((seg, True, RED if mark == "##" else None))
                i = end + 2
                continue
        buf += text[i]; i += 1
    if buf:
        parts.append((buf, False, None))
    return parts


def para(text="", size=10.5, bold=False, color=None, align=None, before=0, after=4, spacing=1.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before); pf.space_after = Pt(after); pf.line_spacing = spacing
    if align == "c":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "r":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if text:
        r = p.add_run(text); _rpr(r, size, bold, color)
    return p


def rich(parts, size=10.5, spacing=1.5, before=0, after=4, indent=True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before); pf.space_after = Pt(after); pf.line_spacing = spacing
    if indent:
        pf.first_line_indent = Cm(0.74)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if isinstance(parts, str):
        parts = parse_markup(parts)
    for t, b, c in parts:
        r = p.add_run(t); _rpr(r, size, b, c)
    return p


def bullet(text, bold_head=None, size=10.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(0.9); pf.first_line_indent = Cm(-0.42)
    pf.space_before = Pt(0); pf.space_after = Pt(3); pf.line_spacing = 1.45
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run("▪  "); _rpr(r, size, True, NAVY)
    if bold_head:
        r2 = p.add_run(bold_head); _rpr(r2, size, True, NAVY)
    r3 = p.add_run(text); _rpr(r3, size, False)
    return p


def h1(num, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(18); pf.space_after = Pt(8); pf.keep_with_next = True
    r = p.add_run("%s  " % num); _rpr(r, 15, True, NAVY)
    r2 = p.add_run(text); _rpr(r2, 15, True, NAVY)
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "12"); b.set(qn("w:space"), "6"); b.set(qn("w:color"), HEX_NAVY)
    pbdr.append(b); pPr.append(pbdr)
    return p


def h2(text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12); pf.space_after = Pt(4); pf.keep_with_next = True
    r = p.add_run(text); _rpr(r, 11.5, True, NAVY)
    return p


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def cell_text(cell, text, size=9, bold=False, color=None, align="l"):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    if align == "c":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "r":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(str(text)); _rpr(r, size, bold, color)


def table(headers, rows, widths, aligns=None, first_col_bold=False, fsize=9, hdr_bg=HEX_NAVY, wraps=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:%s" % edge)
        e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0"); e.set(qn("w:color"), "C9D1DC")
        borders.append(e)
    tblPr.append(borders)
    for i, hh in enumerate(headers):
        c = t.rows[0].cells[i]
        cell_text(c, hh, fsize, True, RGBColor(0xFF, 0xFF, 0xFF), "c")
        shade(c, hdr_bg)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            al = (aligns[i] if aligns else "l")
            cell_text(cells[i], v, fsize, first_col_bold and i == 0, None, al)
    total = sum(widths)
    scale = 15.9 / total if total > 15.9 else 1.0
    scaled = [w * scale for w in widths]
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:type"), "dxa"); tblW.set(qn("w:w"), str(int(sum(scaled) * 567)))
    tblPr.append(tblW)
    layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed"); tblPr.append(layout)
    for row in t.rows:
        for i, w in enumerate(scaled):
            row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def callout(title, body, color=HEX_BAND, accent=HEX_NAVY):
    t = doc.add_table(rows=1, cols=1)
    t.autofit = False
    tblPr = t._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, sz, col in (("top", 4, "C9D1DC"), ("bottom", 4, "C9D1DC"), ("right", 4, "C9D1DC"),
                          ("left", 18, accent), ("insideH", 0, "auto"), ("insideV", 0, "auto")):
        e = OxmlElement("w:%s" % edge)
        e.set(qn("w:val"), "single" if sz else "none"); e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0"); e.set(qn("w:color"), col)
        borders.append(e)
    tblPr.append(borders)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:type"), "dxa"); tblW.set(qn("w:w"), str(int(15.9 * 567)))
    tblPr.append(tblW)
    layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed"); tblPr.append(layout)
    c = t.rows[0].cells[0]
    c.width = Cm(15.9)
    shade(c, color)
    c.text = ""
    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.3
    r = p.add_run(title); _rpr(r, 10, True, NAVY)
    p2 = c.add_paragraph()
    p2.paragraph_format.space_after = Pt(4); p2.paragraph_format.line_spacing = 1.35
    for seg, bold, col in parse_markup(body):
        r2 = p2.add_run(seg); _rpr(r2, 9.5, bold, col)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def footer_page(text):
    f = doc.sections[0].footer
    p = f.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("%s    |    " % text)
    _rpr(r, 8, False, GREY)
    fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE")
    rr = OxmlElement("w:r"); t = OxmlElement("w:t"); t.text = "1"
    rr.append(t); fld.append(rr); p._p.append(fld)


# ============ 默认判断文本 ============
def default_judgments(F, B):
    m, c, f, s, e, t, r = (F["meta"], F["concentration"], F["funnel"], F["sizing"],
                           F["expiry"], F["trend"], F["rhythm"])
    comp = m["competitor"]
    verdict = ("%s是一台「%s」的小机器：月流水约 %s 元，%s 营收来自 %s 元档，"
               "而它 %d 位低价用户里%s。更关键的是——%d 位付费用户（%s）会在未来 90 天内到期。"
               "这不是一个要靠产品力去打败的对手，而是一个到期日可以精确计时的客户池。"
               % (comp, "单发动机" if c["cr1"] >= 0.6 else "多引擎", M.money(s["monthly_rev"]),
                  M.pct(c["cr1"]), M.money(B["vip"]["price"]), f["low_users"],
                  ("一个人都没升级" if f["upgraded"] == 0 else "只有 %d 人升级" % f["upgraded"]),
                  e["d90_users"], M.pct(e["d90_share"])))
    j1 = ("##%s 的营收来自 %s 元档##，全期只有 %d 单，月均 %.1f 单。折算下来月流水约 %s 元、年化约 %.1f 万元——"
          "这是小团队或个人产品的量级。竞争含义有两个：从它手里抢 2 单高价档/月，它的月营收就掉 %s；"
          "所以不要用「打败一家公司」的框架去想它，那会高估它；用「抢一批到期用户」的框架，才打得准。"
          % (M.pct(c["cr1"]), M.money(B["vip"]["price"]), c["vip_orders"], s["vip_monthly_orders"],
             M.money(s["monthly_rev"]), s["annual_rev"] / 10000, M.pct(B["drop2"])))
    j2 = ("低价档日单量依次是 %s 单/天（%s，按自然日折算），从首月到末月 %s；该档日均营收 %s。"
          "同期高价档日均营收 %s。两条线%s——这就是典型的##「存量守高端、增量在枯竭」##。"
          % (M.arrow(t["low_daily_orders"]), " / ".join(t["months"]), M.sgn(t["low_orders_pct"]),
             " → ".join("%.1f" % v for v in t["low_daily_rev"]) + " 元" if len(t["low_daily_rev"]) > 1
             else "%.1f 元" % t["low_daily_rev"][0],
             " → ".join("%.1f" % v for v in t["vip_daily_rev"]) + " 元" if len(t["vip_daily_rev"]) > 1
             else "%.1f 元" % t["vip_daily_rev"][0],
             "明确分叉" if (t["vip_rev_pct"] or 0) > 0 > (t["low_rev_pct"] or 0) else "同步变化"))
    if f["upgraded"] == 0:
        j3 = ("%d 位买过低价档的用户，##%d 人升级到 %s 元档##。复购的 %d 个人买的还是同款。"
              "这说明它大概是「一次性售卖」的产品逻辑：没有到期提醒、没有升级入口、没有差价抵扣。"
              "它把最有价值的一段——用户试用后的转化——整段丢掉了。这一段，是我们最该捡的。"
              % (f["low_users"], f["upgraded"], M.money(B["vip"]["price"]), len(m["same_pkg_repeat"])))
    else:
        j3 = ("%d 位买过低价档的用户中，%d 人升级到 %s 元档（升级率 %s）；复购率 %s，其中 %d 人是同款重复购买。"
              "##它已经具备一部分升级链路，这段不再是「空白」，而是「效率问题」##——我方要比它更快、更自动。"
              % (f["low_users"], f["upgraded"], M.money(B["vip"]["price"]), M.pct(f["upgrade_rate"]),
                 M.pct(m["repeat_rate"]), len(m["same_pkg_repeat"])))
    nxt = list(e["by_month"].keys())[:3]
    j4 = ("按套餐时长推算到期日：%d 位用户（占其付费用户的 %s）在未来 90 天内到期，"
          "分布为 %s。结合上一条（几乎无续费运营），可以推出：##这批用户到期时，大概率不会收到任何来自对手的续费触达。##"
          "这是成本最低、时点最准、且只有一次的机会——他们到期后若换平台，迁移成本极低。"
          % (e["d90_users"], M.pct(e["d90_share"]),
             "、".join("%s 月 %d 人" % (k[5:].lstrip("0"), e["by_month"][k]["users"]) for k in nxt)))
    closing = ("%s 不是我们要打败的对手，它是一份免费的答案。它用 %d 笔成交告诉我们："
               "这个市场里有人愿意付 %s 元、有人只肯付 %s 元、决策发生在%s、而中间那一档%s。"
               "我们真正要做的三件事，按顺序是：##先把中间那一档补上，再把试用转付费的链路做顺，"
               "最后在到期名单最密集的那一周，站在他们能找到的地方。##"
               % (comp, m["n"], M.money(B["vip"]["price"]), M.money(B["low_max"]["price"]),
                  "工作日白天" if r["workday_share"] > 0.85 else "分散在全天",
                  "没人做" if any(b["empty"] for b in M.price_bands(F)) else "被对手占着"))
    return {"verdict": verdict, "j1": j1, "j2": j2, "j3": j3, "j4": j4, "closing": closing}


# ============ 正文 ============
def build(F_, out, judgments=None):
    global F, B, doc
    F = F_
    B = M.basics(F)
    m, c, f, s, e, t, r = (F["meta"], F["concentration"], F["funnel"], F["sizing"],
                           F["expiry"], F["trend"], F["rhythm"])
    comp = m["competitor"]
    cat = m["category"] or ""
    asof = m["as_of"] or m["last"]
    J = default_judgments(F, B)
    if judgments:
        J.update({k: v for k, v in judgments.items() if v})

    pk_rows = [[p["short"], "%s 元 / %.2f 元" % (M.money(p["price"]), p["per_month"]),
                p["selling_point"] or "—", "%d 单，占 %s 营收" % (p["orders"], M.pct(p["rev_share"])),
                p["intent"] or "—"] for p in F["packages"]]

    init_doc()

    # ---------- 封面 ----------
    for _ in range(2):
        para("", after=0)
    para("COMPETITIVE  INTELLIGENCE  ·  INTERNAL ONLY", 8.5, True, GREY, "l", after=6)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(54); p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.25
    r_ = p.add_run("%s拆解\n它缺的那一档，就是我们的位置" % comp)
    _rpr(r_, 27, True, NAVY)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    r_ = p.add_run("从 %d 笔成交反推一个对手的结构、节奏与到期窗口" % m["n"])
    _rpr(r_, 13, False, RED)

    t_ = doc.add_table(rows=1, cols=1)
    cc = t_.rows[0].cells[0]; cc.text = ""
    p = cc.paragraphs[0]
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "18"); b.set(qn("w:space"), "1"); b.set(qn("w:color"), HEX_NAVY)
    pbdr.append(b); pPr.append(pbdr)

    for _ in range(3):
        para("", after=0)

    meta = [
        ("分析对象", "%s · %s（%d 档套餐）" % (comp, cat or "在线服务", len(F["packages"]))),
        ("观测窗口", "%s — %s（共 %d 天）" % (m["first"], m["last"], m["span_days"])),
        ("样本规模", "%d 笔成交 / %d 位付费用户 / 成交额 %s 元" % (m["n"], m["users"], M.money(m["rev"]))),
        ("体量测算", "月均约 %s 元，年化约 %.1f 万元" % (M.money(s["monthly_rev"]), s["annual_rev"] / 10000)),
        ("文档性质", "内部竞争情报：仅作决策参考，不得对外使用"),
        ("成稿日期", "%s 年 %s 月 %s 日" % tuple(asof.split("-")[i].lstrip("0") for i in range(3))),
    ]
    t_ = doc.add_table(rows=0, cols=2)
    t_.autofit = False
    for k, v in meta:
        cells = t_.add_row().cells
        cell_text(cells[0], k, 9, True, GREY)
        cell_text(cells[1], v, 9.5, False)
        cells[0].width = Cm(2.6); cells[1].width = Cm(12.0)

    for _ in range(4):
        para("", after=0)
    callout("一句话结论", J["verdict"], HEX_BAND, HEX_RED)
    doc.add_page_break()

    # ---------- 一 ----------
    h1("一", "判断与窗口：四个判断、三个窗口")
    rich([("这份拆解的依据是 %s %d 天内 %d 笔成交的完整记录。样本不大，但足以回答三个问题："
           "它靠什么赚钱、它的钱在变多还是变少、它的用户什么时候会做下一次决策。答案对我们是好消息："
           % (comp, m["span_days"], m["n"]), False, None),
          ("它没有运营，只有产品。", True, RED)])
    h2("判断一：它的营收是一台单发动机，而且排量很小（证据 %s）" % ("A" if m["n"] >= 20 else "B"))
    rich(J["j1"])
    h2("判断二：它的进水管在变细还是变粗（证据 A）")
    rich(J["j2"])
    h2("判断三：它没有「试用→付费」这条链路（证据 A）")
    rich(J["j3"])
    h2("判断四：它的用户会集中到期，而它不会去接（证据 A）")
    rich(J["j4"])

    h2("三个窗口（按紧迫度）")
    nxt = list(e["by_month"].keys())[:2]
    near = sum(e["by_month"][k]["users"] for k in nxt)
    table(["优先级", "窗口", "时点", "为什么必须抓", "成功判据"],
          [["P0", "到期截流", "%s 起，主攻 %s 月" % (dt.date.fromisoformat(asof).isoformat(), nxt[0][5:] if nxt else "次"),
            "%d 位用户集中到期，对手无触达机制" % e["d90_users"], "到期窗口内迁移 ≥3 人"],
           ["P0", "中间档卡位", "本月内上线", "对手 %s→%s 是 %.0f 倍断层，无产品承接"
            % (M.money(B["low_max"]["price"]), M.money(B["vip"]["price"]), B["gap_price"]), "4 周内该档成交 ≥2 单"],
           ["P1", "周末内容位", "本月起持续", "对手周末仅 %d 单、凌晨 %d 单，是真空地带"
            % (r["weekend_orders"], r["dawn_orders"]), "周末自然进站占比提升"]],
          [1.6, 3.0, 4.0, 5.6, 3.4], ["c", "l", "l", "l", "l"])

    # ---------- 二 ----------
    h1("二", "情报基础：这份拆解能信到什么程度")
    rich("竞对分析最容易犯的错，是把推断当结论。所以先把证据强度摊开：哪些是算出来的，哪些是猜的。")
    table(["等级", "含义", "本文涉及"],
          [["A（高）", "由成交时间、套餐、金额直接算术得出，口径清楚", "营收结构、月度走势、到期日历、复购率、时段分布"],
           ["B（中）", "方向明确，但受样本或口径限制", "用户场景推断（工作日双峰→开发者/企业）"],
           ["C（低）", "属推断，落地前需验证", "渠道结构（无投放脉冲）、内部运营能力、成本结构"]],
          [2.2, 7.6, 6.6])
    pp = 100.0 / m["n"]
    table(["边界", "情况", "使用限制"],
          [["样本量", "%d 笔 / %d 天" % (m["n"], m["span_days"]), "单笔即可使任一占比变动 %.1fpp，只作方向判断" % pp],
           ["金额口径", "标价 × 单量，退款与折扣不可见", "其真实收入应按「不超过 %s 元」理解" % M.money(m["rev"])],
           ["成本结构", "完全不可见", "不对其毛利下任何定量结论"],
           ["流量数据", "无（UV、来源、曝光均不可得）", "渠道相关结论一律降为 C 级"],
           ["身份信息", "手机号掩码，无法区分企业与个人", "客群只描述「行为时段」，不描述「身份」"]],
          [2.4, 6.4, 7.6], first_col_bold=True)
    callout("一个容易被忽略的提醒",
            "它月流水 %s 元，意味着这个细分市场的「单人可服务规模」可能就这么大。"
            "所以我们真正该拿走的不是它的收入，而是它已经验证过的三件事：①有人愿意为最高档付 %s 元；"
            "②有人愿意为单次调试付 %s 元；③这些人主要在%s做决策。这三点比它的流水值钱得多。"
            % (M.money(s["monthly_rev"]), M.money(B["vip"]["price"]), M.money(B["low_max"]["price"]),
               "工作日白天" if r["workday_share"] > 0.85 else "分散时段"),
            "F5F0E6", "B26B00")

    # ---------- 三 ----------
    h1("三", "对手画像：产品矩阵与真实体量")
    h2("3.1 各套餐的真实分工")
    table(["套餐", "价格 / 折合月单价", "卖点", "实际表现", "它的意图（推断）"], pk_rows,
          [3.2, 3.4, 3.6, 4.0, 4.6], first_col_bold=True)
    ratio = B["vip"]["per_month"] / B["low_min"]["per_month"] if B["low_min"]["per_month"] else 0
    rich([("注意最低价那一档：折合 %.2f 元/月，是最高价档的 1/%.0f。这一档几乎肯定不是为了赚钱，"
           "而是为了把用户先拉进来。" % (B["low_min"]["per_month"], ratio), False, None),
          ("这说明%s的真实优势在覆盖范围上，而不是价格或服务。" % comp, True, None),
          ("这一点对我方是防守项：如果我们的机型覆盖跟不上，这个细分会被它长期占住。", False, None)])

    h2("3.2 体量与结构测算")
    act = 30.0 * m["active_days"] / m["span_days"]
    table(["测算项", "数值", "算法 / 说明"],
          [["月均营收", "约 %s 元" % M.money(s["monthly_rev"]), "%s 元 ÷ %d 天 × 30" % (M.money(m["rev"]), m["span_days"])],
           ["年化营收", "约 %.2f 万元" % (s["annual_rev"] / 10000), "月均 × 12（假设节奏不变，实际受季节影响）"],
           ["月均高价档单量", "约 %.1f 单" % s["vip_monthly_orders"],
            "%d 单 ÷ %d 天 × 30；贡献月营收约 %s 元" % (c["vip_orders"], m["span_days"], M.money(s["vip_monthly_rev"]))],
           ["月均低价档单量", "约 %.1f 单" % s["low_monthly_orders"],
            "%d 单 ÷ %d 天 × 30；贡献月营收约 %s 元" % (c["low_orders"], m["span_days"], M.money(s["low_monthly_rev"]))],
           ["客单价 / 中位数", "%s 元 / %s 元" % (m["aov"], M.money(m["median"])),
            "均值被少数大单拉高，中位数才代表典型用户"],
           ["有单天数占比", "%s（%d/%d 天）"
            % (M.pct(m["active_days"] / m["span_days"]), m["active_days"], m["span_days"]),
            "%s 的日子零成交，说明日活盘子很小" % M.pct(1 - m["active_days"] / m["span_days"])]],
          [3.4, 4.2, 8.2], ["l", "r", "l"], first_col_bold=True)
    rich([("把数字摆在一起，它的画像很清楚：", False, None),
          ("一个小团队做的、靠自然流量获客的、结构极简的服务平台，月流水%s元上下。" % M.money(s["monthly_rev"]), True, None),
          ("这类对手通常有两个特征：一是产品响应快（新机型上得勤），二是服务与商务能力弱（没合同、没 SLA、没发票流程）。"
           "我们的打法应该正好相反——不打它的强项，打它的弱项。", False, None)])

    # ---------- 四 ----------
    h1("四", "收入结构：一台发动机的脆弱性")
    h2("4.1 集中度有多高")
    rich([("CR1 = %s（单一 SKU 营收占比），HHI = %.2f。作为参照，通常 CR1 超过 50%% 就应视为结构性风险。"
           "换算成更好用的语言：" % (M.pct(c["cr1"]), c["hhi"]), False, None),
          ("它每个月只有 %.1f 次收大钱的机会，每一次都值 %s 元。" % (s["vip_monthly_orders"], M.money(B["vip"]["price"])), True, RED)])
    table(["攻击动作", "对它的影响", "对我方的成本"],
          [["抢走 1 单高价档/月", "月营收 -%s 元（%s）" % (M.money(B["vip_lost_1"]), M.sgn(-B["drop1"])), "一次定向触达 + 商务对接"],
           ["抢走 2 单高价档/月", "月营收 -%s 元（%s）" % (M.money(B["vip_lost_2"]), M.sgn(-B["drop2"])), "同上，加一个可对比的服务承诺"],
           ["抢走全部 %d 单" % c["vip_orders"], "它基本失去经营基础", "需产品与服务体系支撑，周期 6 个月以上"]],
          [4.2, 6.4, 5.2], first_col_bold=True)
    rich([("这不是让我们去打价格战。恰恰相反：", False, None),
          ("能付 %s 元的客户，本来就不是被低价吸引来的，他们买的是「全都能调、不用来回折腾」。"
           "要抢这类客户，靠的是覆盖度、稳定性、以及一个能签字盖章的商务流程——这正好是小团队的短板。"
           % M.money(B["vip"]["price"]), True, None)])

    h2("4.2 它的客户是谁（从行为反推）")
    rich("没有实名信息，但从下单时间可以反推两类人：")
    bullet("%s 订单、峰值在 %s 点、%d 单高价档里有 %d 单落在下午。这是典型的「工作中遇到问题，当场搜、当场买」，"
           "大概率是开发/测试岗或小型团队。"
           % (M.pct(r["workday_share"]), "、".join("%02d" % h["hour"] for h in r["top_hours"]),
              c["vip_orders"], r["afternoon_vip"]), "一类是「工作场景」：")
    bullet("凌晨 %d 单、夜间 %d 单，多数买的是低价档。这是长尾个人开发者或学生，价格敏感、需求零散。"
           % (r["dawn_orders"], r["night_orders"]), "另一类是「个人长尾」：")
    rich([("它用同一套价格打这两类人，只做了很粗的分层。我们可以做得更细：", False, None),
          ("对个人走低价高频，对团队走年包 + 服务。", True, None)])

    # ---------- 五 ----------
    doc.add_page_break()
    h1("五", "获客引擎：它在丢低端还是在守高端")
    h2("5.1 剪刀差")
    fday = int(m["first"][8:10]); lday = int(m["last"][8:10])
    mon_rows = [["%s（%d 日起）" % (k, fday) if i == 0 else
                 ("%s（至 %d 日）" % (k, lday) if i == len(F["months"]) - 1 else k),
                 str(v["days"]), str(v["orders"]), M.money(v["rev"]), str(v["vip"]), str(v["low"]),
                 "%.1f 元" % v["low_daily_rev"], "%.1f 元" % v["vip_daily_rev"]]
                for i, (k, v) in enumerate(F["months"].items())]
    table(["月份", "自然天数", "订单数", "营收(元)", "高价单", "低价单", "低价日均营收", "高价日均营收"],
          mon_rows, [3.4, 1.8, 1.6, 2.0, 1.4, 1.4, 2.2, 2.2],
          ["l", "c", "c", "r", "c", "c", "r", "r"])
    rich([("低价盘日均营收 %s，高价盘日均营收 %s，两条线%s。" % (M.sgn(t["low_rev_pct"]), M.sgn(t["vip_rev_pct"]),
                                                    "明确分叉" if (t["vip_rev_pct"] or 0) > 0 > (t["low_rev_pct"] or 0) else "同步变化"),
          True, None),
          ("如果只看总营收（%s），容易误以为它在增长；把高价档抽掉，非高价日均营收从 %.1f 元降到 %.1f 元（%s）。"
           "这才是它真实的增量表现。"
           % (" → ".join(M.money(x) for x in t["rev"]), t["low_daily_rev"][0],
              t["low_daily_rev"][-1], M.sgn(t["low_rev_pct"])), False, None)])
    rich([("对我们的意义：", False, None),
          ("如果它的增量入口在萎缩，说明「靠自然流量+低价试用」这套获客方式对它已经失效。我们如果复制它的老路，"
           "结局大概率一样。要抢它的增量，得用另一种获客逻辑：", True, None),
          ("内容承接 + 明确的试用转付费链路。", True, RED)])

    h2("5.2 它几乎没有付费投放（推断，C 级）")
    rich([("%d 周订单 %d-%d 单震荡，峰值周 %d 单也分散在多天，没有任何单日尖峰。付费投放通常制造「单日 5-10 单」的脉冲；"
           "这里看不到。所以判断它的增长基本靠自然搜索与口碑。"
           % (len(F["weeks"]), min(w["orders"] for w in F["weeks"]), max(w["orders"] for w in F["weeks"]),
              max(w["orders"] for w in F["weeks"])), False, None)])
    rich([("如果这个判断成立，那它的天花板就是「搜索词能吃多少量」。我们在同一批词上做更完整的内容覆盖"
           "（机型兼容、报错处理、调试教程），就能在不对它做任何针对性动作的情况下，把增量截走。"
           "这也是最干净的一种竞争方式。", False, None)])

    # ---------- 六 ----------
    h1("六", "转化与留存：%s 升级与 %s 复购" % (M.pct(f["upgrade_rate"], 0), M.pct(m["repeat_rate"])))
    h2("6.1 一个 %s，说明这条链路的状态" % M.pct(f["upgrade_rate"], 0))
    table(["环节", "它的人数", "它的转化率", "我方对应做法"],
          [["买过低价档", "%d 人" % f["low_users"], "—", "入口不做低价，做 7 天免费试用（获客成本更低、线索更多）"],
           ["再次购买同款", "%d 人" % len(m["same_pkg_repeat"]), M.pct(f["low_repurchase_rate"]),
            "不设「同款续买」，只设「升级」与「续期」两个动作"],
           ["升级到高价档", "%d 人" % f["upgraded"], M.pct(f["upgrade_rate"]),
            "到期前 7 天自动推送专属价 + 差价抵扣，做成自动化"]],
          [3.2, 2.6, 2.6, 7.4], ["l", "c", "c", "l"], first_col_bold=True)
    if f["upgraded"] == 0:
        rich([("%d 个低价用户、0 个升级，这个 0 有两种解释：一是用户本就不需要高档，二是它没有做任何升级动作。"
               "从「%d 位复购者买的还是同款」来看，第二种解释更可能——" % (f["low_users"], len(m["same_pkg_repeat"])), False, None),
              ("用户不是不需要，是没人告诉他可以升级。", True, RED)])
    else:
        rich([("已经有 %d 人完成升级，说明需求存在、链路部分跑通。剩下的问题是效率——" % f["upgraded"], False, None),
              ("用自动化把它做成常态，而不是靠个别用户的自觉。", True, RED)])
    rich([("我方要做的事情很具体：把「试用→付费→续期」做成一条有节点的自动化流程，而不是靠人记。"
           "这条链路一旦跑顺，同样的流量能产出比它高一个量级的收入。", False, None)])

    h2("6.2 复购率 %s：它的用户几乎都是一次买断" % M.pct(m["repeat_rate"]))
    lo, hi = wilson(len(m["repeat_users"]), m["users"])
    rich([("%d 位用户、%d 人复购。需要提醒的是，这个 %s 的 95%% 置信区间约为 %s—%s，样本太小，不能当基准用。"
           "但方向是清楚的：" % (m["users"], len(m["repeat_users"]), M.pct(m["repeat_rate"]),
                             M.pct(lo), M.pct(hi)), False, None),
          ("它的用户结构是「一次性成交」，没有留存运营。", True, None),
          ("而一次性成交的用户，在到期那一刻是最容易被换掉的。", False, None)])

    # ---------- 七 ----------
    doc.add_page_break()
    h1("七", "到期日历：一次可以精确计时的抢客窗口")
    rich("这是整份拆解里最可以直接变成动作的一节。把每笔成交按套餐时长往后推，就得到它的用户到期时间表。"
         "结合「它几乎没有续费运营」这个判断，这批用户到期时大概率处于「无人管」状态。")
    h2("7.1 按月分布")
    exp_rows = []
    for k, v in e["by_month"].items():
        days = (dt.date(int(k[:4]), int(k[5:]), 1) - dt.date.fromisoformat(asof)).days
        exp_rows.append(["%s" % k, str(v["orders"]), str(v["users"]), "%s 元" % M.money(v["rev"]),
                         str(v["vip"]),
                         "★主攻：到期前 7 天触达，主窗口本月" if days <= 60 else
                         "延续同打法，叠加跨期套餐" if days <= 120 else "远期名单，季度复核"])
    table(["到期月份", "到期订单", "涉及人数", "到期金额", "其中高价单", "备战建议"], exp_rows,
          [2.4, 1.8, 1.8, 2.4, 2.0, 7.0], ["l", "c", "c", "r", "c", "l"], first_col_bold=True)
    rich([("合计 %d 人 / %d 单将在 90 天内到期（占其付费用户 %s）。要说明的是："
           % (e["d90_users"], e["d90_orders"], M.pct(e["d90_share"])), False, None),
          ("这批低端用户本身只值 %s 元/人，直接抢来的钱很少。真正的价值是把他们变成我方的中档用户——"
           % M.money(B["low_max"]["price"]), True, None),
          ("单个用户价值从 %s 元抬到 %s 元，是 %.1f 倍。" % (M.money(B["low_max"]["price"]), M.money(B["our_mid"]), B["lift"]), True, RED)])

    h2("7.2 最近一个到期窗口的作战细节")
    wm = list(e["by_month"].keys())[0] if e["by_month"] else None
    wsub = sorted([x for x in F["orders"] if x["expiry_month"] == wm], key=lambda z: z["expiry"]) if wm else []
    wr = "%s—%s" % (wsub[0]["expiry"][5:], wsub[-1]["expiry"][5:]) if wsub else "—"
    table(["要素", "建议做法", "注意"],
          [["时间", "%s 月，用户到期集中在 %s，触达高峰放在到期前 7 天" % (wm[5:].lstrip("0") if wm else "—", wr),
            "到期前 7 天是最佳时点，早于 14 天用户还没感知"],
           ["触达对象", "该批用户目前只能通过公开渠道触达，不建议私信骚扰", "仅对主动咨询、搜索到我方的人群做承接"],
           ["钩子", "「凭任一平台的有效订阅截图，迁移享专属价」", "不出现对手名称、不做贬损性比较"],
           ["承接页", "做一张「机型覆盖 + 到期迁移说明 + 常见迁移问题」的落地页", "迁移成本要讲清：数据、配置、账号如何衔接"],
           ["转化动作", "一步到位卖中档（%s 元/%d 个月），不卖低价档" % (M.money(B["our_mid"]), B["our_mid_months"]),
            "卖低价档等于复制它的错误"]],
          [2.2, 8.0, 5.6], first_col_bold=True)
    callout("为什么这个窗口很窄",
            "用户到期后有两周左右的高感知期（服务停止、需要重新配置），这段时间迁移意愿最强。"
            "过了这个窗口，要么他已经续了别家，要么他已经改用免费方案。"
            "而对手下一批用户到期要等到下一个季度——所以最近这一波，是未来三个月里密度最高的一次。",
            HEX_BAND, HEX_RED)

    # ---------- 八 ----------
    h1("八", "价格体系：%.0f 倍断层与我们的插入点" % B["gap_price"])
    h2("8.1 价格带地图")
    table(["价格带（折合月单价）", "它的产品", "它的单量 / 营收", "我方定位"],
          [[b["band"], b["sku"], "%d 单 / %s" % (b["orders"], M.pct(b["share"], 0)), b["pos"]]
           for b in M.price_bands(F)],
          [3.4, 5.2, 3.4, 5.6], first_col_bold=True)
    empty = [b for b in M.price_bands(F) if b["empty"]]
    if empty:
        rich([("这张表最值钱的是空白行：", False, None),
              ("对手在 %s 这个区间完全是空的，而它的用户从 %.2f 元/月要跳到 %.2f 元/月，跨了 %.0f 倍。"
               % (empty[0]["band"], B["low_max"]["per_month"], B["vip"]["per_month"], B["gap"]), True, RED),
              ("任何一个在这段区间提供产品的同行，都会天然受益——因为用户不是不想付费，而是找不到台阶。", False, None)])
    else:
        rich([("这张表里没有空白带，", False, None),
              ("说明它的价格阶梯是连续的，我方无法靠「补空档」取巧，只能在服务与效率上做差异。", True, RED),
              ("此时攻击面要转向第四章的单点依赖与第六章的转化链路。", False, None)])

    h2("8.2 三种情况下的定价方案")
    table(["若我方主力价", "建议动作", "月单价定位", "理由"],
          [[("%s ★" % o["band"]) if o["mine"] else o["band"], o["action"], o["pos"], o["why"]]
           for o in M.pricing_options(F)],
          [3.0, 5.8, 3.4, 5.0], first_col_bold=True)
    rich("上表中带 ★ 的一行，是按 config.json 里配置的我方主力价自动匹配的；改配置即可换方案。")

    h2("8.3 为什么不要跟最低价档的价")
    ratio2 = B["vip"]["per_month"] / B["low_min"]["per_month"] if B["low_min"]["per_month"] else 0
    rich([("最低价那一档，对手自己都只卖了 %d 单。它的作用不是赚钱，是拉低整个价格锚："
           "用户一旦看到 %.2f 元/月，会觉得 %.2f 元/月的高价档「贵了 %.0f 倍」。"
           % (B["low_min"]["orders"], B["low_min"]["per_month"], B["vip"]["per_month"], ratio2), False, None)])
    rich([("如果我方跟进这个价位，等于接下两个问题：一是这个价位不可能有服务投入，二是它会反过来压低我方主力款的性价比感知。"
           "正确的应对不是跟价，而是", False, None),
          ("把「试用」做成免费（0 元 7 天），从价格维度彻底退出来——免费永远比几元钱更有说服力，且不污染价格体系。", True, RED)])

    # ---------- 九 ----------
    h1("九", "节奏与渠道：它的盲区在哪")
    h2("9.1 它在的时间位：争")
    rich([("%s 的订单发生在工作日，峰值在 %s 点，且 %d 单高价档有 %d 单落在下午。这是它的主场。"
           "我方在这些时段的投放，是「正面争抢」，值得花钱，但要有明确差异化：同一时间、同一批人，"
           "凭什么选我们——覆盖度、稳定性、开通速度。"
           % (M.pct(r["workday_share"]), "、".join("%02d" % h["hour"] for h in r["top_hours"]),
              c["vip_orders"], r["afternoon_vip"]), False, None)])
    h2("9.2 它不在的时间位：占")
    table(["时间位", "它的表现", "我方动作", "成本"],
          [["周六、周日", "全期仅 %d 单（%s）" % (r["weekend_orders"], M.pct(r["weekend_share"])),
            "做内容：机型兼容答疑、调试教程、开发者社群", "低（人力内容为主）"],
           ["晚间 18-24 点", "%d 单（%s）" % (r["night_orders"], M.pct(r["night_orders"] / m["n"])),
            "社群答疑、案例分享，不做硬广", "低"],
           ["凌晨 0-6 点", "%d 单（%s）" % (r["dawn_orders"], M.pct(r["dawn_orders"] / m["n"])),
            "只保证自助开通能力，人力不投入", "极低"]],
          [3.4, 4.4, 6.4, 3.4], first_col_bold=True)
    rich([("这条的价值不在短期转化，而在长期认知：", False, None),
          ("当用户在周末遇到问题、搜到的是我们的教程和社群，而他只在工作日才有客服回应，选择就已经倾斜了。", True, None)])

    h2("9.3 假期：需求被积压，不是消失")
    if r["zero_weeks"]:
        rich([("零单周（%s）之后的下一周反弹到 %d 单、%s 元。这说明假期里需求在积压，只是没人承接。"
               "我方节前做「节后开工包」预售，等于提前锁定这批需求。"
               % ("、".join("第%d周" % w for w in r["zero_weeks"]),
                  r["rebound"]["orders"] if r["rebound"] else 0,
                  M.money(r["rebound"]["rev"] if r["rebound"] else 0)), False, None)])
    else:
        rich("全期没有零成交的整周，说明需求相对平稳、不存在明显假期缺口。这一条暂不作为攻击面，"
             "但仍建议在长假前做预售，锁住节后开工需求。")

    # ---------- 十 ----------
    doc.add_page_break()
    h1("十", "攻击面矩阵与三个战役")
    h2("10.1 十个攻击面（按可利用度与见效速度排序）")
    table(["#", "攻击面", "它的暴露证据", "我方动作", "优先级"],
          [[str(a["id"]), a["name"], a["evidence"], a["action"], a["pri"]] for a in M.attacks(F)],
          [0.8, 3.2, 6.2, 6.0, 1.2], ["c", "l", "l", "l", "c"])
    for bt in M.battles(F):
        h2("10.%d 战役%s：%s（%s，%s）" % (int(bt["no"].translate(str.maketrans("一二三", "123"))) + 1,
                                       bt["no"], bt["name"], bt["pri"], bt["window"]))
        table(["要素", "内容"],
              [["目标", bt["goal"]], ["打法", bt["plays"]], ["关键约束", bt["limits"]],
               ["预算", bt["budget"]], ["判据", bt["kpi"]]],
              [2.4, 13.4], first_col_bold=True)

    # ---------- 十一 ----------
    h1("十一", "情报缺口：下一步还要侦查什么")
    rich([("这份拆解有 %d 个明显空白，都可以在两周内用低成本方式补上。补上之后，判断会从「方向」变成「定量」。"
           % len(M.GAPS), False, None)])
    table(["情报项", "获取方式", "周期", "用途"], [list(g) for g in M.GAPS],
          [4.2, 7.2, 1.6, 3.4], ["l", "l", "c", "l"], first_col_bold=True)
    callout("一条底线：只做合法情报",
            "上述方式均为公开信息与自身试用体验。不得使用爬虫抓取其非公开数据、不得以虚假身份套取其商业信息、"
            "不得在对外宣传中指名比价或贬损（《反不正当竞争法》第十一条对商业诋毁有明确约束）。"
            "竞争的目的是让用户有更好的选择，不是让对手难堪——这条线守住了，长期才站得住。",
            "F5F0E6", "B26B00")

    # ---------- 十二 ----------
    h1("十二", "风险与竞对反应预判")
    table(["风险", "触发条件", "我方预案"], [list(x) for x in M.RISKS],
          [3.2, 5.6, 6.6], first_col_bold=True)

    para("")
    h2("结语")
    rich(J["closing"])

    h2("附录 A：指标定义")
    table(["指标", "定义", "本报告取值"],
          [["成交额", "套餐标价 × 单量（不含退款与折扣）", "%s 元" % M.money(m["rev"])],
           ["月均营收", "成交额 ÷ 观测天数 × 30", "约 %s 元" % M.money(s["monthly_rev"])],
           ["CR1 / HHI", "最大 SKU 营收占比 / 各 SKU 营收占比平方和", "%s / %.2f" % (M.pct(c["cr1"]), c["hhi"])],
           ["折合月单价", "套餐价 ÷ 套餐月数", " / ".join("%.2f" % p["per_month"] for p in F["packages"]) + " 元/月"],
           ["复购率", "复购人数 ÷ 付费人数", "%s（%d/%d）" % (M.pct(m["repeat_rate"]), len(m["repeat_users"]), m["users"])],
           ["到期日", "购买日 + 套餐月数（按自然月推算）", "见《05_到期日历》"],
           ["90 天到期占比", "未来 90 天内到期人数 ÷ 付费人数",
            "%s（%d/%d）" % (M.pct(e["d90_share"]), e["d90_users"], m["users"])]],
          [3.0, 8.0, 5.4], first_col_bold=True)

    if F.get("alerts"):
        h2("附录 B：本期数据告警（复跑时先看这里）")
        table(["级别", "代码", "说明"],
              [["高" if a["level"] == "high" else "中", a["code"], a["msg"]] for a in F["alerts"]],
              [1.4, 3.6, 10.8], ["c", "l", "l"])

    para("—— 报告完 ——", 9, False, GREY, "c", before=10)
    footer_page("%s（竞对）拆解报告 · 内部资料" % comp)
    doc.save(out)
    print("已写出 → %s" % out)


def wilson(k, n, z=1.96):
    if n == 0:
        return 0, 0
    p = k / n
    d = 1 + z * z / n
    ctr = (p + z * z / (2 * n)) / d
    hw = z * ((p * (1 - p) / n + z * z / (4 * n * n)) ** 0.5) / d
    return max(0, ctr - hw), min(1, ctr + hw)


def main():
    global F
    ap = argparse.ArgumentParser()
    ap.add_argument("--facts", "-f", default="facts.json")
    ap.add_argument("--out", "-o", required=True)
    ap.add_argument("--judgments", "-j", default=None, help="覆盖四个判断与结语的 json")
    a = ap.parse_args()
    F = json.load(open(a.facts, encoding="utf-8"))
    J = json.load(open(a.judgments, encoding="utf-8")) if a.judgments else None
    build(F, a.out, J)


if __name__ == "__main__":
    main()
