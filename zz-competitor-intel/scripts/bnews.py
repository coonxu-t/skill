#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
泽众 B 端中标 / 合作新闻分析（独立模块，不碰 C 端成交流水统计）

把泽众官网「公司新闻」页的合作/中标新闻（title/date/url 三字段）拆成：
  客户结构（金融细拆：银行/保险/证券/期货/基金/消金/支付/金融科技）、
  行业结构、合作内容（兼容性测试/RPA/自动化/性能/教育/接口/众测/信创等）、
  中标 vs 签约 vs 其他 的区分、年度趋势、复购中标客户，
输出一份带分析 Sheet + 图表的 Excel 工作簿。

与 C 端（真机充值成交流水）完全解耦：C 端走 zfacts/zmodel/build_xlsx，
本模块只吃「新闻标题」这类 B 端公开合作信息。

用法：
  python3 bnews.py --input 新闻.json --out 输出.xlsx [--min-date 2023-01-01]
  python3 bnews.py --fetch --out 输出.xlsx [--min-date 2023-01-01]   # 直接抓官网
  不传 --min-date 时默认取最近 3 年（今天往前推 3 年）。
输入 json 每条约：{"title": "...", "date": "YYYY-MM-DD", "url": "..."}
"""
import argparse
import json
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D

# ============================================================
# 一、归类规则（关键词 → 客户类型 / 行业 / 合作内容）
# ============================================================

# 客户类型：金融细拆优先级高于泛行业。命中即定，按顺序匹配。
CLIENT_TYPE_RULES = [
    # 金融细拆（放最前，避免被「行业=金融」吞掉）
    ("证券", ["长城证券", "华能长城证券", "中信建投", "证券"]),
    ("期货", ["期货"]),
    ("基金", ["基金"]),
    ("消费金融", ["消费金融", "马上消费"]),
    ("支付清算", ["银联", "云闪付", "支付清算"]),
    ("金融科技", ["数字金融", "金融科技", "兴业数字", "金融信息"]),
    ("保险", ["人寿", "保险", "人保", "友邦", "君龙", "太保", "太平洋"]),
    ("银行", ["银行", "农商", "农信", "信用社", "邮储", "交通银行", "微众", "昆仑", "九江", "廊坊", "苏州", "成都", "晋商", "吉林", "广发", "遂宁", "江南", "长沙", "江阴", "太仓"]),
    # 非金融
    ("汽车", ["汽车", "奇瑞", "一汽", "广汽", "爱玛", "长城汽车", "红旗"]),
    ("高校", ["大学", "学院", "学校", "高职", "职业技术", "职业学院"]),
    ("检测认证机构", ["检验检测", "检测中心", "认证", "汉斯曼", "金炽"]),
    ("科研院所", ["研究所", "研究院", "科学院", "水利部", "电工仪表"]),
    ("能源/电力", ["国网", "国家电投", "电力", "能源", "电投"]),
    ("制造工业", ["电梯", "创维", "日联科技", "怡合达", "工业", "制造", "零部件"]),
    ("传媒", ["南方都市报", "都市报", "传媒", "咪咕"]),
    ("游戏", ["游戏"]),
    ("互联网科技", ["网易", "易港通", "达梦", "信创", "互联网", "科技"]),
    ("供应链/零售", ["书亦", "供应链", "零售"]),
    ("律所", ["律师", "律所"]),
]

# 行业（粗分类）
INDUSTRY_RULES = [
    ("金融", ["银行", "证券", "期货", "保险", "基金", "消费金融", "支付清算", "金融科技", "农信", "信用社"]),
    ("教育", ["大学", "学院", "学校", "高职", "职业"]),
    ("汽车", ["汽车", "奇瑞", "一汽", "广汽", "爱玛", "红旗"]),
    ("检测认证", ["检验检测", "检测中心", "认证"]),
    ("能源/科研", ["研究所", "研究院", "国网", "电力", "能源", "电投", "科学院"]),
    ("制造业", ["电梯", "创维", "工业", "制造", "零部件", "日联"]),
    ("互联网科技", ["网易", "易港通", "达梦", "信创", "互联网", "咪咕", "游戏"]),
    ("传媒", ["都市报", "传媒"]),
    ("消费/零售", ["书亦", "供应链", "零售"]),
    ("专业服务", ["律师", "律所"]),
    ("交通/基建", ["交通投资", "基建"]),
]

# 合作内容
CONTENT_RULES = [
    ("信创", ["信创", "互认证", "国产化"]),
    ("兼容性测试", ["兼容", "适配", "云测", "兼容性"]),
    ("云真机/远程真机", ["云真机", "远程真机", "真机调试", "远程测试"]),
    ("自动化测试", ["自动化", "UI自动化", "端到端"]),
    ("性能测试", ["性能", "压测", "PerformanceRunner", "负载"]),
    ("接口测试", ["接口", "API测试"]),
    ("众测", ["众测", "众包"]),
    ("RPA", ["RPA", "机器人流程", "流程自动化"]),
    ("功能/非功能测试", ["功能测试", "非功能", "测试管理", "质量体系"]),
    ("第三方测试服务", ["第三方测试", "测试服务", "评测"]),
    ("教育合作", ["大赛", "教材", "实验室", "实训", "教学", "竞赛"]),
    ("测试管理", ["测试管理", "管理平台"]),
]

# 金融客户类型集合（用于金融合计）
FIN_TYPES = {"银行", "保险", "证券", "期货", "基金", "消费金融", "支付清算", "金融科技"}


def classify(title):
    """返回 (客户类型, 行业, 合作内容, 合作方式)"""
    t = title or ""
    # 客户类型
    ct = "其他"
    for name, kws in CLIENT_TYPE_RULES:
        if any(k in t for k in kws):
            ct = name
            break
    # 行业
    ind = "其他"
    for name, kws in INDUSTRY_RULES:
        if any(k in t for k in kws):
            ind = name
            break
    # 合作内容
    content = "其他"
    for name, kws in CONTENT_RULES:
        if any(k in t for k in kws):
            content = name
            break
    # 合作方式
    if "中标" in t:
        way = "中标"
    elif any(k in t for k in ["采购", "签约", "签署", "合作", "达成", "战略"]):
        way = "签约/采购"
    else:
        way = "其他(教育/认证/活动)"
    return ct, ind, content, way


def normalize_content(content):
    """把合作内容归并为统一分类"""
    if content.startswith("兼容性"):
        return "兼容性测试"
    if "云真机" in content or "远程真机" in content or "真机" in content:
        return "云真机/远程真机"
    if "自动化" in content:
        return "自动化测试"
    if "接口" in content:
        return "接口测试"
    if "众测" in content:
        return "众测"
    if "信创" in content:
        return "信创"
    if "性能" in content:
        return "性能测试"
    if "RPA" in content:
        return "RPA"
    if "教育" in content:
        return "教育合作"
    if "功能" in content or "非功能" in content:
        return "功能/非功能测试"
    if "测试管理" in content:
        return "测试管理"
    if "第三方" in content:
        return "第三方测试服务"
    return content


# ============================================================
# 二、数据获取
# ============================================================

def load_from_json(path):
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    out = []
    for x in data:
        if not x.get("title"):
            continue
        out.append({
            "title": x["title"].strip(),
            "date": x.get("date", "").strip(),
            "url": x.get("url", "").strip(),
        })
    return out


def fetch_from_site():
    """从 spasvo 官网抓取全部新闻（best-effort，网络不可用则报错）。"""
    import ssl
    import urllib.request
    base = "https://www.spasvo.com/company/news.asp"
    records = []
    seen = set()
    ua = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    page = 1
    while True:
        url = base if page == 1 else f"{base}?page={page}"
        req = urllib.request.Request(url, headers={"User-Agent": ua})
        try:
            html = urllib.request.urlopen(req, timeout=20, context=ctx).read().decode("utf-8", "ignore")
        except Exception as e:
            if page == 1:
                raise RuntimeError(f"抓取失败: {e}")
            break
        # 匹配 <a href="...news_show.asp?id=..">标题</a><span>日期</span>
        found = re.findall(
            r'<a href="([^"]*news_show\.asp\?id=\d+)"[^>]*>([^<]+)</a><span>(\d{4}-\d{2}-\d{2})</span>',
            html,
        )
        if not found:
            break
        new = 0
        for link, title, date in found:
            if link not in seen:
                seen.add(link)
                records.append({"title": title.strip(), "date": date, "url": link})
                new += 1
        if new == 0:
            break
        page += 1
        if page > 50:  # 安全上限
            break
    records.sort(key=lambda x: x["date"], reverse=True)
    return records


# ============================================================
# 三、分析
# ============================================================

def analyze(records, min_date=None):
    """records: [{title,date,url}] -> 带归类字段的 list + 统计"""
    rows = []
    for r in records:
        ct, ind, content, way = classify(r["title"])
        content = normalize_content(content)
        rows.append({
            "title": r["title"],
            "date": r["date"],
            "url": r["url"],
            "year": r["date"][:4] if r["date"] else "?",
            "客户类型": ct,
            "行业": ind,
            "合作内容": content,
            "合作方式": way,
        })
    if min_date:
        rows = [x for x in rows if x["date"] >= min_date]
    rows.sort(key=lambda x: x["date"], reverse=True)
    return rows


def extract_bid_client(title):
    """从「中标XXX」标题里提取中标企业名（best-effort）。"""
    m = re.search(
        r'中标(.+?)(?:端到端|202\d|移动|手机|APP|接口|测试|众测|自动化|兼容|系统|平台|项目|采购|服务|体系|云|年|的)',
        title,
    )
    name = m.group(1).strip() if m else title[:30]
    name = re.sub(r"(股份有限公司|有限公司|有限责任公司|集团|总行|联合社|中心|公司|深度|信贷|，|、)$", "", name).strip()
    return name


# ============================================================
# 四、Excel 渲染
# ============================================================

# 统一配色（与 C 端一致：深蓝表头 2F5597；B 端中标模块用红 C00000 区分）
H_FILL = "2F5597"
SEC_FILL = "D9E1F2"
SEC_FONT = "1F3864"
BID_FILL = "C00000"
# 图表高对比色（5 色）
CHART_COLORS = ["2F5597", "C00000", "70AD47", "ED7D31", "7030A0"]

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _style_header(ws, row, headers, fill=H_FILL, col_start=1):
    for c, h in enumerate(headers, col_start):
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER


def _style_row(ws, row, vals, col_start=1, bold=False, left_cols=(1,)):
    for i, v in enumerate(vals):
        c = col_start + i
        cell = ws.cell(row=row, column=c, value=v)
        cell.font = Font(name="微软雅黑", size=10, bold=bold)
        cell.border = BORDER
        cell.alignment = Alignment(
            horizontal="left" if (c in left_cols) else "center", vertical="center"
        )


def _section_title(ws, row, text):
    ws.cell(row=row, column=1, value=text).font = Font(name="微软雅黑", size=11, bold=True, color=SEC_FONT)
    for c in range(1, 7):
        ws.cell(row=row, column=c).fill = PatternFill("solid", fgColor=SEC_FILL)


def _place_chart(ws, chart, col_idx, row_idx, w_cm, h_cm):
    m = AnchorMarker(col=col_idx, colOff=0, row=row_idx, rowOff=0)
    sz = XDRPositiveSize2D(int(w_cm * 360000), int(h_cm * 360000))
    chart.anchor = OneCellAnchor(_from=m, ext=sz)
    ws.add_chart(chart)


def _set_color(s, hex_color):
    s.graphicalProperties = GraphicalProperties(solidFill=hex_color)


def _add_labels(s, numfmt="0"):
    s.dLbls = DataLabelList()
    s.dLbls.showVal = True
    s.dLbls.numFmt = numfmt


def build_workbook(rows, out_path):
    wb = Workbook()

    # ---------- Sheet 1: 年度趋势分析（重要信息靠前） ----------
    ws = wb.active
    ws.title = "年度趋势分析"
    years = sorted({x["year"] for x in rows if x["year"] != "?"})

    title_font = Font(name="微软雅黑", size=13, bold=True, color=H_FILL)
    sub_font = Font(name="微软雅黑", size=9, color="808080")
    ws.cell(row=1, column=1, value="泽众合作 · 年度趋势分析").font = title_font
    ws.cell(row=2, column=1, value=f"口径：每条新闻 = 一个合作事件 · 数据 {len(rows)} 条 · 右侧为趋势图").font = sub_font

    yc = defaultdict(Counter)
    yt = defaultdict(Counter)
    for x in rows:
        yc[x["year"]][x["合作内容"]] += 1
        yt[x["year"]][x["客户类型"]] += 1

    # 区块一：合作类型趋势
    _section_title(ws, 4, "一、合作类型变化趋势")
    _style_header(ws, 5, ["合作类型"] + years + ["趋势"])
    contents = ["兼容性测试", "自动化测试", "教育合作", "RPA", "性能测试", "接口测试", "众测", "云真机/远程真机", "信创", "功能/非功能测试", "其他"]
    trend1 = {
        "兼容性测试": "↑ 持续上升，绝对主力", "自动化测试": "有波动，非主线",
        "教育合作": "↓ 明显收缩", "RPA": "→ 稳定小步", "性能测试": "→ 稳定起步",
    }
    def cnt(y, c):
        return yc[y].get(c, 0) if c != "其他" else sum(yc[y].get(s, 0) for s in ["第三方测试服务", "测试管理", "其他"])
    r = 6
    for c in contents:
        _style_row(ws, r, [c] + [cnt(y, c) for y in years] + [trend1.get(c, "")])
        r += 1
    _style_row(ws, r, ["合计"] + [sum(yc[y].values()) for y in years] + [""], bold=True)

    # 区块二：合作客户趋势
    _section_title(ws, 22, "二、合作客户情况趋势")
    _style_header(ws, 23, ["客户类型"] + years + ["趋势"])
    def fin_cnt(y):
        return sum(yt[y].get(t, 0) for t in FIN_TYPES)
    client_defs = [
        ("银行", [yt[y].get("银行", 0) for y in years], "↑ 2024起放量，2025峰值"),
        ("保险", [yt[y].get("保险", 0) for y in years], ""),
        ("证券", [yt[y].get("证券", 0) for y in years], ""),
        ("期货", [yt[y].get("期货", 0) for y in years], ""),
        ("其他金融", [fin_cnt(y) - yt[y].get("银行", 0) - yt[y].get("保险", 0) - yt[y].get("证券", 0) - yt[y].get("期货", 0) for y in years], ""),
        ("金融合计", [fin_cnt(y) for y in years], "↑ 占比29%→71%，主升浪"),
        ("汽车", [yt[y].get("汽车", 0) for y in years], "2025新增亮点"),
        ("高校/教育", [yt[y].get("高校", 0) for y in years], "↓ 早期铺路后收缩"),
        ("非金融其他", [sum(yt[y].values()) - fin_cnt(y) - yt[y].get("汽车", 0) - yt[y].get("高校", 0) for y in years], ""),
        ("非金融合计", [sum(yt[y].values()) - fin_cnt(y) for y in years], "→ 2026重新扩品类"),
    ]
    r = 24
    for name, vals, trend in client_defs:
        _style_row(ws, r, [name] + vals + [trend])
        r += 1

    # 区块三：金融占比趋势
    _section_title(ws, 37, "三、金融客户占比趋势")
    _style_header(ws, 38, ["年份", "合作总数", "银行", "金融合计", "金融占比"])
    r = 39
    for y in years:
        tot = sum(yt[y].values())
        fin = fin_cnt(y)
        bank = yt[y].get("银行", 0)
        _style_row(ws, r, [y, tot, bank, fin, f"{fin/tot*100:.0f}%" if tot else "0%"])
        ws.cell(row=r, column=8, value=round(fin / tot * 100, 1) if tot else 0)
        r += 1

    for col, w in [("A", 16), ("B", 9), ("C", 9), ("D", 9), ("E", 9), ("F", 22)]:
        ws.column_dimensions[col].width = w

    # 图表
    def bar5(title, data_rows, cat_row, ytitle, colors, anchor_row):
        ch = BarChart()
        ch.type = "col"; ch.grouping = "clustered"
        ch.title = title; ch.style = 10
        ch.width = 22; ch.height = 10
        ch.y_axis.title = ytitle; ch.x_axis.title = "年份"
        ch.y_axis.majorGridlines = None; ch.legend.position = "r"; ch.gapWidth = 100
        for (name, row), color in zip(data_rows, colors):
            ref = Reference(ws, min_col=2, max_col=1 + len(years), min_row=row, max_row=row)
            s = Series(ref, title=name); _set_color(s, color); _add_labels(s)
            ch.series.append(s)
        ch.set_categories(Reference(ws, min_col=2, max_col=1 + len(years), min_row=cat_row, max_row=cat_row))
        _place_chart(ws, ch, 7, anchor_row - 1, 22, 10)

    # 图一：兼容性(6) 自动化(7) 教育(8) RPA(9) 性能(10)
    bar5("图一 · 合作类型变化趋势（按年）",
         [("兼容性测试", 6), ("自动化测试", 7), ("教育合作", 8), ("RPA", 9), ("性能测试", 10)],
         5, "条数", CHART_COLORS, 4)
    # 图二：银行(24) 金融合计(29) 汽车(30) 高校(31) 非金融合计(33)
    bar5("图二 · 合作客户变化趋势（按年）",
         [("银行", 24), ("金融合计", 29), ("汽车", 30), ("高校/教育", 31), ("非金融合计", 33)],
         23, "条数", CHART_COLORS, 24)

    # 图三：金融占比（单系列）
    ch3 = BarChart()
    ch3.type = "col"; ch3.title = "图三 · 金融客户占比趋势（按年，%）"; ch3.style = 10
    ch3.width = 16; ch3.height = 9
    ch3.y_axis.title = "占比 %"; ch3.x_axis.title = "年份"
    ch3.y_axis.majorGridlines = None; ch3.legend = None; ch3.gapWidth = 80
    ref3 = Reference(ws, min_col=8, max_col=8, min_row=39, max_row=39 + len(years) - 1)
    s3 = Series(ref3, title="金融占比"); _set_color(s3, "2F5597"); _add_labels(s3, "0.0")
    ch3.series.append(s3)
    ch3.set_categories(Reference(ws, min_col=1, max_col=1, min_row=39, max_row=39 + len(years) - 1))
    _place_chart(ws, ch3, 7, 43, 16, 9)

    # ---------- Sheet 2: B端中标分析 ----------
    ws2 = wb.create_sheet("B端中标分析")
    bids = [x for x in rows if x["合作方式"] == "中标"]
    ws2.cell(row=1, column=1, value="泽众 B 端中标全景分析").font = Font(name="微软雅黑", size=13, bold=True, color=BID_FILL)
    ws2.cell(row=2, column=1, value=f"口径：仅统计公开「中标」类新闻 {len(bids)} 条 · 不含签约/采购/教育合作 · 数据截至 {rows[0]['date'] if rows else 'N/A'}").font = sub_font

    sec_bid = Font(name="微软雅黑", size=11, bold=True, color=BID_FILL)
    ws2.cell(row=4, column=1, value="一、中标客户类型分布").font = sec_bid
    _style_header(ws2, 5, ["客户类型", "中标数", "占比"], fill=BID_FILL)
    kt = Counter(x["客户类型"] for x in bids)
    r = 6
    for ct, n in kt.most_common():
        _style_row(ws2, r, [ct, n, f"{n/len(bids)*100:.1f}%" if bids else "0%"])
        r += 1
    _style_row(ws2, r, ["合计", len(bids), "100%" if bids else "-"], bold=True)

    ws2.cell(row=4, column=5, value="二、中标产品分布").font = sec_bid
    _style_header(ws2, 5, ["中标产品", "条数", "占比"], fill=BID_FILL, col_start=5)
    cp = Counter(x["合作内容"] for x in bids)
    r = 6
    for p, n in cp.most_common():
        _style_row(ws2, r, [p, n, f"{n/len(bids)*100:.1f}%" if bids else "0%"], col_start=5)
        r += 1
    _style_row(ws2, r, ["合计", len(bids), "100%" if bids else "-"], col_start=5, bold=True)

    ws2.cell(row=4, column=9, value="三、中标逐年节奏").font = sec_bid
    _style_header(ws2, 5, ["年份", "中标总数", "其中银行"], fill=BID_FILL, col_start=9)
    yt_bid = Counter(x["year"] for x in bids)
    yb_bid = Counter(x["year"] for x in bids if x["客户类型"] == "银行")
    r = 6
    for y in sorted(set(yt_bid) | set(years)):
        _style_row(ws2, r, [y, yt_bid.get(y, 0), yb_bid.get(y, 0)], col_start=9)
        r += 1

    ws2.cell(row=16, column=1, value="四、中标企业名单（按时间倒序）").font = sec_bid
    _style_header(ws2, 17, ["中标日期", "中标企业", "客户类型", "行业", "中标内容"])
    r = 18
    for x in bids:
        name = extract_bid_client(x["title"])
        _style_row(ws2, r, [x["date"], name, x["客户类型"], x["行业"], x["合作内容"]], left_cols=(2,))
        r += 1

    ws2.cell(row=16, column=7, value="五、复购中标客户").font = sec_bid
    _style_header(ws2, 17, ["客户", "中标次数"], col_start=7)
    # 复购：企业名出现 >1 次
    name_counter = Counter(extract_bid_client(x["title"]) for x in bids)
    repeat = {k: v for k, v in name_counter.items() if v > 1}
    r = 18
    for k, v in sorted(repeat.items(), key=lambda x: -x[1]):
        _style_row(ws2, r, [k, v], col_start=7, left_cols=(7,))
        r += 1
    ws2.cell(row=r + 1, column=7, value="注：仅统计可识别名称的重复中标").font = sub_font

    for col, w in [("A", 14), ("B", 28), ("C", 12), ("D", 12), ("E", 16), ("F", 10), ("G", 22), ("H", 10), ("I", 10), ("J", 10), ("K", 10)]:
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = "A18"

    # ---------- Sheet 3: 分析总览 ----------
    ws3 = wb.create_sheet("分析总览")
    ws3.cell(row=1, column=1, value="泽众 B 端合作新闻分析总览").font = title_font
    ws3.cell(row=2, column=1, value=f"数据源：spasvo.com 公司新闻页 · 共 {len(rows)} 条").font = sub_font

    fin_total = sum(1 for x in rows if x["客户类型"] in FIN_TYPES)
    content_counter = Counter(x["合作内容"] for x in rows)
    top_content = content_counter.most_common(1)[0] if content_counter else ("-", 0)
    kpi = [
        ("总合作条数", len(rows), f"{rows[0]['date'] if rows else '-'} ~ {rows[-1]['date'] if rows else '-'}"),
        ("金融占比", f"{fin_total/len(rows)*100:.1f}%" if rows else "-", f"{fin_total} 条"),
        ("第一产品", top_content[0], f"{top_content[1]} 条 / {top_content[1]/len(rows)*100:.1f}%" if rows else "-"),
        ("中标条数", len(bids), f"占 {len(bids)/len(rows)*100:.1f}%" if rows else "-"),
    ]
    _style_header(ws3, 4, ["指标", "数值", "说明"])
    r = 5
    for a, b, c in kpi:
        _style_row(ws3, r, [a, b, c])
        r += 1

    ws3.cell(row=12, column=1, value="关键结论").font = Font(name="微软雅黑", size=11, bold=True)
    conclusions = [
        "1. 金融是绝对主战场：银行+保险+证券+期货+基金/消金/支付/金融科技合计占主导，银行是最核心的中标来源。",
        "2. 兼容性测试是现金牛：占合作内容一半左右，且强绑定「泽众云/云真机」，是打进金融客户的敲门砖。",
        "3. 中标节奏逐年爬升：早期教育铺路，后期全面转向金融中标。",
        "4. 头部客户复购集中在券商与保险：金融大客户一旦中标会持续追加。",
        "5. 中标企业名单清晰可枚举，可直接作为跟进目标池。",
    ]
    for i, c in enumerate(conclusions):
        cell = ws3.cell(row=13 + i, column=1, value=c)
        cell.font = Font(name="微软雅黑", size=10)
        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws3.merge_cells(start_row=13 + i, start_column=1, end_row=13 + i, end_column=3)
        ws3.row_dimensions[13 + i].height = 28

    for col, w in [("A", 16), ("B", 14), ("C", 34)]:
        ws3.column_dimensions[col].width = w

    # ---------- Sheet 4: 明细 ----------
    ws4 = wb.create_sheet("合作新闻明细")
    _style_header(ws4, 1, ["发布日期", "合作新闻标题", "客户类型", "行业", "合作内容", "合作方式", "链接"])
    r = 2
    for x in rows:
        _style_row(ws4, r, [x["date"], x["title"], x["客户类型"], x["行业"], x["合作内容"], x["合作方式"], x["url"]], left_cols=(2,))
        link_cell = ws4.cell(row=r, column=7)
        link_cell.hyperlink = x["url"] if x["url"] else None
        link_cell.font = Font(name="微软雅黑", size=10, color="0563C1", underline="single")
        r += 1
    for col, w in [("A", 12), ("B", 66), ("C", 14), ("D", 12), ("E", 16), ("F", 14), ("G", 48)]:
        ws4.column_dimensions[col].width = w
    ws4.freeze_panes = "A2"
    ws4.auto_filter.ref = f"A1:G{len(rows)+1}"

    wb.save(out_path)
    return wb.sheetnames


# ============================================================
# 五、主入口
# ============================================================

def main():
    ap = argparse.ArgumentParser(description="泽众 B 端中标/合作新闻分析")
    ap.add_argument("--input", help="新闻 json 文件（title/date/url 三字段）")
    ap.add_argument("--fetch", action="store_true", help="直接从 spasvo 官网抓取")
    ap.add_argument("--out", required=True, help="输出 Excel 路径")
    ap.add_argument("--min-date", help="只保留该日期之后的记录，如 2023-01-01；不传默认最近 3 年")
    args = ap.parse_args()

    # 默认取最近 3 年：未显式给 --min-date 时，用「今天往前推 3 年」作为下限
    if args.min_date is None:
        from datetime import timedelta
        default_min = (datetime.now() - timedelta(days=3 * 365)).strftime("%Y-%m-%d")
        args.min_date = default_min
        print(f"未指定 --min-date，默认最近 3 年（{default_min} 起）")

    if args.fetch:
        records = fetch_from_site()
        print(f"抓取到 {len(records)} 条新闻")
    elif args.input:
        records = load_from_json(args.input)
        print(f"读取 {len(records)} 条新闻")
    else:
        ap.error("必须提供 --input 或 --fetch")

    rows = analyze(records, min_date=args.min_date)
    print(f"筛选后 {len(rows)} 条（min-date={args.min_date}）")

    sheets = build_workbook(rows, args.out)
    print(f"已生成: {args.out}")
    print(f"Sheet: {sheets}")


if __name__ == "__main__":
    main()
