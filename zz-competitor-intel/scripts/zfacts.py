#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""zfacts.py —— 把成交记录算成一个「事实包」facts.json

所有下游产物（工作簿、报告）都只读 facts.json，不再自己算数，
这样数字永远同源，复跑时只需换输入文件。

用法：
  python3 zfacts.py --input 泽众线上充值统计.md --as-of 2026-10-29 --out facts.json
  python3 zfacts.py --input orders.csv --config config.json --as-of 2026-11-30
  python3 zfacts.py --input xx.md --baseline 上次的facts.json   # 附带环比

输入格式：
  1) markdown 成交流水：  - 用户138****0000购买了"套餐名"2026-08-19 09:30:35
  2) csv：表头需含 用户/phone/user、套餐/产品/pkg、时间/日期/datetime 三类列
"""
import argparse
import calendar
import csv
import datetime as dt
import json
import os
import re
import statistics
import sys
from collections import Counter, OrderedDict, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
WD = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
SEGS = [("凌晨 0-6点", 0, 6), ("上午 6-12点", 6, 12), ("下午 12-18点", 12, 18), ("晚上 18-24点", 18, 24)]
MD_RE = re.compile(r'用户(\S*?)购买了["“](.+?)["”]\s*(\d{4}-\d{1,2}-\d{1,2}[ T]\d{1,2}:\d{2}(?::\d{2})?)')
PKG_MONTH_RE = re.compile(r'(\d+)\s*个月')


def norm_pkg(s):
    return re.sub(r'\s+', '', s or '')


def load_config(path=None):
    path = path or os.path.join(HERE, "config.json")
    with open(path, encoding="utf-8") as f:
        cfg = json.load(f)
    cfg["_index"] = {norm_pkg(p["name"]): p for p in cfg.get("packages", [])}
    return cfg


def parse_time(s):
    s = s.strip().replace("T", " ").replace("/", "-")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError("无法解析时间：%r（支持 2026-08-19 09:30[:35]）" % s)


def load_rows(path, cfg):
    ext = os.path.splitext(path)[1].lower()
    raw = []
    if ext in (".csv", ".tsv"):
        with open(path, encoding="utf-8-sig") as f:
            rd = csv.DictReader(f, delimiter="\t" if ext == ".tsv" else ",")
            cols = {k.strip(): k for k in (rd.fieldnames or [])}
            ukey = next((cols[k] for k in cols if k in ("用户", "手机号", "user", "买家", "账号")), None)
            pkey = next((cols[k] for k in cols if k in ("套餐", "产品", "pkg", "商品", "套餐名")), None)
            tkey = next((cols[k] for k in cols if k in ("时间", "购买时间", "日期", "datetime", "date", "created_at")), None)
            if not (ukey and pkey and tkey):
                sys.exit("CSV 需要三列：用户 / 套餐 / 时间。当前表头：%s" % list(cols))
            for r in rd:
                raw.append((r[ukey], r[pkey], r[tkey]))
    else:
        text = open(path, encoding="utf-8").read()
        for line in text.splitlines():
            m = MD_RE.search(line)
            if m:
                raw.append((m.group(1), m.group(2), m.group(3)))
        if not raw:  # 宽松兜底：任意「买了…时间」的行
            loose = re.compile(r'用户(\S*?)购买了(.+?)(\d{4}-\d{1,2}-\d{1,2}[ T]\d{1,2}:\d{2}(?::\d{2})?)')
            for line in text.splitlines():
                m = loose.search(line)
                if m:
                    raw.append((m.group(1), m.group(2).strip().strip('"“”'), m.group(3)))
    if not raw:
        sys.exit("没有解析到任何成交记录。请检查 %s 是否为「- 用户xxx购买了\"套餐\"2026-08-19 09:30:35」格式。" % path)

    rows, unknown = [], OrderedDict()
    for u, p, t in raw:
        key = norm_pkg(p)
        pk = cfg["_index"].get(key)
        if pk is None:  # 容许后缀差异，如带「套餐」两字
            for k, v in cfg["_index"].items():
                if key and (key in k or k in key):
                    pk = v
                    break
        if pk is None:
            unknown.setdefault(p, 0)
            unknown[p] += 1
            continue
        rows.append({"user": (u or "").strip().replace("\\", ""), "pkg": pk["name"],
                     "short": pk.get("short", pk["name"]), "dt": parse_time(t),
                     "amt": pk["price"], "months": pk.get("months") or _months_from_name(pk["name"])})
    if unknown:
        sys.exit("发现未在 config.json 登记的套餐：%s\n请把它们补进 scripts/config.json 的 packages（含 price / months / short）后重跑。"
                 % json.dumps(unknown, ensure_ascii=False))
    rows.sort(key=lambda r: r["dt"])
    return rows


def _months_from_name(name):
    m = PKG_MONTH_RE.search(name)
    return int(m.group(1)) if m else 1


def add_months(d, m):
    y = d.year + (d.month - 1 + m) // 12
    mo = (d.month - 1 + m) % 12 + 1
    day = d.day
    while True:
        try:
            return dt.date(y, mo, day)
        except ValueError:
            day -= 1


def month_day_counts(first, last):
    out = OrderedDict()
    y, m = first.year, first.month
    while (y, m) <= (last.year, last.month):
        dim = calendar.monthrange(y, m)[1]
        start = first.day if (y, m) == (first.year, first.month) else 1
        end = last.day if (y, m) == (last.year, last.month) else dim
        out["%04d-%02d" % (y, m)] = max(end - start + 1, 1)
        m += 1
        if m == 13:
            y, m = y + 1, 1
    return out


def pct(a, b):
    return None if not b else (a - b) / b


def compute(rows, cfg, as_of):
    n = len(rows)
    rev = sum(r["amt"] for r in rows)
    first, last = rows[0]["dt"], rows[-1]["dt"]
    span = (last.date() - first.date()).days + 1
    users = Counter(r["user"] for r in rows)
    repeat_users = [u for u, c in users.items() if c > 1]

    # —— 套餐维度
    packages = []
    for name in OrderedDict.fromkeys(r["pkg"] for r in rows):
        pk = cfg["_index"][norm_pkg(name)]
        sub = [r for r in rows if r["pkg"] == name]
        amt = sum(r["amt"] for r in sub)
        c = len(sub)
        packages.append({
            "name": name, "short": pk.get("short", name), "price": pk["price"], "months": pk.get("months"),
            "selling_point": pk.get("selling_point", ""), "intent": pk.get("intent", ""),
            "orders": c, "order_share": round(c / n, 4), "rev": amt, "rev_share": round(amt / rev, 4),
            "per_month": round(pk["price"] / (pk.get("months") or 1), 2),
            "users": len(set(r["user"] for r in sub)),
            "per_user": round(c / len(set(r["user"] for r in sub)), 2) if sub else 0,
        })
    packages.sort(key=lambda p: -p["rev"])
    vip_name = packages[0]["name"] if packages else None
    vip_pkg = next((p for p in packages if p["name"] == vip_name), None)

    def is_vip(r):
        return r["pkg"] == vip_name

    # —— 月度（含自然日折算）
    mdays = month_day_counts(first.date(), last.date())
    mon = OrderedDict()
    for r in rows:
        k = r["dt"].strftime("%Y-%m")
        v = mon.setdefault(k, {"orders": 0, "rev": 0, "vip": 0, "low": 0, "low_rev": 0, "vip_rev": 0})
        v["orders"] += 1
        v["rev"] += r["amt"]
        if is_vip(r):
            v["vip"] += 1
            v["vip_rev"] += r["amt"]
        else:
            v["low"] += 1
            v["low_rev"] += r["amt"]
    for k, v in mon.items():
        d = mdays.get(k, 30)
        v["days"] = d
        v["daily_orders"] = round(v["orders"] / d, 2)
        v["daily_rev"] = round(v["rev"] / d, 1)
        v["low_daily_orders"] = round(v["low"] / d, 2)
        v["low_daily_rev"] = round(v["low_rev"] / d, 1)
        v["vip_daily_rev"] = round(v["vip_rev"] / d, 1)
        v["vip_daily_orders"] = round(v["vip"] / d, 2)

    # —— 周度（周一至周日）
    wk = OrderedDict()
    d = first.date() - dt.timedelta(days=first.date().weekday())
    end_w = last.date()
    weeks = []
    while d <= end_w:
        e = d + dt.timedelta(days=6)
        iw = d.isocalendar()[1]
        sub = [r for r in rows if d <= r["dt"].date() <= e]
        weeks.append({"week": iw, "range": "%d/%d-%d/%d" % (d.month, d.day, e.month, e.day),
                      "start": d.isoformat(), "end": e.isoformat(),
                      "orders": len(sub), "rev": sum(r["amt"] for r in sub),
                      "partial": e > last.date()})
        d += dt.timedelta(days=7)

    # —— 逐日
    daily = OrderedDict()
    d = first.date()
    while d <= last.date():
        daily[d.isoformat()] = {"orders": 0, "rev": 0}
        d += dt.timedelta(days=1)
    for r in rows:
        k = r["dt"].date().isoformat()
        daily[k]["orders"] += 1
        daily[k]["rev"] += r["amt"]

    # —— 星期 / 时段 / 小时
    weekday = OrderedDict((w, {"orders": 0, "rev": 0}) for w in WD)
    for r in rows:
        w = WD[r["dt"].weekday()]
        weekday[w]["orders"] += 1
        weekday[w]["rev"] += r["amt"]
    seg = OrderedDict((s, {"orders": 0, "rev": 0}) for s, _, _ in SEGS)
    for r in rows:
        s = next(x for x, a, b in SEGS if a <= r["dt"].hour < b)
        seg[s]["orders"] += 1
        seg[s]["rev"] += r["amt"]
    hours = Counter(r["dt"].hour for r in rows)
    workday_orders = sum(v["orders"] for w, v in weekday.items() if w not in ("周六", "周日"))
    weekend_orders = n - workday_orders

    # —— 集中度
    cr1 = max(p["rev"] for p in packages) / rev if packages else 0
    hhi = round(sum((p["rev"] / rev) ** 2 for p in packages), 3)

    # —— 升级链路
    vip_users = {r["user"] for r in rows if is_vip(r)}
    # 买过低价档的人（含后来升级的人）；升级 = 先买低价、之后又买了最高档
    low_users = [u for u in users if any(not is_vip(r) for r in rows if r["user"] == u)]
    upgraded = []
    for u in low_users:
        subs = [r for r in rows if r["user"] == u]
        i0 = next((i for i, r in enumerate(subs) if not is_vip(r)), None)
        if i0 is not None and any(is_vip(r) for r in subs[i0 + 1:]):
            upgraded.append(u)
    same_pkg_repeat = []
    for u in repeat_users:
        subs = [r for r in rows if r["user"] == u]
        if len({r["pkg"] for r in subs}) == 1:
            same_pkg_repeat.append(u)

    # —— 到期日历
    orows = []
    for i, r in enumerate(rows, 1):
        exp = add_months(r["dt"].date(), r["months"])
        left = (exp - as_of).days
        seq = sum(1 for x in rows[:i] if x["user"] == r["user"])
        prev = [x for x in rows[:i - 1] if x["user"] == r["user"]]
        gap_h = round((r["dt"] - prev[-1]["dt"]).total_seconds() / 3600, 1) if prev else None
        orows.append({
            "seq": i, "user": r["user"], "pkg": r["pkg"], "short": r["short"], "amt": r["amt"],
            "months": r["months"], "date": r["dt"].date().isoformat(), "time": r["dt"].strftime("%H:%M:%S"),
            "datetime": r["dt"].strftime("%Y-%m-%d %H:%M:%S"), "wd": WD[r["dt"].weekday()],
            "hour": r["dt"].hour,
            "seg": next(s for s, a, b in SEGS if a <= r["dt"].hour < b),
            "month": r["dt"].strftime("%Y-%m"),
            "expiry": exp.isoformat(), "left": left, "expiry_month": exp.strftime("%Y-%m"),
            "user_seq": seq, "repeat": seq > 1, "gap_h": gap_h,
            "is_vip": is_vip(r),
        })
    by_month = OrderedDict()
    for x in sorted(orows, key=lambda z: z["expiry"]):
        v = by_month.setdefault(x["expiry_month"], {"orders": 0, "users": set(), "rev": 0, "vip": 0})
        v["orders"] += 1
        v["users"].add(x["user"])
        v["rev"] += x["amt"]
        v["vip"] += 1 if x["is_vip"] else 0
    for k, v in by_month.items():
        v["users"] = len(v["users"])

    d90 = [x for x in orows if 0 <= x["left"] <= 90]
    d180 = [x for x in orows if 0 <= x["left"] <= 180]
    d90_users = {x["user"] for x in d90}

    # —— 体量
    monthly_rev = rev / span * 30
    vip_orders = sum(p["orders"] for p in packages if p["name"] == vip_name)
    low_orders = n - vip_orders
    vip_rev = vip_pkg["rev"] if vip_pkg else 0
    low_rev = rev - vip_rev

    # —— 剪刀差
    keys = list(mon.keys())
    tk = [k for k in keys if mon[k]["orders"] >= 2] or keys  # 剔除只有一两单的边缘月份
    k0, k1 = tk[0], tk[-1]
    trend = {
        "months": keys,
        "low_daily_orders": [mon[k]["low_daily_orders"] for k in keys],
        "low_daily_rev": [mon[k]["low_daily_rev"] for k in keys],
        "vip_daily_rev": [mon[k]["vip_daily_rev"] for k in keys],
        "nonvip_rev": [mon[k]["low_rev"] for k in keys],
        "rev": [mon[k]["rev"] for k in keys],
        "low_orders_pct": pct(mon[k1]["low_daily_orders"], mon[k0]["low_daily_orders"]),
        "low_rev_pct": pct(mon[k1]["low_daily_rev"], mon[k0]["low_daily_rev"]),
        "vip_rev_pct": pct(mon[k1]["vip_daily_rev"], mon[k0]["vip_daily_rev"]),
        "nonvip_rev_pct": pct(mon[k1]["low_rev"], mon[k0]["low_rev"]),
        "rev_pct": pct(mon[k1]["rev"], mon[k0]["rev"]),
        "from": k0, "to": k1,
    }

    # —— 节奏特征
    top_hours = sorted(hours.items(), key=lambda kv: -kv[1])[:2]
    zero_weeks = [w for w in weeks if w["orders"] == 0 and not w["partial"]]
    rebound = None
    for i, w in enumerate(weeks[:-1]):
        if w["orders"] == 0:
            rebound = weeks[i + 1]
    afternoon_vip = sum(1 for x in orows if x["is_vip"] and 12 <= x["hour"] < 18)

    # —— 告警：判断是否需要改写结论
    alerts = []
    if span < 30:
        alerts.append({"level": "high", "code": "SAMPLE_SPAN", "msg": "观测窗口仅 %d 天，任何占比的单笔敏感度极高，只能作方向判断。" % span})
    if n < 20:
        alerts.append({"level": "high", "code": "SAMPLE_SIZE", "msg": "样本仅 %d 笔，占比类结论需标 C 级。" % n})
    if upgraded:
        alerts.append({"level": "high", "code": "UPGRADE_EXISTS",
                       "msg": "出现 %d 人从低价档升级到高端档（%s）。原报告「0 升级、无升级链路」的判断已失效，必须改写第六章与攻击面第 2 条。"
                              % (len(upgraded), "、".join(upgraded))})
    if trend["low_orders_pct"] is not None and trend["low_orders_pct"] > 0.05:
        alerts.append({"level": "high", "code": "LOW_REVIVING",
                       "msg": "低价档日单量由 %(a).2f 回升到 %(b).2f（%(p)s）。原「进水管持续变细」的判断需要修正。" %
                              {"a": trend["low_daily_orders"][0], "b": trend["low_daily_orders"][-1],
                               "p": "%+.0f%%" % (trend["low_orders_pct"] * 100)}})
    if cr1 < 0.6:
        alerts.append({"level": "mid", "code": "LOW_CONCENTRATION",
                       "msg": "CR1 降至 %.1f%%，单点依赖风险下降，第四章的「单发动机」叙事需弱化。" % (cr1 * 100)})
    if as_of and (as_of - last.date()).days > 45:
        alerts.append({"level": "high", "code": "STALE_DATA",
                       "msg": "数据止于 %s，距分析日 %d 天，中间可能有成交未导出，结论会失真。" % (last.date(), (as_of - last.date()).days)})
    dups = [x for x in orows if x["gap_h"] is not None and x["gap_h"] < 24]
    if dups:
        alerts.append({"level": "mid", "code": "DUP_PAYMENT",
                       "msg": "发现 %d 笔同款 24 小时内重复下单（%s），需确认是补单还是重复扣款，会虚增单量与人数。"
                              % (len(dups), "、".join("%s %.1fh" % (x["user"], x["gap_h"]) for x in dups))})
    if len(by_month) >= 2 and all(v["vip"] == 0 for v in by_month.values()):
        alerts.append({"level": "high", "code": "NO_VIP", "msg": "全期没有任何高端档成交，收入结构与历史不同，第四章需重写。"})

    facts = {
        "meta": {
            "competitor": cfg.get("competitor", "对手"),
            "category": cfg.get("category", ""),
            "as_of": as_of.isoformat() if as_of else None,
            "first": first.date().isoformat(), "last": last.date().isoformat(),
            "first_dt": first.strftime("%Y-%m-%d %H:%M"), "last_dt": last.strftime("%Y-%m-%d %H:%M"),
            "span_days": span, "n": n, "rev": rev, "aov": round(rev / n, 2),
            "median": statistics.median([r["amt"] for r in rows]),
            "users": len(users), "repeat_users": repeat_users,
            "repeat_rate": round(len(repeat_users) / len(users), 4),
            "same_pkg_repeat": same_pkg_repeat,
            "active_days": len(set(r["dt"].date() for r in rows)),
            "orders_per_user": round(n / len(users), 2),
            "vip_name": vip_name, "vip_short": vip_pkg["short"] if vip_pkg else "",
            "cfg": {"our_band": cfg.get("our_band"), "our_mid_price": cfg.get("our_mid_price"),
                    "our_mid_months": cfg.get("our_mid_months")},
        },
        "packages": packages,
        "months": mon, "weeks": weeks, "daily": daily,
        "weekday": weekday, "segments": seg, "hours": dict(sorted(hours.items())),
        "orders": orows,
        "expiry": {"by_month": by_month, "d90": d90, "d180": d180,
                   "d90_orders": len(d90), "d90_users": len(d90_users),
                   "d90_share": round(len(d90_users) / len(users), 4) if users else 0,
                   "d180_orders": len(d180), "d90_rev": sum(x["amt"] for x in d90),
                   "next_month": sorted(by_month.keys())[0] if by_month else None},
        "concentration": {"cr1": round(cr1, 4), "hhi": hhi,
                          "vip_orders": vip_orders, "low_orders": low_orders,
                          "vip_rev": vip_rev, "low_rev": low_rev},
        "funnel": {"vip_users": len(vip_users), "low_users": len(low_users),
                   "upgraded": len(upgraded), "upgraded_users": upgraded,
                   "upgrade_rate": round(len(upgraded) / len(low_users), 4) if low_users else 0,
                   "low_repurchase": len([u for u in low_users if users[u] > 1]),
                   "low_repurchase_rate": round(len([u for u in low_users if users[u] > 1]) / len(low_users), 4) if low_users else 0},
        "sizing": {"monthly_rev": round(monthly_rev), "annual_rev": round(monthly_rev * 12),
                   "vip_monthly_orders": round(vip_orders / span * 30, 2),
                   "vip_monthly_rev": round(vip_rev / span * 30),
                   "low_monthly_orders": round(low_orders / span * 30, 2),
                   "low_monthly_rev": round(low_rev / span * 30)},
        "trend": trend,
        "rhythm": {"workday_orders": workday_orders, "weekend_orders": weekend_orders,
                   "workday_share": round(workday_orders / n, 4),
                   "weekend_share": round(weekend_orders / n, 4),
                   "night_orders": seg["晚上 18-24点"]["orders"],
                   "dawn_orders": seg["凌晨 0-6点"]["orders"],
                   "afternoon_orders": seg["下午 12-18点"]["orders"],
                   "morning_orders": seg["上午 6-12点"]["orders"],
                   "top_hours": [{"hour": h, "orders": c} for h, c in top_hours],
                   "afternoon_vip": afternoon_vip,
                   "zero_weeks": [w["week"] for w in zero_weeks],
                   "rebound": rebound},
        "alerts": alerts,
    }
    return facts


def print_brief(F):
    m, c, s, t, r = F["meta"], F["concentration"], F["sizing"], F["trend"], F["rhythm"]
    print("=" * 62)
    print("%s｜%s ~ %s（%d 天）" % (m["competitor"], m["first"], m["last"], m["span_days"]))
    print("订单 %d 笔 / 用户 %d 人 / 成交额 %s 元 / 客单 %s 元（中位数 %s）"
          % (m["n"], m["users"], format(m["rev"], ","), m["aov"], m["median"]))
    print("月均营收 %s 元，年化 %.1f 万元；CR1 %.1f%%，HHI %.2f"
          % (format(s["monthly_rev"], ","), s["annual_rev"] / 10000, c["cr1"] * 100, c["hhi"]))
    for p in F["packages"]:
        print("  · %-16s %5d 元/%2s月 = %7.2f 元/月 | %2d 单(%5.1f%%) | %6d 元(%5.1f%%)"
              % (p["short"], p["price"], p["months"], p["per_month"],
                 p["orders"], p["order_share"] * 100, p["rev"], p["rev_share"] * 100))
    print("剪刀差（%s→%s）：低价日单 %s；低价日均营收 %+.0f%%；高端日均营收 %+.0f%%"
          % (t["from"], t["to"],
             " → ".join("%.2f" % x for x in t["low_daily_orders"]),
             (t["low_rev_pct"] or 0) * 100, (t["vip_rev_pct"] or 0) * 100))
    print("转化：%d 位低价用户，%d 人升级（%.1f%%）；复购率 %.1f%%，其中同款重复 %d 人"
          % (F["funnel"]["low_users"], F["funnel"]["upgraded"], F["funnel"]["upgrade_rate"] * 100,
             m["repeat_rate"] * 100, len(m["same_pkg_repeat"])))
    print("到期：90 天内 %d 人（%.0f%%）/ %d 单，最近到期月 %s"
          % (F["expiry"]["d90_users"], F["expiry"]["d90_share"] * 100,
             F["expiry"]["d90_orders"], F["expiry"]["next_month"]))
    print("节奏：工作日 %.1f%%，周末 %d 单；峰值小时 %s；零单周 %s"
          % (r["workday_share"] * 100, r["weekend_orders"],
             "、".join("%02d点" % h["hour"] for h in r["top_hours"]), r["zero_weeks"] or "无"))
    if F["alerts"]:
        print("-" * 62)
        for a in F["alerts"]:
            print("[%s] %s：%s" % (a["level"].upper(), a["code"], a["msg"]))
    print("=" * 62)


def main():
    ap = argparse.ArgumentParser(description="成交记录 → facts.json")
    ap.add_argument("--input", "-i", required=True, help="成交流水文件（.md 或 .csv）")
    ap.add_argument("--out", "-o", default="facts.json")
    ap.add_argument("--config", "-c", default=None)
    ap.add_argument("--as-of", default=None, help="分析基准日 YYYY-MM-DD，默认今天")
    ap.add_argument("--baseline", default=None, help="上次的 facts.json，用于输出环比")
    args = ap.parse_args()

    cfg = load_config(args.config)
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else dt.date.today()
    rows = load_rows(args.input, cfg)
    F = compute(rows, cfg, as_of)

    if args.baseline and os.path.exists(args.baseline):
        B = json.load(open(args.baseline, encoding="utf-8"))
        F["baseline"] = {
            "as_of": B["meta"].get("as_of"),
            "n": B["meta"]["n"], "rev": B["meta"]["rev"], "users": B["meta"]["users"],
            "monthly_rev": B["sizing"]["monthly_rev"], "cr1": B["concentration"]["cr1"],
            "d90_users": B["expiry"]["d90_users"], "low_orders": B["concentration"]["low_orders"],
            "vip_orders": B["concentration"]["vip_orders"],
        }
        print("已挂载基线：%s（%d 单 / %s 元）" % (B["meta"].get("as_of"), B["meta"]["n"], format(B["meta"]["rev"], ",")))

    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(F, f, ensure_ascii=False, indent=1)
    print_brief(F)
    print("已写出 → %s" % os.path.abspath(args.out))


if __name__ == "__main__":
    main()
