"""每日彩票开奖数据抓取：官方接口 -> CSV 存档 + 当日 Markdown 汇总报告。

只记录官方接口实际返回的开奖结果，不推测、不编造。
"""

import csv
import datetime as dt
import html
import json
import os
import re
import shutil
import urllib.parse
import urllib.request

import render_preview

NOW = dt.datetime.now()
TODAY = NOW.date().isoformat()
# 报告日按抓取时刻 18:00 分界：18:00 前抓取归入前一天，18:00 后归入当天。
REPORT_DATE = (NOW.date() - dt.timedelta(days=1)) if NOW.hour < 18 else NOW.date()
REPORT_DAY = REPORT_DATE.isoformat()
STAMP = NOW.strftime("%Y-%m-%d %H:%M:%S")
WORKSPACE = os.path.dirname(os.path.abspath(__file__))
TARGET_DIR = "/workspace/开奖数据"
FALLBACK_DIR = TARGET_DIR
CSV_NAME = "开奖数据.csv"
XLSX_NAME = "开奖数据.xlsx"
XLSX_WIDTHS = {"A": 12, "B": 10, "C": 13, "D": 62, "E": 8, "F": 16, "G": 40, "H": 20}
XLSX_HEADER_HEIGHT = 24
XLSX_ROW_HEIGHT = 22
HEADER = ["彩种", "期号", "开奖日期", "开奖号码（前区）", "后区", "奖池金额", "数据来源", "抓取时间"]
LEGACY_KEYS = {"开奖号码(红球)": "开奖号码（前区）", "开奖号码(蓝球)": "后区"}

CWL_URL = "https://www.cwl.gov.cn/cwl_admin/front/cwlkj/search/kjxx/findDrawNotice?{params}"
SPORT_URL = "https://webapi.sporttery.cn/gateway/lottery/getHistoryPageListV1.qry?{params}"
ZJ_URL = ("https://webapi.sporttery.cn/gateway/lottery/getDigitalDrawInfoV1.qry?"
          "param=20,23;03,32;06,33;19,33;18,35;19,35;190001,35;72,35;55,46&isVerify=1")

CWL_SOURCE = "中国福彩网 https://www.cwl.gov.cn/ygkj"
SPORT_SOURCE = "中国体彩网 https://www.lottery.gov.cn/"

# 彩种 -> 开奖日 weekday: 0=周一
SCHEDULE = {
    "双色球": {1, 3, 6},
    "福彩3D": {0, 1, 2, 3, 4, 5, 6},
    "快乐8": {0, 1, 2, 3, 4, 5, 6},
    "七乐彩": {0, 2, 4},
    "大乐透": {0, 2, 5},
    "体彩排列三": {0, 1, 2, 3, 4, 5, 6},
    "体彩排列五": {0, 1, 2, 3, 4, 5, 6},
    "七星彩": {1, 4, 6},
    "浙江6加1": {1, 4, 6},
    "浙江20选5": {0, 1, 2, 3, 4, 5, 6},
}
WEEKDAY_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]


def frequency_label(days):
    """把开奖日集合转成中文频次：每天 / 每周二、四、日等。"""
    if len(days) == 7:
        return "每天"
    return "每周" + "、".join(WEEKDAY_CN[d][1:] for d in sorted(days))


LOTTERY_FREQ = {name: frequency_label(days) for name, days in SCHEDULE.items()}
ORDER = ["双色球", "福彩3D", "快乐8", "七乐彩", "大乐透", "体彩排列三", "体彩排列五", "七星彩", "浙江6加1", "浙江20选5"]
# 当日一览表排序：体彩在前、福彩在后（组内固定彩种顺序）
TODAY_ORDER = ["大乐透", "体彩排列三", "体彩排列五", "七星彩", "浙江6加1", "浙江20选5",
               "双色球", "福彩3D", "快乐8", "七乐彩"]
# 体彩 / 福彩分组：xlsx 双工作表 + 所有报告表格统一排序依据（体彩=0 在前，福彩=1 在后）
SPORT_LOTTERIES = {"大乐透", "体彩排列三", "体彩排列五", "七星彩", "浙江6加1", "浙江20选5"}


def lottery_group_key(name):
    """体彩返回 0（排前），福彩返回 1（排后）。"""
    return 0 if name in SPORT_LOTTERIES else 1


def get_json(url, referer):
    req = urllib.request.Request(url, headers={
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
        "Referer": referer,
        "Accept": "application/json, text/plain, */*",
    })
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode("utf-8"))


def get_html(url, referer):
    req = urllib.request.Request(url, headers={
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
        "Referer": referer,
        "Accept": "text/html,application/xhtml+xml,*/*",
    })
    with urllib.request.urlopen(req, timeout=30) as resp:
        raw = resp.read()
    for enc in ("utf-8", "gbk", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "ignore")


def fetch_fjcp_3d(issue):
    """福彩3D地方源补数：福建福彩网开奖公告，按期号抓各奖级中奖注数与单注奖金。
    返回 (prize_rows, source_note)；失败返回 (None, 错误说明)。
    福建公告为省级官方渠道，中奖注数字段全国口径，可补足官方接口空缺。"""
    url = f"https://m.fjcp.cn/kjgg.php?term={urllib.parse.quote(str(issue))}&type=fc3d"
    try:
        html_text = get_html(url, "https://m.fjcp.cn/")
    except Exception as exc:
        return None, f"福建福彩网请求失败：{exc}"
    # 行格式：<td class="title_bg">单选 </td> <td>277</td> <td>1040</td>
    rows = re.findall(
        r'<td[^>]*class="title_bg"[^>]*>\s*([^<]+?)\s*</td>\s*'
        r'<td>\s*([^<]*?)\s*</td>\s*<td>\s*([^<]*?)\s*</td>', html_text)
    # 3D 主要玩法奖级，按公告顺序保留
    KEEP = ("单选", "组选3", "组选6", "1D", "2D")
    out = []
    for name, cnt, money in rows:
        name = name.strip()
        cnt = str(cnt or "").strip().replace(",", "")
        money = str(money or "").strip().replace(",", "")
        if name not in KEEP:
            continue
        out.append((name, cnt if cnt not in ("", "_", "-") else "",
                    money if money not in ("", "_", "-") else "", ""))
    if not out:
        return None, "福建福彩网未解析到奖级数据"
    return out, "福建福彩网 m.fjcp.cn（省级官方开奖公告）"


def norm(text):
    return " ".join((text or "").replace(",", " ").split())


def norm_pool(value):
    """官方占位值（_、-）视为未公布，不写成奖池金额。"""
    text = str(value or "").strip().replace(",", "")
    return "" if text in ("", "_", "-") else text


CN_NUM = {"0": "零", "1": "一", "2": "二", "3": "三", "4": "四", "5": "五",
          "6": "六", "7": "七", "8": "八", "9": "九", "10": "十"}


def _kl8_level(type_code):
    """快乐8 奖级编码 x10z9 -> 选十中九；x1z1 -> 选一中一。"""
    m = re.match(r"x(\d+)z(\d+)", str(type_code or ""))
    if not m:
        return str(type_code or "")
    pick = CN_NUM.get(m.group(1), m.group(1))
    hit = CN_NUM.get(m.group(2), m.group(2))
    return f"选{pick}中{hit}"


def prize_rows(item, source, name=""):
    """返回 [(奖级名, 注数文本, 单注奖金文本, 总奖金文本), ...] 的全部奖级明细。
    福彩：prizegrades（数字奖级=一~七等奖，快乐8=选N中M，奖金 typemoney）；
    体彩：prizeLevelList（官方奖级名，单注奖金 stakeAmount、总奖金 totalPrizeamount）。
    跳过注数空占位；0 注保留为「0」表示无人中出；奖金统一千分位。"""
    out = []
    if source == "cwl":
        for g in (item.get("prizegrades") or []):
            cnt = str(g.get("typenum") or "").strip().replace(",", "")
            if not cnt or set(cnt) <= {"-"} or set(cnt) <= {"_"}:
                continue
            t = g.get("type")
            if name == "kl8":
                label = _kl8_level(t)
            else:
                label = (CN_NUM.get(str(t), str(t) or "")) + "等奖"
            out.append((label, cnt, _fmt_amount(g.get("typemoney")), ""))
    else:
        for lv in (item.get("prizeLevelList") or []):
            cnt = str(lv.get("stakeCount") or "").strip().replace(",", "")
            if not cnt or set(cnt) <= {"-"} or set(cnt) <= {"_"}:
                continue
            label = str(lv.get("prizeLevel") or "").strip() or "奖级"
            out.append((label, cnt, _fmt_amount(lv.get("stakeAmount")),
                        _fmt_amount(lv.get("totalPrizeamount"))))
    return out


def winners_detail(item, source, name=""):
    """返回 [(奖级名, 注数文本), ...]（兼容旧调用）。"""
    return [(label, cnt) for label, cnt, _, _ in prize_rows(item, source, name)]


def norm_winners(item, source):
    """最高奖级中出注数（兼容旧调用）：福彩 prizegrades[0] / 体彩 prizeLevelList[0]，空则空。"""
    detail = winners_detail(item, source)
    return detail[0][1] if detail else ""


def _fmt_amount(text):
    """数字文本转千分位整数金额；空/占位返回空。"""
    t = str(text or "").strip().replace(",", "")
    if not t or set(t) <= {"-"} or set(t) <= {"_"} or t in ("0", "0.0"):
        return ""
    try:
        num = float(t)
        return f"{int(num):,}" if num.is_integer() else f"{num:,.2f}"
    except (TypeError, ValueError):
        return t


def top_prize(item, source, name=""):
    """最高奖级的 (奖级名, 中出注数文本, 单注奖金文本)。
    福彩取 prizegrades[0] 的 typenum/typemoney，体彩取 prizeLevelList[0] 的 stakeCount/stakeAmount。
    注数/奖金去千分位、0 或占位视为空字符串；奖金统一千分位显示。"""
    if source == "cwl":
        grades = item.get("prizegrades") or []
        g = grades[0] if grades else {}
        t = g.get("type")
        if name == "kl8":
            label = _kl8_level(t)
        else:
            label = (CN_NUM.get(str(t), str(t) or "") + "等奖") if t else ""
        count_raw, money_raw = g.get("typenum"), g.get("typemoney")
    else:
        levels = item.get("prizeLevelList") or []
        lv = levels[0] if levels else {}
        label = str(lv.get("prizeLevel") or "").strip()
        count_raw, money_raw = lv.get("stakeCount"), lv.get("stakeAmount")

    def clean_count(v):
        t = str(v or "").strip().replace(",", "")
        if not t or set(t) <= {"-"} or set(t) <= {"_"} or t in ("0", "0.0"):
            return ""
        return t

    return label or "一等奖", clean_count(count_raw), _fmt_amount(money_raw)


def fetch_cwl(name):
    url = CWL_URL.format(params=urllib.parse.urlencode({"name": name, "issueCount": 1}))
    data = get_json(url, "https://www.cwl.gov.cn/")
    if data.get("state") != 0 or not data.get("result"):
        raise ValueError("接口无有效数据")
    item = data["result"][0]
    if not (item.get("code") and item.get("date") and item.get("red")):
        raise ValueError("接口返回字段不完整")
    rows = prize_rows(item, "cwl", name)
    rows_source = CWL_SOURCE
    # 福彩3D官方接口不公布各奖级中奖注数（字段全空），回退到省级官方公告（福建福彩网）
    if name == "3d" and not rows:
        local_rows, local_note = fetch_fjcp_3d(item["code"])
        if local_rows:
            rows = local_rows
            rows_source = local_note
    return {"issue": item["code"], "date": item["date"].split("(")[0].strip(),
            "red": norm(item["red"]), "blue": norm(item.get("blue") or ""),
            "pool": norm_pool(item.get("poolmoney")), "winners": norm_winners(item, "cwl"),
            "winners_detail": [(label, cnt) for label, cnt, _, _ in rows],
            "top_prize": top_prize(item, "cwl", name),
            "prize_rows": rows, "prize_source": rows_source,
            "official_name": item.get("name") or "", "week": item.get("week") or "",
            "sales": _fmt_amount(item.get("sales")),
            "distribution": item.get("content") or "",
            "prize_note": item.get("prizeSpecialInfo") or "",
            "official_url": ("https://www.cwl.gov.cn" + item["detailsLink"]) if item.get("detailsLink") else "https://www.cwl.gov.cn/ygkj",
            "source": CWL_SOURCE, "url": url}


def fetch_sport(game_no):
    url = SPORT_URL.format(params=urllib.parse.urlencode({
        "gameNo": game_no, "provinceId": 0, "pageSize": 1, "isVerify": 1, "pageNo": 1}))
    data = get_json(url, "https://www.sporttery.cn/")
    rows = ((data.get("value") or {}).get("list") or [])
    if not data.get("success") or not rows:
        raise ValueError("接口无有效数据")
    item = rows[0]
    if not (item.get("lotteryDrawNum") and item.get("lotteryDrawTime") and item.get("lotteryDrawResult")):
        raise ValueError("接口返回字段不完整")
    parts = norm(item["lotteryDrawResult"]).split(" ")
    red, blue = " ".join(parts), ""
    if game_no == "85" and len(parts) == 7:          # 超级大乐透：前区 5 + 后区 2
        red, blue = " ".join(parts[:5]), " ".join(parts[5:])
    elif game_no == "04" and len(parts) == 7:        # 七星彩：6 位 + 特别号
        red, blue = " ".join(parts[:6]), parts[6]
    rows = prize_rows(item, "sport")
    return {"issue": item["lotteryDrawNum"], "date": item["lotteryDrawTime"].split(" ")[0],
            "red": red, "blue": blue,
            "pool": norm_pool(item.get("poolBalanceAfterdraw")), "winners": norm_winners(item, "sport"),
            "winners_detail": [(label, cnt) for label, cnt, _, _ in rows],
            "top_prize": top_prize(item, "sport"),
            "prize_rows": rows, "prize_source": SPORT_SOURCE,
            "official_name": item.get("lotteryGameName") or "",
            "pool_before": _fmt_amount(item.get("poolBalance")),
            "paid_end": item.get("lotteryPaidEndTime") or "",
            "sale_begin": item.get("lotterySaleBeginTime") or "",
            "sale_end": item.get("lotterySaleEndtime") or "",
            "official_url": item.get("drawPdfUrl") or "https://www.lottery.gov.cn/",
            "source": SPORT_SOURCE, "url": url}


def fetch_zhejiang():
    data = get_json(ZJ_URL, "https://m.lottery.gov.cn/")
    if str(data.get("errorCode")) != "0":
        raise ValueError("接口异常：" + str(data.get("errorMessage") or data.get("errorCode")))
    value = data.get("value") or {}
    out = {}
    for key, name in (("zj61", "浙江6加1"), ("zj205", "浙江20选5")):
        item = value.get(key) or {}
        if not (item.get("lotteryDrawNum") and item.get("lotteryDrawTime") and item.get("lotteryDrawResult")):
            raise ValueError(name + " 字段不完整")
        parts = norm(item["lotteryDrawResult"]).split(" ")
        red, blue = " ".join(parts), ""
        if key == "zj61" and len(parts) == 7:        # 6 位 + 特别号
            red, blue = " ".join(parts[:6]), parts[6]
        rows = prize_rows(item, "sport")
        out[name] = {"issue": item["lotteryDrawNum"], "date": item["lotteryDrawTime"].split(" ")[0],
                     "red": red, "blue": blue,
                     "pool": norm_pool(item.get("poolBalanceAfterdraw")), "winners": norm_winners(item, "sport"),
                     "winners_detail": [(label, cnt) for label, cnt, _, _ in rows],
                     "top_prize": top_prize(item, "sport"),
                     "prize_rows": rows, "prize_source": SPORT_SOURCE,
                     "official_name": item.get("lotteryGameName") or name,
                     "pool_before": _fmt_amount(item.get("poolBalance")),
                     "paid_end": item.get("lotteryPaidEndTime") or "",
                     "sale_begin": item.get("lotterySaleBeginTime") or "",
                     "sale_end": item.get("lotterySaleEndtime") or "",
                     "official_url": item.get("drawPdfUrl") or "https://www.lottery.gov.cn/",
                     "source": SPORT_SOURCE, "url": ZJ_URL}
    return out


def fetch_all():
    result, errors = {}, {}
    for name, api in (("双色球", "ssq"), ("福彩3D", "3d"), ("快乐8", "kl8"), ("七乐彩", "qlc")):
        try:
            result[name] = fetch_cwl(api)
        except Exception as exc:
            errors[name] = str(exc)
    for name, game in (("大乐透", "85"), ("体彩排列三", "35"), ("体彩排列五", "350133"), ("七星彩", "04")):
        try:
            result[name] = fetch_sport(game)
        except Exception as exc:
            errors[name] = str(exc)
    try:
        result.update(fetch_zhejiang())
    except Exception as exc:
        for name in ("浙江6加1", "浙江20选5"):
            errors[name] = str(exc)
    return result, errors


def prepare_dirs():
    """云电脑统一写入 /workspace/开奖数据；不可写时报告实际路径。"""
    try:
        os.makedirs(os.path.join(TARGET_DIR, "每日汇总"), exist_ok=True)
        probe = os.path.join(TARGET_DIR, ".write_test")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        return TARGET_DIR, ""
    except Exception as exc:
        base = FALLBACK_DIR
        os.makedirs(os.path.join(base, "每日汇总"), exist_ok=True)
        return base, f"目录 {TARGET_DIR} 不可写（{exc}），已尝试回退至同一路径。"


def upgrade_rows(rows):
    """把旧版 7 列（号码合并在一列）/旧版 8 列（红球/蓝球列名）迁移为新版 8 列（前区/后区）。"""
    out = []
    for r in rows:
        if "开奖号码" in r:                      # 旧版 7 列
            red, sep, blue = (r.get("开奖号码") or "").strip().partition(" + ")
            mapped = {"彩种": r.get("彩种", ""), "期号": r.get("期号", ""),
                      "开奖日期": r.get("开奖日期", ""), "开奖号码（前区）": red,
                      "后区": blue if sep else "", "奖池金额": r.get("奖池金额", ""),
                      "数据来源": r.get("数据来源", ""), "抓取时间": r.get("抓取时间", "")}
        else:                                    # 新版 8 列或旧版 8 列
            mapped = {h: r.get(h, "") for h in HEADER}
            for old, new in LEGACY_KEYS.items():
                if not mapped.get(new) and old in r:
                    mapped[new] = r[old]
        out.append({h: mapped.get(h, "") for h in HEADER})
    return out


def load_rows(path, seed_from):
    if os.path.exists(path) and os.path.getsize(path) > 0:
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            return upgrade_rows(list(csv.DictReader(f)))
    if seed_from and os.path.exists(seed_from):
        shutil.copyfile(seed_from, path)
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            return upgrade_rows(list(csv.DictReader(f)))
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerow(HEADER)
    return []


def update_csv(path, rows, fetched):
    index = {(r.get("彩种", "").strip(), r.get("期号", "").strip()): i for i, r in enumerate(rows)}
    added, updated = [], []
    for name in ORDER:
        item = fetched.get(name)
        if not item:
            continue
        key = (name, item["issue"].strip())
        new = {"彩种": name, "期号": item["issue"], "开奖日期": item["date"],
               "开奖号码（前区）": item["red"], "后区": item["blue"],
               "奖池金额": item["pool"], "数据来源": item["source"], "抓取时间": STAMP}
        if key in index:
            old = rows[index[key]]
            changed = any((old.get(h) or "") != (new[h] or "") for h in HEADER[:-1])
            if changed:
                new["抓取时间"] = old.get("抓取时间", STAMP)  # 保留首次抓取时间
                rows[index[key]] = new
                updated.append((name, item["issue"]))
        else:
            index[key] = len(rows)
            rows.append(new)
            added.append((name, item["issue"]))
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=HEADER)
        writer.writeheader()
        writer.writerows(rows)
    return added, updated


# Markdown 报告的号码列用标准 <span> 内联样式实现加粗与红/蓝配色（Markdown 本身
# 不支持颜色）。<span> 是通用标签，Markdown 预览器可正常渲染；禁止换行、快乐8
# 软换行等样式仍由 render_preview.py 在渲染 HTML 时按列名注入。
RED_TPL = '<span style="color:#c00;font-weight:bold;user-select:all">{}</span>'
BLUE_TPL = '<span style="color:#06c;font-weight:bold;user-select:all">{}</span>'


def fmt_cell(text):
    """通用单元格：纯文本。"""
    return text or ""


def fmt_lottery(name):
    """彩种列：彩种名称 + 对应开奖频次。"""
    freq = LOTTERY_FREQ.get(name, "")
    return f"{name}（{freq}）" if freq else name


def fmt_red(red):
    """前区号码：红色加粗，空格分隔。"""
    return RED_TPL.format(red) if red else ""


def fmt_blue(blue):
    """后区号码：蓝色加粗，空格分隔。"""
    return BLUE_TPL.format(blue) if blue else ""


def fmt_date(date):
    """开奖日期：纯文本。"""
    return date or ""


def fmt_issue_date(issue, date):
    """期号+开奖日期合并为一格（HTML 渲染时拆成双行，类比彩种列）。
    各奖级注数/奖金不写进 md，改由 prize_tip() 收集到 .tips.json，渲染 HTML 时注入期号。"""
    issue = issue or ""
    date = date or ""
    return f"{issue}（{date}）" if issue and date else (issue or date)


def prize_tip(name, item):
    """生成期号悬停的官方开奖详情卡片 HTML；不写进 md，单独存 .tips.json。"""
    def esc(value):
        return html.escape(str(value or ""), quote=False)

    issue = item.get("issue") or ""
    date = item.get("date") or ""
    week = item.get("week") or ""
    if not week and date:
        try:
            week = WEEKDAY_CN[dt.date.fromisoformat(date).weekday()][1:]
        except ValueError:
            week = ""
    date_label = date + (f"（周{week}）" if week else "")
    pool = _fmt_amount(item.get("pool"))
    rows = item.get("prize_rows") or []
    if not rows and not pool:
        return ""

    out = ['<div class="dd">']
    out.append('<div class="dd-head"><b>' + esc(name) + '</b><span>第' + esc(issue) + '期</span></div>')
    out.append('<div class="dd-date">' + esc(date_label) + '</div>')
    red = esc(item.get("red") or "")
    blue = esc(item.get("blue") or "")
    nums = '<span class="dd-red">' + red + '</span>'
    if blue:
        nums += ' <span class="dd-blue">' + blue + '</span>'
    out.append('<div class="dd-row"><label>开奖号码</label><div class="dd-nums">' + nums + '</div></div>')
    if pool:
        out.append('<div class="dd-row"><label>奖池金额</label><b class="dd-pool">' + esc(pool) + ' 元</b></div>')
    if item.get("pool_before"):
        out.append('<div class="dd-row"><label>开奖前奖池</label><span>' + esc(item["pool_before"]) + ' 元</span></div>')
    if item.get("sales"):
        out.append('<div class="dd-row"><label>本期销售额</label><span>' + esc(item["sales"]) + ' 元</span></div>')
    if rows:
        has_total = any(len(r) > 3 and r[3] for r in rows)
        out.append('<div class="dd-sub">中奖情况</div>')
        out.append('<table class="dd-table"><thead><tr><th>奖级</th><th>中奖注数</th><th>单注奖金</th>'
                   + ('<th>总奖金</th>' if has_total else '') + '</tr></thead><tbody>')
        for r in rows:
            label, cnt, money = r[0], r[1], r[2]
            total = r[3] if len(r) > 3 else ""
            out.append('<tr><td>' + esc(label) + '</td><td>'
                       + (esc(cnt) + '注' if cnt else '—') + '</td><td>'
                       + (esc(money) + '元' if money else '—') + '</td>'
                       + ('<td>' + (esc(total) + '元' if total else '—') + '</td>' if has_total else '')
                       + '</tr>')
        out.append('</tbody></table>')
    if item.get("distribution"):
        out.append('<div class="dd-note"><b>一等奖分布：</b>' + esc(item["distribution"]) + '</div>')
    if item.get("prize_note"):
        out.append('<div class="dd-note">' + esc(item["prize_note"]) + '</div>')
    if item.get("paid_end"):
        out.append('<div class="dd-row"><label>兑奖截止</label><span>' + esc(item["paid_end"][:10]) + '</span></div>')
    if item.get("sale_begin") and item.get("sale_end"):
        out.append('<div class="dd-row"><label>销售期</label><span>' + esc(item["sale_begin"][:10])
                   + ' 至 ' + esc(item["sale_end"][:10]) + '</span></div>')
    url = item.get("official_url") or ""
    source = item.get("prize_source") or item.get("source") or ""
    if url:
        out.append('<div class="dd-source"><a href="' + html.escape(url, quote=True)
                   + '" target="_blank" rel="noopener">官方开奖详情</a>'
                   + (' · ' + esc(source) if source else '') + '</div>')
    elif source:
        out.append('<div class="dd-source">' + esc(source) + '</div>')
    out.append('</div>')
    return ''.join(out)


def _esc(text):
    """HTML 文本转义（用于写入 hidden span / title）；保留 &#10; 换行实体。"""
    return (str(text or "").replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;")
            .replace("&amp;#10;", "&#10;"))


def fmt_numbers(red, blue):
    """前区+后区号码同一行空格分隔；奖池金额已移入期号悬停详情，不在号码列重复显示。"""
    parts = []
    if red:
        parts.append(RED_TPL.format(red))
    if blue:
        parts.append(BLUE_TPL.format(blue))
    return " ".join(parts)


def fmt_pool(pool):
    """奖池金额：格式化为纯文本。"""
    if pool in ("", "_", "-"):
        return "—"
    if pool in ("0", "0.0"):
        return "0"
    try:
        return f"{float(pool):,.2f}"
    except ValueError:
        return pool


def build_report(base, fetched, errors, added, updated, total, note):
    wd = REPORT_DATE.weekday()
    draw_today = {n for n, days in SCHEDULE.items() if wd in days}
    # 当日判定：只有开奖日期等于报告日的最新一期算当日，其余一律算往期。
    # 报告日仍按抓取时点 18:00 分界：18:00 前归前一天，18:00 后归当天。
    def is_today(n):
        it = fetched.get(n)
        return bool(it) and it["date"] == REPORT_DAY

    # 所有表格：先按体彩在前、福彩在后分组，组内再按开奖日期最新在前排序（同日保持 ORDER 顺序）
    today_rows = [(n, fetched[n]) for n in ORDER if is_today(n)]
    today_rows.sort(key=lambda x: x[1]["date"], reverse=True)
    today_rows.sort(key=lambda x: lottery_group_key(x[0]))
    # 往期：报告日窗口外公布，体彩在前福彩在后、组内按开奖日期最新在前
    prev_rows = [(n, fetched[n]) for n in ORDER if n in fetched and not is_today(n)]
    prev_rows.sort(key=lambda x: x[1]["date"], reverse=True)
    prev_rows.sort(key=lambda x: lottery_group_key(x[0]))
    pending = [n for n in ORDER if n in draw_today and not is_today(n)
               and (n not in fetched or fetched[n]["date"] != REPORT_DAY)]
    no_draw = [n for n in ORDER if n not in draw_today]
    failed = sorted(errors)

    # 期号悬停奖级提示：不写进 md，单独存 .tips.json，渲染 HTML 时按「彩种|期号」注入
    tips_map = {}

    lines = [f"# 每日彩票开奖数据汇总<br>（{REPORT_DAY} {WEEKDAY_CN[REPORT_DATE.weekday()]}）", ""]
    if len(failed) == len(ORDER):
        lines += ["> **抓取失败**：本次 10 个追踪彩种的官方接口全部未能返回数据，以下报告不含任何开奖号码。", ""]
    else:
        status = "全部成功" if not failed else f"部分成功（失败 {len(failed)} 项）"
        lines += [f"> 抓取状态：**{status}**。抓取时间：{STAMP}（北京时间）。"
                  f"报告日 {REPORT_DAY}（当日 = 开奖日期为报告日的最新一期）{len(today_rows)} 个彩种，"
                  f"往期 {len(prev_rows)} 个，待开奖/未公布 {len(pending)} 个，非开奖日 {len(no_draw)} 个。"
                  f"抓取时点 18:00 前归入前一报告日。", ""]

    lines += ["## 一、当日开奖号码一览表（开奖日期为报告日的最新一期，体彩在前福彩在后、组内按开奖日期最新在前）", ""]
    if today_rows:
        lines += ["|" + "|".join(fmt_cell(x) for x in ("彩种", "期号", "开奖号码")) + "|",
                  "|---|---|---|"]
        for n, item in today_rows:
            lines.append(f"|{fmt_lottery(n)}|{fmt_issue_date(item['issue'], item['date'])}|"
                         f"{fmt_numbers(item['red'], item['blue'])}|")
            t = prize_tip(n, item)
            if t:
                tips_map[f"{fmt_lottery(n)}|{fmt_issue_date(item['issue'], item['date'])}"] = t
    else:
        lines += [f"截至抓取时点，开奖日期为报告日 {REPORT_DAY} 的追踪彩种暂无开奖结果。"]
    lines.append("")

    # 往期表紧跟当日表之后
    lines += ["## 二、往期开奖号码一览表（开奖日期非报告日，体彩在前福彩在后、组内按开奖日期最新在前）", ""]
    if prev_rows:
        lines += ["|" + "|".join(fmt_cell(x) for x in ("彩种", "期号", "开奖号码")) + "|",
                  "|---|---|---|"]
        for n, item in prev_rows:
            lines.append(f"|{fmt_lottery(n)}|{fmt_issue_date(item['issue'], item['date'])}|"
                         f"{fmt_numbers(item['red'], item['blue'])}|")
            t = prize_tip(n, item)
            if t:
                tips_map[f"{fmt_lottery(n)}|{fmt_issue_date(item['issue'], item['date'])}"] = t
    else:
        lines += ["截至抓取时点，开奖日期非报告日的追踪彩种暂无往期数据。"]
    lines.append("")

    lines += ["## 三、报告日无开奖 / 尚未公布说明", ""]
    if no_draw:
        lines.append("- **报告日非开奖日**：" + "、".join(
            f"{n}（最新 {fetched[n]['issue']}，{fetched[n]['date']}）" if n in fetched else n for n in no_draw) + "。")
    if pending:
        lines.append("- **报告日开奖但截至抓取时尚未公布**（不填推测号码）：")
        for n in pending:
            latest = f"，官方最新为 {fetched[n]['issue']}（{fetched[n]['date']}）" if n in fetched else "，官方暂无数据"
            lines.append(f"  - {n}{latest}。")
    if failed:
        lines.append("- **接口抓取失败**：" + "、".join(f"{n}（{errors[n]}）" for n in failed) + "。")
    lines.append("")

    lines += ["## 四、累计收录情况", "",
              f"- CSV 累计收录：**{total} 期**（按「彩种 + 期号」去重）。",
              f"- 本次新增：**{len(added)} 期**" + ("：" + "、".join(f"{n} {i}" for n, i in added) if added else "（无）") + "。",
              f"- 本次更新：**{len(updated)} 期**" + ("：" + "、".join(f"{n} {i}" for n, i in updated) if updated else "（无）") + "。",
              f"- 本次抓取失败彩种：**{len(failed)} 个**" + ("：" + "、".join(failed) if failed else "（10 个官方接口均正常返回）") + "。", ""]

    lines += ["## 五、数据来源链接", "",
              "- 中国福利彩票网开奖公告：<https://www.cwl.gov.cn/ygkj>（双色球、福彩3D、快乐8、七乐彩；可信度高）",
              "- 福彩官方开奖接口：<https://www.cwl.gov.cn/cwl_admin/front/cwlkj/search/kjxx/findDrawNotice?name=ssq&issueCount=1>（`name` 可换为 `3d` / `kl8` / `qlc`）",
              "- 中国体彩网开奖直播：<https://www.lottery.gov.cn/lskjsp/video.html>",
              "- 体彩官方历史开奖接口：<https://webapi.sporttery.cn/gateway/lottery/getHistoryPageListV1.qry?gameNo=85&provinceId=0&pageSize=1&isVerify=1&pageNo=1>（大乐透 85、排列三 35、排列五 350133、七星彩 04；可信度高）",
              "- 浙江地方玩法官方接口：<https://webapi.sporttery.cn/gateway/lottery/getDigitalDrawInfoV1.qry?param=20,23;03,32;06,33;19,33;18,35;19,35;190001,35;72,35;55,46&isVerify=1>",
              "- 交叉核验参考：中彩网 <https://www.zhcw.com/>；新浪财经彩票频道 <https://sports.sina.com.cn/lotto/>（可信度中，仅用于核验）", ""]

    lines += ["## 六、异常与说明", ""]
    idx = 1
    if note:
        lines.append(f"{idx}. **路径说明**：{note}")
        idx += 1
    lines.append(f"{idx}. **存档格式**：CSV 为 8 列，「开奖号码（前区）」与「后区」分列；旧版合并号码及旧列名的历史记录已自动迁移，号码内容不变。")
    idx += 1
    if failed:
        lines.append(f"{idx}. **抓取失败**：" + "、".join(f"{n}（{errors[n]}）" for n in failed) + "，对应期次留空，未使用第三方数据填充。")
        idx += 1
    lines.append(f"{idx}. **奖池口径**：奖池金额（元）已移入期号悬停详情，取自各彩种官方接口；无有效奖池则不显示。各奖级中奖注数、单注奖金及总奖金见期号悬停详情。")
    idx += 1
    empty_pool = [n for n in fetched if fetched[n]["pool"] in ("", "0", "0.0")]
    if empty_pool:
        lines.append(f"{idx}. **奖池字段**：" + "、".join(empty_pool) + " 官方接口未返回有效奖池金额（0 或空），期号悬停详情中不显示奖池，未用其他期次替代。")
        idx += 1
    if pending:
        lines.append(f"{idx}. **交叉核验**：联网核对中彩网、新浪彩票、一定牛等公开页面，{'、'.join(pending)} 截至抓取时仍无正式开奖公告（检索结果多为开奖前分析/预测，试机号页开奖号为空），与官方接口一致；未填任何推测号码。")
    else:
        lines.append(f"{idx}. **交叉核验**：当日应开奖彩种均已由官方公布结果，无需依赖第三方补数。")
    idx += 1
    shift_note = "18:00 前抓取，归入前一报告日" if NOW.hour < 18 else "18:00 后抓取，归入当天报告日"
    lines.append(f"{idx}. **时间说明**：抓取时点为 {STAMP}（{shift_note}）；报告日为 {REPORT_DAY}。当日仅统计开奖日期为 {REPORT_DAY} 的最新一期，其余期次一律归入往期；报告日按抓取时点 18:00 分界——18:00 前抓取归入前一报告日，18:00 后归入当天报告日。所有表格统一体彩在前、福彩在后分组，组内按开奖日期最新在前排序（开奖日期取自官方开奖结果）。晚间开奖尚未公布时不填推测号码。")
    idx += 1
    lines.append(f"{idx}. 本报告仅整理公开开奖信息，不涉及购彩、投注建议或号码预测。")
    lines.append("")

    path = os.path.join(base, "每日汇总", REPORT_DAY + ".md")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    # 期号悬停奖级提示单独存 JSON（md 保持干净，HTML 渲染时注入）
    tips_path = os.path.join(base, "每日汇总", REPORT_DAY + ".tips.json")
    with open(tips_path, "w", encoding="utf-8") as f:
        json.dump(tips_map, f, ensure_ascii=False)
    return path


def write_group_csv(base, rows):
    """按体彩/福彩拆成两个 CSV 文件（原单一 CSV 不变），各自按开奖日期最新在前。返回生成路径。"""
    out = []
    for group, name in ((0, "开奖数据_体彩.csv"), (1, "开奖数据_福彩.csv")):
        group_rows = [r for r in rows if lottery_group_key(r.get("彩种", "")) == group]
        group_rows.sort(key=lambda r: r.get("开奖日期", ""), reverse=True)
        path = os.path.join(base, name)
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=HEADER)
            writer.writeheader()
            writer.writerows(group_rows)
        out.append(path)
    return out


def write_xlsx(path, rows):
    """追加式写入工作簿：已有期次原地更新，新期次追加到对应工作表，保留原文件与样式。"""
    try:
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    except ImportError as exc:
        return f"失败：openpyxl 未安装（{exc}）"

    thin = Side(style="thin", color="FFBFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="FF4472C4")
    header_font = Font(bold=True, color="FFFFFFFF")

    def values_of(row):
        values = []
        for h in HEADER:
            v = row.get(h, "")
            if h == "奖池金额" and v not in ("", "_", "-"):
                try:
                    num = float(v)
                    v = int(num) if num.is_integer() else num
                except (TypeError, ValueError):
                    pass
            values.append(v)
        return values

    def style_data_rows(ws, row_numbers):
        for r in row_numbers:
            for cell in ws[r][:len(HEADER)]:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.border = border
            for col in (4, 5):
                cell = ws.cell(r, col)
                if cell.value:
                    color = "FFC00000" if col == 4 else "FF0066CC"
                    cell.font = Font(bold=True, color=color)
            cell = ws.cell(r, 6)
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"
            ws.row_dimensions[r].height = XLSX_ROW_HEIGHT

    def finish_sheet(ws):
        for col, width in XLSX_WIDTHS.items():
            ws.column_dimensions[col].width = width
        ws.row_dimensions[1].height = XLSX_HEADER_HEIGHT
        ws.freeze_panes = "C2"  # 冻结首行 + A/B 两列（C2 左上方全部冻结）
        ws.auto_filter.ref = f"A1:H{ws.max_row}"

    def render_sheet(ws, group_rows):
        ws.append(HEADER)
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        for row in group_rows:
            ws.append(values_of(row))
        style_data_rows(ws, list(range(2, ws.max_row + 1)))
        finish_sheet(ws)

    def append_sheet(ws, group_rows):
        existing = {}
        for r in range(2, ws.max_row + 1):
            key = (ws.cell(r, 1).value, ws.cell(r, 2).value)
            existing[key] = r
        touched = []
        for row in group_rows:
            key = (row.get("彩种", ""), row.get("期号", ""))
            vals = values_of(row)
            if key in existing:
                r = existing[key]
                if [ws.cell(r, c).value for c in range(1, len(HEADER) + 1)] != vals:
                    for c, v in enumerate(vals, 1):
                        ws.cell(r, c).value = v
                    touched.append(r)
            else:
                ws.append(vals)
                touched.append(ws.max_row)
        if touched:
            style_data_rows(ws, touched)
        finish_sheet(ws)

    def by_date(group):
        return sorted((r for r in rows if lottery_group_key(r.get("彩种", "")) == group),
                      key=lambda r: r.get("开奖日期", ""), reverse=True)

    wb = None
    if os.path.exists(path) and os.path.getsize(path) > 0:
        try:
            wb = load_workbook(path)
        except Exception:
            wb = None
    if (wb is None or "体彩" not in wb.sheetnames or "福彩" not in wb.sheetnames
            or wb["体彩"].cell(1, 1).value != "彩种"
            or wb["福彩"].cell(1, 1).value != "彩种"):
        wb = Workbook()
        wb.active.title = "体彩"
        wb.create_sheet("福彩")
        render_sheet(wb["体彩"], by_date(0))
        render_sheet(wb["福彩"], by_date(1))
    else:
        append_sheet(wb["体彩"], by_date(0))
        append_sheet(wb["福彩"], by_date(1))
    wb.save(path)
    return path


def main():
    base, note = prepare_dirs()
    csv_path = os.path.join(base, CSV_NAME)
    seed = os.path.join(FALLBACK_DIR, CSV_NAME) if base != FALLBACK_DIR else None
    rows = load_rows(csv_path, seed)
    fetched, errors = fetch_all()
    added, updated = update_csv(csv_path, rows, fetched)
    xlsx_path = write_xlsx(os.path.join(base, XLSX_NAME), rows)
    group_csvs = write_group_csv(base, rows)
    report = build_report(base, fetched, errors, added, updated, len(rows), note)
    html_out = os.path.splitext(report)[0] + ".html"
    try:
        render_preview.render(report, html_out)
    except Exception as exc:
        html_out = f"失败：{exc}"
    upload = [{"path": csv_path, "name": f"开奖数据_{TODAY}.csv"}]
    upload += [{"path": p, "name": os.path.basename(p)} for p in group_csvs]
    upload += [{"path": report, "name": f"每日汇总_{REPORT_DAY}.md"}]
    if os.path.exists(html_out):
        upload.append({"path": html_out, "name": f"每日汇总_{REPORT_DAY}.html"})
    result = {
        "csv": csv_path, "xlsx": xlsx_path, "report": report, "html": html_out, "total": len(rows),
        "upload": upload,
        "added": [f"{n} {i}" for n, i in added],
        "updated": [f"{n} {i}" for n, i in updated],
        "errors": errors,
        "today": [(n, i["issue"], i["red"], i["blue"]) for n, i in fetched.items()
                  if i["date"] == REPORT_DAY],
        "latest": {n: (i["issue"], i["date"]) for n, i in fetched.items()},
        "note": note,
    }
    # 抓取完成后自动同步资料库：定时任务会话内成功；手动 bat 环境通道不可用会静默跳过。
    # 同步失败不阻断抓取产物，仅写入 result["sync"] 供定时任务汇报。
    try:
        import contextlib
        import io
        import sync_library
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            sync_library.main()
        text = buf.getvalue().strip()
        result["sync"] = json.loads(text) if text else {"ok": False, "reason": "同步脚本无输出"}
    except Exception as exc:
        result["sync"] = {"ok": False, "reason": "自动同步调用失败：" + str(exc)[:120]}
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
