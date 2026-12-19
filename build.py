"""纯静态版数据构建：抓取最新开奖 -> 入库 SQLite(保留历史) -> 导出 data.json。

这是「每日自动更新」的唯一入口，供 cron / GitHub Actions / 云函数定时调用：
    python build.py

产物 data.json 与 index.html 同源，页面运行时 fetch 它渲染，无需后端服务。
"""
import base64
import datetime as dt
import json
import os
import sys

import db

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "vendor"))
import fetch_daily_lottery as fetcher  # noqa: E402

OUT_JSON = os.path.join(HERE, "data.json")
# 内嵌数据脚本：file:// 直接打开 index.html 时浏览器禁止读本地 data.json，页面自动加载它兜底。
EMBED_JS = os.path.join(HERE, "data-embed.js")
# 官方 LOGO 内嵌脚本：把 logos/ 下的 PNG 以 data URI 内嵌，file:// 离线也能显示真实 LOGO。
LOGOS_DIR = os.path.join(HERE, "logos")
LOGOS_EMBED_JS = os.path.join(HERE, "logos-embed.js")
# 彩种 -> LOGO 文件名（取自福彩/体彩/浙江体彩官网图标，96x96 透明底 PNG）
LOGO_FILES = {
    "双色球": "ssq.png", "福彩3D": "fc3d.png", "快乐8": "kl8.png", "七乐彩": "qlc.png",
    "大乐透": "dlt.png", "体彩排列三": "pl3.png", "体彩排列五": "pl5.png",
    "七星彩": "qxc.png", "浙江6加1": "zj6j1.png", "浙江20选5": "zj205.png",
}
BRAND_FILES = {"sport": "brand_sport.png", "welfare": "brand_welfare.png", "wechat_qr": "wechat_qr.png"}


DETAIL_FIELDS = ("prize_rows", "top_prize", "distribution", "prize_note", "pool_before",
                 "paid_end", "sale_begin", "sale_end", "sales", "official_url",
                 "prize_source", "official_name", "week")


def build_item(name, it):
    # 详情（奖级表、奖池、兑奖截止、官方链接等）单独以 JSON 存储，供页面点击号码展示。
    detail = {k: it.get(k, "") for k in DETAIL_FIELDS if it.get(k, "") not in ("", None, [])}
    detail.update({"issue": it["issue"], "draw_date": it["date"],
                   "front": it.get("red", ""), "back": it.get("blue", ""),
                   "pool": it.get("pool", ""), "source": it.get("source", "")})
    return {
        "lottery": name,
        "grp": db.group_of(name),
        "issue": it["issue"],
        "draw_date": it["date"],
        "front": it.get("red", ""),
        "back": it.get("blue", ""),
        "pool": it.get("pool", ""),
        "source": it.get("source", ""),
        "detail": json.dumps(detail, ensure_ascii=False),
    }


def export_json():
    """把 SQLite 里全部历史导出成按日期分组的 data.json。"""
    dates = db.all_dates()
    payload = {
        "generated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "dates": dates,
        "groups": {"sport": db.GROUP_NAME["sport"], "welfare": db.GROUP_NAME["welfare"]},
        "by_date": {},
        "stats": db.stats(),
    }
    for d in dates:
        rows = db.query_by_date(d)
        for r in rows:
            r["front_nums"] = r["front"].split()
            r["back_nums"] = r["back"].split()
            raw = r.pop("detail", "")
            try:
                r["detail"] = json.loads(raw) if raw else {}
            except (ValueError, TypeError):
                r["detail"] = {}
        payload["by_date"][d] = rows
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    with open(EMBED_JS, "w", encoding="utf-8") as f:
        f.write("window.__EMBED_DATA__=" + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";\n")
    # 同一份数据同时内联进 index.html：页面单文件即可显示完整详情（含中奖情况），
    # 不依赖 data.json / data-embed.js 是否被缓存或加载成功。
    try:
        idx_path = os.path.join(HERE, "index.html")
        with open(idx_path, encoding="utf-8") as f:
            html = f.read()
        s, e = "/*INLINE_DATA_START*/", "/*INLINE_DATA_END*/"
        if s in html and e in html:
            blob = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
            i, j = html.index(s) + len(s), html.index(e)
            html = html[:i] + "window.__EMBED_DATA__=" + blob + ";" + html[j:]
            with open(idx_path, "w", encoding="utf-8") as f:
                f.write(html)
    except Exception:
        pass
    return payload


def export_logos():
    """把官方 LOGO 以 data URI 内嵌成 logos-embed.js，file:// 离线也能显示真实图标。"""
    logos = {}
    for name, fn in list(LOGO_FILES.items()) + list(BRAND_FILES.items()):
        path = os.path.join(LOGOS_DIR, fn)
        if not os.path.exists(path):
            continue
        with open(path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
        logos[name] = "data:image/png;base64," + b64
    with open(LOGOS_EMBED_JS, "w", encoding="utf-8") as f:
        f.write("window.__LOTTERY_LOGOS__=" + json.dumps(logos, ensure_ascii=False, separators=(",", ":")) + ";\n")
    # 品牌 LOGO（体彩/福彩）同时内联进 index.html：手机端不依赖 logos-embed.js 是否被缓存
    try:
        idx_path = os.path.join(HERE, "index.html")
        with open(idx_path, encoding="utf-8") as f:
            html = f.read()
        s, e = "/*INLINE_BRAND_START*/", "/*INLINE_BRAND_END*/"
        if s in html and e in html:
            brand = {k: logos[k] for k in ("sport", "welfare") if k in logos}
            i, j = html.index(s) + len(s), html.index(e)
            html = html[:i] + "window.__BRAND_LOGOS__=" + json.dumps(brand, ensure_ascii=False, separators=(",", ":")) + ";" + html[j:]
            with open(idx_path, "w", encoding="utf-8") as f:
                f.write(html)
    except Exception:
        pass
    return len(logos)


def main():
    db.init_db()
    fetched, errors = fetcher.fetch_all()
    stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    items = [build_item(name, it) for name, it in fetched.items()]
    added, updated = db.upsert_many(items, stamp)
    payload = export_json()
    logo_count = export_logos()

    result = {
        "time": stamp,
        "added": added,
        "updated": updated,
        "errors": errors,
        "latest_date": db.latest_date(),
        "dates": len(payload["dates"]),
        "stats": payload["stats"],
        "out": OUT_JSON,
        "embed": EMBED_JS,
        "logos_embed": LOGOS_EMBED_JS,
        "logo_count": logo_count,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
