"""SQLite 数据层：开奖数据的建表、写入（按彩种+期号去重）、历史查询。

设计要点：
- 一条记录 = 某彩种某一期开奖，主键 (lottery, issue)，重复抓取只更新不新增。
- 不同期号全部保留，天然积累历史；每日抓取入库即可实现「每日更新 + 保留历史」。
- 只依赖 Python 标准库 sqlite3，独立部署无需额外数据库服务。
"""
import csv
import os
import sqlite3

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "lottery.db")
SEED_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "seed.csv")

# 体彩组（排在前面），其余为福彩组
SPORT_LOTTERIES = {"大乐透", "体彩排列三", "体彩排列五", "七星彩", "浙江6加1", "浙江20选5"}
# 组内展示顺序
ORDER = ["大乐透", "体彩排列三", "体彩排列五", "七星彩", "浙江6加1", "浙江20选5",
         "双色球", "福彩3D", "快乐8", "七乐彩"]
GROUP_NAME = {"sport": "中国体育彩票", "welfare": "中国福利彩票"}


def group_of(lottery):
    return "sport" if lottery in SPORT_LOTTERIES else "welfare"


def connect():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with connect() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS draws (
                lottery    TEXT NOT NULL,
                grp        TEXT NOT NULL,
                issue      TEXT NOT NULL,
                draw_date  TEXT NOT NULL,
                front      TEXT NOT NULL DEFAULT '',
                back       TEXT NOT NULL DEFAULT '',
                pool       TEXT NOT NULL DEFAULT '',
                source     TEXT NOT NULL DEFAULT '',
                fetched_at TEXT NOT NULL DEFAULT '',
                detail     TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (lottery, issue)
            )
        """)
        # 旧库表迁移：早期版本没有 detail 列，逐列补齐（SQLite 不支持 ADD COLUMN IF NOT EXISTS）
        cols = {r["name"] for r in conn.execute("PRAGMA table_info(draws)").fetchall()}
        for col, decl in (("detail", "TEXT NOT NULL DEFAULT ''"),):
            if col not in cols:
                conn.execute(f"ALTER TABLE draws ADD COLUMN {col} {decl}")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_draws_date ON draws(draw_date)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_draws_grp ON draws(grp)")


def upsert(item, fetched_at):
    """写入一期开奖；已存在则更新。返回 'insert' / 'update'。"""
    lottery = item["lottery"]
    issue = str(item["issue"])
    with connect() as conn:
        existed = conn.execute(
            "SELECT 1 FROM draws WHERE lottery=? AND issue=?", (lottery, issue)
        ).fetchone()
        conn.execute("""
            INSERT INTO draws (lottery, grp, issue, draw_date, front, back, pool, source, fetched_at, detail)
            VALUES (?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(lottery, issue) DO UPDATE SET
                grp=excluded.grp, draw_date=excluded.draw_date, front=excluded.front,
                back=excluded.back, pool=excluded.pool, source=excluded.source,
                fetched_at=excluded.fetched_at, detail=excluded.detail
        """, (lottery, group_of(lottery), issue, item["draw_date"],
              item.get("front", ""), item.get("back", ""), item.get("pool", ""),
              item.get("source", ""), fetched_at, item.get("detail", "")))
    return "update" if existed else "insert"


def upsert_many(items, fetched_at):
    """批量写入，返回 (新增数, 更新数)。"""
    added = updated = 0
    for it in items:
        if upsert(it, fetched_at) == "insert":
            added += 1
        else:
            updated += 1
    return added, updated


def import_seed():
    """首次运行时从种子 CSV 导入历史（已存在记录自动跳过）。返回导入条数。"""
    if not os.path.exists(SEED_CSV):
        return 0
    stamp = "历史导入"
    count = 0
    with open(SEED_CSV, "r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            lottery = (row.get("彩种") or "").strip()
            issue = (row.get("期号") or "").strip()
            if not lottery or not issue:
                continue
            item = {
                "lottery": lottery,
                "issue": issue,
                "draw_date": (row.get("开奖日期") or "").strip(),
                "front": (row.get("开奖号码（前区）") or row.get("开奖号码(红球)") or "").strip(),
                "back": (row.get("后区") or row.get("开奖号码(蓝球)") or "").strip(),
                "pool": (row.get("奖池金额") or "").strip(),
                "source": (row.get("数据来源") or "").strip(),
            }
            with connect() as conn:
                existed = conn.execute(
                    "SELECT 1 FROM draws WHERE lottery=? AND issue=?", (lottery, issue)
                ).fetchone()
            if not existed:
                upsert(item, stamp)
                count += 1
    return count


def all_dates():
    """返回有数据的全部开奖日期（倒序，最新在前）。"""
    with connect() as conn:
        rows = conn.execute(
            "SELECT DISTINCT draw_date FROM draws WHERE draw_date<>'' ORDER BY draw_date DESC"
        ).fetchall()
    return [r["draw_date"] for r in rows]


def latest_date():
    dates = all_dates()
    return dates[0] if dates else ""


def query_by_date(draw_date):
    """查询某一天的开奖数据，按「体彩在前福彩在后、组内按 ORDER」排序。"""
    with connect() as conn:
        rows = conn.execute(
            "SELECT * FROM draws WHERE draw_date=?", (draw_date,)
        ).fetchall()
    items = [dict(r) for r in rows]
    items.sort(key=lambda r: (0 if r["grp"] == "sport" else 1,
                              ORDER.index(r["lottery"]) if r["lottery"] in ORDER else 99))
    return items


def stats():
    with connect() as conn:
        total = conn.execute("SELECT COUNT(*) FROM draws").fetchone()[0]
        dates = conn.execute("SELECT COUNT(DISTINCT draw_date) FROM draws").fetchone()[0]
    return {"total": total, "dates": dates}
