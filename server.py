# -*- coding: utf-8 -*-
"""匠艺诗 · 圆弧/异形板接单工作台 —— 本地服务端
纯 Python 标准库 + SQLite + openpyxl，无其他依赖。
启动：python server.py --open
"""
import argparse
import base64
import hashlib
import json
import math
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs, unquote

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

import ocr_parser as order_parser

FROZEN = bool(getattr(sys, "frozen", False))
# 打包成 exe 后：web 等资源在解包目录 _MEIPASS；数据、输出、数据库放在 exe 所在目录（便携）
RES_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
APP_DIR = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parent
BASE_DIR = APP_DIR
DATA_DIR = APP_DIR / "data"
WEB_DIR = RES_DIR / "web"
DB_PATH = DATA_DIR / "workbench.db"
DEFAULT_OUTPUT_DIR = APP_DIR / "订单输出"

# 云端/团队共享访问码：环境变量 JYS_ACCESS_CODE 或程序目录下 access_code.txt（存在才启用）
ACCESS_CODE = os.environ.get("JYS_ACCESS_CODE", "").strip()
if not ACCESS_CODE:
    _code_file = APP_DIR / "access_code.txt"
    try:
        if _code_file.exists():
            lines = [x.strip() for x in _code_file.read_text(encoding="utf-8").splitlines() if x.strip()]
            ACCESS_CODE = lines[0] if lines else ""
    except Exception:
        ACCESS_CODE = ""
ACCESS_CODE = (ACCESS_CODE or "").replace("\ufeff", "").strip()
AUTH_TOKEN = hashlib.sha256(("jys|" + ACCESS_CODE).encode("utf-8")).hexdigest()[:32] if ACCESS_CODE else ""

# 阶梯报价表：R 档 × 高度档 → 按个 / 按米
# h_max 为高度上限（mm），None 表示「超过以上档位，按米计」
DEFAULT_TIERS = [
    {"r_min": 18, "r_max": 50, "h_max": 300, "mode": "piece", "price": 38},
    {"r_min": 18, "r_max": 50, "h_max": 500, "mode": "piece", "price": 60},
    {"r_min": 18, "r_max": 50, "h_max": 1000, "mode": "piece", "price": 78},
    {"r_min": 18, "r_max": 50, "h_max": None, "mode": "meter", "price": 78},
    {"r_min": 55, "r_max": 80, "h_max": 300, "mode": "piece", "price": 60},
    {"r_min": 55, "r_max": 80, "h_max": 500, "mode": "piece", "price": 80},
    {"r_min": 55, "r_max": 80, "h_max": 1000, "mode": "piece", "price": 108},
    {"r_min": 55, "r_max": 80, "h_max": None, "mode": "meter", "price": 108},
    {"r_min": 100, "r_max": 100, "h_max": 500, "mode": "piece", "price": 100},
    {"r_min": 100, "r_max": 100, "h_max": 1000, "mode": "piece", "price": 138},
    {"r_min": 100, "r_max": 100, "h_max": None, "mode": "meter", "price": 138},
]

DEFAULT_SETTINGS = {
    "company": "匠艺诗",
    "output_dir": str(DEFAULT_OUTPUT_DIR),
    "quote_tiers": [dict(t) for t in DEFAULT_TIERS],
    "double_r_multiplier": 2.0,       # 双R 倍数
    "flush_multiplier": 1.5,          # 齐边倍数（勾选齐边时单价 × 该倍数）
    "edge_band_fee": 50.0,            # 封边默认单价（元/个），每行可另填
    "reinforce_short_fee": 70.0,      # 加固 ≤1m（元/个）
    "reinforce_long_fee": 140.0,      # 加固 >1m（元/个）
    "crate_fee": 60.0,                # 木架（元/个）
    "cutting_fee": 20.0,              # 开料（元/次）
    "max_r": 150.0,                   # R 达到该值停产不接单
    "quote_remark": (
        "1. 圆弧/异形板为定制产品，下单排产后不支持退换，运输损坏不包赔。\n"
        "2. R 值说明：R 减 2M。\n"
        "3. 加固说明：18 板 + 22 封边条。\n"
        "4. 加固、封边单独成行计价，未并入圆弧单价。\n"
        "5. 齐边单价 ×1.5；R ≥ 150 停产不接单。"
    ),
    "sheet_remark": "损坏不包赔；R减2M；加固18板+22封边条；加固/封边单独成行。",
    "doc_quote_title": "定制圆弧报价单",
    "doc_prod_title": "匠艺诗圆弧生产单",
    "doc_terms": (
        "1.生产中造成的材料损坏不包赔，客户再次提供材料，我方只收取一次加工费\n"
        "2.如有圆弧盖板，R尺寸减小2个M，例：圆弧R55，盖板弧为R53，盖板大一点好遮盖\n"
        "3.提供的成品板材需要封好边，圆弧处封边收费50元/个，需配60封边带\n"
        "4.背板加固的，需提供18板，22封边条；背板无需加固的，工厂自行简易加固\n"
        "5.上下要封边的，需提供0.6*0.6的封边条，提供不了的，工厂无法封边\n"
        "6.木架打包60一个"
    ),
}

SEED_CUSTOMERS = [
    {"name": "派莱格", "channel": "国内", "note": "历史客户"},
    {"name": "慕和木居", "channel": "国内", "note": "历史客户"},
    {"name": "斯特恩", "channel": "国内", "note": "历史客户"},
    {"name": "吴忠刘总", "channel": "国内", "note": "历史客户"},
    {"name": "爱琳", "channel": "国内", "note": "历史客户"},
    {"name": "卡弗莱", "channel": "国内", "note": "历史客户"},
    {"name": "蒂洛维思", "channel": "国内", "note": "历史客户"},
    {"name": "KKK", "channel": "国内", "note": "历史客户"},
    {"name": "栖凤", "channel": "国内", "note": "历史客户"},
    {"name": "菲洛德", "channel": "国内", "note": "历史客户"},
    {"name": "唯客尚品", "channel": "国内", "note": "历史客户"},
    {"name": "美饰家", "channel": "青白江", "note": "青白江价（与同方案客户同价）"},
    {"name": "金比居", "channel": "青白江", "note": "青白江价（与同方案客户同价）"},
    {"name": "川韵", "channel": "青白江", "note": "青白江客户"},
    {"name": "华蒂风尚", "channel": "青白江", "note": "青白江客户"},
    {"name": "木森景", "channel": "青白江", "note": "青白江客户"},
    {"name": "维亿", "channel": "青白江", "note": "青白江客户"},
    {"name": "老刘", "channel": "国内", "note": "历史客户"},
    {"name": "华捷", "channel": "国内", "note": "历史客户"},
    {"name": "欧典", "channel": "青白江", "note": "青白江客户"},
    {"name": "沃莱尼亚", "channel": "青白江", "note": "青白江客户"},
    {"name": "美百合", "channel": "青白江", "note": "青白江客户"},
    {"name": "衣诺曼", "channel": "青白江", "note": "青白江客户"},
    {"name": "芮森", "channel": "青白江", "note": "青白江客户"},
    {"name": "山势源亭", "channel": "青白江", "note": "青白江客户"},
    {"name": "万俱源", "channel": "青白江", "note": "青白江客户"},
    {"name": "金芊源", "channel": "青白江", "note": "青白江客户"},
    {"name": "贝乐", "channel": "青白江", "note": "青白江客户"},
    {"name": "鑫天成", "channel": "青白江", "note": "青白江客户"},
    {"name": "优乐馨", "channel": "青白江", "note": "青白江客户"},
    {"name": "华升", "channel": "青白江", "note": "青白江客户"},
    {"name": "依维嘉", "channel": "青白江", "note": "青白江客户"},
    {"name": "HZL", "channel": "国内", "note": "历史客户"},
    {"name": "八号", "channel": "青白江", "note": "青白江客户"},
    {"name": "鑫森蒂", "channel": "青白江", "note": "青白江客户"},
    {"name": "美格", "channel": "青白江", "note": "青白江客户"},
    {"name": "索菲亚", "channel": "青白江", "note": "青白江客户"},
    {"name": "RS", "channel": "青白江", "note": "青白江客户"},
    {"name": "欧米森", "channel": "青白江", "note": "青白江客户"},
    {"name": "刘总", "channel": "青白江", "note": "青白江客户"},
    {"name": "万合居", "channel": "青白江", "note": "青白江客户"},
    {"name": "海布斯卡", "channel": "青白江", "note": "青白江客户"},
    {"name": "柏林", "channel": "青白江", "note": "青白江客户"},
    {"name": "艾柏格", "channel": "青白江", "note": "青白江客户"},
    {"name": "罗江", "channel": "青白江", "note": "青白江客户"},
    {"name": "克洛斯.邦德", "channel": "青白江", "note": "青白江客户"},
    {"name": "品俊", "channel": "青白江", "note": "青白江客户"},
    {"name": "万聚源", "channel": "青白江", "note": "青白江客户"},
    {"name": "德雅帝诺", "channel": "国内", "note": "历史客户"},
    {"name": "木言", "channel": "青白江", "note": "青白江客户"},
    {"name": "兰州王总", "channel": "青白江", "note": "青白江客户"},
    {"name": "川美", "channel": "青白江", "note": "青白江客户"},
    {"name": "大森林邓姐", "channel": "青白江", "note": "青白江客户"},
    {"name": "荣创美居", "channel": "青白江", "note": "青白江客户"},
    {"name": "造术", "channel": "国内", "note": "历史客户"},
    {"name": "匠造家", "channel": "青白江", "note": "青白江客户"},
    {"name": "汐派", "channel": "青白江", "note": "青白江客户"},
    {"name": "优家派", "channel": "青白江", "note": "青白江客户"},
    {"name": "金麦浪", "channel": "青白江", "note": "青白江客户"},
    {"name": "华曼", "channel": "青白江", "note": "青白江客户"},
    {"name": "瑞亿佳", "channel": "国内", "note": "历史客户"},
    {"name": "万鸿鑫", "channel": "青白江", "note": "青白江客户"},
    {"name": "美仕嘉", "channel": "青白江", "note": "青白江客户"},
    {"name": "PRS", "channel": "青白江", "note": "青白江客户"},
    {"name": "鑫华雅居", "channel": "国内", "note": "历史客户"},
    {"name": "匠訚", "channel": "国内", "note": "历史客户"},
    {"name": "茄果", "channel": "国内", "note": "历史客户"},
    {"name": "一帆全屋定制", "channel": "国内", "note": "历史客户"},
    {"name": "木语巢", "channel": "国内", "note": "历史客户"},
    {"name": "趣品木", "channel": "国内", "note": "历史客户"},
    {"name": "兴洋利", "channel": "国内", "note": "历史客户"},
    {"name": "恺格美", "channel": "国内", "note": "历史客户"},
    {"name": "心意美", "channel": "国内", "note": "历史客户"},
    {"name": "衣贵尔", "channel": "国内", "note": "历史客户"},
    {"name": "爱尚", "channel": "青白江", "note": "青白江客户"},
    {"name": "凯迪居", "channel": "国内", "note": "历史客户"},
    {"name": "合木", "channel": "国内", "note": "历史客户"},
    {"name": "依诗米", "channel": "国内", "note": "历史客户"},
    {"name": "青悦定制", "channel": "国内", "note": "历史客户"},
    {"name": "森金格", "channel": "国内", "note": "历史客户"},
    {"name": "壹咻", "channel": "国内", "note": "历史客户"},
    {"name": "安然", "channel": "国内", "note": "历史客户"},
    {"name": "拓木匠", "channel": "国内", "note": "历史客户"},
    {"name": "逸之佳", "channel": "国内", "note": "历史客户"},
    {"name": "艾尚博瑞", "channel": "国内", "note": "历史客户"},
    {"name": "肯汀", "channel": "国内", "note": "历史客户"},
    {"name": "佐美森", "channel": "国内", "note": "历史客户"},
]


# --------------------------------------------------------------------------
# 数据库
# --------------------------------------------------------------------------
def get_conn():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    DEFAULT_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS settings (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                data TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS customers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                channel TEXT DEFAULT '国内',
                base_price REAL DEFAULT 0,
                discount REAL DEFAULT 1,
                tiers_overrides TEXT DEFAULT '{}',
                note TEXT DEFAULT '',
                created_at TEXT DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS price_profiles (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                overrides TEXT DEFAULT '{}',
                note TEXT DEFAULT '',
                created_at TEXT DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_no TEXT NOT NULL,
                order_date TEXT NOT NULL,
                seq INTEGER NOT NULL,
                customer TEXT DEFAULT '',
                customer_id INTEGER,
                terminal TEXT DEFAULT '',
                channel TEXT DEFAULT '国内',
                remark TEXT DEFAULT '',
                items_json TEXT NOT NULL,
                pricing_json TEXT NOT NULL,
                total REAL DEFAULT 0,
                status TEXT DEFAULT '待下单',
                paid REAL DEFAULT 0,
                arrival_date TEXT DEFAULT '',
                file_path TEXT DEFAULT '',
                created_at TEXT DEFAULT '',
                updated_at TEXT DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ts TEXT NOT NULL,
                kind TEXT NOT NULL,
                detail TEXT NOT NULL
            );
            """
        )
        # 兼容旧库：补客户专属价字段
        cols = [r[1] for r in conn.execute("PRAGMA table_info(customers)").fetchall()]
        if "tiers_overrides" not in cols:
            conn.execute("ALTER TABLE customers ADD COLUMN tiers_overrides TEXT DEFAULT '{}'")
        if "profile_id" not in cols:
            conn.execute("ALTER TABLE customers ADD COLUMN profile_id INTEGER DEFAULT 0")
        # 兼容旧库：订单补收款金额 / 到厂日期
        ocols = [r[1] for r in conn.execute("PRAGMA table_info(orders)").fetchall()]
        if "paid" not in ocols:
            conn.execute("ALTER TABLE orders ADD COLUMN paid REAL DEFAULT 0")
        if "arrival_date" not in ocols:
            conn.execute("ALTER TABLE orders ADD COLUMN arrival_date TEXT DEFAULT ''")
        row = conn.execute("SELECT data FROM settings WHERE id = 1").fetchone()
        if not row:
            conn.execute("INSERT INTO settings (id, data) VALUES (1, ?)", (json.dumps(DEFAULT_SETTINGS, ensure_ascii=False),))
        else:
            # 合并新增的默认项，保留用户已修改的值
            cur = json.loads(row["data"])
            merged = json.loads(json.dumps(DEFAULT_SETTINGS, ensure_ascii=False))
            merged.update(cur)
            merged["quote_tiers"] = normalize_tiers(merged.get("quote_tiers"))
            conn.execute("UPDATE settings SET data = ? WHERE id = 1", (json.dumps(merged, ensure_ascii=False),))
        cnt = conn.execute("SELECT COUNT(*) AS c FROM customers").fetchone()["c"]
        if cnt == 0:
            now = datetime.now().isoformat(timespec="seconds")
            for c in SEED_CUSTOMERS:
                conn.execute(
                    "INSERT INTO customers (name, channel, discount, note, created_at) VALUES (?,?,?,?,?)",
                    (c["name"], c["channel"], 1.0, c["note"], now),
                )
        # 价格方案：首次初始化时建立「青白江价」方案，并把金比居、美饰家归入同一方案
        pcount = conn.execute("SELECT COUNT(*) AS c FROM price_profiles").fetchone()["c"]
        if pcount == 0:
            now = datetime.now().isoformat(timespec="seconds")
            cur_p = conn.execute(
                "INSERT INTO price_profiles (name, overrides, note, created_at) VALUES (?,?,?,?)",
                ("青白江价", "{}", "金比居、美饰家等同价客户共用；修改一次，同方案客户一起生效", now),
            )
            pid = cur_p.lastrowid
            conn.execute("UPDATE customers SET profile_id = ? WHERE name IN ('金比居', '美饰家')", (pid,))
        conn.commit()


def get_settings():
    with get_conn() as conn:
        row = conn.execute("SELECT data FROM settings WHERE id = 1").fetchone()
    data = json.loads(json.dumps(DEFAULT_SETTINGS, ensure_ascii=False))
    if row:
        try:
            data.update(json.loads(row["data"]))
        except Exception:
            pass
    data["quote_tiers"] = normalize_tiers(data.get("quote_tiers"))
    return data


def save_settings(new_data):
    cur = get_settings()
    for k in DEFAULT_SETTINGS:
        if k in new_data:
            v = new_data[k]
            if isinstance(DEFAULT_SETTINGS[k], (int, float)):
                try:
                    v = float(v)
                except Exception:
                    continue
            cur[k] = v
    if "quote_tiers" in new_data:
        cur["quote_tiers"] = normalize_tiers(new_data.get("quote_tiers"))
    if isinstance(cur.get("output_dir"), str):
        raw = cur["output_dir"].strip() or str(DEFAULT_OUTPUT_DIR)
        p = Path(raw).expanduser()
        if not p.is_absolute():
            p = BASE_DIR / p
        cur["output_dir"] = str(p.resolve())
    with get_conn() as conn:
        conn.execute("UPDATE settings SET data = ? WHERE id = 1", (json.dumps(cur, ensure_ascii=False),))
        conn.commit()
    return cur


def add_log(kind, detail):
    with get_conn() as conn:
        conn.execute("INSERT INTO logs (ts, kind, detail) VALUES (?,?,?)",
                     (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), kind, detail))
        conn.commit()


# --------------------------------------------------------------------------
# 核价引擎
# --------------------------------------------------------------------------
def to_num(v, default=None):
    if v is None or v == "":
        return default
    try:
        return float(v)
    except Exception:
        return default


def round2(x):
    return round(float(x) + 1e-9, 2)


def round3(x):
    return round(float(x) + 1e-9, 3)


def round0(x):
    """四舍五入取整（同 Excel ROUND(x,0)，用于总金额）。"""
    return int(math.floor(float(x) + 0.5 + 1e-9))


def normalize_tiers(raw):
    """规范化阶梯报价表。空/非法记录丢弃，全空时回退默认表。"""
    out = []
    for t in raw if isinstance(raw, list) else []:
        if not isinstance(t, dict):
            continue
        r_min = to_num(t.get("r_min"), None)
        r_max = to_num(t.get("r_max"), None)
        price = to_num(t.get("price"), None)
        if r_min is None or r_max is None or price is None:
            continue
        h_raw = t.get("h_max")
        h_max = None if h_raw is None or str(h_raw).strip() == "" else to_num(h_raw, None)
        mode = "meter" if str(t.get("mode", "piece")).lower() in ("meter", "m", "按米") else "piece"
        out.append({"r_min": r_min, "r_max": r_max, "h_max": h_max, "mode": mode, "price": price})
    return out or [dict(x) for x in DEFAULT_TIERS]


def tier_key(t):
    """档位唯一键：'18-50|300' / '18-50|meter'。"""
    h = "meter" if t.get("h_max") is None else f"{float(t['h_max']):g}"
    return f"{float(t['r_min']):g}-{float(t['r_max']):g}|{h}"


def parse_tier_overrides(raw):
    """把客户专属价字段解析为 {档位key: 单价}，过滤非法值。"""
    if not raw:
        return {}
    if isinstance(raw, dict):
        data = raw
    elif isinstance(raw, str):
        try:
            data = json.loads(raw)
        except Exception:
            data = {}
    else:
        return {}
    if not isinstance(data, dict):
        return {}
    out = {}
    for k, v in data.items():
        p = to_num(v, None)
        if p is not None and p > 0:
            out[str(k)] = p
    return out


def apply_tier_overrides(tiers, overrides):
    """用客户专属价覆盖全局阶梯表对应档位的单价。"""
    if not overrides:
        return tiers
    out = []
    for t in tiers:
        nt = dict(t)
        k = tier_key(t)
        if k in overrides:
            nt["price"] = float(overrides[k])
        out.append(nt)
    return out


def overrides_from_prices(prices, global_tiers):
    """把完整价格表 {档位key: 单价} 转成只保存与全局默认不同的覆盖字典。"""
    gmap = {tier_key(t): float(t["price"]) for t in global_tiers}
    overrides = {}
    if isinstance(prices, dict):
        for k, v in prices.items():
            if k not in gmap:
                continue
            p = to_num(v, None)
            if p is not None and p > 0 and abs(p - gmap[k]) > 1e-9:
                overrides[k] = p
    return overrides


def customer_to_api(row):
    """客户行 → 接口对象：附加解析后的专属价字典、方案 ID 与标记。"""
    d = dict(row)
    d["tiers_overrides"] = parse_tier_overrides(d.get("tiers_overrides"))
    d["profile_id"] = int(d.get("profile_id") or 0)
    d["has_custom_price"] = bool(d["tiers_overrides"]) or d["profile_id"] > 0
    return d


def profile_to_api(row):
    d = dict(row)
    d["overrides"] = parse_tier_overrides(d.get("overrides"))
    return d


def get_profiles(conn=None):
    own = conn is None
    if own:
        conn = get_conn()
    try:
        rows = [profile_to_api(r) for r in conn.execute("SELECT * FROM price_profiles ORDER BY id").fetchall()]
    finally:
        if own:
            conn.close()
    return rows


def tier_ranges(tiers):
    ranges = []
    for t in tiers:
        key = (t["r_min"], t["r_max"])
        if key not in ranges:
            ranges.append(key)
    ranges.sort()
    return ranges


def resolve_tier(tiers, r, h):
    """按 R 档 → 高度档匹配。返回 (tier|None, (r_min, r_max)|None, exact, label)。"""
    r = float(r)
    h = float(h)
    rng = None
    exact = False
    for lo, hi in tier_ranges(tiers):
        if lo - 1e-9 <= r <= hi + 1e-9:
            rng = (lo, hi)
            exact = True
            break
    if rng is None:
        best = None
        for lo, hi in tier_ranges(tiers):
            d = 0.0 if lo <= r <= hi else (lo - r if r < lo else r - hi)
            if best is None or d < best[0] - 1e-9:
                best = (d, (lo, hi))
        rng = best[1]
    rows = [t for t in tiers if abs(t["r_min"] - rng[0]) < 1e-9 and abs(t["r_max"] - rng[1]) < 1e-9]
    rows.sort(key=lambda t: (float("inf") if t["h_max"] is None else float(t["h_max"])))
    chosen = None
    for t in rows:
        if t["h_max"] is None or h <= float(t["h_max"]) + 1e-9:
            chosen = t
            break
    label = f"R{rng[0]:g}" if abs(rng[0] - rng[1]) < 1e-9 else f"R{rng[0]:g}-{rng[1]:g}"
    return chosen, rng, exact, label


def compute_order(settings, customer, payload):
    """核价引擎：按「R 档 × 高度档」阶梯表自动计价。

    单行基础价：
      - 按个：档位单价 × 数量
      - 按米（高度超过阶梯阈值）：档位单价 × 高度(m) × 数量
    双R 时基础价 × 倍数；加固、封边、木架、开料各自单独成行。
    如填写「指定单价」，则覆盖该行档位单价（仍按该档的按个/按米方式计）。
    """
    items_raw = payload.get("items") or []
    extras_raw = payload.get("extras") or {}

    mul = float(settings["double_r_multiplier"])
    flush_mul = float(settings.get("flush_multiplier", 1.5))
    edge_fee = float(settings["edge_band_fee"])
    short_fee = float(settings["reinforce_short_fee"])
    long_fee_r = float(settings["reinforce_long_fee"])
    crate_fee = float(settings["crate_fee"])
    cutting_fee = float(settings["cutting_fee"])
    max_r = float(settings["max_r"])
    tiers = normalize_tiers(settings.get("quote_tiers"))
    # 价格方案：客户绑定方案时用方案里的覆盖价；未绑定（0=默认价）时按全局阶梯表，
    # 同时兼容旧的按客户 tiers_overrides 字段。
    overrides = {}
    profile_name = ""
    profile_note = ""
    if customer:
        pid = int(customer.get("profile_id") or 0)
        profile = None
        if pid:
            with get_conn() as conn:
                pr = conn.execute("SELECT * FROM price_profiles WHERE id = ?", (pid,)).fetchone()
            if pr:
                profile = dict(pr)
                overrides = parse_tier_overrides(profile.get("overrides"))
                profile_name = profile.get("name") or ""
        if profile is None:
            overrides = parse_tier_overrides(customer.get("tiers_overrides"))
        tiers = apply_tier_overrides(tiers, overrides)
    price_tag = ("·" + profile_name) if profile_name else ("·客户专属价" if overrides else "")

    warnings, errors = [], []
    blocked = False
    computed_items = []
    total_base = 0.0
    total_surcharge = 0.0

    for i, it in enumerate(items_raw):
        idx = i + 1
        name = (it.get("name") or "").strip() or "圆弧板"
        itype = (it.get("type") or "圆弧板").strip()
        r = to_num(it.get("r"), None)
        h = to_num(it.get("h"), None)
        face_w = to_num(it.get("face_w"), None)
        depth = to_num(it.get("depth"), None)
        qty_raw = to_num(it.get("qty"), 1)
        qty = int(qty_raw) if qty_raw and qty_raw > 0 else 1

        if h is None or h <= 0:
            errors.append(f"第 {idx} 行「{name}」请填写高度(mm)")
        if r is None or r < 0:
            errors.append(f"第 {idx} 行「{name}」请填写 R 值")

        double_r = bool(it.get("double_r"))
        flush = bool(it.get("flush"))
        edge_band = bool(it.get("edge_band"))
        reinforce = bool(it.get("reinforce"))
        edge_override = to_num(it.get("edge_price"), None)
        edge_price_specified = edge_override is not None and edge_override > 0
        edge_unit = edge_override if edge_price_specified else edge_fee

        tier, rng, r_exact, r_label = (None, None, True, "")
        if r is not None and h is not None and h > 0:
            tier, rng, r_exact, r_label = resolve_tier(tiers, r, h)

        tier_mode = tier["mode"] if tier else "piece"
        tier_price = float(tier["price"]) if tier else 0.0
        if tier is None and h is not None and h > 0 and r is not None and r >= 0:
            errors.append(f"第 {idx} 行「{name}」高度 {h:g}mm 超出阶梯表范围，请在规则配置里补充档位")
        if tier is not None and not r_exact and not (r is not None and r >= max_r):
            h_disp = "高度超1m按米" if tier["h_max"] is None else f"高≤{tier['h_max']:g}"
            warnings.append(f"第 {idx} 行 R{r:g} 未在报价档位内，已按最近档 {r_label}（{h_disp}）计算，可填指定单价修正")

        override = to_num(it.get("unit_price"), None)
        price_specified = override is not None and override > 0
        base_rate = override if price_specified else tier_price
        # 齐边：单价 ×1.5；双R：单价 ×2；两者可叠加
        effective_rate = base_rate * (mul if double_r else 1.0) * (flush_mul if flush else 1.0)

        height_m = round(float(h or 0) / 1000.0, 4)
        if tier_mode == "meter":
            bill_qty = round(height_m * qty, 3)
            unit = "米"
            base_amount = round3(height_m * effective_rate * qty)
        else:
            bill_qty = qty
            unit = "个"
            base_amount = round3(effective_rate * qty)

        edge_amount = round3(edge_unit * qty) if edge_band else 0.0
        reinforce_over_1m = h is not None and h > 1000
        reinforce_unit = long_fee_r if reinforce_over_1m else short_fee
        reinforce_amount = round3(reinforce_unit * qty) if reinforce else 0.0

        dims = []
        if h is not None:
            dims.append(f"{h:g}")
        if face_w is not None:
            dims.append(f"{face_w:g}")
        if depth is not None:
            dims.append(f"{depth:g}")
        if r is not None:
            dims.append(f"R{r:g}")
        spec_str = "*".join(dims)

        # 表内写法对齐原报价单：规格「高*宽*深度*R50 / 双R50」，品名「单R50 / 双R50」
        sheet_dims = []
        if h is not None:
            sheet_dims.append(f"{h:g}")
        if face_w is not None:
            sheet_dims.append(f"{face_w:g}")
        if depth is not None:
            sheet_dims.append(f"{depth:g}")
        if r is not None:
            sheet_dims.append(f"双R{r:g}" if double_r else f"R{r:g}")
        spec_sheet = "*".join(sheet_dims)
        grade_name = (f"双R{r:g}" if double_r else f"单R{r:g}") if r is not None else name

        # 圆弧板下料尺寸（公式来自「圆弧尺寸公式.xlsx」）：
        # 单R：展开 = 宽 + 深 + R×3.14/2 − R×2
        # 双R：展开 = 宽 + 宽2 + 深 + (R×3.14/2 − R×2) + (R2×3.14/2 − R2×2)（宽2=宽、R2=R）
        # 展开长向下取整（mm），备注写作「高×展开」。
        geom = None
        if h is not None and face_w is not None and depth is not None and r is not None and h > 0:
            arc_term = 3.14 * float(r) / 2.0 - 2.0 * float(r)
            if double_r:
                dev_raw = 2.0 * float(face_w) + float(depth) + 2.0 * arc_term
            else:
                dev_raw = float(face_w) + float(depth) + arc_term
            dev_int = int(math.floor(dev_raw + 1e-9))
            geom = {
                "dev_raw": round(dev_raw, 2),
                "dev_mm": dev_int,
                "blank": f"{float(h):g}×{dev_int}",
                "area_m2": round(float(h) * dev_int / 1000000.0, 4),
            }

        cust_priced = tier is not None and not price_specified and tier_key(tier) in overrides
        base_note = []
        if price_specified:
            base_note.append("指定单价")
        elif tier is not None:
            if tier_mode == "meter":
                base_note.append(f"阶梯价{r_label}·高>1m按米 ¥{tier_price:g}/米" + (price_tag if cust_priced else ""))
            else:
                base_note.append(f"阶梯价{r_label}·高≤{tier['h_max']:g} ¥{tier_price:g}/个" + (price_tag if cust_priced else ""))
        else:
            base_note.append("未匹配档位")
        if double_r:
            base_note.append(f"双R×{mul:g}")
        if flush:
            base_note.append(f"齐边×{flush_mul:g}")

        lines = [{
            "category": "base",
            "label": name,
            "spec": spec_str,
            "qty": bill_qty,
            "unit": unit,
            "unit_price": round3(effective_rate),
            "amount": base_amount,
            "note": "；".join(base_note),
        }]
        if reinforce_amount > 0:
            lines.append({
                "category": "surcharge",
                "label": "加固（>1m）" if reinforce_over_1m else "加固（≤1m）",
                "spec": f"{qty}件",
                "qty": qty,
                "unit": "个",
                "unit_price": round3(reinforce_unit),
                "amount": reinforce_amount,
                "note": "单独成行，不并入圆弧单价",
            })
        if edge_amount > 0:
            lines.append({
                "category": "surcharge",
                "label": "封边",
                "spec": f"{qty}件",
                "qty": qty,
                "unit": "个",
                "unit_price": round3(edge_unit),
                "amount": edge_amount,
                "note": ("指定封边单价；" if edge_price_specified else "") + "单独成行，不并入圆弧单价",
            })

        item_warnings = []
        if r is not None and r >= max_r:
            msg = f"第 {idx} 行 R{r:g} ≥ {max_r:g}：停产不接单"
            warnings.append(msg)
            item_warnings.append(msg)
            blocked = True

        surcharge = edge_amount + reinforce_amount
        subtotal = round3(base_amount + surcharge)
        total_base += base_amount
        total_surcharge += surcharge

        computed_items.append({
            "index": idx,
            "name": name,
            "type": itype,
            "color": (str(it.get("color") or "").strip() or "0"),
            "grade_name": grade_name,
            "spec_sheet": spec_sheet,
            "geom": geom,
            "h": h,
            "face_w": face_w,
            "depth": depth,
            "r": r,
            "qty": qty,
            "tier_mode": tier_mode,
            "unit": unit,
            "bill_qty": bill_qty,
            "tier_label": r_label if tier is not None else "",
            "tier_price": round3(tier_price),
            "price_specified": price_specified,
            "double_r": double_r,
            "flush": flush,
            "edge_band": edge_band,
            "reinforce": reinforce,
            "edge_unit_price": round3(edge_unit),
            "edge_price_specified": edge_price_specified,
            "effective_rate": round3(effective_rate),
            "base_amount": base_amount,
            "reinforce_amount": reinforce_amount,
            "edge_amount": edge_amount,
            "subtotal": subtotal,
            "lines": lines,
            "warnings": item_warnings,
        })

    extras = []
    total_extras = 0.0
    for key, label, fee in (("crate", "木架", crate_fee), ("cutting", "开料", cutting_fee)):
        q = to_num(extras_raw.get(key), 0)
        q = int(q) if q and q > 0 else 0
        if q > 0:
            amt = round3(q * fee)
            total_extras += amt
            extras.append({
                "key": key, "label": label, "spec": "整单",
                "qty": q, "unit": "个", "unit_price": round3(fee), "amount": amt,
            })

    raw_total = total_base + total_surcharge + total_extras
    total = round0(raw_total)
    return {
        "items": computed_items,
        "extras": extras,
        "totals": {
            "base": round3(total_base),
            "surcharge": round3(total_surcharge),
            "extras": round3(total_extras),
            "raw_total": round3(raw_total),
            "total": total,
            "count": len(computed_items),
            "pieces": sum(x["qty"] for x in computed_items),
        },
        "warnings": warnings,
        "errors": errors,
        "blocked": blocked,
        "rates": {
            "double_r_multiplier": mul,
            "flush_multiplier": flush_mul,
            "edge_band_fee": edge_fee,
            "reinforce_short_fee": short_fee,
            "reinforce_long_fee": long_fee_r,
            "crate_fee": crate_fee,
            "cutting_fee": cutting_fee,
            "max_r": max_r,
            "customer_overrides": len(overrides),
            "price_profile": profile_name,
            "tiers_count": len(tiers),
        },
    }


# --------------------------------------------------------------------------
# 订单
# --------------------------------------------------------------------------
def sanitize_filename(s, fallback="未命名"):
    s = (s or "").strip()
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "", s)
    s = re.sub(r"\s+", "", s)
    return s or fallback


def serialize_order(row):
    d = dict(row)
    d["items"] = json.loads(d.pop("items_json"))
    d["pricing"] = json.loads(d.pop("pricing_json"))
    d["has_file"] = bool(d.get("file_path")) and os.path.exists(d["file_path"])
    d["paid"] = round2(d.get("paid") or 0)
    d["unpaid"] = round2(max(float(d.get("total") or 0) - d["paid"], 0.0))
    d["arrival_date"] = d.get("arrival_date") or ""
    d["arrived"] = bool(d["arrival_date"])
    d["month"] = (d.get("order_date") or "")[:7]
    return d


def create_order(payload, settings=None):
    settings = settings or get_settings()
    customer = None
    if payload.get("customer_id"):
        with get_conn() as conn:
            c = conn.execute("SELECT * FROM customers WHERE id = ?", (payload["customer_id"],)).fetchone()
            if c:
                customer = dict(c)
    if customer is None and payload.get("customer"):
        with get_conn() as conn:
            c = conn.execute("SELECT * FROM customers WHERE name = ?", (payload["customer"],)).fetchone()
            if c:
                customer = dict(c)

    calc = compute_order(settings, customer, payload)
    if calc["errors"]:
        return None, {"error": "；".join(calc["errors"]), "compute": calc}
    if calc["blocked"]:
        return None, {"error": "；".join(calc["warnings"]), "compute": calc}

    order_date = payload.get("order_date") or datetime.now().strftime("%Y-%m-%d")
    try:
        datetime.strptime(order_date, "%Y-%m-%d")
    except Exception:
        order_date = datetime.now().strftime("%Y-%m-%d")
    mmdd = order_date[5:7] + order_date[8:10]
    now = datetime.now().isoformat(timespec="seconds")
    customer_name = (payload.get("customer") or "").strip() or (customer["name"] if customer else "散客")
    terminal = (payload.get("terminal") or "").strip()
    channel = (payload.get("channel") or "").strip() or (customer.get("channel") if customer else "国内")

    with get_conn() as conn:
        row = conn.execute("SELECT MAX(seq) AS m FROM orders WHERE order_date = ?", (order_date,)).fetchone()
        seq = (row["m"] or 0) + 1
        # 对齐原表订单编号：前导 0 + 月日 + “-” + 当日序号，如 01217-16
        order_no = f"0{mmdd}-{seq}"
        cur = conn.execute(
            """INSERT INTO orders (order_no, order_date, seq, customer, customer_id, terminal, channel, remark,
                                   items_json, pricing_json, total, status, created_at, updated_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (order_no, order_date, seq, customer_name, payload.get("customer_id"), terminal, channel,
             (payload.get("remark") or "").strip(), json.dumps(payload, ensure_ascii=False),
             json.dumps(calc, ensure_ascii=False), calc["totals"]["total"], "待下单", now, now),
        )
        oid = cur.lastrowid
        conn.commit()
        row = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
    add_log("接单", f"新增订单 {order_no}｜{customer_name} / {terminal or '未填终端'}｜{chanl(channel)}｜合计 ¥{calc['totals']['total']:,.2f}")
    return serialize_order(row), None


def chanl(c):
    return c or "国内"


def update_order(oid, payload, settings=None):
    settings = settings or get_settings()
    with get_conn() as conn:
        old = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
    if not old:
        return None, {"error": "订单不存在"}
    customer = None
    if payload.get("customer_id"):
        with get_conn() as conn:
            c = conn.execute("SELECT * FROM customers WHERE id = ?", (payload["customer_id"],)).fetchone()
            if c:
                customer = dict(c)
    if customer is None and payload.get("customer"):
        with get_conn() as conn:
            c = conn.execute("SELECT * FROM customers WHERE name = ?", (payload["customer"],)).fetchone()
            if c:
                customer = dict(c)
    calc = compute_order(settings, customer, payload)
    if calc["errors"]:
        return None, {"error": "；".join(calc["errors"]), "compute": calc}
    if calc["blocked"]:
        return None, {"error": "；".join(calc["warnings"]), "compute": calc}
    customer_name = (payload.get("customer") or "").strip() or (customer["name"] if customer else old["customer"])
    terminal = (payload.get("terminal") or "").strip()
    channel = (payload.get("channel") or "").strip() or old["channel"]
    now = datetime.now().isoformat(timespec="seconds")
    with get_conn() as conn:
        conn.execute(
            """UPDATE orders SET customer=?, customer_id=?, terminal=?, channel=?, remark=?, items_json=?, pricing_json=?,
                                 total=?, updated_at=? WHERE id=?""",
            (customer_name, payload.get("customer_id"), terminal, channel, (payload.get("remark") or "").strip(),
             json.dumps(payload, ensure_ascii=False), json.dumps(calc, ensure_ascii=False),
             calc["totals"]["total"], now, oid),
        )
        conn.commit()
        row = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
    add_log("接单", f"修改订单 {row['order_no']}｜{customer_name} / {terminal or '未填终端'}｜合计 ¥{calc['totals']['total']:,.2f}")
    # 已生成过生产单的，同步刷新 Excel
    if old["file_path"] and os.path.exists(old["file_path"]):
        try:
            order = serialize_order(row)
            new_path, filename = build_excel(order, settings)
            with get_conn() as conn:
                conn.execute("UPDATE orders SET file_path = ? WHERE id = ?", (new_path, oid))
                conn.commit()
            if new_path != old["file_path"] and os.path.exists(old["file_path"]):
                try:
                    os.remove(old["file_path"])
                except Exception:
                    pass
            add_log("下单", f"同步刷新生产单：{filename}")
        except Exception as e:
            add_log("系统", f"刷新生产单失败：{e}")
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
    return serialize_order(row), None


# --------------------------------------------------------------------------
# Excel 生成
# --------------------------------------------------------------------------
THIN = Side(style="thin", color="B7C0CE")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NAVY = "1E3A5F"
LIGHT = "EEF2F7"
ACCENT = "E8EEF6"


FONT_NAME = "微软雅黑"
HEAD_FILL = "EEF2F7"
ROW_TINT = "F7F9FC"


def sheet_title_safe(s, fallback="Sheet"):
    s = re.sub(r'[\\/*?:\[\]]', "", (s or "").strip())[:31]
    return s or fallback


def _put(ws, row, col, value, size=11, bold=False, align="center", fill=None,
         fmt=None, wrap=False, color="24364B", valign="center", italic=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic)
    c.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
    c.border = BORDER
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        c.number_format = fmt
    return c


def _merge_put(ws, r1, c1, r2, c2, value, **kw):
    if r2 > r1 or c2 > c1:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    fill = kw.get("fill")
    for rr in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            x = ws.cell(row=rr, column=cc)
            x.border = BORDER
            if fill:
                x.fill = PatternFill("solid", fgColor=fill)
    return _put(ws, r1, c1, value, **kw)


def _fill_quote_sheet(ws, order, settings):
    """定制圆弧报价单（对齐原表：客户/终端、9 列、总数量/总金额、底部条款）"""
    widths = {"A": 16.5, "B": 14, "C": 10, "D": 12, "E": 18, "F": 8.5, "G": 10, "H": 9.5, "I": 11.5, "J": 28}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    # 标题
    _merge_put(ws, 1, 1, 1, 10, settings.get("doc_quote_title") or "定制圆弧报价单",
               size=30, bold=True, align="center", color=NAVY)
    ws.row_dimensions[1].height = 56

    # 客户 / 终端
    _put(ws, 2, 1, "客户：", size=12, align="left", bold=True)
    _merge_put(ws, 2, 2, 2, 4, order.get("customer", ""), size=12, align="left", bold=True)
    _put(ws, 2, 5, "终端：", size=12, align="right", bold=True)
    _merge_put(ws, 2, 6, 2, 10, order.get("terminal") or "", size=12, align="left", bold=True)
    ws.row_dimensions[2].height = 24

    # 表头
    headers = [("A", "订单编号"), ("B", "品名"), ("C", "颜色"), ("D", "高*宽*深度*R"),
               ("F", "数量"), ("G", "单价"), ("H", "面积"), ("I", "金额"), ("J", "备注")]
    _merge_put(ws, 3, 4, 3, 5, "高*宽*深度*R", size=12, bold=True, fill=HEAD_FILL, wrap=True)
    for col, txt in headers:
        if col == "D":
            continue
        _put(ws, 3, ord(col) - 64, txt, size=12, bold=True, fill=HEAD_FILL)
    ws.row_dimensions[3].height = 30

    r = 4
    total_qty = 0
    for it in order["pricing"]["items"]:
        color = (it.get("color") or "").strip() or "0"
        geom = it.get("geom") or {}
        total_qty += it["qty"]
        # 基础行：单价、面积(计费数量)、金额=单价×面积、备注=下料尺寸
        _put(ws, r, 1, order["order_no"], size=11)
        _put(ws, r, 2, it.get("grade_name") or it["name"], size=11, bold=True)
        _put(ws, r, 3, color, size=11)
        _merge_put(ws, r, 4, r, 5, it.get("spec_sheet") or "", size=11, bold=True)
        _put(ws, r, 6, it["qty"], size=11, fmt="0")
        _put(ws, r, 7, it["effective_rate"], size=11, fmt="0.##")
        _put(ws, r, 8, it["bill_qty"], size=11, fmt="0.###")
        _put(ws, r, 9, f"=G{r}*H{r}", size=11, fmt="0.000", align="right")
        _put(ws, r, 10, geom.get("blank", ""), size=11)
        ws.row_dimensions[r].height = 24
        r += 1
        # 工艺行（加固/封边等）
        for line in it["lines"][1:]:
            _put(ws, r, 1, order["order_no"], size=10.5)
            _put(ws, r, 2, line["label"], size=10.5)
            _put(ws, r, 3, color, size=10.5)
            _merge_put(ws, r, 4, r, 5, "工艺", size=10.5, color="6B7889")
            _put(ws, r, 6, it["qty"], size=10.5, fmt="0")
            _put(ws, r, 7, line["unit_price"], size=10.5, fmt="0.##")
            _put(ws, r, 8, line["qty"], size=10.5, fmt="0.###")
            _put(ws, r, 9, f"=G{r}*H{r}", size=10.5, fmt="0.000", align="right")
            _put(ws, r, 10, "单独成行", size=10.5, color="6B7889")
            ws.row_dimensions[r].height = 22
            r += 1

    # 整单费用（木架/开料）
    for ex in order["pricing"]["extras"]:
        _put(ws, r, 1, order["order_no"], size=10.5)
        _put(ws, r, 2, ex["label"], size=10.5)
        _put(ws, r, 3, "", size=10.5)
        _merge_put(ws, r, 4, r, 5, "整单", size=10.5, color="6B7889")
        _put(ws, r, 6, ex["qty"], size=10.5, fmt="0")
        _put(ws, r, 7, ex["unit_price"], size=10.5, fmt="0.##")
        _put(ws, r, 8, ex["qty"], size=10.5, fmt="0.###")
        _put(ws, r, 9, f"=G{r}*H{r}", size=10.5, fmt="0.000", align="right")
        _put(ws, r, 10, "单独成行", size=10.5, color="6B7889")
        ws.row_dimensions[r].height = 22
        r += 1

    last_data = r - 1
    if last_data < 4:
        last_data = 4
    # 总数量 / 总金额（总金额 = ROUND(SUM(金额),0)，对齐原表）
    _merge_put(ws, r, 1, r, 3, f"总数量：{total_qty}", size=12, align="left", bold=True, fill=ACCENT)
    _merge_put(ws, r, 4, r, 4, "总金额", size=12, bold=True, fill=ACCENT)
    _merge_put(ws, r, 5, r, 10, f"=ROUND(SUM(I4:I{last_data}),0)", size=13, bold=True,
               align="center", fmt="0", fill=ACCENT, color="C0392B")
    ws.row_dimensions[r].height = 26
    r += 1

    # 底部条款
    terms = settings.get("doc_terms") or ""
    n_lines = max(1, len([x for x in terms.splitlines() if x.strip()]))
    terms_row = r
    _merge_put(ws, terms_row, 1, terms_row, 10, terms, size=10, align="left", valign="top", wrap=True)
    ws.row_dimensions[terms_row].height = max(70, min(180, n_lines * 19 + 12))
    ws.freeze_panes = "A4"


def _fill_prod_sheet(ws, order, settings):
    """匠艺诗圆弧生产单（对齐原表：编号/品名/颜色/规格/数量/备注-下料尺寸）"""
    widths = {"A": 16.5, "B": 14, "C": 10, "D": 30, "E": 8.5, "F": 28}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    _merge_put(ws, 1, 1, 1, 6, settings.get("doc_prod_title") or "匠艺诗圆弧生产单",
               size=30, bold=True, align="center", color=NAVY)
    ws.row_dimensions[1].height = 52

    _put(ws, 2, 1, "客户：", size=12, align="left", bold=True)
    _merge_put(ws, 2, 2, 2, 3, order.get("customer", ""), size=12, align="left", bold=True)
    _put(ws, 2, 4, "终端：", size=12, align="right", bold=True)
    _merge_put(ws, 2, 5, 2, 6, order.get("terminal") or "", size=12, align="left", bold=True)
    ws.row_dimensions[2].height = 24

    headers = ["订单编号", "品名", "颜色", "高*宽*深度*R", "数量", "备注"]
    for ci, h in enumerate(headers, start=1):
        _put(ws, 3, ci, h, size=12, bold=True, fill=HEAD_FILL)
    ws.row_dimensions[3].height = 28

    r = 4
    total_qty = 0
    for it in order["pricing"]["items"]:
        geom = it.get("geom") or {}
        color = (it.get("color") or "").strip() or "0"
        total_qty += it["qty"]
        _put(ws, r, 1, order["order_no"], size=11)
        _put(ws, r, 2, it.get("grade_name") or it["name"], size=11, bold=True)
        _put(ws, r, 3, color, size=11)
        _put(ws, r, 4, it.get("spec_sheet") or "", size=11, bold=True)
        _put(ws, r, 5, it["qty"], size=11, fmt="0")
        _put(ws, r, 6, geom.get("blank", ""), size=11, bold=True)
        ws.row_dimensions[r].height = 24
        r += 1
        for line in it["lines"][1:]:
            _put(ws, r, 1, order["order_no"], size=10.5)
            _put(ws, r, 2, line["label"], size=10.5)
            _put(ws, r, 3, color, size=10.5)
            _put(ws, r, 4, "", size=10.5)
            _put(ws, r, 5, it["qty"], size=10.5, fmt="0")
            _put(ws, r, 6, "单独成行", size=10.5, color="6B7889")
            ws.row_dimensions[r].height = 22
            r += 1

    for ex in order["pricing"]["extras"]:
        _put(ws, r, 1, order["order_no"], size=10.5)
        _put(ws, r, 2, ex["label"], size=10.5)
        _put(ws, r, 3, "", size=10.5)
        _put(ws, r, 4, "整单", size=10.5, color="6B7889")
        _put(ws, r, 5, ex["qty"], size=10.5, fmt="0")
        _put(ws, r, 6, "单独成行", size=10.5, color="6B7889")
        ws.row_dimensions[r].height = 22
        r += 1

    r += 1  # 空一行
    _merge_put(ws, r, 1, r, 2, f"数量：{total_qty}", size=12, align="left", bold=True, fill=ACCENT)
    _merge_put(ws, r, 3, r, 3, "", size=12, fill=ACCENT)
    _put(ws, r, 4, "出单日期：", size=12, align="right", bold=True, fill=ACCENT)
    _merge_put(ws, r, 5, r, 6, order.get("order_date", ""), size=12, align="left", bold=True, fill=ACCENT)
    ws.row_dimensions[r].height = 26
    ws.freeze_panes = "A4"


def _setup_print(ws, last_col, last_row):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "3:3"
    ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"


def build_excel(order, settings):
    """生成一份工作簿：Sheet1 定制圆弧报价单 + Sheet2 匠艺诗圆弧生产单。
    输出按月份自动分文件夹：<output_dir>/<YYYY-MM>/编号-客户-终端.xlsx
    """
    month = (order.get("order_date") or datetime.now().strftime("%Y-%m-%d"))[:7]
    if not re.fullmatch(r"\d{4}-\d{2}", month or ""):
        month = datetime.now().strftime("%Y-%m")
    out_dir = Path(settings["output_dir"]) / month
    out_dir.mkdir(parents=True, exist_ok=True)
    customer = sanitize_filename(order["customer"])
    terminal = sanitize_filename(order["terminal"], "未填终端")
    filename = f"{order['order_no']}-{customer}-{terminal}.xlsx"
    file_path = out_dir / filename

    wb = Workbook()
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass
    ws_q = wb.active
    ws_q.title = sheet_title_safe(settings.get("doc_quote_title") or "定制圆弧报价单")
    ws_p = wb.create_sheet(sheet_title_safe(settings.get("doc_prod_title") or "匠艺诗圆弧生产单"))

    _fill_quote_sheet(ws_q, order, settings)
    _fill_prod_sheet(ws_p, order, settings)
    _setup_print(ws_q, 10, ws_q.max_row)
    _setup_print(ws_p, 6, ws_p.max_row)

    wb.save(file_path)
    return str(file_path), filename


def generate_excel_for_order(oid):
    settings = get_settings()
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
        if not row:
            return None, "订单不存在"
        order = serialize_order(row)
        # 如果客户/终端改了，清理旧文件
        old_path = row["file_path"]
        try:
            path, filename = build_excel(order, settings)
        except PermissionError:
            return None, "Excel 文件正被打开占用，请先关闭该文件再重试"
        except Exception as e:
            return None, f"生成失败：{e}"
        if old_path and old_path != path and os.path.exists(old_path):
            try:
                os.remove(old_path)
            except Exception:
                pass
        conn.execute("UPDATE orders SET file_path = ?, status = '已下单', updated_at = ? WHERE id = ?",
                     (path, datetime.now().isoformat(timespec="seconds"), oid))
        conn.commit()
    add_log("下单", f"生成生产单：{filename}｜{order['customer']} / {order['terminal'] or '未填终端'}｜合计 ¥{order['total']:,.2f}")
    return {"file_path": path, "filename": filename, "url": f"/api/orders/{oid}/download"}, None


def pick_folder_dialog(start_dir=""):
    """在 Windows 桌面弹出系统「选择文件夹」对话框，返回所选路径（取消返回空串）。"""
    if os.name != "nt":
        return ""
    safe = (start_dir or "").replace("'", "''")
    ps = (
        "Add-Type -AssemblyName System.Windows.Forms;"
        "$dlg = New-Object System.Windows.Forms.FolderBrowserDialog;"
        "$dlg.Description = '选择订单输出文件夹（系统会按月份自动建立子文件夹）';"
        "$dlg.ShowNewFolderButton = $true;"
        f"if (Test-Path '{safe}') {{ $dlg.SelectedPath = '{safe}' }};"
        "if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {"
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; Write-Output $dlg.SelectedPath"
        "}"
    )
    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        r = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", ps],
            capture_output=True, timeout=300, creationflags=flags,
        )
        out = r.stdout.decode("utf-8", errors="replace").strip()
        if not out:
            # 兼容老系统 PowerShell 默认编码
            out = r.stdout.decode("gbk", errors="replace").strip()
        lines = [x.strip() for x in out.splitlines() if x.strip()]
        return lines[-1] if lines else ""
    except Exception:
        return ""


# --------------------------------------------------------------------------
# HTTP 服务
# --------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = "JYSWorkbench/1.0"

    def log_message(self, fmt, *args):
        pass

    # ---- 工具 ----
    def send_json(self, obj, status=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def read_json(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(length) if length else b"{}"
            return json.loads(raw.decode("utf-8") or "{}")
        except Exception:
            return {}

    def send_file(self, path, download_name=None):
        p = Path(path)
        if not p.exists():
            self.send_json({"error": "文件不存在"}, 404)
            return
        data = p.read_bytes()
        from urllib.parse import quote
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Length", str(len(data)))
        name = download_name or p.name
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(name)}")
        self.end_headers()
        self.wfile.write(data)

    def send_static(self, rel):
        if rel in ("", "/"):
            rel = "index.html"
        rel = rel.lstrip("/")
        target = (WEB_DIR / rel).resolve()
        if not str(target).startswith(str(WEB_DIR.resolve())) or not target.exists() or target.is_dir():
            self.send_error(404)
            return
        ctype = {
            ".html": "text/html; charset=utf-8",
            ".css": "text/css; charset=utf-8",
            ".js": "application/javascript; charset=utf-8",
            ".svg": "image/svg+xml",
            ".png": "image/png",
            ".ico": "image/x-icon",
        }.get(target.suffix.lower(), "application/octet-stream")
        data = target.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        self.wfile.write(data)

    # ---- 路由 ----
    def end_headers(self):
        if getattr(self, "_grant_cookie", False) and AUTH_TOKEN:
            self.send_header("Set-Cookie", f"jys_auth={AUTH_TOKEN}; Path=/; Max-Age=2592000; HttpOnly; SameSite=Lax")
            self._grant_cookie = False
        super().end_headers()

    def _require_auth(self):
        """网络版访问码校验（本地/exe 未设置 access_code.txt 时不启用）。
        支持：链接带 ?code=访问码（自动种 30 天 Cookie）、Cookie、X-Access-Code 头、Basic Auth。
        """
        if not ACCESS_CODE:
            return True
        cookie = self.headers.get("Cookie", "") or ""
        for part in cookie.split(";"):
            k, _, v = part.strip().partition("=")
            if k == "jys_auth" and v == AUTH_TOKEN:
                return True
        qs = parse_qs(urlparse(self.path).query)
        code_q = (qs.get("code", [""])[0] or "").strip()
        if code_q and code_q == ACCESS_CODE:
            self._grant_cookie = True
            return True
        if (self.headers.get("X-Access-Code", "") or "").strip() == ACCESS_CODE:
            return True
        h = self.headers.get("Authorization", "") or ""
        if h.lower().startswith("basic "):
            try:
                raw = base64.b64decode(h.split(None, 1)[1].strip()).decode("utf-8", "replace")
                _, _, pwd = raw.partition(":")
                if pwd == ACCESS_CODE:
                    return True
            except Exception:
                pass
        body = "匠艺诗圆弧系统：需要访问密码。请使用带访问码的链接打开（链接末尾加 &code=访问码），或联系管理员获取访问链接。".encode("utf-8")
        self.send_response(401)
        self.send_header("WWW-Authenticate", 'Basic realm="JYS Arc System", charset="UTF-8"')
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)
        return False

    def do_GET(self):
        if not self._require_auth():
            return
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        qs = parse_qs(parsed.query)
        try:
            if path.startswith("/api/"):
                self.route_get(path, qs)
            else:
                self.send_static(path)
        except BrokenPipeError:
            pass
        except Exception as e:
            self.send_json({"error": f"服务端错误：{e}"}, 500)

    def do_POST(self):
        self.handle_write("POST")

    def do_PUT(self):
        self.handle_write("PUT")

    def do_DELETE(self):
        self.handle_write("DELETE")

    def handle_write(self, method):
        if not self._require_auth():
            return
        parsed = urlparse(self.path)
        path = unquote(parsed.path)
        try:
            self.route_write(method, path, self.read_json())
        except BrokenPipeError:
            pass
        except Exception as e:
            self.send_json({"error": f"服务端错误：{e}"}, 500)

    def route_get(self, path, qs):
        if path == "/api/ping":
            return self.send_json({"ok": True, "time": time.strftime("%Y-%m-%d %H:%M:%S")})

        if path == "/api/bootstrap":
            settings = get_settings()
            with get_conn() as conn:
                customers = [customer_to_api(r) for r in conn.execute("SELECT * FROM customers ORDER BY id ASC").fetchall()]
                profiles = get_profiles(conn)
                today = datetime.now().strftime("%Y-%m-%d")
                month = today[:7]
                t = conn.execute("SELECT COUNT(*) c, COALESCE(SUM(total),0) s FROM orders WHERE order_date = ?", (today,)).fetchone()
                m = conn.execute("SELECT COUNT(*) c, COALESCE(SUM(total),0) s FROM orders WHERE substr(order_date,1,7) = ?", (month,)).fetchone()
                pend = conn.execute("SELECT COUNT(*) c FROM orders WHERE status = '待下单'").fetchone()["c"]
                allc = conn.execute("SELECT COUNT(*) c, COALESCE(SUM(total),0) s FROM orders").fetchone()
                recent = [serialize_order(r) for r in conn.execute("SELECT * FROM orders ORDER BY id DESC LIMIT 6").fetchall()]
            return self.send_json({
                "settings": settings,
                "customers": customers,
                "profiles": profiles,
                "stats": {
                    "today_count": t["c"], "today_amount": round2(t["s"]),
                    "month_count": m["c"], "month_amount": round2(m["s"]),
                    "pending": pend, "all_count": allc["c"], "all_amount": round2(allc["s"]),
                },
                "recent_orders": recent,
            })

        if path == "/api/customers":
            with get_conn() as conn:
                rows = [customer_to_api(r) for r in conn.execute("SELECT * FROM customers ORDER BY id ASC").fetchall()]
            return self.send_json({"customers": rows})

        if path == "/api/profiles":
            return self.send_json({"profiles": get_profiles()})

        if path == "/api/orders":
            q = (qs.get("q", [""])[0] or "").strip()
            status = (qs.get("status", [""])[0] or "").strip()
            arrived = (qs.get("arrived", [""])[0] or "").strip()
            month = (qs.get("month", [""])[0] or "").strip()
            with get_conn() as conn:
                sql = "SELECT * FROM orders WHERE 1=1"
                args = []
                if q:
                    sql += " AND (order_no LIKE ? OR customer LIKE ? OR terminal LIKE ? OR channel LIKE ?)"
                    like = f"%{q}%"
                    args += [like, like, like, like]
                if status:
                    sql += " AND status = ?"
                    args.append(status)
                if arrived in ("1", "true", "yes", "已到厂"):
                    sql += " AND arrival_date IS NOT NULL AND arrival_date <> ''"
                elif arrived in ("0", "false", "no", "未到厂"):
                    sql += " AND (arrival_date IS NULL OR arrival_date = '')"
                if month:
                    sql += " AND substr(order_date, 1, 7) = ?"
                    args.append(month)
                sql += " ORDER BY id DESC LIMIT 800"
                rows = [serialize_order(r) for r in conn.execute(sql, args).fetchall()]
                month_rows = conn.execute(
                    "SELECT DISTINCT substr(order_date, 1, 7) AS m FROM orders WHERE order_date <> '' ORDER BY m DESC"
                ).fetchall()
            months = [r["m"] for r in month_rows if r["m"]]
            return self.send_json({"orders": rows, "months": months})

        m = re.fullmatch(r"/api/orders/(\d+)", path)
        if m:
            with get_conn() as conn:
                row = conn.execute("SELECT * FROM orders WHERE id = ?", (int(m.group(1)),)).fetchone()
            if not row:
                return self.send_json({"error": "订单不存在"}, 404)
            return self.send_json({"order": serialize_order(row)})

        m = re.fullmatch(r"/api/orders/(\d+)/download", path)
        if m:
            with get_conn() as conn:
                row = conn.execute("SELECT * FROM orders WHERE id = ?", (int(m.group(1)),)).fetchone()
            if not row or not row["file_path"]:
                return self.send_json({"error": "尚未生成生产单"}, 404)
            return self.send_file(row["file_path"])

        if path == "/api/logs":
            limit = int((qs.get("limit", ["200"])[0] or 200))
            limit = max(1, min(limit, 1000))
            with get_conn() as conn:
                rows = [dict(r) for r in conn.execute("SELECT * FROM logs ORDER BY id DESC LIMIT ?", (limit,)).fetchall()]
            return self.send_json({"logs": rows})

        if path == "/api/settings":
            return self.send_json({"settings": get_settings()})

        return self.send_json({"error": "接口不存在"}, 404)

    def route_write(self, method, path, body):
        # ---- 智能识别：文本规格 / 上传图纸表格 ----
        if path == "/api/parse-order-text" and method == "POST":
            text = body.get("text") or ""
            if not str(text).strip():
                return self.send_json({"error": "请先输入或粘贴规格内容"}, 400)
            res = order_parser.parse_text(str(text))
            if not res["items"]:
                return self.send_json({"error": "没有识别到规格。请按 2000*80*600*R50 格式输入，可多行或直接从表格粘贴", "result": res}, 400)
            res["count"] = len(res["items"])
            res["ok"] = True
            return self.send_json(res)

        if path == "/api/parse-order-file" and method == "POST":
            filename = (body.get("filename") or "").strip()
            data_b64 = body.get("data") or ""
            if not data_b64:
                return self.send_json({"error": "未收到文件内容"}, 400)
            try:
                res = order_parser.parse_upload_base64(filename, data_b64)
            except ValueError as e:
                return self.send_json({"error": str(e)}, 400)
            except Exception as e:
                return self.send_json({"error": f"解析失败：{e}"}, 500)
            if not res["items"]:
                return self.send_json({"error": "文件里没有识别到规格数据，请确认表格包含 高 / 宽 / 深 / R（图片尽量清晰、正拍）", "result": res}, 400)
            res["count"] = len(res["items"])
            res["ok"] = True
            return self.send_json(res)

        if path == "/api/ocr-table" and method == "POST":
            # 仅提取表格原始文字（图片走 OCR），前端再交给大模型按任意表头理解
            filename = (body.get("filename") or "").strip()
            data_b64 = body.get("data") or ""
            if not data_b64:
                return self.send_json({"error": "未收到文件内容"}, 400)
            try:
                text = order_parser.extract_table_base64(filename, data_b64)
            except ValueError as e:
                return self.send_json({"error": str(e)}, 400)
            except Exception as e:
                return self.send_json({"error": f"读取表格失败：{e}"}, 500)
            return self.send_json({"ok": True, "text": text})

        m = re.fullmatch(r"/api/orders/(\d+)/track", path)
        if m and method == "PUT":
            oid = int(m.group(1))
            with get_conn() as conn:
                old = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
                if not old:
                    return self.send_json({"error": "订单不存在"}, 404)
                paid = round2(old["paid"] or 0)
                arrival = old["arrival_date"] or ""
                if "paid" in body:
                    raw_paid = body.get("paid")
                    if raw_paid is None or str(raw_paid).strip() == "":
                        paid = 0.0
                    else:
                        p = to_num(raw_paid, None)
                        if p is None or p < 0:
                            return self.send_json({"error": "收款金额需为不小于 0 的数字"}, 400)
                        paid = round2(p)
                if "arrival_date" in body:
                    ad = (body.get("arrival_date") or "").strip()
                    if ad:
                        try:
                            datetime.strptime(ad, "%Y-%m-%d")
                        except Exception:
                            return self.send_json({"error": "到厂日期格式应为 YYYY-MM-DD"}, 400)
                    arrival = ad
                conn.execute(
                    "UPDATE orders SET paid = ?, arrival_date = ?, updated_at = ? WHERE id = ?",
                    (paid, arrival, datetime.now().isoformat(timespec="seconds"), oid),
                )
                conn.commit()
                row = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
            add_log("订单", f"订单 {row['order_no']}｜登记收款 ¥{paid:,.2f}｜到厂日期 {arrival or '未到厂'}")
            return self.send_json({"order": serialize_order(row)})

        if path == "/api/quote" and method == "POST":
            settings = get_settings()
            customer = None
            if body.get("customer_id"):
                with get_conn() as conn:
                    c = conn.execute("SELECT * FROM customers WHERE id = ?", (body["customer_id"],)).fetchone()
                    if c:
                        customer = dict(c)
            if customer is None and body.get("customer"):
                with get_conn() as conn:
                    c = conn.execute("SELECT * FROM customers WHERE name = ?", (body["customer"],)).fetchone()
                    if c:
                        customer = dict(c)
            return self.send_json({"compute": compute_order(settings, customer, body)})

        # ---- 客户 ----
        if path == "/api/customers" and method == "POST":
            name = (body.get("name") or "").strip()
            if not name:
                return self.send_json({"error": "客户名称不能为空"}, 400)
            with get_conn() as conn:
                dup = conn.execute("SELECT id FROM customers WHERE name = ?", (name,)).fetchone()
                if dup:
                    return self.send_json({"error": f"客户「{name}」已存在"}, 400)
                pid = int(to_num(body.get("profile_id"), 0) or 0)
                if pid and not conn.execute("SELECT id FROM price_profiles WHERE id = ?", (pid,)).fetchone():
                    pid = 0
                cur = conn.execute(
                    "INSERT INTO customers (name, channel, profile_id, note, created_at) VALUES (?,?,?,?,?)",
                    (name, (body.get("channel") or "国内").strip(), pid, (body.get("note") or "").strip(),
                     datetime.now().isoformat(timespec="seconds")),
                )
                cid = cur.lastrowid
                conn.commit()
                row = customer_to_api(conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone())
            add_log("客户", f"新增客户「{name}」｜渠道 {row['channel']}")
            return self.send_json({"customer": row})

        # ---- 价格方案（多个客户可共用同一套价格） ----
        if path == "/api/profiles" and method == "POST":
            name = (body.get("name") or "").strip()
            if not name:
                return self.send_json({"error": "方案名称不能为空"}, 400)
            if name == "默认价":
                return self.send_json({"error": "「默认价」为系统默认方案，请换一个名称"}, 400)
            with get_conn() as conn:
                dup = conn.execute("SELECT id FROM price_profiles WHERE name = ?", (name,)).fetchone()
                if dup:
                    return self.send_json({"error": f"价格方案「{name}」已存在"}, 400)
                overrides = {}
                src = int(to_num(body.get("copy_from"), 0) or 0)
                if src:
                    pr = conn.execute("SELECT overrides FROM price_profiles WHERE id = ?", (src,)).fetchone()
                    if pr:
                        overrides = parse_tier_overrides(pr["overrides"])
                cur = conn.execute(
                    "INSERT INTO price_profiles (name, overrides, note, created_at) VALUES (?,?,?,?)",
                    (name, json.dumps(overrides, ensure_ascii=False), (body.get("note") or "").strip(),
                     datetime.now().isoformat(timespec="seconds")),
                )
                pid = cur.lastrowid
                conn.commit()
                row = profile_to_api(conn.execute("SELECT * FROM price_profiles WHERE id = ?", (pid,)).fetchone())
            add_log("定价", f"新增价格方案「{name}」")
            return self.send_json({"profile": row})

        m = re.fullmatch(r"/api/profiles/(\d+)", path)
        if m and method == "PUT":
            pid = int(m.group(1))
            with get_conn() as conn:
                old = conn.execute("SELECT * FROM price_profiles WHERE id = ?", (pid,)).fetchone()
                if not old:
                    return self.send_json({"error": "价格方案不存在"}, 404)
                name = old["name"]
                if "name" in body:
                    name = (body.get("name") or "").strip()
                    if not name:
                        return self.send_json({"error": "方案名称不能为空"}, 400)
                    if name == "默认价":
                        return self.send_json({"error": "「默认价」为系统默认方案，请换一个名称"}, 400)
                    dup = conn.execute("SELECT id FROM price_profiles WHERE name = ? AND id <> ?", (name, pid)).fetchone()
                    if dup:
                        return self.send_json({"error": f"价格方案「{name}」已存在"}, 400)
                ov_raw = old["overrides"]
                if "prices" in body:
                    glob = normalize_tiers(get_settings().get("quote_tiers"))
                    ov_raw = json.dumps(overrides_from_prices(body.get("prices") or {}, glob), ensure_ascii=False)
                note = old["note"] if "note" not in body else (body.get("note") or "").strip()
                conn.execute("UPDATE price_profiles SET name = ?, overrides = ?, note = ? WHERE id = ?",
                             (name, ov_raw, note, pid))
                conn.commit()
                row = profile_to_api(conn.execute("SELECT * FROM price_profiles WHERE id = ?", (pid,)).fetchone())
            n = len(row["overrides"])
            add_log("定价", f"修改价格方案「{name}」" + (f"：{n} 档与默认不同" if n else "：与默认阶梯价一致"))
            return self.send_json({"profile": row})

        m = re.fullmatch(r"/api/profiles/(\d+)", path)
        if m and method == "DELETE":
            pid = int(m.group(1))
            with get_conn() as conn:
                old = conn.execute("SELECT * FROM price_profiles WHERE id = ?", (pid,)).fetchone()
                if not old:
                    return self.send_json({"error": "价格方案不存在"}, 404)
                cnt = conn.execute("SELECT COUNT(*) AS c FROM customers WHERE profile_id = ?", (pid,)).fetchone()["c"]
                conn.execute("UPDATE customers SET profile_id = 0 WHERE profile_id = ?", (pid,))
                conn.execute("DELETE FROM price_profiles WHERE id = ?", (pid,))
                conn.commit()
            add_log("定价", f"删除价格方案「{old['name']}」，{cnt} 位客户已改回默认价")
            return self.send_json({"ok": True, "moved": cnt})

        m = re.fullmatch(r"/api/customers/(\d+)/profile", path)
        if m and method == "PUT":
            cid = int(m.group(1))
            pid = int(to_num(body.get("profile_id"), 0) or 0)
            with get_conn() as conn:
                old = conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone()
                if not old:
                    return self.send_json({"error": "客户不存在"}, 404)
                pname = "默认价"
                if pid:
                    pr = conn.execute("SELECT name FROM price_profiles WHERE id = ?", (pid,)).fetchone()
                    if not pr:
                        return self.send_json({"error": "价格方案不存在"}, 404)
                    pname = pr["name"]
                conn.execute("UPDATE customers SET profile_id = ? WHERE id = ?", (pid, cid))
                conn.commit()
                row = customer_to_api(conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone())
            add_log("定价", f"客户「{row['name']}」改用价格方案「{pname}」")
            return self.send_json({"customer": row})

        # 修改客户专属阶梯价：只存与全局默认不同的档位
        m = re.fullmatch(r"/api/customers/(\d+)/tiers", path)
        if m and method == "PUT":
            cid = int(m.group(1))
            with get_conn() as conn:
                old = conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone()
            if not old:
                return self.send_json({"error": "客户不存在"}, 404)
            glob = normalize_tiers(get_settings().get("quote_tiers"))
            gmap = {tier_key(t): float(t["price"]) for t in glob}
            prices = body.get("prices") or {}
            overrides = {}
            if isinstance(prices, dict):
                for k, v in prices.items():
                    if k not in gmap:
                        continue
                    p = to_num(v, None)
                    if p is not None and p > 0 and abs(p - gmap[k]) > 1e-9:
                        overrides[k] = p
            with get_conn() as conn:
                conn.execute("UPDATE customers SET tiers_overrides = ? WHERE id = ?",
                             (json.dumps(overrides, ensure_ascii=False), cid))
                conn.commit()
                row = customer_to_api(conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone())
            if overrides:
                add_log("客户", f"修改客户「{row['name']}」专属阶梯价：{len(overrides)} 档与默认不同")
            else:
                add_log("客户", f"客户「{row['name']}」恢复默认阶梯价")
            return self.send_json({"customer": row})

        m = re.fullmatch(r"/api/customers/(\d+)", path)
        if m and method == "PUT":
            cid = int(m.group(1))
            name = (body.get("name") or "").strip()
            if not name:
                return self.send_json({"error": "客户名称不能为空"}, 400)
            with get_conn() as conn:
                old = conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone()
                if not old:
                    return self.send_json({"error": "客户不存在"}, 404)
                dup = conn.execute("SELECT id FROM customers WHERE name = ? AND id <> ?", (name, cid)).fetchone()
                if dup:
                    return self.send_json({"error": f"客户「{name}」已存在"}, 400)
                pid = int(old["profile_id"] or 0)
                if "profile_id" in body:
                    pid = int(to_num(body.get("profile_id"), 0) or 0)
                    if pid and not conn.execute("SELECT id FROM price_profiles WHERE id = ?", (pid,)).fetchone():
                        pid = 0
                conn.execute(
                    "UPDATE customers SET name=?, channel=?, profile_id=?, note=? WHERE id=?",
                    (name, (body.get("channel") or "国内").strip(), pid, (body.get("note") or "").strip(), cid),
                )
                conn.commit()
                row = customer_to_api(conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone())
            add_log("客户", f"修改客户「{name}」｜渠道 {row['channel']}")
            return self.send_json({"customer": row})

        m = re.fullmatch(r"/api/customers/(\d+)", path)
        if m and method == "DELETE":
            cid = int(m.group(1))
            with get_conn() as conn:
                old = conn.execute("SELECT * FROM customers WHERE id = ?", (cid,)).fetchone()
                if not old:
                    return self.send_json({"error": "客户不存在"}, 404)
                conn.execute("DELETE FROM customers WHERE id = ?", (cid,))
                conn.commit()
            add_log("客户", f"删除客户「{old['name']}」")
            return self.send_json({"ok": True})

        # ---- 订单 ----
        if path == "/api/orders" and method == "POST":
            order, err = create_order(body)
            if err:
                return self.send_json(err, 400)
            return self.send_json({"order": order})

        m = re.fullmatch(r"/api/orders/(\d+)", path)
        if m and method == "PUT":
            order, err = update_order(int(m.group(1)), body)
            if err:
                return self.send_json(err, 400)
            return self.send_json({"order": order})

        m = re.fullmatch(r"/api/orders/(\d+)", path)
        if m and method == "DELETE":
            oid = int(m.group(1))
            with get_conn() as conn:
                row = conn.execute("SELECT * FROM orders WHERE id = ?", (oid,)).fetchone()
                if not row:
                    return self.send_json({"error": "订单不存在"}, 404)
                conn.execute("DELETE FROM orders WHERE id = ?", (oid,))
                conn.commit()
            if row["file_path"] and os.path.exists(row["file_path"]):
                try:
                    os.remove(row["file_path"])
                except Exception:
                    pass
            add_log("删除", f"删除订单 {row['order_no']}｜{row['customer']} / {row['terminal'] or '未填终端'}｜合计 ¥{row['total']:,.2f}")
            return self.send_json({"ok": True})

        m = re.fullmatch(r"/api/orders/(\d+)/excel", path)
        if m and method == "POST":
            res, err = generate_excel_for_order(int(m.group(1)))
            if err:
                return self.send_json({"error": err}, 400)
            return self.send_json(res)

        if path == "/api/settings" and method == "PUT":
            before = get_settings()
            after = save_settings(body)
            changed = [k for k in DEFAULT_SETTINGS if before.get(k) != after.get(k)]
            add_log("配置", "修改规则配置：" + ("、".join(changed) if changed else "无变化"))
            return self.send_json({"settings": after})

        if path == "/api/open-output-dir" and method == "POST":
            root = Path(get_settings()["output_dir"])
            root.mkdir(parents=True, exist_ok=True)
            target = root
            month = str((body or {}).get("month") or "").strip()
            if month and re.fullmatch(r"\d{4}-\d{2}", month):
                target = root / month
                target.mkdir(parents=True, exist_ok=True)
            try:
                if os.name == "nt":
                    os.startfile(str(target))  # noqa
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", str(target)])
                else:
                    subprocess.Popen(["xdg-open", str(target)])
            except Exception as e:
                return self.send_json({"error": f"无法打开文件夹：{e}"}, 400)
            return self.send_json({"ok": True, "path": str(target), "root": str(root)})

        if path == "/api/output-dir/pick" and method == "POST":
            picked = pick_folder_dialog(get_settings()["output_dir"])
            if not picked:
                return self.send_json({"ok": False, "canceled": True})
            p = Path(picked).expanduser().resolve()
            p.mkdir(parents=True, exist_ok=True)
            save_settings({"output_dir": str(p)})
            add_log("配置", f"设置订单输出文件夹：{p}")
            return self.send_json({"ok": True, "path": str(p), "settings": get_settings()})

        if path == "/api/shutdown" and method == "POST":
            try:
                add_log("系统", "手动退出工作台（关闭后台服务）")
            except Exception:
                pass
            self.send_json({"ok": True, "message": "工作台已退出，可关闭页面；下次双击程序即可重新启动"})
            threading.Timer(0.8, lambda: os._exit(0)).start()
            return

        return self.send_json({"error": "接口不存在"}, 404)


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def _ping_existing(port):
    """检查该端口是否已有本工作台在运行。"""
    try:
        import urllib.request
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with opener.open(f"http://127.0.0.1:{port}/api/ping", timeout=1.2) as resp:
            raw = resp.read(200)
            return resp.status == 200 and b'"ok"' in raw
    except Exception:
        return False


def main():
    parser = argparse.ArgumentParser(description="匠艺诗接单工作台")
    default_host = os.environ.get("HOST") or ("0.0.0.0" if os.environ.get("PORT") else "127.0.0.1")
    parser.add_argument("--host", default=default_host)
    parser.add_argument("--port", type=int, default=int(os.environ.get("PORT") or 8765))
    parser.add_argument("--open", action="store_true")
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--selftest", action="store_true")
    parser.add_argument("--ocr-test", default="")
    args = parser.parse_args()

    # 无控制台（pythonw / 打包后的无窗口 exe）时，日志写入程序目录 server.log
    if sys.stdout is None or getattr(sys, "frozen", False):
        try:
            log_file = open(APP_DIR / "server.log", "a", encoding="utf-8", buffering=1)
            if sys.stdout is None:
                sys.stdout = log_file
            if sys.stderr is None:
                sys.stderr = log_file
        except Exception:
            pass

    if args.selftest:
        print("FROZEN:", FROZEN)
        print("APP_DIR:", APP_DIR)
        print("RES_DIR:", RES_DIR)
        print("WEB_DIR:", WEB_DIR, "index:", (WEB_DIR / "index.html").exists())
        print("DEFAULT_OUTPUT_DIR:", DEFAULT_OUTPUT_DIR)
        print("openpyxl ok:", bool(Workbook))
        r = order_parser.parse_text("2000*80*600*R50")
        print("parse_text:", [(x["h"], x["face_w"], x["depth"], x["r"]) for x in r["items"]])
        if args.ocr_test:
            try:
                ri = order_parser.parse_image(args.ocr_test)
                print("ocr terminal:", ri["terminal"])
                print("ocr items:", [(x["h"], x["face_w"], x["depth"], x["r"]) for x in ri["items"]])
            except Exception as e:
                print("OCR ERROR:", repr(e))
        return

    init_db()
    port = args.port
    httpd = None
    existing_url = ""
    for _ in range(20):
        try:
            httpd = Server((args.host, port), Handler)
            break
        except OSError:
            # 若该端口已有本工作台在运行：不再重复启动，直接打开页面
            if _ping_existing(port):
                existing_url = f"http://127.0.0.1:{port}/"
                break
            port += 1
    if existing_url:
        print(f"工作台已在运行：{existing_url}", flush=True)
        if not args.no_browser:
            webbrowser.open(existing_url)
        return
    if httpd is None:
        print("无法绑定端口，请检查是否已有实例在运行。")
        sys.exit(1)

    url = f"http://127.0.0.1:{port}/"
    print("=" * 58, flush=True)
    print("  匠艺诗圆弧系统 · 智能核价与下单", flush=True)
    print(f"  访问地址：{url}", flush=True)
    print(f"  订单输出：{get_settings()['output_dir']}", flush=True)
    print("  数据目录：%s" % str(DATA_DIR), flush=True)
    print("  请保持本窗口开启，关闭窗口即停止服务（按 Ctrl+C 也可停止）", flush=True)
    print("=" * 58, flush=True)
    if not args.no_browser and (args.open or FROZEN):
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
