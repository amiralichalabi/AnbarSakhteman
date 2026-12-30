# -*- coding: utf-8 -*-
import os
import json
import shutil
import secrets
import sqlite3
from datetime import datetime, date
from pathlib import Path
from typing import Optional, List, Dict, Any

from fastapi import FastAPI, HTTPException, Depends, Header, UploadFile, File, Query
from fastapi.responses import HTMLResponse, StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from excel_utils import build_workbook, parse_excel_upload, COLUMNS

import sys
if getattr(sys, "frozen", False):
    BUNDLE_DIR = Path(sys._MEIPASS)
    EXEC_DIR = Path(sys.executable).resolve().parent
else:
    BUNDLE_DIR = Path(__file__).resolve().parent
    EXEC_DIR = BUNDLE_DIR

DATA_DIR = EXEC_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)
DB_PATH = DATA_DIR / "anbar.db"
STATIC_DIR = BUNDLE_DIR / "static"

ALL_TABS = ["dashboard", "input", "output", "calendar", "contacts", "notes", "admin"]

DEFAULT_DROPDOWNS = {
    "warehouse_location": [
        "انبار مرکزی کارگاه",
        "سوله سرپوشیده ۱",
        "محوطه روباز مصالح",
        "کانکس ابزارآلات",
    ],
    "category": [
        "مصالح بنایی",
        "فولاد و میلگرد",
        "سیمان و گچ",
        "تاسیسات برقی",
        "تاسیسات مکانیکی",
        "ابزارآلات و تجهیزات",
        "رنگ و عایق",
        "چوب و قالب‌بندی",
        "ایمنی کارگاه",
        "متفرقه",
    ],
    "unit": [
        "کیسه",
        "شاخه",
        "کیلوگرم",
        "تن",
        "مترمکعب",
        "مترمربع",
        "مترطول",
        "عدد",
        "کارتن",
        "بسته",
        "لیتر",
        "بشکه",
        "سرویس",
        "جفت",
    ],
    "usage_type": [
        "ورود خرید",
        "خروج مصرفی",
        "خروج امانی",
        "برگشت به انبار",
        "ضایعات و پرت",
    ],
    "usage_location": [
        "فونداسیون",
        "اسکلت و ستون",
        "طبقه همکف",
        "طبقه اول",
        "طبقه دوم",
        "طبقه سوم",
        "بام و پشت‌بام",
        "نما",
        "محوطه‌سازی",
        "تاسیسات مرکزی",
    ],
    "note_category": [
        "فوری",
        "خرید و تدارکات",
        "پیگیری پیمانکار",
        "فنی و اجرایی",
        "شخصی",
    ],
}

# Pure-Python Gregorian -> Jalali (Zero external date dependencies)
def gregorian_to_jalali(gy: int, gm: int, gd: int) -> str:
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = 355666 + (365 * gy) + ((gy2 + 3) // 4) - ((gy2 + 99) // 100) + ((gy2 + 399) // 400) + gd + g_d_m[gm - 1]
    jy = -1595 + (33 * (days // 12053))
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365
    if days < 186:
        jm = 1 + (days // 31)
        jd = 1 + (days % 31)
    else:
        jm = 7 + ((days - 186) // 30)
        jd = 1 + ((days - 186) % 30)
    return f"{jy:04d}/{jm:02d}/{jd:02d}"


def today_jalali() -> str:
    t = date.today()
    return gregorian_to_jalali(t.year, t.month, t.day)


def now_jalali_str() -> str:
    now = datetime.now()
    return f"{gregorian_to_jalali(now.year, now.month, now.day)} - {now.strftime('%H:%M:%S')}"


# In-memory sessions (simple & fast for local app)
SESSIONS: Dict[str, int] = {}


def get_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db()
    cur = conn.cursor()

    cur.executescript("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        full_name TEXT NOT NULL,
        role_title TEXT DEFAULT 'انباردار',
        is_admin INTEGER DEFAULT 0,
        is_active INTEGER DEFAULT 1,
        allowed_tabs TEXT NOT NULL,
        can_create INTEGER DEFAULT 1,
        can_edit INTEGER DEFAULT 0,
        can_delete INTEGER DEFAULT 0,
        can_export INTEGER DEFAULT 1,
        can_manage_lists INTEGER DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS dropdown_options (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        list_key TEXT NOT NULL,
        value TEXT NOT NULL,
        sort_order INTEGER DEFAULT 0,
        UNIQUE(list_key, value)
    );

    CREATE TABLE IF NOT EXISTS transactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        doc_code TEXT UNIQUE NOT NULL,
        item_name TEXT NOT NULL,
        category TEXT DEFAULT '',
        quantity REAL NOT NULL,
        unit TEXT DEFAULT '',
        usage_type TEXT DEFAULT '',
        direction TEXT NOT NULL DEFAULT 'in',
        deliverer TEXT DEFAULT '',
        entry_date TEXT DEFAULT '',
        receiver TEXT DEFAULT '',
        warehouse_location TEXT DEFAULT '',
        exit_date TEXT DEFAULT '',
        consumer TEXT DEFAULT '',
        usage_location TEXT DEFAULT '',
        supplier TEXT DEFAULT '',
        description TEXT DEFAULT '',
        due_return_date TEXT DEFAULT '',
        is_returned INTEGER DEFAULT 0,
        is_deleted INTEGER DEFAULT 0,
        delete_reason TEXT DEFAULT '',
        created_by TEXT DEFAULT '',
        created_at TEXT DEFAULT '',
        updated_at TEXT DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS stock_thresholds (
        item_name TEXT PRIMARY KEY,
        min_stock REAL NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS calendar_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT NOT NULL,
        event_date TEXT NOT NULL,
        event_type TEXT DEFAULT 'عمومی',
        description TEXT DEFAULT '',
        created_by TEXT DEFAULT '',
        created_at TEXT DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS contacts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        full_name TEXT NOT NULL,
        role_type TEXT NOT NULL,
        company_or_team TEXT DEFAULT '',
        phone TEXT DEFAULT '',
        specialty TEXT DEFAULT '',
        notes TEXT DEFAULT '',
        created_at TEXT DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS notes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT NOT NULL,
        category TEXT DEFAULT 'شخصی',
        content TEXT DEFAULT '',
        is_pinned INTEGER DEFAULT 0,
        created_by TEXT DEFAULT '',
        created_at TEXT DEFAULT ''
    );

    CREATE TABLE IF NOT EXISTS audit_logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT NOT NULL,
        action TEXT NOT NULL,
        entity TEXT NOT NULL,
        entity_id TEXT DEFAULT '',
        details TEXT DEFAULT '',
        created_at TEXT NOT NULL
    );
    """)

    # Seed default admin user (simple credentials per user request)
    cur.execute("SELECT COUNT(*) FROM users")
    if cur.fetchone()[0] == 0:
        cur.execute("""
            INSERT INTO users (username, password, full_name, role_title, is_admin, is_active,
                               allowed_tabs, can_create, can_edit, can_delete, can_export, can_manage_lists)
            VALUES (?, ?, ?, ?, 1, 1, ?, 1, 1, 1, 1, 1)
        """, ("admin", "1234", "مدیر سیستم", "ادمین کل", json.dumps(ALL_TABS)))

        # Seed a sample regular worker account so admin can immediately test tab restrictions
        cur.execute("""
            INSERT INTO users (username, password, full_name, role_title, is_admin, is_active,
                               allowed_tabs, can_create, can_edit, can_delete, can_export, can_manage_lists)
            VALUES (?, ?, ?, ?, 0, 1, ?, 1, 0, 0, 1, 0)
        """, ("anbar", "1234", "انباردار کارگاه", "انباردار", json.dumps(["dashboard", "input", "output", "calendar", "notes"])))

    # Seed dropdown lists
    for list_key, values in DEFAULT_DROPDOWNS.items():
        for idx, val in enumerate(values):
            cur.execute(
                "INSERT OR IGNORE INTO dropdown_options (list_key, value, sort_order) VALUES (?, ?, ?)",
                (list_key, val, idx),
            )

    conn.commit()
    conn.close()


def log_audit(conn: sqlite3.Connection, username: str, action: str, entity: str, entity_id: str = "", details: str = ""):
    conn.execute(
        "INSERT INTO audit_logs (username, action, entity, entity_id, details, created_at) VALUES (?, ?, ?, ?, ?, ?)",
        (username, action, entity, str(entity_id), details, now_jalali_str()),
    )


def get_dropdown_map(conn: sqlite3.Connection) -> Dict[str, List[str]]:
    rows = conn.execute("SELECT list_key, value FROM dropdown_options ORDER BY sort_order, id").fetchall()
    res: Dict[str, List[str]] = {k: [] for k in DEFAULT_DROPDOWNS.keys()}
    for r in rows:
        res.setdefault(r["list_key"], []).append(r["value"])
    return res


def serialize_user(row: sqlite3.Row) -> Dict[str, Any]:
    return {
        "id": row["id"],
        "username": row["username"],
        "password": row["password"],
        "full_name": row["full_name"],
        "role_title": row["role_title"],
        "is_admin": bool(row["is_admin"]),
        "is_active": bool(row["is_active"]),
        "allowed_tabs": json.loads(row["allowed_tabs"] or "[]"),
        "can_create": bool(row["can_create"]),
        "can_edit": bool(row["can_edit"]),
        "can_delete": bool(row["can_delete"]),
        "can_export": bool(row["can_export"]),
        "can_manage_lists": bool(row["can_manage_lists"]),
    }


def get_current_user(x_auth_token: Optional[str] = Header(default=None)) -> Dict[str, Any]:
    if not x_auth_token or x_auth_token not in SESSIONS:
        raise HTTPException(status_code=401, detail="نشست شما منقضی شده است. لطفاً مجدداً وارد شوید.")
    uid = SESSIONS[x_auth_token]
    conn = get_db()
    row = conn.execute("SELECT * FROM users WHERE id = ? AND is_active = 1", (uid,)).fetchone()
    conn.close()
    if not row:
        raise HTTPException(status_code=401, detail="کاربر غیرفعال است.")
    return serialize_user(row)


def require_tab(tab_name: str):
    def checker(user: Dict[str, Any] = Depends(get_current_user)):
        if not user["is_admin"] and tab_name not in user["allowed_tabs"]:
            raise HTTPException(status_code=403, detail="شما مجوز دسترسی به این بخش را ندارید.")
        return user
    return checker


def generate_doc_code(conn: sqlite3.Connection, direction: str) -> str:
    prefix = "IN" if direction == "in" else "OUT"
    cnt = conn.execute("SELECT COALESCE(MAX(id), 0) + 1 FROM transactions").fetchone()[0]
    return f"{prefix}-{cnt:05d}"


# --- Pydantic Schemas ---
class LoginReq(BaseModel):
    username: str
    password: str


class TransactionIn(BaseModel):
    item_name: str
    category: str = ""
    quantity: float
    unit: str = ""
    usage_type: str = ""
    direction: str = "in"
    deliverer: str = ""
    entry_date: str = ""
    receiver: str = ""
    warehouse_location: str = ""
    exit_date: str = ""
    consumer: str = ""
    usage_location: str = ""
    supplier: str = ""
    description: str = ""
    due_return_date: str = ""


class DeleteReq(BaseModel):
    reason: str = "ابطال توسط کاربر"


class ThresholdReq(BaseModel):
    item_name: str
    min_stock: float


class EventIn(BaseModel):
    title: str
    event_date: str
    event_type: str = "عمومی"
    description: str = ""


class ContactIn(BaseModel):
    full_name: str
    role_type: str
    company_or_team: str = ""
    phone: str = ""
    specialty: str = ""
    notes: str = ""


class NoteIn(BaseModel):
    title: str
    category: str = "شخصی"
    content: str = ""
    is_pinned: bool = False


class UserUpsert(BaseModel):
    username: str
    password: str
    full_name: str
    role_title: str = "کاربر"
    is_admin: bool = False
    is_active: bool = True
    allowed_tabs: List[str] = ["dashboard", "input", "output"]
    can_create: bool = True
    can_edit: bool = False
    can_delete: bool = False
    can_export: bool = True
    can_manage_lists: bool = False


class DropdownAddReq(BaseModel):
    list_key: str
    value: str


class ExcelCommitReq(BaseModel):
    rows: List[Dict[str, Any]]


# --- App Init ---
init_db()
app = FastAPI(title="سامانه هوشمند انبارداری صنعت ساختمان", version="1.0.0")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.get("/", response_class=HTMLResponse)
def serve_index():
    return (STATIC_DIR / "index.html").read_text(encoding="utf-8")


# --- Auth Endpoints ---
@app.post("/api/login")
def login(req: LoginReq):
    conn = get_db()
    row = conn.execute(
        "SELECT * FROM users WHERE username = ? AND password = ? AND is_active = 1",
        (req.username.strip(), req.password),
    ).fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=401, detail="نام کاربری یا رمز عبور اشتباه است.")
    token = secrets.token_hex(24)
    SESSIONS[token] = row["id"]
    log_audit(conn, row["username"], "ورود به سیستم", "auth", str(row["id"]), "ورود موفق")
    conn.commit()
    user_data = serialize_user(row)
    user_data.pop("password", None)
    conn.close()
    return {"token": token, "user": user_data, "today_jalali": today_jalali()}


@app.post("/api/logout")
def logout(x_auth_token: Optional[str] = Header(default=None)):
    if x_auth_token in SESSIONS:
        del SESSIONS[x_auth_token]
    return {"ok": True}


@app.get("/api/me")
def me(user: Dict[str, Any] = Depends(get_current_user)):
    safe_user = dict(user)
    safe_user.pop("password", None)
    return {"user": safe_user, "today_jalali": today_jalali()}


# --- Dropdown Lists ---
@app.get("/api/dropdowns")
def get_dropdowns(user: Dict[str, Any] = Depends(get_current_user)):
    conn = get_db()
    data = get_dropdown_map(conn)
    conn.close()
    return data


@app.post("/api/dropdowns")
def add_dropdown(req: DropdownAddReq, user: Dict[str, Any] = Depends(get_current_user)):
    if not (user["is_admin"] or user["can_manage_lists"]):
        raise HTTPException(status_code=403, detail="شما مجوز ویرایش لیست‌های کشویی را ندارید.")
    val = req.value.strip()
    if not val:
        raise HTTPException(status_code=400, detail="مقدار نمی‌تواند خالی باشد.")
    conn = get_db()
    try:
        conn.execute(
            "INSERT INTO dropdown_options (list_key, value) VALUES (?, ?)",
            (req.list_key, val),
        )
        log_audit(conn, user["username"], "افزودن به لیست", "dropdown", req.list_key, val)
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        raise HTTPException(status_code=400, detail="این مورد قبلاً در لیست وجود دارد.")
    data = get_dropdown_map(conn)
    conn.close()
    return data


@app.delete("/api/dropdowns")
def delete_dropdown(list_key: str, value: str, user: Dict[str, Any] = Depends(get_current_user)):
    if not (user["is_admin"] or user["can_manage_lists"]):
        raise HTTPException(status_code=403, detail="شما مجوز حذف از لیست‌ها را ندارید.")
    conn = get_db()
    conn.execute("DELETE FROM dropdown_options WHERE list_key = ? AND value = ?", (list_key, value))
    log_audit(conn, user["username"], "حذف از لیست", "dropdown", list_key, value)
    conn.commit()
    data = get_dropdown_map(conn)
    conn.close()
    return data


# --- Dashboard KPI & Analytics ---
@app.get("/api/dashboard")
def get_dashboard(user: Dict[str, Any] = Depends(require_tab("dashboard"))):
    conn = get_db()
    today = today_jalali()

    txs = conn.execute("SELECT * FROM transactions WHERE is_deleted = 0").fetchall()
    thresholds = {
        r["item_name"]: r["min_stock"]
        for r in conn.execute("SELECT item_name, min_stock FROM stock_thresholds").fetchall()
    }

    stock_map: Dict[str, Dict[str, Any]] = {}
    cat_out: Dict[str, float] = {}
    item_out: Dict[str, float] = {}
    wh_count: Dict[str, int] = {}
    today_in = 0
    today_out = 0
    unreturned_loans = []

    for t in txs:
        item = t["item_name"]
        unit = t["unit"] or "واحد"
        qty = float(t["quantity"])
        key = f"{item}||{unit}"
        if key not in stock_map:
            stock_map[key] = {
                "item_name": item,
                "category": t["category"],
                "unit": unit,
                "total_in": 0.0,
                "total_out": 0.0,
                "balance": 0.0,
                "min_stock": thresholds.get(item, 0.0),
            }
        if t["direction"] == "in":
            stock_map[key]["total_in"] += qty
            stock_map[key]["balance"] += qty
            if t["entry_date"] == today:
                today_in += 1
        else:
            stock_map[key]["total_out"] += qty
            stock_map[key]["balance"] -= qty
            if t["exit_date"] == today:
                today_out += 1
            cat = t["category"] or "سایر"
            cat_out[cat] = cat_out.get(cat, 0.0) + qty
            item_out[item] = item_out.get(item, 0.0) + qty

        wh = t["warehouse_location"] or "نامشخص"
        wh_count[wh] = wh_count.get(wh, 0) + 1

        if t["usage_type"] == "خروج امانی" and not t["is_returned"]:
            unreturned_loans.append({
                "id": t["id"],
                "doc_code": t["doc_code"],
                "item_name": t["item_name"],
                "quantity": t["quantity"],
                "unit": t["unit"],
                "consumer": t["consumer"] or t["receiver"],
                "exit_date": t["exit_date"],
                "due_return_date": t["due_return_date"],
            })

    low_stock_alerts = [
        s for s in stock_map.values()
        if (s["min_stock"] > 0 and s["balance"] <= s["min_stock"]) or s["balance"] < 0
    ]

    top_consumed = sorted(
        [{"label": k, "value": round(v, 2)} for k, v in item_out.items()],
        key=lambda x: x["value"],
        reverse=True,
    )[:7]

    by_category = sorted(
        [{"label": k, "value": round(v, 2)} for k, v in cat_out.items()],
        key=lambda x: x["value"],
        reverse=True,
    )[:7]

    total_in_docs = sum(1 for t in txs if t["direction"] == "in")
    total_out_docs = sum(1 for t in txs if t["direction"] == "out")

    conn.close()
    return {
        "kpis": {
            "total_transactions": len(txs),
            "unique_items": len(stock_map),
            "low_stock_count": len(low_stock_alerts),
            "unreturned_loans_count": len(unreturned_loans),
            "today_in": today_in,
            "today_out": today_out,
            "total_in_docs": total_in_docs,
            "total_out_docs": total_out_docs,
        },
        "low_stock_alerts": low_stock_alerts[:10],
        "unreturned_loans": unreturned_loans[:10],
        "top_consumed": top_consumed,
        "by_category": by_category,
        "by_warehouse": [{"label": k, "value": v} for k, v in wh_count.items()],
    }


# --- Transactions (Input & Output) ---
def query_transactions(
    conn: sqlite3.Connection,
    search: str = "",
    category: str = "",
    warehouse: str = "",
    usage_type: str = "",
    direction: str = "",
    date_from: str = "",
    date_to: str = "",
    include_deleted: bool = False,
) -> List[Dict[str, Any]]:
    sql = "SELECT * FROM transactions WHERE 1=1"
    params: List[Any] = []
    if not include_deleted:
        sql += " AND is_deleted = 0"
    if search:
        like = f"%{search.strip()}%"
        sql += """ AND (item_name LIKE ? OR deliverer LIKE ? OR receiver LIKE ?
                        OR consumer LIKE ? OR supplier LIKE ? OR description LIKE ? OR doc_code LIKE ?)"""
        params.extend([like] * 7)
    if category:
        sql += " AND category = ?"
        params.append(category)
    if warehouse:
        sql += " AND warehouse_location = ?"
        params.append(warehouse)
    if usage_type:
        sql += " AND usage_type = ?"
        params.append(usage_type)
    if direction:
        sql += " AND direction = ?"
        params.append(direction)
    if date_from:
        sql += " AND ((entry_date != '' AND entry_date >= ?) OR (exit_date != '' AND exit_date >= ?))"
        params.extend([date_from, date_from])
    if date_to:
        sql += " AND ((entry_date != '' AND entry_date <= ?) OR (exit_date != '' AND exit_date <= ?))"
        params.extend([date_to, date_to])

    sql += " ORDER BY id DESC"
    rows = conn.execute(sql, params).fetchall()
    result = []
    for idx, r in enumerate(rows, start=1):
        d = dict(r)
        d["row_no"] = idx
        result.append(d)
    return result


@app.get("/api/transactions")
def list_transactions(
    search: str = "",
    category: str = "",
    warehouse: str = "",
    usage_type: str = "",
    direction: str = "",
    date_from: str = "",
    date_to: str = "",
    include_deleted: bool = False,
    user: Dict[str, Any] = Depends(require_tab("output")),
):
    conn = get_db()
    rows = query_transactions(conn, search, category, warehouse, usage_type, direction, date_from, date_to, include_deleted)
    conn.close()
    return {"items": rows, "count": len(rows)}


@app.get("/api/stock")
def get_stock_summary(user: Dict[str, Any] = Depends(require_tab("output"))):
    conn = get_db()
    txs = conn.execute("SELECT * FROM transactions WHERE is_deleted = 0").fetchall()
    thresholds = {
        r["item_name"]: r["min_stock"]
        for r in conn.execute("SELECT item_name, min_stock FROM stock_thresholds").fetchall()
    }
    stock_map: Dict[str, Dict[str, Any]] = {}
    for t in txs:
        item = t["item_name"]
        unit = t["unit"] or "-"
        key = f"{item}||{unit}"
        if key not in stock_map:
            stock_map[key] = {
                "item_name": item,
                "category": t["category"],
                "unit": unit,
                "warehouse_location": t["warehouse_location"],
                "total_in": 0.0,
                "total_out": 0.0,
                "balance": 0.0,
                "min_stock": thresholds.get(item, 0.0),
            }
        if t["direction"] == "in":
            stock_map[key]["total_in"] += float(t["quantity"])
            stock_map[key]["balance"] += float(t["quantity"])
        else:
            stock_map[key]["total_out"] += float(t["quantity"])
            stock_map[key]["balance"] -= float(t["quantity"])
    conn.close()
    items = sorted(stock_map.values(), key=lambda x: x["item_name"])
    return {"items": items}


@app.post("/api/stock/threshold")
def set_threshold(req: ThresholdReq, user: Dict[str, Any] = Depends(require_tab("output"))):
    conn = get_db()
    conn.execute(
        "INSERT OR REPLACE INTO stock_thresholds (item_name, min_stock) VALUES (?, ?)",
        (req.item_name.strip(), max(0.0, req.min_stock)),
    )
    log_audit(conn, user["username"], "تنظیم نقطه سفارش", "stock", req.item_name, f"حداقل موجودی: {req.min_stock}")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/transactions")
def create_transaction(req: TransactionIn, user: Dict[str, Any] = Depends(require_tab("input"))):
    if not (user["is_admin"] or user["can_create"]):
        raise HTTPException(status_code=403, detail="شما مجوز ثبت سند ندارید.")
    if not req.item_name.strip():
        raise HTTPException(status_code=400, detail="نام کالا الزامی است.")
    if req.quantity <= 0:
        raise HTTPException(status_code=400, detail="مقدار باید بزرگ‌تر از صفر باشد.")
    if not req.entry_date and not req.exit_date:
        raise HTTPException(status_code=400, detail="تاریخ ورود یا تاریخ خروج باید مشخص شود.")

    conn = get_db()
    doc_code = generate_doc_code(conn, req.direction)
    now_str = now_jalali_str()
    cur = conn.execute("""
        INSERT INTO transactions (
            doc_code, item_name, category, quantity, unit, usage_type, direction,
            deliverer, entry_date, receiver, warehouse_location, exit_date,
            consumer, usage_location, supplier, description, due_return_date,
            created_by, created_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        doc_code, req.item_name.strip(), req.category, req.quantity, req.unit, req.usage_type, req.direction,
        req.deliverer.strip(), req.entry_date.strip(), req.receiver.strip(), req.warehouse_location,
        req.exit_date.strip(), req.consumer.strip(), req.usage_location, req.supplier.strip(),
        req.description.strip(), req.due_return_date.strip(), user["username"], now_str, now_str,
    ))
    tx_id = cur.lastrowid
    log_audit(conn, user["username"], "ثبت تراکنش", "transaction", doc_code, f"{req.item_name} ({req.quantity} {req.unit})")
    conn.commit()
    conn.close()
    return {"ok": True, "id": tx_id, "doc_code": doc_code}


@app.put("/api/transactions/{tx_id}")
def update_transaction(tx_id: int, req: TransactionIn, user: Dict[str, Any] = Depends(require_tab("output"))):
    if not (user["is_admin"] or user["can_edit"]):
        raise HTTPException(status_code=403, detail="شما مجوز ویرایش اسناد را ندارید.")
    conn = get_db()
    row = conn.execute("SELECT doc_code FROM transactions WHERE id = ?", (tx_id,)).fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="سند یافت نشد.")
    conn.execute("""
        UPDATE transactions SET
            item_name=?, category=?, quantity=?, unit=?, usage_type=?, direction=?,
            deliverer=?, entry_date=?, receiver=?, warehouse_location=?, exit_date=?,
            consumer=?, usage_location=?, supplier=?, description=?, due_return_date=?, updated_at=?
        WHERE id=?
    """, (
        req.item_name.strip(), req.category, req.quantity, req.unit, req.usage_type, req.direction,
        req.deliverer.strip(), req.entry_date.strip(), req.receiver.strip(), req.warehouse_location,
        req.exit_date.strip(), req.consumer.strip(), req.usage_location, req.supplier.strip(),
        req.description.strip(), req.due_return_date.strip(), now_jalali_str(), tx_id,
    ))
    log_audit(conn, user["username"], "ویرایش تراکنش", "transaction", row["doc_code"], f"{req.item_name} ({req.quantity} {req.unit})")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/transactions/{tx_id}/mark-returned")
def mark_loan_returned(tx_id: int, user: Dict[str, Any] = Depends(get_current_user)):
    conn = get_db()
    row = conn.execute("SELECT doc_code, item_name FROM transactions WHERE id = ?", (tx_id,)).fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="سند یافت نشد.")
    conn.execute("UPDATE transactions SET is_returned = 1, updated_at = ? WHERE id = ?", (now_jalali_str(), tx_id))
    log_audit(conn, user["username"], "ثبت عودت امانی", "transaction", row["doc_code"], row["item_name"])
    conn.commit()
    conn.close()
    return {"ok": True}


@app.post("/api/transactions/{tx_id}/void")
def void_transaction(tx_id: int, req: DeleteReq, user: Dict[str, Any] = Depends(require_tab("output"))):
    if not (user["is_admin"] or user["can_delete"]):
        raise HTTPException(status_code=403, detail="شما مجوز ابطال اسناد را ندارید.")
    conn = get_db()
    row = conn.execute("SELECT doc_code, item_name FROM transactions WHERE id = ?", (tx_id,)).fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="سند یافت نشد.")
    conn.execute(
        "UPDATE transactions SET is_deleted = 1, delete_reason = ?, updated_at = ? WHERE id = ?",
        (req.reason.strip() or "ابطال توسط کاربر", now_jalali_str(), tx_id),
    )
    log_audit(conn, user["username"], "ابطال (حذف نرم)", "transaction", row["doc_code"], f"{row['item_name']} | علت: {req.reason}")
    conn.commit()
    conn.close()
    return {"ok": True}


# --- Excel Template, Preview Import, Commit & Filtered Export ---
@app.get("/api/excel/template")
def download_excel_template(user: Dict[str, Any] = Depends(get_current_user)):
    conn = get_db()
    dropdowns = get_dropdown_map(conn)
    conn.close()
    # Provide 2 clean sample rows so even non-technical users instantly understand Green Entry vs Orange Exit
    sample_rows = [
        {
            "row_no": 1,
            "item_name": "سیمان پرتلند تیپ ۲ (نمونه ورود)",
            "category": "سیمان و گچ",
            "quantity": 500,
            "unit": "کیسه",
            "usage_type": "ورود خرید",
            "deliverer": "راننده باربری احمدی",
            "entry_date": today_jalali(),
            "receiver": "مسئول انبار",
            "warehouse_location": (dropdowns.get("warehouse_location") or ["انبار مرکزی کارگاه"])[0],
            "exit_date": "",
            "consumer": "",
            "usage_location": "",
            "supplier": "کارخانه سیمان تهران",
            "description": "فاکتور شماره ۱۰۴۵ - پلاک ۱۲ب۳۴۵",
        },
        {
            "row_no": 2,
            "item_name": "سیمان پرتلند تیپ ۲ (نمونه خروج)",
            "category": "سیمان و گچ",
            "quantity": 80,
            "unit": "کیسه",
            "usage_type": "خروج مصرفی",
            "deliverer": "مسئول انبار",
            "entry_date": "",
            "receiver": "استادکار حسینی",
            "warehouse_location": (dropdowns.get("warehouse_location") or ["انبار مرکزی کارگاه"])[0],
            "exit_date": today_jalali(),
            "consumer": "اکیپ سفت‌کاری",
            "usage_location": "طبقه اول",
            "supplier": "",
            "description": "مصرف دیوارچینی ضلع شمالی",
        },
    ]
    data = build_workbook(sample_rows, dropdowns)
    return StreamingResponse(
        iter([data]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="Anbar_Standard_Template.xlsx"'},
    )


@app.post("/api/excel/preview")
async def preview_excel(file: UploadFile = File(...), user: Dict[str, Any] = Depends(require_tab("input"))):
    if not (user["is_admin"] or user["can_create"]):
        raise HTTPException(status_code=403, detail="شما مجوز ورود اطلاعات اکسل را ندارید.")
    content = await file.read()
    if len(content) > 10 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="حجم فایل بیش از ۱۰ مگابایت است.")
    valid_rows, errors = parse_excel_upload(content)
    return {"valid_rows": valid_rows, "errors": errors}


@app.post("/api/excel/commit")
def commit_excel(req: ExcelCommitReq, user: Dict[str, Any] = Depends(require_tab("input"))):
    if not (user["is_admin"] or user["can_create"]):
        raise HTTPException(status_code=403, detail="شما مجوز ثبت گروهی را ندارید.")
    conn = get_db()
    inserted = 0
    now_str = now_jalali_str()
    for r in req.rows:
        direction = r.get("direction", "in")
        doc_code = generate_doc_code(conn, direction)
        conn.execute("""
            INSERT INTO transactions (
                doc_code, item_name, category, quantity, unit, usage_type, direction,
                deliverer, entry_date, receiver, warehouse_location, exit_date,
                consumer, usage_location, supplier, description,
                created_by, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            doc_code, r.get("item_name", "").strip(), r.get("category", ""), float(r.get("quantity", 0)),
            r.get("unit", ""), r.get("usage_type", ""), direction,
            r.get("deliverer", ""), r.get("entry_date", ""), r.get("receiver", ""),
            r.get("warehouse_location", ""), r.get("exit_date", ""), r.get("consumer", ""),
            r.get("usage_location", ""), r.get("supplier", ""), r.get("description", ""),
            user["username"], now_str, now_str,
        ))
        inserted += 1
    log_audit(conn, user["username"], "ورود گروهی اکسل", "excel", str(inserted), f"ثبت {inserted} ردیف از فایل اکسل")
    conn.commit()
    conn.close()
    return {"ok": True, "inserted": inserted}


@app.get("/api/excel/export")
def export_excel(
    search: str = "",
    category: str = "",
    warehouse: str = "",
    usage_type: str = "",
    direction: str = "",
    date_from: str = "",
    date_to: str = "",
    user: Dict[str, Any] = Depends(require_tab("output")),
):
    if not (user["is_admin"] or user["can_export"]):
        raise HTTPException(status_code=403, detail="شما مجوز دریافت خروجی اکسل را ندارید.")
    conn = get_db()
    rows = query_transactions(conn, search, category, warehouse, usage_type, direction, date_from, date_to, False)
    dropdowns = get_dropdown_map(conn)
    log_audit(conn, user["username"], "خروجی اکسل", "excel", str(len(rows)), f"تعداد ردیف: {len(rows)}")
    conn.commit()
    conn.close()
    data = build_workbook(rows, dropdowns, include_validation_rows=len(rows) + 50)
    return StreamingResponse(
        iter([data]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="Anbar_Export.xlsx"'},
    )


# --- Calendar Events (Merged with Transactions & Loan Due Dates) ---
@app.get("/api/calendar")
def get_calendar_items(month_prefix: str = "", user: Dict[str, Any] = Depends(require_tab("calendar"))):
    conn = get_db()
    events = [dict(r) for r in conn.execute("SELECT * FROM calendar_events ORDER BY event_date DESC, id DESC").fetchall()]
    txs = conn.execute("SELECT id, doc_code, item_name, quantity, unit, direction, entry_date, exit_date, usage_type, due_return_date, is_returned FROM transactions WHERE is_deleted = 0").fetchall()
    conn.close()

    tx_markers = []
    for t in txs:
        if t["entry_date"]:
            tx_markers.append({
                "date": t["entry_date"], "kind": "in",
                "title": f"ورود: {t['item_name']} ({t['quantity']} {t['unit']})",
                "doc_code": t["doc_code"],
            })
        if t["exit_date"]:
            tx_markers.append({
                "date": t["exit_date"], "kind": "out",
                "title": f"خروج: {t['item_name']} ({t['quantity']} {t['unit']})",
                "doc_code": t["doc_code"],
            })
        if t["usage_type"] == "خروج امانی" and t["due_return_date"] and not t["is_returned"]:
            tx_markers.append({
                "date": t["due_return_date"], "kind": "loan_due",
                "title": f"سررسید برگشت امانی: {t['item_name']}",
                "doc_code": t["doc_code"],
            })

    if month_prefix:
        events = [e for e in events if e["event_date"].startswith(month_prefix)]
        tx_markers = [m for m in tx_markers if m["date"].startswith(month_prefix)]

    return {"events": events, "tx_markers": tx_markers}


@app.post("/api/calendar")
def add_calendar_event(req: EventIn, user: Dict[str, Any] = Depends(require_tab("calendar"))):
    conn = get_db()
    cur = conn.execute(
        "INSERT INTO calendar_events (title, event_date, event_type, description, created_by, created_at) VALUES (?, ?, ?, ?, ?, ?)",
        (req.title.strip(), req.event_date.strip(), req.event_type, req.description.strip(), user["username"], now_jalali_str()),
    )
    log_audit(conn, user["username"], "ثبت رویداد تقویم", "calendar", str(cur.lastrowid), req.title)
    conn.commit()
    conn.close()
    return {"ok": True, "id": cur.lastrowid}


@app.delete("/api/calendar/{ev_id}")
def delete_calendar_event(ev_id: int, user: Dict[str, Any] = Depends(require_tab("calendar"))):
    conn = get_db()
    conn.execute("DELETE FROM calendar_events WHERE id = ?", (ev_id,))
    log_audit(conn, user["username"], "حذف رویداد تقویم", "calendar", str(ev_id), "")
    conn.commit()
    conn.close()
    return {"ok": True}


# --- Contacts (People & Teams - Standalone Directory) ---
@app.get("/api/contacts")
def list_contacts(search: str = "", role_type: str = "", user: Dict[str, Any] = Depends(require_tab("contacts"))):
    conn = get_db()
    sql = "SELECT * FROM contacts WHERE 1=1"
    params: List[Any] = []
    if search:
        like = f"%{search.strip()}%"
        sql += " AND (full_name LIKE ? OR company_or_team LIKE ? OR phone LIKE ? OR specialty LIKE ?)"
        params.extend([like] * 4)
    if role_type:
        sql += " AND role_type = ?"
        params.append(role_type)
    sql += " ORDER BY id DESC"
    rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
    conn.close()
    return {"items": rows}


@app.post("/api/contacts")
def add_contact(req: ContactIn, user: Dict[str, Any] = Depends(require_tab("contacts"))):
    conn = get_db()
    cur = conn.execute(
        "INSERT INTO contacts (full_name, role_type, company_or_team, phone, specialty, notes, created_at) VALUES (?, ?, ?, ?, ?, ?, ?)",
        (req.full_name.strip(), req.role_type, req.company_or_team.strip(), req.phone.strip(), req.specialty.strip(), req.notes.strip(), now_jalali_str()),
    )
    log_audit(conn, user["username"], "افزودن مخاطب", "contacts", str(cur.lastrowid), req.full_name)
    conn.commit()
    conn.close()
    return {"ok": True, "id": cur.lastrowid}


@app.put("/api/contacts/{cid}")
def update_contact(cid: int, req: ContactIn, user: Dict[str, Any] = Depends(require_tab("contacts"))):
    conn = get_db()
    conn.execute(
        "UPDATE contacts SET full_name=?, role_type=?, company_or_team=?, phone=?, specialty=?, notes=? WHERE id=?",
        (req.full_name.strip(), req.role_type, req.company_or_team.strip(), req.phone.strip(), req.specialty.strip(), req.notes.strip(), cid),
    )
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/contacts/{cid}")
def delete_contact(cid: int, user: Dict[str, Any] = Depends(require_tab("contacts"))):
    conn = get_db()
    conn.execute("DELETE FROM contacts WHERE id = ?", (cid,))
    log_audit(conn, user["username"], "حذف مخاطب", "contacts", str(cid), "")
    conn.commit()
    conn.close()
    return {"ok": True}


# --- Notes ---
@app.get("/api/notes")
def list_notes(category: str = "", search: str = "", user: Dict[str, Any] = Depends(require_tab("notes"))):
    conn = get_db()
    sql = "SELECT * FROM notes WHERE 1=1"
    params: List[Any] = []
    if category:
        sql += " AND category = ?"
        params.append(category)
    if search:
        like = f"%{search.strip()}%"
        sql += " AND (title LIKE ? OR content LIKE ?)"
        params.extend([like, like])
    sql += " ORDER BY is_pinned DESC, id DESC"
    rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
    conn.close()
    return {"items": rows}


@app.post("/api/notes")
def add_note(req: NoteIn, user: Dict[str, Any] = Depends(require_tab("notes"))):
    conn = get_db()
    cur = conn.execute(
        "INSERT INTO notes (title, category, content, is_pinned, created_by, created_at) VALUES (?, ?, ?, ?, ?, ?)",
        (req.title.strip(), req.category, req.content.strip(), int(req.is_pinned), user["username"], now_jalali_str()),
    )
    conn.commit()
    conn.close()
    return {"ok": True, "id": cur.lastrowid}


@app.put("/api/notes/{nid}")
def update_note(nid: int, req: NoteIn, user: Dict[str, Any] = Depends(require_tab("notes"))):
    conn = get_db()
    conn.execute(
        "UPDATE notes SET title=?, category=?, content=?, is_pinned=? WHERE id=?",
        (req.title.strip(), req.category, req.content.strip(), int(req.is_pinned), nid),
    )
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/notes/{nid}")
def delete_note(nid: int, user: Dict[str, Any] = Depends(require_tab("notes"))):
    conn = get_db()
    conn.execute("DELETE FROM notes WHERE id = ?", (nid,))
    conn.commit()
    conn.close()
    return {"ok": True}


# --- Admin Panel: Users, Tab Visibility, Audit Log, Backup/Restore ---
@app.get("/api/admin/users")
def admin_list_users(user: Dict[str, Any] = Depends(require_tab("admin"))):
    conn = get_db()
    rows = [serialize_user(r) for r in conn.execute("SELECT * FROM users ORDER BY id").fetchall()]
    conn.close()
    return {"items": rows}


@app.post("/api/admin/users")
def admin_create_user(req: UserUpsert, user: Dict[str, Any] = Depends(require_tab("admin"))):
    conn = get_db()
    tabs = ALL_TABS if req.is_admin else [t for t in req.allowed_tabs if t in ALL_TABS]
    try:
        cur = conn.execute("""
            INSERT INTO users (username, password, full_name, role_title, is_admin, is_active,
                               allowed_tabs, can_create, can_edit, can_delete, can_export, can_manage_lists)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            req.username.strip(), req.password, req.full_name.strip(), req.role_title.strip(),
            int(req.is_admin), int(req.is_active), json.dumps(tabs),
            int(req.can_create), int(req.can_edit), int(req.can_delete), int(req.can_export), int(req.can_manage_lists),
        ))
        log_audit(conn, user["username"], "ایجاد کاربر", "users", str(cur.lastrowid), f"{req.username} | تب‌ها: {','.join(tabs)}")
        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        raise HTTPException(status_code=400, detail="این نام کاربری قبلاً ثبت شده است.")
    conn.close()
    return {"ok": True}


@app.put("/api/admin/users/{uid}")
def admin_update_user(uid: int, req: UserUpsert, user: Dict[str, Any] = Depends(require_tab("admin"))):
    conn = get_db()
    tabs = ALL_TABS if req.is_admin else [t for t in req.allowed_tabs if t in ALL_TABS]
    conn.execute("""
        UPDATE users SET username=?, password=?, full_name=?, role_title=?, is_admin=?, is_active=?,
                         allowed_tabs=?, can_create=?, can_edit=?, can_delete=?, can_export=?, can_manage_lists=?
        WHERE id=?
    """, (
        req.username.strip(), req.password, req.full_name.strip(), req.role_title.strip(),
        int(req.is_admin), int(req.is_active), json.dumps(tabs),
        int(req.can_create), int(req.can_edit), int(req.can_delete), int(req.can_export), int(req.can_manage_lists), uid,
    ))
    log_audit(conn, user["username"], "ویرایش دسترسی کاربر", "users", str(uid), f"{req.username} | تب‌ها: {','.join(tabs)}")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.delete("/api/admin/users/{uid}")
def admin_delete_user(uid: int, user: Dict[str, Any] = Depends(require_tab("admin"))):
    if uid == user["id"]:
        raise HTTPException(status_code=400, detail="نمی‌توانید حساب کاربری فعلی خود را حذف کنید.")
    conn = get_db()
    conn.execute("DELETE FROM users WHERE id = ?", (uid,))
    log_audit(conn, user["username"], "حذف کاربر", "users", str(uid), "")
    conn.commit()
    conn.close()
    return {"ok": True}


@app.get("/api/admin/audit")
def admin_audit_logs(limit: int = 100, user: Dict[str, Any] = Depends(require_tab("admin"))):
    conn = get_db()
    rows = [dict(r) for r in conn.execute("SELECT * FROM audit_logs ORDER BY id DESC LIMIT ?", (limit,)).fetchall()]
    conn.close()
    return {"items": rows}


@app.get("/api/admin/backup")
def admin_download_backup(user: Dict[str, Any] = Depends(require_tab("admin"))):
    conn = get_db()
    log_audit(conn, user["username"], "دانلود بکاپ دیتابیس", "backup", "anbar.db", "")
    conn.commit()
    conn.close()
    stamp = today_jalali().replace("/", "-")
    return FileResponse(str(DB_PATH), filename=f"anbar_backup_{stamp}.db", media_type="application/octet-stream")


@app.post("/api/admin/restore")
async def admin_restore_backup(file: UploadFile = File(...), user: Dict[str, Any] = Depends(require_tab("admin"))):
    content = await file.read()
    if len(content) < 16 or not content.startswith(b"SQLite format 3\x00"):
        raise HTTPException(status_code=400, detail="فایل انتخاب‌شده یک دیتابیس معتبر SQLite نیست.")
    # Save safety copy before overwrite
    safety_copy = DATA_DIR / "anbar_before_restore.db"
    if DB_PATH.exists():
        shutil.copy2(DB_PATH, safety_copy)
    DB_PATH.write_bytes(content)
    return {"ok": True, "message": "بازیابی دیتابیس با موفقیت انجام شد. لطفاً صفحه را رفرش کنید."}


if __name__ == "__main__":
    import uvicorn
    import webbrowser
    import threading

    def open_browser():
        import time
        time.sleep(1.2)
        webbrowser.open("http://127.0.0.1:8080")

    threading.Thread(target=open_browser, daemon=True).start()
    uvicorn.run(app, host="127.0.0.1", port=8080)
