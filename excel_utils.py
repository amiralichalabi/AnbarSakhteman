# -*- coding: utf-8 -*-
import io
import re
from typing import List, Dict, Any, Tuple
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# Exact 15 columns matching user specification (1-to-1 with web form)
COLUMNS = [
    ("row_no", "ردیف"),
    ("item_name", "اسم کالا"),
    ("category", "دسته‌بندی کالا"),
    ("quantity", "مقدار"),
    ("unit", "واحد"),
    ("usage_type", "نوع مصرف"),
    ("deliverer", "تحویل‌دهنده"),
    ("entry_date", "تاریخ ورود"),
    ("receiver", "تحویل‌گیرنده"),
    ("warehouse_location", "محل انبار"),
    ("exit_date", "تاریخ خروج"),
    ("consumer", "مصرف‌کننده (شخص)"),
    ("usage_location", "محل مصرف"),
    ("supplier", "تامین‌کننده (فروشنده)"),
    ("description", "توضیحات"),
]

HEADER_TO_KEY = {title: key for key, title in COLUMNS}
PERSIAN_RE = re.compile(r"[\u0600-\u06FF]")

# Colors (Muted, clear enterprise tones; Green for Entry, Orange for Exit)
HEADER_NAVY = "1E293B"
HEADER_GREEN = "1B5E20"
HEADER_ORANGE = "D84315"
CELL_GREEN_FILL = "E8F5E9"
CELL_ORANGE_FILL = "FFF3E0"
ZEBRA_FILL = "F8FAFC"
BORDER_COLOR = "CBD5E1"

COL_WIDTHS = {
    1: 10,   # ردیف
    2: 26,   # اسم کالا
    3: 20,   # دسته‌بندی کالا
    4: 13,   # مقدار
    5: 13,   # واحد
    6: 18,   # نوع مصرف
    7: 20,   # تحویل‌دهنده
    8: 16,   # تاریخ ورود
    9: 20,   # تحویل‌گیرنده
    10: 22,  # محل انبار
    11: 16,  # تاریخ خروج
    12: 22,  # مصرف‌کننده (شخص)
    13: 22,  # محل مصرف
    14: 22,  # تامین‌کننده (فروشنده)
    15: 34,  # توضیحات
}

# Dropdown column mapping (ONLY predefined lists; manual columns excluded intentionally)
DROPDOWN_COL_MAP = {
    3: "category",           # دسته‌بندی کالا
    5: "unit",               # واحد
    6: "usage_type",         # نوع مصرف
    10: "warehouse_location",# محل انبار
    13: "usage_location",    # محل مصرف
}

LIST_TITLES = {
    "category": "دسته‌بندی کالا",
    "unit": "واحد",
    "usage_type": "نوع مصرف",
    "warehouse_location": "محل انبار",
    "usage_location": "محل مصرف",
}


def sanitize_excel_value(val: Any) -> Any:
    """Prevent Excel Formula Injection (=, +, -, @ at start of strings)."""
    if isinstance(val, str):
        stripped = val.strip()
        if stripped and stripped[0] in ("=", "+", "-", "@"):
            return "'" + stripped
        return stripped
    return val


def clean_imported_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.startswith("'") and len(s) > 1 and s[1] in ("=", "+", "-", "@"):
        s = s[1:]
    # Normalize Persian/Arabic digits to English digits for consistent parsing if needed
    return s


def normalize_digits(text: str) -> str:
    trans = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
    return text.translate(trans)


def pick_font(value: Any, bold: bool = False, color: str = "1E293B") -> Font:
    """
    User typography rule:
    - Persian text: B Nazanin 14
    - English text & numbers: Times New Roman 12
    """
    text = "" if value is None else str(value)
    if PERSIAN_RE.search(text):
        return Font(name="B Nazanin", size=14, bold=bold, color=color)
    return Font(name="Times New Roman", size=12, bold=bold, color=color)


def build_workbook(
    rows: List[Dict[str, Any]],
    dropdown_lists: Dict[str, List[str]],
    include_validation_rows: int = 500,
) -> bytes:
    """
    Generates an Excel (.xlsx) workbook used identically for:
    1) Blank Standard Input Template (with sample or empty rows + dropdowns)
    2) Filtered Output Export (same exact columns, colors, fonts & validations)
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "انبار کارگاه"
    ws.views.sheetView[0].rightToLeft = True
    ws.freeze_panes = "A2"

    # Secondary sheet for dynamic dropdown lists
    ws_lists = wb.create_sheet(title="لیست‌های_کشویی")
    ws_lists.views.sheetView[0].rightToLeft = True

    thin_side = Side(border_style="thin", color=BORDER_COLOR)
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Populate dropdown lists sheet
    list_ranges: Dict[str, str] = {}
    for col_idx, list_key in enumerate(
        ["category", "unit", "usage_type", "warehouse_location", "usage_location"], start=1
    ):
        col_letter = get_column_letter(col_idx)
        hdr = ws_lists.cell(row=1, column=col_idx, value=LIST_TITLES[list_key])
        hdr.font = Font(name="B Nazanin", size=14, bold=True, color="FFFFFF")
        hdr.fill = PatternFill("solid", fgColor=HEADER_NAVY)
        hdr.alignment = Alignment(horizontal="center", vertical="center")
        ws_lists.column_dimensions[col_letter].width = 24

        items = dropdown_lists.get(list_key, []) or ["-"]
        for r_idx, item in enumerate(items, start=2):
            c = ws_lists.cell(row=r_idx, column=col_idx, value=sanitize_excel_value(item))
            c.font = pick_font(item)
            c.alignment = Alignment(horizontal="right", vertical="center")
        max_r = max(2, len(items) + 1)
        list_ranges[list_key] = f"='لیست‌های_کشویی'!${col_letter}$2:${col_letter}${max_r}"

    # Style Main Sheet Headers
    ws.row_dimensions[1].height = 34
    for col_idx, (key, title) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        if key == "entry_date":
            bg = HEADER_GREEN
        elif key == "exit_date":
            bg = HEADER_ORANGE
        else:
            bg = HEADER_NAVY

        cell.fill = PatternFill("solid", fgColor=bg)
        cell.font = Font(name="B Nazanin", size=14, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
        ws.column_dimensions[get_column_letter(col_idx)].width = COL_WIDTHS.get(col_idx, 18)

    # Write Data Rows
    total_styled_rows = max(len(rows) + 1, min(include_validation_rows, 50) + 1)
    for r_i, row_data in enumerate(rows, start=2):
        ws.row_dimensions[r_i].height = 26
        is_zebra = (r_i % 2 == 1)
        for col_idx, (key, _title) in enumerate(COLUMNS, start=1):
            raw_val = row_data.get(key, "")
            if key == "row_no" and (raw_val is None or raw_val == ""):
                raw_val = r_i - 1
            if key == "quantity" and raw_val not in ("", None):
                try:
                    raw_val = float(raw_val)
                    if raw_val.is_integer():
                        raw_val = int(raw_val)
                except (ValueError, TypeError):
                    pass
            val = sanitize_excel_value(raw_val)
            cell = ws.cell(row=r_i, column=col_idx, value=val)
            cell.font = pick_font(val, bold=(key in ("entry_date", "exit_date") and bool(val)))
            cell.border = cell_border

            if key == "entry_date":
                cell.fill = PatternFill("solid", fgColor=CELL_GREEN_FILL)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if val:
                    cell.font = pick_font(val, bold=True, color="14532D")
            elif key == "exit_date":
                cell.fill = PatternFill("solid", fgColor=CELL_ORANGE_FILL)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if val:
                    cell.font = pick_font(val, bold=True, color="9A3412")
            else:
                if is_zebra:
                    cell.fill = PatternFill("solid", fgColor=ZEBRA_FILL)
                if key in ("row_no", "quantity"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if key == "quantity":
                        cell.number_format = "#,##0.##"
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # Pre-style empty input rows (Green/Orange columns stay visually clear for manual Excel entry)
    start_empty = len(rows) + 2
    for r_i in range(start_empty, total_styled_rows + 1):
        ws.row_dimensions[r_i].height = 24
        for col_idx, (key, _) in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=r_i, column=col_idx)
            cell.border = cell_border
            if key == "entry_date":
                cell.fill = PatternFill("solid", fgColor=CELL_GREEN_FILL)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(name="Times New Roman", size=12, color="14532D")
            elif key == "exit_date":
                cell.fill = PatternFill("solid", fgColor=CELL_ORANGE_FILL)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(name="Times New Roman", size=12, color="9A3412")
            elif key in ("row_no", "quantity"):
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.font = Font(name="Times New Roman", size=12)
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.font = Font(name="B Nazanin", size=14)

    # Apply DataValidation dropdowns ONLY to predefined list columns
    last_val_row = max(include_validation_rows, len(rows) + 100)
    for col_idx, list_key in DROPDOWN_COL_MAP.items():
        col_letter = get_column_letter(col_idx)
        dv = DataValidation(
            type="list",
            formula1=list_ranges[list_key],
            allow_blank=True,
        )
        dv.promptTitle = LIST_TITLES[list_key]
        dv.prompt = "لطفاً یکی از گزینه‌های لیست را انتخاب کنید"
        dv.errorStyle = "warning"
        dv.errorTitle = "مقدار خارج از لیست"
        dv.error = "این مقدار در لیست پیش‌فرض نیست؛ در صورت نیاز از پنل ادمین اضافه کنید."
        ws.add_data_validation(dv)
        dv.add(f"{col_letter}2:{col_letter}{last_val_row}")

    # AutoFilter on all 15 columns
    ws.auto_filter.ref = f"A1:O{max(len(rows) + 1, 2)}"

    # Print setup (Landscape A4 fit to 1 page wide)
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def parse_excel_upload(file_bytes: bytes) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Parses an uploaded .xlsx file matching the 15-column format.
    Returns (valid_rows, errors).
    Validates magic bytes (ZIP signature) for security.
    """
    if len(file_bytes) < 4 or file_bytes[:4] != b"PK\x03\x04":
        return [], [{"row": 0, "error": "فرمت فایل نامعتبر است. لطفاً فقط فایل اکسل استاندارد (.xlsx) آپلود کنید."}]

    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    except Exception:
        return [], [{"row": 0, "error": "فایل اکسل آسیب دیده یا قابل خواندن نیست."}]

    ws = wb.active
    header_row = [clean_imported_text(c.value) for c in ws[1]]

    # Map header positions flexibly (exact match or normalized match)
    col_map: Dict[int, str] = {}
    for idx, title in enumerate(header_row):
        norm_title = title.replace("ي", "ی").replace("ك", "ک").strip()
        for key, expected in COLUMNS:
            if norm_title == expected or norm_title.startswith(expected.split("(")[0].strip()):
                if key not in col_map.values():
                    col_map[idx] = key
                    break

    required_keys = {"item_name", "quantity"}
    if not required_keys.issubset(set(col_map.values())):
        return [], [{
            "row": 1,
            "error": "ستون‌های فایل با قالب استاندارد مطابقت ندارد. لطفاً ابتدا «قالب اکسل استاندارد» را دانلود و استفاده کنید."
        }]

    valid_rows: List[Dict[str, Any]] = []
    errors: List[Dict[str, Any]] = []

    for r_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        # Skip completely empty rows
        if all(v is None or str(v).strip() == "" for v in row):
            continue

        record: Dict[str, Any] = {key: "" for key, _ in COLUMNS}
        for c_idx, key in col_map.items():
            if c_idx < len(row):
                record[key] = clean_imported_text(row[c_idx])

        row_errs = []
        if not record["item_name"]:
            row_errs.append("اسم کالا خالی است")

        qty_str = normalize_digits(record["quantity"]).replace(",", "")
        try:
            qty_val = float(qty_str)
            if qty_val <= 0:
                row_errs.append("مقدار باید بزرگ‌تر از صفر باشد")
            else:
                record["quantity"] = qty_val
        except ValueError:
            row_errs.append("مقدار عددی معتبر نیست")

        entry_d = normalize_digits(record["entry_date"])
        exit_d = normalize_digits(record["exit_date"])
        record["entry_date"] = entry_d
        record["exit_date"] = exit_d

        if not entry_d and not exit_d:
            row_errs.append("حداقل یکی از «تاریخ ورود» یا «تاریخ خروج» باید پر شود")

        # Infer movement direction cleanly
        usage = record["usage_type"]
        if entry_d and not exit_d:
            record["direction"] = "in"
            if not usage:
                record["usage_type"] = "ورود خرید"
        elif exit_d and not entry_d:
            record["direction"] = "out"
            if not usage:
                record["usage_type"] = "خروج مصرفی"
        else:
            # Both filled: infer from usage_type
            if "ورود" in usage or "برگشت" in usage:
                record["direction"] = "in"
            else:
                record["direction"] = "out"

        if row_errs:
            errors.append({"row": r_idx, "item": record.get("item_name", ""), "error": " ، ".join(row_errs)})
        else:
            record["excel_row"] = r_idx
            valid_rows.append(record)

    return valid_rows, errors
