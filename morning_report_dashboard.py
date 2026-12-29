import calendar
import io
import json
import os
import shutil
import tempfile
import hashlib
import html
import math
import re
from pathlib import Path
from datetime import date, datetime, time, timedelta
from time import sleep as _sleep

import pandas as pd
import plotly.graph_objects as go
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st
import streamlit.components.v1 as components

def _norm_key(value):
    if pd.isna(value):
        return ""
    value = str(value).strip()
    return value[:-2] if value.endswith(".0") else value


def _clean_header(value):
    return re.sub(r"\s+", " ", str(value).replace("\u00a0", " ").strip()).casefold()


def _read_report(upload, required_headers):
    """Find the report header row from its known fields, then read its detail rows."""
    if upload is None:
        return None
    raw = pd.read_excel(upload, header=None, dtype=object)
    required = [_clean_header(x) for x in required_headers]
    header_idx = None
    for i, row in raw.head(30).iterrows():
        labels = {_clean_header(v) for v in row if pd.notna(v)}
        if all(any(req in label for label in labels) for req in required):
            header_idx = i
            break
    if header_idx is None:
        raise ValueError("หารายการหัวคอลัมน์ที่ต้องใช้ไม่พบ กรุณาตรวจว่าเลือกไฟล์รายงานถูกประเภท")
    upload.seek(0)
    frame = pd.read_excel(upload, header=header_idx, dtype=object)
    frame.columns = [str(c).strip() for c in frame.columns]
    frame = frame.loc[:, ~frame.columns.str.startswith("Unnamed:")]
    return frame.dropna(how="all").reset_index(drop=True)


def _read_summary_report(upload, required_headers):
    """Read RP03 Summary from Excel row 5 through the first blank row."""
    if upload is None:
        return None
    raw = pd.read_excel(upload, header=None, dtype=object)
    # The supplied export has headers on Excel row 4 and data starts on row 5.
    header_idx = 3
    if len(raw) <= header_idx:
        raise ValueError("RP03 ไม่มีข้อมูลถึงแถวที่ 5")
    header_labels = {_clean_header(v) for v in raw.iloc[header_idx] if pd.notna(v)}
    required = [_clean_header(x) for x in required_headers]
    if not all(any(req in label for label in header_labels) for req in required):
        raise ValueError("ไม่พบหัวคอลัมน์ Summary ที่กำหนดก่อนข้อมูลแถวที่ 5 ของ RP03")
    rows = []
    for i in range(header_idx + 1, len(raw)):
        row = raw.iloc[i]
        row_text = " ".join(_clean_header(v) for v in row if pd.notna(v))
        if "goods receive note (grn) report" in row_text:
            break
        if row.isna().all():
            break
        rows.append(row)
    frame = pd.DataFrame(rows, columns=raw.iloc[header_idx].tolist())
    frame.columns = [str(c).strip() for c in frame.columns]
    frame = frame.loc[:, ~frame.columns.str.startswith("Unnamed:")].dropna(how="all").reset_index(drop=True)
    # Keep only the five explicitly defined Summary columns for RP03.
    selected = [
        _optional_column(frame, ("Total Purchase Orders",)),
        _optional_column(frame, ("Total Vendors",)),
        _optional_column(frame, ("Total Item",)),
        _optional_column(frame, ("Total UOM Rec.",)),
        _optional_column(frame, ("Total Case Rec.",)),
    ]
    selected = [column for column in selected if column is not None]
    return frame.loc[:, selected] if selected else frame


def _read_detail_from_row(upload, required_headers, first_data_row):
    """Read a detail table from a fixed Excel data row through the end of the sheet."""
    raw = pd.read_excel(upload, header=None, dtype=object)
    data_idx = first_data_row - 1
    required = [_clean_header(x) for x in required_headers]
    header_idx = None
    for i, row in raw.head(max(12, data_idx)).iterrows():
        labels = {_clean_header(v) for v in row if pd.notna(v)}
        if all(any(req in label for label in labels) for req in required):
            header_idx = i
            break
    if header_idx is None:
        raise ValueError(f"ไม่พบหัวคอลัมน์ Detail ก่อนแถวที่ {first_data_row}")
    data_idx = max(data_idx, header_idx + 1)
    if len(raw) <= data_idx:
        raise ValueError(f"ไม่พบข้อมูลตั้งแต่แถวที่ {first_data_row}")
    frame = raw.iloc[data_idx:].copy()
    frame.columns = [str(c).strip() for c in raw.iloc[header_idx].tolist()]
    frame = frame.loc[:, ~frame.columns.str.startswith("Unnamed:")]
    return frame.dropna(how="all").reset_index(drop=True)


def _column(frame, name):
    matches = [c for c in frame.columns if c.strip().casefold() == name.casefold()]
    if not matches:
        raise ValueError(f"ไม่พบคอลัมน์ {name}")
    return matches[0]


def _sum_numeric(frame, name, mask=None):
    col = _column(frame, name)
    values = pd.to_numeric(frame[col], errors="coerce").fillna(0)
    total = values[mask].sum() if mask is not None else values.sum()
    total = float(total)
    return int(total) if total.is_integer() else total


def _format_quantity(value):
    number = float(value)
    return f"{int(number):,}" if number.is_integer() else f"{number:,.2f}".rstrip("0").rstrip(".")


def _minutes_since_midnight(value):
    if pd.isna(value):
        return None
    if isinstance(value, (datetime, pd.Timestamp, time)):
        return value.hour * 60 + value.minute
    if isinstance(value, (int, float)) and 0 <= float(value) < 1:
        return int(round(float(value) * 24 * 60))
    # RP exports may store Window Time as either 17:00 or 17.00 (sometimes
    # followed by the end of the range, e.g. 17.00-05.00).
    match = re.search(r"(?<!\d)(\d{1,2})\s*[:.]\s*(\d{2})(?!\d)", str(value).strip())
    if not match:
        return None
    hour, minute = int(match.group(1)), int(match.group(2))
    valid_time = minute < 60 and (hour < 24 or (hour == 24 and minute == 0))
    return hour * 60 + minute if valid_time else None


def _window_mask(frame, shift):
    col = _column(frame, "Window Time")
    minutes = frame[col].map(_minutes_since_midnight)
    # Shift windows are half-open intervals: night 18:00–07:00,
    # morning 07:00–18:00. This keeps boundary rows in exactly one shift.
    if shift == "night":
        return minutes.notna() & ((minutes >= 18 * 60) | (minutes < 7 * 60))
    return minutes.notna() & (minutes >= 7 * 60) & (minutes < 18 * 60)


def _load_morning_metrics(files):
    result = {}
    try:
        rp01_file = files["rp01_1610"] if files["rp01_1610"] is not None else files["rp01_2200"]
        if rp01_file is not None:
            rp01 = _read_report(rp01_file, ["Pallets Qty", "P/O", "Window Time"])
            result["report_date"] = _report_date_from_frame(rp01)
            result["inv_all"] = _sum_numeric(rp01, "Pallets Qty")
            # Divide RP01 Pallets Qty by its Window Time: night 18:00–06:59,
            # morning 07:00–17:59. Unreadable times go to morning so totals
            # still reconcile to the full RP01 Pallets Qty.
            night_mask = _window_mask(rp01, "night")
            morning_mask = _window_mask(rp01, "morning")
            result["night_received"] = _sum_numeric(rp01, "Pallets Qty", night_mask)
            morning_window_total = _sum_numeric(rp01, "Pallets Qty", morning_mask)
            unclassified = max(0, result["inv_all"] - result["night_received"] - morning_window_total)
            result["morning_received"] = morning_window_total + unclassified
        if files["rp42"] is not None:
            rp42 = _read_report(files["rp42"], ["Pallets Qty", "ASN_STATUS_DESC", "Window Time", "CHECK_IN_USER"])
            status = rp42[_column(rp42, "ASN_STATUS_DESC")].astype(str).str.strip().str.casefold()
            verified = status.isin({"verified", "receiving verified"})
            started = status.eq("receiving started")
            in_transit = status.eq("intransit")
            user = rp42[_column(rp42, "CHECK_IN_USER")]
            checked_in = user.notna() & user.astype(str).str.strip().ne("")
            result["complete_night"] = _sum_numeric(rp42, "Pallets Qty", verified & _window_mask(rp42, "night"))
            result["complete_morning"] = _sum_numeric(rp42, "Pallets Qty", verified & _window_mask(rp42, "morning"))
            result["recv_start"] = _sum_numeric(rp42, "Pallets Qty", started)
            result["in_transit"] = _sum_numeric(rp42, "Pallets Qty", in_transit & checked_in)
            result["sup_night_missing"] = _sum_numeric(
                rp42, "Pallets Qty", in_transit & ~checked_in & _window_mask(rp42, "night")
            )
            result["sup_morning_missing"] = _sum_numeric(
                rp42, "Pallets Qty", in_transit & ~checked_in & _window_mask(rp42, "morning")
            )
        if files["rp03"] is not None:
            rp03 = _read_report(files["rp03"], ["Total Case Qty (iLPNs)", "Schedule Date"])
            schedule = pd.to_datetime(rp03[_column(rp03, "Schedule Date")], dayfirst=True, errors="coerce").dt.date
            today = result.get("report_date") or pd.Timestamp.now(tz="Asia/Bangkok").date()
            result["extra_work"] = _sum_numeric(
                rp03, "Total Case Qty (iLPNs)", schedule.notna() & schedule.ne(today)
            )
        if all(k in result for k in ("recv_start", "in_transit", "sup_night_missing", "sup_morning_missing")):
            result["total_remaining"] = (
                result["recv_start"] + result["in_transit"]
                + result["sup_night_missing"] + result["sup_morning_missing"]
            )
        return result, None
    except Exception as exc:
        return result, str(exc)


def _report_date_from_frame(frame):
    """Use the most common delivery date in RP01 as the report date."""
    try:
        col = _column(frame, "Delivery Date")
    except ValueError:
        return None
    dates = frame[col].map(_date_value).dropna()
    if dates.empty:
        return None
    return dates.value_counts().index[0]


def _date_value(value):
    if pd.isna(value):
        return None
    if isinstance(value, (datetime, pd.Timestamp)):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    patterns = (
        r"\d{4}-\d{1,2}-\d{1,2}",
        r"\d{1,2}/\d{1,2}/\d{2,4}",
        r"\d{1,2}/[A-Za-z]{3}/\d{4}",
        r"[A-Za-z]{3}\s+\d{1,2},\s*\d{4}",
    )
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            found = match.group(0)
            # รูปแบบ ปี-เดือน-วัน ห้ามอ่านแบบเอาวันขึ้นก่อน
            parsed = pd.to_datetime(found, dayfirst=not re.match(r"\d{4}-", found), errors="coerce")
            if not pd.isna(parsed):
                return parsed.date()
    return None


def _report_metadata_date(upload):
    """Read the export/report date from the preamble above a report's table."""
    if upload is None:
        return None
    upload.seek(0)
    raw = pd.read_excel(upload, header=None, dtype=object, nrows=12)
    upload.seek(0)
    for _, row in raw.iterrows():
        values = list(row)
        for index, value in enumerate(values):
            if "report date" not in str(value).strip().casefold():
                continue
            parsed = _date_value(value)
            if parsed:
                return parsed
            for next_value in values[index + 1:]:
                parsed = _date_value(next_value)
                if parsed:
                    return parsed
    return None


def _report_date_warnings(files, rp01_date):
    if rp01_date is None:
        if files.get("rp01_1610") is not None or files.get("rp01_2200") is not None:
            return ["อ่านวันที่จาก Delivery Date ใน RP01 ไม่ได้ จึงยังตรวจสอบวันที่ของรายงานอื่นไม่ได้"]
        return []
    warnings = []
    for key, label in (("rp03", "RP03"), ("rp42", "RP42")):
        upload = files.get(key)
        if upload is None:
            continue
        try:
            source_date = _report_metadata_date(upload)
        except Exception:
            source_date = None
        if source_date is None:
            warnings.append(f"ไม่พบ Report Date ใน {label} ({upload.name}) จึงตรวจสอบวันเทียบกับ RP01 ไม่ได้")
        elif source_date != rp01_date:
            warnings.append(
                f"วันที่รายงานไม่ตรงกัน: RP01 {rp01_date:%d/%m/%Y} แต่ {label} {source_date:%d/%m/%Y} ({upload.name})"
            )
    return warnings


def _extra_complete(rp01_1610, rp03):
    """Sum RP03 case quantities for POs absent from RP01 16.10 (VLOOKUP #N/A)."""
    rp01_col = _column(rp01_1610, "P/O")
    rp03_po_col = _column(rp03, "Purchase Order")
    rp03_col = _column(rp03, "Total Case Qty (iLPNs)")
    rp01_po = rp01_1610[rp01_col].map(lambda value: _norm_key(value).casefold())
    rp03_po = rp03[rp03_po_col].map(lambda value: _norm_key(value).casefold())
    rp03_qty = pd.to_numeric(rp03[rp03_col], errors="coerce")
    rp01_po_keys = set(value for value in rp01_po if value)
    unmatched = rp03_qty.notna() & rp03_po.ne("") & ~rp03_po.isin(rp01_po_keys)
    missing_count = int(unmatched.sum())
    total = float(rp03_qty[unmatched].sum())
    total = int(total) if total.is_integer() else total
    return total, rp01_col, rp03_po_col, missing_count


def _po_values(text_value):
    values = re.split(r"[\s,;]+", str(text_value or "").strip())
    return list(dict.fromkeys(key for value in values if (key := _norm_key(value))))


def _item_column(frame, preferred):
    preferred_match = next((c for c in frame.columns if c.strip().casefold() == preferred.casefold()), None)
    if preferred_match is not None:
        return preferred_match
    aliases = {
        "item code", "item name", "item", "item number", "item no", "item no.",
        "sku", "product code",
    }
    return next((c for c in frame.columns if c.strip().casefold() in aliases), None)


def _lookup_delayed_pallets(rp01_file, po_text):
    frame = _read_report(rp01_file, ["P/O", "Pallets Qty"])
    requested = set(_po_values(po_text))
    po_col = _column(frame, "P/O")
    qty_col = _column(frame, "Pallets Qty")
    matched = frame[po_col].map(_norm_key).isin(requested)
    found = set(frame.loc[matched, po_col].map(_norm_key))
    missing = sorted(requested - found)
    total = pd.to_numeric(frame.loc[matched, qty_col], errors="coerce").fillna(0).sum()
    total = float(total)
    return (int(total) if total.is_integer() else total), missing


def _lookup_reject_pallets(rp01_file, rp03_file, item_text):
    requested = {value.casefold() for value in _po_values(item_text)}
    if not requested:
        return 0, [], []
    rp01 = _read_report(rp01_file, ["Pack Qty", "TI", "HI"])
    rp03 = _read_report(rp03_file, ["Total Pack Qty"])
    item1, item3 = _item_column(rp01, "Item Name"), _item_column(rp03, "Item Code")
    if item1 is None:
        raise ValueError("ไม่พบคอลัมน์ Item Name ใน RP01")
    if item3 is None:
        raise ValueError("ไม่พบคอลัมน์ Item Code ใน RP03")
    rp01 = rp01.assign(
        _item=rp01[item1].map(lambda value: _norm_key(value).casefold()),
        _expected=pd.to_numeric(rp01[_column(rp01, "Pack Qty")], errors="coerce").fillna(0),
        _ti=pd.to_numeric(rp01[_column(rp01, "TI")], errors="coerce"),
        _hi=pd.to_numeric(rp01[_column(rp01, "HI")], errors="coerce"),
    )
    rp03 = rp03.assign(
        _item=rp03[item3].map(lambda value: _norm_key(value).casefold()),
        _received=pd.to_numeric(rp03[_column(rp03, "Total Pack Qty")], errors="coerce").fillna(0),
    )
    rp01 = rp01[rp01["_item"].isin(requested) & rp01["_item"].ne("")]
    rp03 = rp03[rp03["_item"].isin(requested) & rp03["_item"].ne("")]
    expected = rp01.groupby("_item", as_index=False).agg(
        _expected=("_expected", "sum"), _ti=("_ti", "first"), _hi=("_hi", "first")
    )
    received = rp03.groupby("_item", as_index=False)["_received"].sum()
    ti_hi_counts = (
        rp01[["_item", "_ti", "_hi"]]
        .dropna(subset=["_ti", "_hi"])
        .drop_duplicates()
        .groupby("_item")
        .size()
    )
    ambiguous_items = set(ti_hi_counts[ti_hi_counts.gt(1)].index)
    expected = expected[~expected["_item"].isin(ambiguous_items)]
    matched_items = set(expected["_item"])
    missing = sorted(requested - matched_items - ambiguous_items)
    joined = expected.merge(received, on="_item", how="left")
    joined["_received"] = joined["_received"].fillna(0)
    valid = (
        joined["_ti"].notna() & joined["_ti"].gt(0)
        & joined["_hi"].notna() & joined["_hi"].gt(0)
    )
    invalid_items = joined.loc[~valid, "_item"].drop_duplicates().tolist()
    joined = joined.loc[valid].copy()
    joined["_reject_pack"] = (joined["_expected"] - joined["_received"]).clip(lower=0)
    total = (joined["_reject_pack"] / joined["_ti"] / joined["_hi"]).sum()
    total = math.ceil(float(total))
    invalid_items.extend(f"Item {item} มี TI/HI หลายชุด" for item in sorted(ambiguous_items))
    return total, missing, invalid_items


def _load_imported_metrics(files):
    result = {}
    try:
        d16 = None
        if files["rp01_1610"] is not None:
            d16 = _read_report(files["rp01_1610"], ["Pallets Qty", "P/O"])
            result["hist_total_recv"] = _sum_numeric(d16, "Pallets Qty")
            result["report_date"] = _report_date_from_frame(d16)
        if files["rp01_2200"] is not None:
            d22 = _read_report(files["rp01_2200"], ["Pallets Qty", "P/O"])
            result["hist_not_billed"] = _sum_numeric(d22, "Pallets Qty")
            if not result.get("report_date"):
                result["report_date"] = _report_date_from_frame(d22)
        else:
            d22 = None
        if files["rp03"] is not None:
            d03 = _read_report(files["rp03"], ["Total Case Qty (iLPNs)"])
            result["hist_complete"] = _sum_numeric(d03, "Total Case Qty (iLPNs)")
            if d16 is not None:
                extra, left, right, overlap = _extra_complete(d16, d03)
                result["hist_extra"] = extra
                result["extra_join"] = (
                    f"ตรวจงานนอกรอบ: VLOOKUP PO {right} (RP03) ↔ {left} (RP01 16.10) "
                    f"พบ PO ที่เป็น #N/A {overlap:,} แถว · รวมเฉพาะ Total Case Qty จากแถวนั้น"
                )
        return result, None
    except Exception as exc:
        return result, str(exc)

# วันที่ที่ยังไม่เคย import/บันทึกข้อมูล ให้เริ่มจาก 0 ทุกค่า
REPORT_DEFAULTS = {
    "hist_inv": 0,
    "hist_total_recv": 0,
    "hist_complete": 0,
    "hist_extra": 0,
    "hist_delayed": 0,
    "hist_not_po": 0,
    "hist_not_billed": 0,
}
HISTORY_PO_FIELDS = ("hist_delayed_po_input", "hist_reject_item_input", "hist_po_rp01_source")
CLOSE_CHECKLIST_FIELDS = tuple(f"close_check_{i}" for i in range(1, 12))
MORNING_DEFAULTS = {k: 0 for k in (
    "inv_all", "night_received", "morning_received", "complete_night", "complete_morning",
    "extra_work", "total_remaining", "recv_start", "in_transit", "sup_night_missing", "sup_morning_missing",
)}


# ตั้งโฟลเดอร์เก็บข้อมูลถาวรได้ด้วยตัวแปรสภาพแวดล้อม DCSB_DATA_DIR
# (ถ้าไม่ตั้ง จะเก็บข้างไฟล์โค้ดเหมือนเดิม) · ควรชี้ไปดิสก์ที่ไม่ถูกล้างตอนรีสตาร์ต/deploy
_data_dir = os.environ.get("DCSB_DATA_DIR")
if _data_dir:
    REPORT_STORE_PATH = Path(_data_dir) / "daily_reports.json"
else:
    _app_dir = Path(__file__).resolve().parent
    _data_candidates = [
        _app_dir / "daily_reports.json",
        _app_dir.parent / "daily_reports.json",
        _app_dir.parent.parent / "daily_reports.json",
    ]
    # ใช้ฐานข้อมูลเดิมที่มีอยู่ก่อน เพื่อไม่ให้ยอดประวัติหายเมื่อย้ายไฟล์แอป
    REPORT_STORE_PATH = next((p for p in _data_candidates if p.exists()), _data_candidates[0])
REPORT_BACKUP_PATH = REPORT_STORE_PATH.with_suffix(".json.bak")


def _read_report_store_file(path):
    with path.open("r", encoding="utf-8") as stream:
        data = json.load(stream)
    if not isinstance(data, dict) or not isinstance(data.get("records"), dict):
        raise ValueError("รูปแบบไฟล์บันทึกไม่ถูกต้อง")
    return data


def _load_report_store():
    """อ่านเพื่อแสดงผล: ถ้าไฟล์หลักอ่านไม่ได้ ลองไฟล์สำรอง ถ้าไม่มีเลยจึงคืนค่าว่าง"""
    for path in (REPORT_STORE_PATH, REPORT_BACKUP_PATH):
        try:
            return _read_report_store_file(path)
        except (OSError, ValueError, TypeError):
            continue
    return {"records": {}}


def _load_report_store_for_save():
    """อ่านก่อนเขียนทับ: ห้ามเริ่มจากค่าว่างถ้าไฟล์เดิมมีอยู่ ไม่งั้นข้อมูลเก่าทั้งหมดจะถูกเขียนทับ"""
    if not REPORT_STORE_PATH.exists():
        try:
            return _read_report_store_file(REPORT_BACKUP_PATH)
        except (OSError, ValueError, TypeError):
            return {"records": {}}
    last_error = None
    for _ in range(4):
        try:
            return _read_report_store_file(REPORT_STORE_PATH)
        except (OSError, ValueError, TypeError) as exc:
            last_error = exc
            _sleep(0.15)
    try:
        data = _read_report_store_file(REPORT_BACKUP_PATH)
    except (OSError, ValueError, TypeError):
        raise OSError(f"อ่านไฟล์บันทึกเดิมไม่ได้ จึงไม่เขียนทับเพื่อป้องกันข้อมูลหาย ({last_error})")
    try:
        shutil.copy2(REPORT_STORE_PATH, REPORT_STORE_PATH.with_name(f"daily_reports.corrupt-{int(pd.Timestamp.now().timestamp())}.json"))
    except OSError:
        pass
    return data


def _json_default(value):
    """แปลงค่าชนิด NumPy/Pandas ให้บันทึกเป็น JSON ได้"""
    if hasattr(value, "item"):
        return value.item()
    if isinstance(value, (date, datetime, time, pd.Timestamp)):
        return value.isoformat()
    return str(value)


def _write_report_store(store):
    # รหัสประจำไฟล์ข้อมูล: เปลี่ยนเมื่อไฟล์ถูกล้าง (แอปรีสตาร์ต) ใช้ตัดสินว่าต้องเติมข้อมูลจากเบราว์เซอร์ไหม
    if not store.get("store_id"):
        try:
            old_id = _read_report_store_file(REPORT_STORE_PATH).get("store_id")
        except (OSError, ValueError, TypeError):
            old_id = None
        store["store_id"] = old_id or os.urandom(8).hex()
    temp_path = REPORT_STORE_PATH.with_suffix(".json.tmp")
    REPORT_STORE_PATH.parent.mkdir(parents=True, exist_ok=True)
    with temp_path.open("w", encoding="utf-8") as stream:
        json.dump(store, stream, ensure_ascii=False, indent=2, default=_json_default)
    if REPORT_STORE_PATH.exists():
        try:
            shutil.copy2(REPORT_STORE_PATH, REPORT_BACKUP_PATH)
        except OSError:
            pass
    temp_path.replace(REPORT_STORE_PATH)


def _get_report_record(report_date, page="history"):
    records = REPORT_STORE.get("records", {})
    return records.get(f"{page}:{report_date}") or (records.get(report_date) if page == "history" else None)


def _save_report_record(report_date, values, page="history"):
    store = _load_report_store_for_save()
    fields = MORNING_DEFAULTS if page == "morning" else REPORT_DEFAULTS
    records = store.setdefault("records", {})
    key = f"{page}:{report_date}"
    # รวมกับข้อมูลเดิมของวันนั้น เพื่อไม่ให้ฟิลด์ที่หน้านี้ไม่ได้แก้ (เช่น ตารางสรุป Close JOB) หายไป
    existing = records.get(key) or (records.get(report_date) if page == "history" else None) or {}
    records[key] = {
        **existing,
        **{field: values.get(field, fields[field]) for field in fields},
        **({field: values.get(field, "") for field in HISTORY_PO_FIELDS} if page == "history" else {}),
        "updated_at": pd.Timestamp.now().isoformat(timespec="seconds"),
    }
    pointer = "morning_latest_date" if page == "morning" else "latest_date"
    store[pointer] = max(str(store.get(pointer) or ""), report_date)
    _write_report_store(store)


def _save_close_report(report_date, rows):
    """เก็บตารางสรุป Report ของหน้า Close JOB ไว้ในบันทึกของวันที่นั้น"""
    store = _load_report_store_for_save()
    records = store.setdefault("records", {})
    key = f"history:{report_date}"
    existing = records.get(key) or records.get(report_date) or {}
    if existing.get("close_report") == rows:
        return False
    records[key] = {**existing, "close_report": rows, "updated_at": pd.Timestamp.now().isoformat(timespec="seconds")}
    store["latest_date"] = max(str(store.get("latest_date") or ""), report_date)
    _write_report_store(store)
    return True


def _save_close_mis(report_date, metrics):
    store = _load_report_store_for_save()
    records = store.setdefault("records", {})
    key = f"history:{report_date}"
    existing = records.get(key) or records.get(report_date) or {}
    if existing.get("close_mis") == metrics:
        return False
    records[key] = {**existing, "close_mis": metrics, "updated_at": pd.Timestamp.now().isoformat(timespec="seconds")}
    store["latest_date"] = max(str(store.get("latest_date") or ""), report_date)
    _write_report_store(store)
    return True


def _save_close_dashboard(report_date, dashboard):
    store = _load_report_store_for_save()
    records = store.setdefault("records", {})
    key = f"history:{report_date}"
    existing = records.get(key) or records.get(report_date) or {}
    if existing.get("close_dashboard") == dashboard:
        return False
    records[key] = {**existing, "close_dashboard": dashboard, "updated_at": pd.Timestamp.now().isoformat(timespec="seconds")}
    store["latest_date"] = max(str(store.get("latest_date") or ""), report_date)
    _write_report_store(store)
    return True


def _autosave_current_report():
    report_date = st.session_state.get("h_date_input")
    if not report_date:
        return
    values = {
        field: st.session_state.get(field, REPORT_DEFAULTS[field])
        for field in REPORT_DEFAULTS
    }
    values.update({field: st.session_state.get(field, "") for field in HISTORY_PO_FIELDS})
    try:
        _save_report_record(report_date.strftime("%Y-%m-%d"), values)
        st.session_state["_autosaved_at"] = pd.Timestamp.now().strftime("%H:%M:%S")
        st.session_state.pop("_autosave_error", None)
    except OSError as exc:
        st.session_state["_autosave_error"] = str(exc)


def _autosave_morning_report():
    report_date = st.session_state.get("m_date_input")
    if not report_date:
        return
    values = {field: st.session_state.get(field, default) for field, default in MORNING_DEFAULTS.items()}
    values["total_remaining"] = sum(values[field] for field in ("recv_start", "in_transit", "sup_night_missing", "sup_morning_missing"))
    try:
        _save_report_record(report_date.strftime("%Y-%m-%d"), values, page="morning")
        st.session_state["_morning_autosaved_at"] = pd.Timestamp.now().strftime("%H:%M:%S")
        st.session_state.pop("_morning_autosave_error", None)
    except OSError as exc:
        st.session_state["_morning_autosave_error"] = str(exc)


def _save_checklist(date_key):
    """บันทึกเฉพาะเครื่องหมายถูกของวันนั้น ไม่แตะตัวเลขอื่น"""
    store = _load_report_store_for_save()
    records = store.setdefault("records", {})
    key = f"history:{date_key}"
    existing = records.get(key) or records.get(date_key) or {}
    records[key] = {
        **existing,
        **{field: bool(st.session_state.get(field, False)) for field in CLOSE_CHECKLIST_FIELDS},
        "updated_at": pd.Timestamp.now().isoformat(timespec="seconds"),
    }
    store["latest_date"] = max(str(store.get("latest_date") or ""), date_key)
    _write_report_store(store)


# ---------- ลบ/ล้างข้อมูล: ทำเฉพาะหน้าที่เลือกอยู่ ----------
PAGE_NAMES = {"night": "Night", "morning": "Morning", "close": "Close JOB"}
CLOSE_DATA_FIELDS = ("close_report", "close_mis", "close_dashboard")


def _record_date(key):
    return key.split(":", 1)[-1]


def _page_fields(page, with_ticks=False):
    """ฟิลด์ที่เป็นของแต่ละหน้า (Night กับ Close JOB เก็บรวมในรายการเดียว จึงต้องแยกตรงนี้)"""
    if page == "morning":
        return set(MORNING_DEFAULTS) | {"job_done"}
    if page == "night":
        return set(REPORT_DEFAULTS) | set(HISTORY_PO_FIELDS)
    return set(CLOSE_DATA_FIELDS) | (set(CLOSE_CHECKLIST_FIELDS) if with_ticks else set())


def _clear_page_data(page, keys, with_ticks=False):
    """ลบเฉพาะฟิลด์ของหน้าที่เลือก โดยสำรองไฟล์เดิมไว้ก่อน"""
    store = _load_report_store_for_save()
    if REPORT_STORE_PATH.exists():
        stamp = pd.Timestamp.now().strftime("%Y%m%d-%H%M%S-%f")
        shutil.copy2(REPORT_STORE_PATH, REPORT_STORE_PATH.with_name(f"daily_reports.before-clear-{stamp}.json"))
    records = store.setdefault("records", {})
    fields = _page_fields(page, with_ticks)
    for key in keys:
        remaining = {f: v for f, v in records.get(key, {}).items() if f not in fields}
        if set(remaining) - {"updated_at"}:
            records[key] = remaining
        else:
            records.pop(key, None)
    for pointer, is_morning in (("latest_date", False), ("morning_latest_date", True)):
        store[pointer] = max(
            (_record_date(k) for k in records if k.startswith("morning:") == is_morning), default=""
        )
    _write_report_store(store)
    # ล้างไฟล์ที่ค้างในช่อง Import ของวันนั้น ไม่ให้ถูกบันทึกกลับเข้ามา
    for day in {_record_date(k) for k in keys}:
        reset_key = f"_upload_reset_{day}"
        st.session_state[reset_key] = st.session_state.get(reset_key, 0) + 1
    st.session_state.pop("_loaded_history_detail_date", None)


def _delete_page_day(page, date_key):
    if not st.session_state.get(f"confirm_delete_{page}_{date_key}"):
        return
    keys = [f"morning:{date_key}"] if page == "morning" else [f"history:{date_key}", date_key]
    try:
        _clear_page_data(page, keys, with_ticks=True)
    except OSError as exc:
        st.session_state["_autosave_error"] = str(exc)
        return
    st.session_state[f"confirm_delete_{page}_{date_key}"] = False


def _render_page_tools(page, page_date):
    name = PAGE_NAMES[page]
    date_key = page_date.strftime("%Y-%m-%d")
    with st.sidebar.expander(f"🗑️ ลบข้อมูลหน้า {name} ของวันที่เลือก"):
        confirm_key = f"confirm_delete_{page}_{date_key}"
        st.checkbox(f"ยืนยันลบ {name} วันที่ {page_date:%d/%m/%Y}", key=confirm_key)
        st.button(
            f"ลบข้อมูลหน้า {name}", key=f"delete_day_{page}", on_click=_delete_page_day, args=(page, date_key),
            disabled=not st.session_state.get(confirm_key),
        )


# =========================================================================
# รอบเก็บข้อมูล 10 ชุดงาน: ครบแล้วดาวน์โหลดทั้ง 3 หน้า จึงเริ่มรอบใหม่
# =========================================================================
# ตัดรอบตามปฏิทินของวันที่ Night: 1–10, 11–20, 21–สิ้นเดือน


def _period(job_day):
    """(วันแรก, วันสุดท้าย) ของรอบที่ชุดงานนั้นอยู่"""
    day = date.fromisoformat(job_day)
    if day.day <= 10:
        first, last = 1, 10
    elif day.day <= 20:
        first, last = 11, 20
    else:
        first, last = 21, calendar.monthrange(day.year, day.month)[1]
    return day.replace(day=first).isoformat(), day.replace(day=last).isoformat()


def _period_text(period):
    first, last = (date.fromisoformat(d) for d in period)
    return f"{first.day}–{last:%d/%m/%Y}"


def _oldest_period(store):
    days = _cycle_dates(store)
    return _period(days[0]) if days else None


def _period_part(store, period):
    return {
        "store_id": store.get("store_id"),
        "records": {
            k: v for k, v in store.get("records", {}).items()
            if _period(_job_date("morning" if k.startswith("morning:") else "history", _record_date(k))) == period
        },
    }


def _cycle_records(store):
    """{(หน้า, วันที่): ข้อมูล} รองรับ key แบบเก่าที่มีแต่วันที่"""
    found = {}
    for key, record in sorted(store.get("records", {}).items(), key=lambda kv: ":" in kv[0]):
        page = "morning" if key.startswith("morning:") else "history"
        found[(page, _record_date(key))] = record
    return found


def _job_date(page, day):
    """ชุดงานนับตามวันของ Night: Morning วันที่ 25 เป็นของชุดงานวันที่ 24"""
    if page != "morning":
        return day
    return (date.fromisoformat(day) - timedelta(days=1)).isoformat()


def _cycle_dates(store):
    return sorted({_job_date(page, day) for page, day in _cycle_records(store)})


def _raw_folder(page, day):
    return REPORT_STORE_PATH.parent / "raw_uploads" / page / day


def _keep_raw_files(page, day, files):
    """เก็บไฟล์ Excel ดิบที่ Import ไว้ เพื่อรวมในไฟล์ชุดงาน"""
    for slot, upload in files.items():
        if upload is None:
            continue
        folder = _raw_folder(page, day) / slot
        try:
            folder.mkdir(parents=True, exist_ok=True)
            for old in folder.iterdir():
                if old.name != Path(upload.name).name:
                    old.unlink()
            (folder / Path(upload.name).name).write_bytes(upload.getvalue())
        except OSError as exc:
            st.sidebar.warning(f"เก็บไฟล์ดิบ {upload.name} ไม่สำเร็จ: {exc}")


def _job_excel(store, night_day, morning_day):
    """Excel ของชุดงาน: ชีตสรุป + ชีตข้อมูลดิบจากไฟล์ที่ Import"""
    keys = (f"history:{night_day}", night_day, f"morning:{morning_day}")
    part = {
        "store_id": store.get("store_id"),
        "records": {k: v for k, v in store.get("records", {}).items() if k in keys},
    }
    book = load_workbook(io.BytesIO(_cycle_excel(part)))
    short = {
        "rp01_1610": "RP01-16", "rp01_2200": "RP01-22", "rp03": "RP03", "rp42": "RP42",
        "close_rp01_new_day": "RP01-NewDay", "close_rp42": "RP42-Close",
    }
    raw_count, failed = 0, []
    for page, day, prefix in (("history", night_day, "Night"), ("morning", morning_day, "Morning")):
        for path in sorted(_raw_folder(page, day).glob("*/*")):
            try:
                frames = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
            except Exception:
                failed.append(path.name)
                continue
            for frame in frames.values():
                sheet = book.create_sheet(f"ดิบ {prefix} {short.get(path.parent.name, path.parent.name)}"[:31])
                for row in frame.itertuples(index=False):
                    sheet.append([
                        None if pd.isna(v) else ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v
                        for v in row
                    ])
                    for cell in sheet[sheet.max_row]:
                        if isinstance(cell.value, str):
                            cell.data_type = "s"  # ห้ามตีความข้อความในไฟล์ดิบเป็นสูตร
                for index in range(1, sheet.max_column + 1):
                    sheet.column_dimensions[get_column_letter(index)].width = 18
            raw_count += 1
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue(), raw_count, failed


def _set_job_done(morning_day, key):
    """จำการยืนยัน "Morning กรอกครบแล้ว" ไว้ในข้อมูล ไม่หายเมื่อเปลี่ยนหน้า"""
    try:
        store = _load_report_store_for_save()
        record = store.get("records", {}).get(f"morning:{morning_day}")
        if record is None:
            return
        record["job_done"] = bool(st.session_state.get(key))
        _write_report_store(store)
    except OSError as exc:
        st.session_state["_cycle_message"] = ("error", f"บันทึกการยืนยันไม่สำเร็จ: {exc}")


def _reopen_period(period):
    """กลับไปแก้ไขรอบเดิมก่อนบันทึก"""
    try:
        store = _load_report_store_for_save()
        part = _period_part(store, period)
        for key, record in part["records"].items():
            if key.startswith("morning:"):
                record.pop("job_done", None)
                st.session_state.pop(f"job_done_{_job_date('morning', _record_date(key))}", None)
        _write_report_store(store)
    except OSError as exc:
        st.session_state["_cycle_message"] = ("error", f"เปิดรอบเดิมไม่สำเร็จ: {exc}")
        return
    last_night = date.fromisoformat(_cycle_dates(part)[-1])
    for prefix, day in (("h", last_night), ("m", last_night + timedelta(days=1))):
        st.session_state[f"{prefix}_date_input"] = day
        st.session_state[f"_remembered_{prefix}_date"] = day


def _show_forced_save(period):
    """ปิดการใช้งานจนกว่าจะบันทึกไฟล์ของรอบนั้นและเริ่มรอบใหม่"""
    store = _load_report_store()
    fingerprint = _fingerprint(store)
    part = _period_part(store, period)
    render_user_admin()
    st.error(f"🔒 ครบรอบ {_period_text(period)} ต้องบันทึกไฟล์ก่อนจึงจะใช้งานต่อได้")
    message = st.session_state.pop("_cycle_message", None)
    if message:
        getattr(st, message[0])(message[1])
    st.download_button(
        "💾 ① บันทึกไฟล์ Excel", _cycle_excel(part), f"DCSB_{period[0]}_{period[1]}.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="force_xlsx", on_click=_mark_downloaded, args=("xlsx", fingerprint),
    )
    ready = st.session_state.get("_cycle_downloaded_xlsx") == fingerprint
    sure = st.checkbox("② เปิดไฟล์ตรวจแล้วว่าใช้ได้", key="force_confirm", disabled=not ready)
    st.button(
        "🔄 ③ เริ่มรอบใหม่", key="force_start", disabled=not (ready and sure),
        on_click=_start_new_cycle, args=(fingerprint, period),
    )
    st.button("✏️ ยังกรอกไม่ครบ กลับไปแก้", key="force_back", on_click=_reopen_period, args=(period,))
    _save_browser_memory()
    st.stop()


def _force_cycle_save():
    """ยืนยัน Morning ของวันสุดท้ายในรอบแล้ว (เช่น Night 10) = ครบรอบ"""
    store = _load_report_store()
    period = _oldest_period(store)
    if not period:
        return
    last_morning = (date.fromisoformat(period[1]) + timedelta(days=1)).isoformat()
    if store.get("records", {}).get(f"morning:{last_morning}", {}).get("job_done"):
        _show_forced_save(period)


def _render_job_package(page, page_date):
    night = page_date - timedelta(days=1) if page == "morning" else page_date
    morning = night + timedelta(days=1)
    night_day, morning_day = night.isoformat(), morning.isoformat()
    store = _load_report_store()
    records = _cycle_records(store)
    history = records.get(("history", night_day), {})
    status = {
        f"Night {night:%d/%m}": any(history.get(f) for f in REPORT_DEFAULTS),
        f"Close JOB {night:%d/%m}": any(history.get(f) for f in CLOSE_DATA_FIELDS),
        f"Morning {morning:%d/%m}": bool(records.get(("morning", morning_day), {}).get("inv_all")),
    }
    ready = all(status.values())
    with st.sidebar.expander(f"🗂️ ชุดงานวันที่ {night:%d/%m/%Y}", expanded=ready):
        for label, done in status.items():
            st.caption(f"{'✅' if done else '⬜'} {label}")
        if not ready:
            st.caption("กรอกครบ 3 หน้าแล้ว ปุ่มบันทึกจะขึ้นที่นี่")
            return
        done_key = f"job_done_{night_day}"
        st.session_state[done_key] = bool(records[("morning", morning_day)].get("job_done"))
        if not st.checkbox("Morning กรอกครบแล้ว", key=done_key, on_change=_set_job_done, args=(morning_day, done_key)):
            return
        data, raw_count, failed = _job_excel(store, night_day, morning_day)
        st.success("ชุดงานครบแล้ว กรุณาบันทึกไฟล์")
        st.download_button(
            "💾 บันทึกชุดงาน (Excel)", data, f"DCSB_job_{night_day}.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="job_xlsx",
        )
        if failed:
            st.warning("ใส่ไฟล์ดิบไม่สำเร็จ: " + ", ".join(failed))
        st.caption(f"มีไฟล์ดิบ {raw_count} ไฟล์")
        if not raw_count:
            st.warning("ไม่พบไฟล์ดิบในแอป · ถ้าต้องการ ให้ Import ไฟล์ของชุดงานนี้อีกครั้ง")


def _cycle_excel(store):
    """ไฟล์ Excel จัดหน้าแบบเดียวกับโปรแกรม: หัวข้ออยู่ซ้าย วันที่เรียงไปทางขวา"""
    records = _cycle_records(store)
    theme = {"Night": "1F3A63", "Morning": "A91E24", "Close JOB": "0E7C86", "PMA TYP": "9D2F67"}
    edge = Side(style="thin", color="C9D3E0")
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    book = Workbook()
    book.remove(book.active)

    def paint(cell, fill=None, bold=False, color="1F2527", align="center", size=11):
        cell.font = Font(name="Tahoma", bold=bold, color=color, size=size)
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
        cell.border = border
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)

    def new_sheet(name, title, headers, widths):
        sheet = book.create_sheet(name)
        sheet.append([title])
        sheet["A1"].font = Font(name="Tahoma", bold=True, size=15, color=theme[name])
        sheet.row_dimensions[1].height = 28
        sheet.append(headers)
        for cell in sheet[2]:
            paint(cell, theme[name], True, "FFFFFF")
        sheet.row_dimensions[2].height = 24
        for index, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        sheet.freeze_panes = "B3"
        sheet.print_title_rows = "2:2"
        sheet.print_title_cols = "A:A"
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.fitToHeight = 0
        return sheet

    def matrix(name, title, days, sections):
        """sections = [(หัวข้อกลุ่ม, [(ชื่อรายการ, ชนิด, ฟังก์ชันอ่านค่าจากวันที่)])]"""
        labels = [date.fromisoformat(d).strftime("%d/%m/%Y") for d in days]
        sheet = new_sheet(name, title, ["รายการ", *labels], [50] + [14] * len(days))
        if not days:
            sheet.append(["ไม่มีข้อมูลในรอบนี้"])
            return
        for group, rows in sections:
            sheet.append([group])
            for column in range(1, len(days) + 2):
                paint(sheet.cell(sheet.max_row, column), "DCE5F0", True, align="left")
            for number, (label, kind, value_of) in enumerate(rows):
                sheet.append([label, *[value_of(day) for day in days]])
                stripe = "F5F8FB" if number % 2 else None
                for cell in sheet[sheet.max_row]:
                    paint(cell, stripe, align="left" if cell.column == 1 else "center")
                    if cell.column == 1:
                        continue
                    if isinstance(cell.value, str):
                        cell.data_type = "s"  # ข้อความที่พิมพ์เอง ห้ามตีความเป็นสูตร
                    elif kind == "pct":
                        cell.number_format = "0.00%"
                    elif cell.value is not None:
                        cell.number_format = "#,##0" if float(cell.value).is_integer() else "#,##0.00"

    def num(record, key):
        return float(record.get(key) or 0)

    # ---------- Night ----------
    night = {}
    for (page, day), record in records.items():
        if page == "history" and any(f in record for f in REPORT_DEFAULTS):
            v = {key: num(record, key) for key in REPORT_DEFAULTS}
            v["base"] = max(0, v["hist_complete"] - v["hist_extra"])
            v["all"] = v["base"] + v["hist_extra"]
            v["not_recv"] = v["hist_not_po"] + v["hist_not_billed"]
            v["pct"] = v["not_recv"] / v["hist_total_recv"] if v["hist_total_recv"] > 0 else 0
            v["po"] = str(record.get("hist_delayed_po_input") or "")
            v["item"] = str(record.get("hist_reject_item_input") or "")
            night[day] = v

    def n(label, key, kind="num"):
        return (label, kind, lambda day: night[day][key])

    matrix("Night", "สรุปงานรับและงานค้างส่ง (Night) · หน่วย Pallets", sorted(night), [
        ("ยอดหลัก", [n("งาน Complete รวมทั้งหมด", "all"), n("งานไม่ได้รับทั้งหมด", "not_recv")]),
        ("ภาพรวมยอดประมาณการและงานรับ", [
            n("ประมาณการรับ (Inventory)", "hist_inv"), n("งานรับทั้งหมด (ประมาณการรับ)", "hist_total_recv")]),
        ("งาน Complete", [
            n("งาน Complete ทั้งหมด (Total Case Qty)", "all"),
            n("งาน Complete จาก RP03 (หักงานนอกรอบแล้ว)", "base"),
            n("งานนอกรอบ Complete (ส่วนย่อย RP03)", "hist_extra")]),
        ("งานค้างส่ง", [
            n("งานไม่ได้รับ (%)", "pct", "pct"), n("เลื่อนส่ง", "hist_delayed"),
            n("Reject / ส่งไม่ครบตาม PO", "hist_not_po"), n("ยังไม่ยื่นบิล", "hist_not_billed"),
            n("งานไม่ได้รับทั้งหมด", "not_recv")]),
        ("รายการที่วางไว้", [n("PO เลื่อนส่ง", "po"), n("Item Reject", "item")]),
    ])

    # ---------- Morning ----------
    morning = {}
    for (page, day), record in records.items():
        if page == "morning":
            v = {key: num(record, key) for key in MORNING_DEFAULTS}
            v["all"] = v["complete_night"] + v["complete_morning"] + v["extra_work"]
            v["left"] = sum(v[k] for k in ("recv_start", "in_transit", "sup_night_missing", "sup_morning_missing"))
            inv = v["inv_all"]
            v["pct_night"] = v["complete_night"] / inv if inv > 0 else 0
            v["pct_left"] = (v["sup_night_missing"] + v["sup_morning_missing"]) / inv if inv > 0 else 0
            morning[day] = v

    def m(label, key, kind="num"):
        return (label, kind, lambda day: morning[day][key])

    matrix("Morning", "สถานการณ์การรับ (Morning) · หน่วย Pallets", sorted(morning), [
        ("ยอดหลัก", [m("ยอดงาน Complete รวมทั้งหมด", "all"), m("Supplier ที่ยังไม่ Check-in", "left")]),
        ("ภาพรวมยอดประมาณการและงานรับ", [
            m("ยอดงานประมาณการรับทั้งหมด", "inv_all"), m("ยอดงานรับกะดึก (18.00-06.00)", "night_received"),
            m("ยอดงานรับกะเช้า (07.00-18.00)", "morning_received")]),
        ("งาน Complete", [
            m("ยอดงาน Complete รับกะดึก (18.00-06.00)", "complete_night"),
            m("ยอดงาน Complete รับกะเช้า (07.00-18.00)", "complete_morning"),
            m("งาน Complete นอกรอบ (RP03)", "extra_work"), m("(%) สรุปยอดงานรับกะดึก", "pct_night", "pct")]),
        ("งานรับคงเหลือ", [
            m("สรุปงานรับคงเหลือทั้งหมด", "left"), m("กำลังลงสินค้า (Receiving Start)", "recv_start"),
            m("InTransit ที่ Check-in แล้ว", "in_transit"),
            m("Supplier ที่ยังไม่มาส่งกะดึก (18.00-06.00)", "sup_night_missing"),
            m("Supplier ที่ยังไม่มาส่งกะเช้า (07.00-18.00)", "sup_morning_missing"),
            m("(%) Supplier ค้างรับรวม", "pct_left", "pct")]),
    ])

    # ---------- Close JOB (ไม่มีข้อมูล = เว้นว่าง) ----------
    close = {
        day: record for (page, day), record in records.items()
        if page == "history" and any(f in record for f in (*CLOSE_DATA_FIELDS, *CLOSE_CHECKLIST_FIELDS))
    }

    def report_value(name, key):
        def read(day):
            for row in close[day].get("close_report") or []:
                if row.get("Report") == name:
                    return float(row.get(key) or 0)
        return read

    def dash(day, part):
        return (close[day].get("close_dashboard") or {}).get(part) or {}

    def one_page(*keys, minus=()):
        def read(day):
            values = dash(day, "one_page")
            if values:
                return sum(num(values, k) for k in keys) - sum(num(values, k) for k in minus)
        return read

    def stored(getter, key):
        def read(day):
            values = getter(day)
            if key in values:
                return values[key] if key == "finish_time" else float(values[key] or 0)
        return read

    def pma(label, key):
        return (label, "num", stored(lambda day: dash(day, "pma_metrics"), key))

    def mis(label, key):
        return (label, "num", stored(lambda day: close[day].get("close_mis") or {}, key))

    def tick(index):
        return lambda day: "✓" if close[day].get(f"close_check_{index}") else "-"

    sections = [
        (f"รายงาน {name}", [
            (label, "num", report_value(name, key))
            for label, key in (("PO", "po"), ("Vendor", "vendor"), ("Item", "item"), ("UOM", "uom"), ("Pallet", "pallet"))
        ])
        for name in ("RP03", "RP01 16.00", "RP01 22.00")
    ]
    sections += [
        ("One page report", [
            ("RP01 22.00 (เช้า)", "num", one_page("22_morning")),
            ("RP01 22.00 (ดึก)", "num", one_page("22_night")),
            ("RP01 16.00 (เช้า)", "num", one_page("16_morning")),
            ("RP01 16.00 (ดึก)", "num", one_page("16_night")),
            ("Pallet rec (เช้า)", "num", one_page("16_morning", minus=("22_morning",))),
            ("Pallet rec (ดึก)", "num", one_page("16_night", minus=("22_night",))),
            ("Total Pallet rec. one page", "num", one_page("16_morning", "16_night", minus=("22_morning", "22_night")))]),
        ("MIS 02.00 AM", [
            mis("Pallets RP01 16.00 (ดึก)", "rp01_night_pallet"), mis("Pallet 02.00-05.00 am.", "rp01_0205_pallet"),
            mis("Pallet 02.00-05.00 (RP42)", "rp42_pallet"), mis("PO RP01 16.00 (ดึก)", "rp01_night_po"),
            mis("PO 02.00-05.00 am.", "rp01_0205_po"), mis("PO 02.00-05.00 (RP42)", "rp42_po")]),
        ("PMA TYP SUMMARY", [
            ("พาเลทรวมรับรวม", "num", one_page("16_morning", "16_night", minus=("22_morning", "22_night"))),
            ("พาเลทรับกะเช้า", "num", one_page("16_morning", minus=("22_morning",))),
            ("พาเลทรับกะดึก", "num", one_page("16_night", minus=("22_night",))),
            pma("เวลารับจบงาน", "finish_time"), pma("งานค้าง (พาเลท)", "remaining"), pma("เลื่อนส่ง", "delayed")]),
        ("Check list", [(label, "text", tick(i)) for i, label in enumerate(CLOSE_CHECKLIST, 1)]),
    ]
    matrix("Close JOB", "Close JOB", sorted(close), sections)

    # ---------- PMA TYP ----------
    sheet = new_sheet("PMA TYP", "PALLETS PMA TYP", ["วันที่", "PMA", "PMA TYP", "PMA Number", "Pallets", "%"],
                      [14, 8, 45, 55, 12, 10])
    for day in sorted(close):
        rows = (close[day].get("close_dashboard") or {}).get("pma_rows") or []
        total = sum(num(row, "pallet") for row in rows)
        for row in rows:
            sheet.append([
                date.fromisoformat(day).strftime("%d/%m/%Y"), row.get("pma_count", 0), str(row.get("type", "")),
                str(row.get("pma", "")), num(row, "pallet"), num(row, "pallet") / total if total else 0,
            ])
            for cell in sheet[sheet.max_row]:
                paint(cell, align="left" if cell.column in (3, 4) else "center")
            sheet.cell(sheet.max_row, 5).number_format = "#,##0"
            sheet.cell(sheet.max_row, 6).number_format = "0.0%"

    # ชีตซ่อนสำหรับกู้คืนข้อมูลกลับเข้าโปรแกรมจากไฟล์ Excel นี้
    hidden = book.create_sheet("_backup")
    hidden.sheet_state = "hidden"
    text = json.dumps(store, ensure_ascii=False, default=_json_default)
    for start in range(0, len(text), 30000):
        hidden.cell(start // 30000 + 1, 1, text[start:start + 30000]).data_type = "s"

    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def _mark_downloaded(kind, fingerprint):
    st.session_state[f"_cycle_downloaded_{kind}"] = fingerprint


def _start_new_cycle(fingerprint, period):
    """ย้ายข้อมูลของรอบที่บันทึกแล้วไปไฟล์ archive · ข้อมูลรอบอื่นยังอยู่"""
    try:
        store = _load_report_store_for_save()
        if _fingerprint(store) != fingerprint:
            st.session_state["_cycle_message"] = ("warning", "ข้อมูลเพิ่งเปลี่ยน กรุณาบันทึกไฟล์ใหม่อีกครั้ง")
            return
        part = _period_part(store, period)
        stamp = pd.Timestamp.now().strftime("%Y%m%d-%H%M%S")
        archive = REPORT_STORE_PATH.with_name(f"daily_reports.archive-{period[0]}_{period[1]}-{stamp}.json")
        with archive.open("w", encoding="utf-8") as stream:
            json.dump(part, stream, ensure_ascii=False, indent=2, default=_json_default)
        records = {k: v for k, v in store.get("records", {}).items() if k not in part["records"]}
        remaining = {"records": records, "store_id": store.get("store_id")}
        for pointer, is_morning in (("latest_date", False), ("morning_latest_date", True)):
            remaining[pointer] = max(
                (_record_date(k) for k in records if k.startswith("morning:") == is_morning), default=""
            )
        _write_report_store(remaining)
    except OSError as exc:
        st.session_state["_cycle_message"] = ("error", f"เริ่มรอบใหม่ไม่สำเร็จ: {exc}")
        return
    for key in part["records"]:
        reset_key = f"_upload_reset_{_record_date(key)}"
        st.session_state[reset_key] = st.session_state.get(reset_key, 0) + 1
    st.session_state.pop("_loaded_history_detail_date", None)
    st.session_state["_cycle_message"] = ("success", f"บันทึกรอบ {_period_text(period)} แล้ว · เริ่มรอบใหม่ได้")


def _fingerprint(store):
    text = json.dumps(store.get("records", {}), sort_keys=True, default=_json_default)
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _restore_backup(upload):
    """เติมข้อมูลจากไฟล์สำรอง โดยไม่เขียนทับค่าที่มีอยู่แล้ว"""
    try:
        if upload.name.lower().endswith(".xlsx"):
            sheet = load_workbook(io.BytesIO(upload.getvalue()), read_only=True)["_backup"]
            data = json.loads("".join(row[0] for row in sheet.iter_rows(values_only=True)))
        else:
            data = json.loads(upload.getvalue().decode("utf-8"))
        incoming = data["records"]
        if not all(isinstance(v, dict) for v in incoming.values()):
            raise ValueError
        for key in incoming:
            date.fromisoformat(_record_date(key))
        store = _load_report_store_for_save()
        records = store.setdefault("records", {})
        for key, record in incoming.items():
            records[key] = {**record, **records.get(key, {})}
        for pointer, is_morning in (("latest_date", False), ("morning_latest_date", True)):
            store[pointer] = max(
                (_record_date(k) for k in records if k.startswith("morning:") == is_morning), default=""
            )
        _write_report_store(store)
        st.session_state.pop("_loaded_history_detail_date", None)
        st.session_state["_cycle_message"] = ("success", f"กู้คืนแล้ว {len(incoming)} รายการ")
    except Exception as exc:
        st.session_state["_cycle_message"] = ("error", f"กู้คืนไม่สำเร็จ ตรวจว่าเป็นไฟล์ที่ดาวน์โหลดจากโปรแกรมนี้ · {exc}")


def _render_cycle_tools():
    store = _load_report_store()
    days = _cycle_dates(store)
    message = st.session_state.pop("_cycle_message", None)
    if message:
        getattr(st.sidebar, message[0])(message[1])
    period = _oldest_period(store)
    title = f"📦 รอบ {_period_text(period)}" if period else "📦 ข้อมูลรอบนี้"
    with st.sidebar.expander(title):
        if period:
            part = _period_part(store, period)
            st.caption(f"มีข้อมูล {len(_cycle_dates(part))} ชุดงาน · ครบรอบแล้วระบบจะบังคับให้บันทึกไฟล์")
            st.download_button(
                "⬇️ Excel ของรอบนี้ (ใช้กู้คืนได้)", _cycle_excel(part), f"DCSB_{period[0]}_{period[1]}.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="cycle_xlsx",
            )
        backup = st.file_uploader("กู้คืนจากไฟล์ Excel ที่บันทึกไว้", type=["xlsx", "json"], key="cycle_restore")
        if backup is not None:
            st.button("กู้คืนข้อมูล", key="cycle_restore_go", on_click=_restore_backup, args=(backup,))


def _require_download_before_new_day(chosen_date, page="history"):
    """เลือกวันของรอบใหม่ ต้องบันทึกไฟล์รอบเก่าก่อน"""
    period = _oldest_period(_load_report_store())
    if not period:
        return
    if _period(_job_date(page, chosen_date.strftime("%Y-%m-%d"))) > period:
        _show_forced_save(period)


def _bangkok_today():
    return pd.Timestamp.now(tz="Asia/Bangkok").date()


def _page_date(page_id):
    """วันที่ที่เลือกของหน้านั้น (ต้องรู้ก่อนสร้างช่อง Import)"""
    prefix = "m" if page_id == "morning" else "h"
    chosen = st.session_state.get(f"{prefix}_date_input") or st.session_state.get(f"_remembered_{prefix}_date")
    if chosen:
        return chosen
    latest = REPORT_STORE.get("morning_latest_date" if page_id == "morning" else "latest_date")
    today = _bangkok_today()
    return min(date.fromisoformat(latest), today) if latest else today


def _upload_slot(day):
    """ชื่อชุดช่องอัปโหลดของวันนั้น (เปลี่ยนเลขหลังลบข้อมูล เพื่อล้างไฟล์ที่ค้างอยู่)"""
    return f"{day:%Y%m%d}_{st.session_state.get(f'_upload_reset_{day:%Y-%m-%d}', 0)}"


def _report_dates_from_upload(upload, required_headers, date_column):
    """อ่านวันที่ทั้งหมดจากคอลัมน์วันที่ของรายงาน ไม่ใช้ Report Date บนหัวกระดาษ"""
    if upload is None:
        return []
    frame = _read_report(upload, required_headers)
    column = _column(frame, date_column)
    dates = frame[column].map(_date_value)
    return sorted(set(value for value in dates if value is not None))


def _validate_night_report_dates(files, chosen_date):
    """Night ต้องใช้วันที่เดียวกันทั้ง RP01 16.00, RP01 22.00 และ RP03"""
    specs = (
        ("rp01_1610", "RP01 16.00", ("Pallets Qty", "P/O", "Delivery Date"), "Delivery Date"),
        ("rp01_2200", "RP01 22.00", ("Pallets Qty", "P/O", "Delivery Date"), "Delivery Date"),
        ("rp03", "RP03", ("Total Case Qty (iLPNs)", "Verified Date"), "Verified Date"),
    )
    errors = []
    actual_dates = {}
    for key, label, required, date_column in specs:
        upload = files.get(key)
        if upload is None:
            continue
        try:
            dates = _report_dates_from_upload(upload, required, date_column)
        except Exception as exc:
            errors.append(f"{label} ({upload.name}): อ่านคอลัมน์ {date_column} ไม่ได้ ({exc})")
            continue
        if not dates:
            errors.append(f"{label} ({upload.name}): ไม่พบวันที่ในคอลัมน์ {date_column}")
            continue
        actual_dates[label] = dates
        if len(dates) > 1:
            date_text = ", ".join(d.strftime("%d/%m/%Y") for d in dates)
            errors.append(f"{label} มีข้อมูลหลายวันในไฟล์เดียว: {date_text}")
        if any(d != chosen_date for d in dates):
            date_text = ", ".join(d.strftime("%d/%m/%Y") for d in dates)
            errors.append(
                f"{label} เป็นวันที่ {date_text} แต่เลือกวันที่ {chosen_date:%d/%m/%Y}"
            )

    # ตรวจซ้ำระหว่างรายงานที่อัปโหลด แม้ผู้ใช้เลือกวันตรงกับไฟล์บางชุดก็ตาม
    if len(actual_dates) > 1:
        first_label, first_dates = next(iter(actual_dates.items()))
        first_set = set(first_dates)
        for label, dates in list(actual_dates.items())[1:]:
            if set(dates) != first_set:
                errors.append(
                    f"วันที่ {first_label} ({', '.join(d.strftime('%d/%m/%Y') for d in first_dates)}) "
                    f"ไม่ตรงกับ {label} ({', '.join(d.strftime('%d/%m/%Y') for d in dates)})"
                )
    return errors


def _step(key):
    return 1.0 if isinstance(st.session_state.get(key), float) else 1


# ตั้งค่าหน้าเว็บแดชบอร์ดหลัก
st.set_page_config(
    page_title="DCSB Distribution Center Morning Report",
    page_icon="🟦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# =========================================================================
# ระบบ Login + จัดการ User / Password
# ข้อมูลผู้ใช้เก็บในไฟล์ users.json ข้างไฟล์นี้ · ลืมรหัสทุกบัญชี: ลบ users.json แล้วรันใหม่
# =========================================================================
import hmac
import secrets
import time as _time

USER_STORE_PATH = Path(__file__).with_name("users.json")
DEFAULT_USERS = {}
MIN_PASSWORD_LENGTH = 4
USERNAME_PATTERN = re.compile(r"^\S{2,32}$")
_ITERATIONS = 200_000
_SESSION_KEY = "auth_user"
_FLASH_KEY = "_auth_flash"


# =========================================================================
# เก็บ / อ่าน / ตรวจรหัสผ่าน
# =========================================================================
def _hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), bytes.fromhex(salt), _ITERATIONS
    )
    return {"salt": salt, "hash": digest.hex()}


def _verify_password(password, record):
    try:
        expected = _hash_password(password or "", record["salt"])["hash"]
        return hmac.compare_digest(expected, record["hash"])
    except (KeyError, TypeError, ValueError):
        return False


def save_users(users):
    temp_path = USER_STORE_PATH.with_suffix(".json.tmp")
    with temp_path.open("w", encoding="utf-8") as stream:
        json.dump({"users": users}, stream, ensure_ascii=False, indent=2)
    temp_path.replace(USER_STORE_PATH)


def load_users():
    if not USER_STORE_PATH.exists():
        bootstrap_password = os.environ.get("DCSB_DEFAULT_PASSWORD", "")
        try:
            bootstrap_password = bootstrap_password or st.secrets.get("DCSB_DEFAULT_PASSWORD", "")
        except Exception:
            pass
        if not bootstrap_password:
            st.error("ยังไม่ได้ตั้งค่า DCSB_DEFAULT_PASSWORD ใน Secrets หรือ Environment Variables")
            st.stop()
        users = {"DCSB": _hash_password(bootstrap_password)}
        save_users(users)
        return users
    try:
        with USER_STORE_PATH.open("r", encoding="utf-8") as stream:
            users = json.load(stream).get("users")
        if isinstance(users, dict) and users:
            return users
    except (OSError, ValueError, TypeError, AttributeError):
        pass
    # ไฟล์เสีย: ไม่รีเซ็ตเป็นรหัสเริ่มต้นเองเพื่อป้องกันการสร้างบัญชีโดยไม่ตั้งใจ
    st.error(
        f"ไฟล์ผู้ใช้ {USER_STORE_PATH.name} เสียหาย · "
        "ลบไฟล์นี้แล้วรันใหม่เพื่อกลับไปใช้ผู้ใช้เริ่มต้น"
    )
    st.stop()


def _find_user(users, name):
    """หา User แบบไม่สนตัวพิมพ์เล็ก/ใหญ่ (รหัสผ่านยังสนตัวพิมพ์)"""
    key = str(name or "").strip().casefold()
    return next((u for u in users if u.casefold() == key), None)


def _username_error(users, name, ignore=None):
    if not USERNAME_PATTERN.match(name):
        return "ชื่อผู้ใช้ต้องยาว 2–32 ตัวอักษร และไม่มีช่องว่าง"
    existing = _find_user(users, name)
    if existing is not None and existing != ignore:
        return f"มีผู้ใช้ชื่อ {existing} อยู่แล้ว"
    return None


def _password_error(password, confirm):
    if len(password) < MIN_PASSWORD_LENGTH:
        return f"รหัสผ่านต้องยาวอย่างน้อย {MIN_PASSWORD_LENGTH} ตัวอักษร"
    if password != confirm:
        return "รหัสผ่านใหม่ทั้งสองช่องไม่ตรงกัน"
    return None


def _flash(kind, message):
    st.session_state[_FLASH_KEY] = (kind, message)
    st.rerun()


# =========================================================================
# หน้า Login
# =========================================================================
LOGIN_CSS = """
<style>
[data-testid="stSidebar"], [data-testid="collapsedControl"], [data-testid="stSidebarCollapsedControl"],
[data-testid="stSidebarCollapsedControl"]:has(button[aria-label="Open sidebar"]),
button[aria-label="Open sidebar"] { display:none !important; }
.login-head { text-align:center; margin:9vh 0 14px; }
.login-logo { width:62px; height:62px; margin:0 auto 10px; border-radius:18px; display:grid; place-items:center;
  background:linear-gradient(145deg,#4a4dff,#2e8bff); border:2px solid #2a2cc9;
  box-shadow:0 10px 20px rgba(58,61,255,.35), inset 2px 2px 4px rgba(255,255,255,.35); }
.login-logo svg { width:34px; height:34px; }
.login-title { color:#2d3650; font-size:1.35rem; font-weight:700; }
.login-desc { color:#5b6b8c; font-size:.9rem; line-height:1.5; margin:4px 0 6px; }
.login-sub { color:#8590a6; font-size:.82rem; }
[data-testid="stForm"] { background:linear-gradient(145deg,#eef2f8,#e1e7f0); border:2px solid #5f77a6;
  border-radius:22px; padding:1.2rem 1.3rem; box-shadow:0 12px 24px rgba(87,103,129,.16); }
[data-testid="stFormSubmitButton"] > button { background:linear-gradient(135deg,#3a3dff,#2e8bff); color:#fff;
  border:0; border-radius:14px; font-weight:600; box-shadow:0 8px 16px rgba(58,61,255,.28); }
[data-testid="stFormSubmitButton"] > button:hover { color:#fff; filter:brightness(1.07); }
</style>
"""

LOGO_SVG = (
    '<svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="1.7" stroke-linecap="round" '
    'stroke-linejoin="round"><path d="M12 2.8 20 7v10l-8 4.2L4 17V7z"/><path d="M4 7l8 4.2L20 7"/>'
    '<path d="M12 11.2v10"/></svg>'
)


# ---------- ออกจากระบบอัตโนมัติเมื่อไม่ได้ใช้งาน ----------
IDLE_TIMEOUT_SECONDS = 60 * 60  # 1 ชั่วโมง (แก้ตัวเลขนี้เพื่อเปลี่ยนเวลา)
_IDLE_KEY = "_auth_last_activity"
_IDLE_NOTICE_KEY = "_auth_idle_notice"


def idle_expired():
    """True ถ้าไม่ได้ใช้งานเกินกำหนด ถ้ายังไม่เกินจะต่อเวลาให้ใหม่ (เรียกทุกครั้งที่มีการใช้งาน)"""
    now = _time.time()
    last = st.session_state.get(_IDLE_KEY)
    if last is not None and now - last > IDLE_TIMEOUT_SECONDS:
        return True
    st.session_state[_IDLE_KEY] = now
    return False


def show_idle_notice():
    if st.session_state.pop(_IDLE_NOTICE_KEY, False):
        st.info("ออกจากระบบอัตโนมัติแล้ว เพราะไม่ได้ใช้งานเกิน 1 ชั่วโมง · กรุณาเข้าสู่ระบบใหม่")


def _idle_countdown():
    left = IDLE_TIMEOUT_SECONDS - (_time.time() - st.session_state.get(_IDLE_KEY, _time.time()))
    if left <= 0:
        try:
            st.rerun(scope="app")
        except TypeError:
            st.rerun()
    st.caption(f"⏱️ ออกจากระบบอัตโนมัติถ้าไม่ใช้งานอีก {int(left // 60) + 1} นาที")


# ตรวจทุก 1 นาทีแม้ไม่มีใครแตะหน้าจอ (ต้องใช้ Streamlit 1.37 ขึ้นไป · รุ่นเก่าจะตรวจตอนกดครั้งถัดไปแทน)
idle_watch = st.fragment(run_every=60)(_idle_countdown) if hasattr(st, "fragment") else _idle_countdown


# ---------- จดจำบัญชีที่เคยเข้าใช้ในเครื่องนี้ (Remember me) ----------
# เบราว์เซอร์เก็บแค่ "กุญแจสุ่ม" ไว้ใน cookie ไม่ได้เก็บรหัสผ่านจริง
# กุญแจจะใช้ไม่ได้ทันทีเมื่อเปลี่ยนรหัสผ่าน / ลบหรือเปลี่ยนชื่อ User / ครบ REMEMBER_DAYS วัน
# ต้องใช้ Streamlit 1.42 ขึ้นไป (รุ่นเก่าจะซ่อนฟีเจอร์นี้เอง ส่วนอื่นใช้ได้ปกติ)
REMEMBER_DAYS = 30
REMEMBER_COOKIE = "dcsb_morning_remember"
_RM_LIST = "_remember_tokens"
_RM_PENDING = "_remember_cookie_pending"
_RM_MAX = 5  # จำได้สูงสุดกี่บัญชีต่อเครื่อง


def remember_supported():
    try:
        return st.context.cookies is not None
    except Exception:
        return False


def _token_hash(token):
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def browser_tokens():
    if _RM_LIST not in st.session_state:
        raw = (st.context.cookies.get(REMEMBER_COOKIE) or "") if remember_supported() else ""
        st.session_state[_RM_LIST] = [t for t in raw.split(".") if re.fullmatch(r"[0-9a-f]{64}", t)][:_RM_MAX]
    return list(st.session_state[_RM_LIST])


def _set_browser_tokens(tokens):
    st.session_state[_RM_LIST] = tokens[:_RM_MAX]
    st.session_state[_RM_PENDING] = True


def write_remember_cookie():
    """เขียน cookie ลงเบราว์เซอร์เมื่อรายการบัญชีที่จำไว้เปลี่ยน"""
    if not st.session_state.pop(_RM_PENDING, False):
        return
    value = ".".join(st.session_state.get(_RM_LIST, []))
    age = REMEMBER_DAYS * 86400 if value else 0
    components.html(
        "<script>window.parent.document.cookie = "
        f"'{REMEMBER_COOKIE}={value}; path=/; max-age={age}; SameSite=Lax';</script>",
        height=0,
    )


def remembered_accounts():
    """[(token, user)] เฉพาะที่ยังใช้ได้ และล้างตัวที่หมดอายุออก"""
    tokens = browser_tokens()
    found = []
    for token in tokens:
        user = _rm_lookup(_token_hash(token))
        if user is None:
            _rm_delete(_token_hash(token))
        else:
            found.append((token, user))
    if len(found) != len(tokens):
        _set_browser_tokens([t for t, _ in found])
    return found


def remember_login(user):
    keep = []
    for token in browser_tokens():
        other = _rm_lookup(_token_hash(token))
        if other is not None and _rm_ident(other) == _rm_ident(user):
            _rm_delete(_token_hash(token))  # แทนที่กุญแจเก่าของคนเดิม
        elif other is not None:
            keep.append(token)
    token = secrets.token_hex(32)
    _rm_save(_token_hash(token), user)
    _set_browser_tokens([token] + keep)


def forget_token(token):
    _rm_delete(_token_hash(token))
    _set_browser_tokens([t for t in browser_tokens() if t != token])


def render_quick_login(do_sign_in):
    """ปุ่มเข้าสู่ระบบคลิกเดียว สำหรับบัญชีที่เคยเข้าใช้ในเครื่องนี้"""
    accounts = remembered_accounts()
    if not accounts:
        return
    st.caption("บัญชีที่เคยเข้าใช้ในเครื่องนี้ · กดเพื่อเข้าสู่ระบบ")
    for i, (token, user) in enumerate(accounts):
        if st.button(f"▶ เข้าสู่ระบบเป็น {_rm_name(user)}", key=f"rm_go_{i}", use_container_width=True):
            _rm_delete(_token_hash(token))
            _rm_save(_token_hash(token), user)  # ต่ออายุอีก REMEMBER_DAYS วัน
            do_sign_in(user)
            st.rerun()
    with st.expander("ลืมบัญชีในเครื่องนี้ (สำหรับเครื่องที่ใช้ร่วมกัน)"):
        for i, (token, user) in enumerate(accounts):
            if st.button(f"🗑️ ลืม {_rm_name(user)}", key=f"rm_forget_{i}", use_container_width=True):
                forget_token(token)
                st.rerun()
    st.caption("หรือเข้าสู่ระบบด้วยบัญชีอื่น")


_REMEMBER_PATH = USER_STORE_PATH.with_name("remember.json")


def _rm_load():
    try:
        with _REMEMBER_PATH.open("r", encoding="utf-8") as stream:
            data = json.load(stream)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _rm_store(data):
    temp_path = _REMEMBER_PATH.with_suffix(".json.tmp")
    with temp_path.open("w", encoding="utf-8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)
    temp_path.replace(_REMEMBER_PATH)


def _rm_save(token_hash, user):
    now = int(_time.time())
    data = {k: v for k, v in _rm_load().items() if v.get("expires", 0) >= now}
    data[token_hash] = {"user": user, "stamp": load_users()[user]["hash"],
                        "expires": now + REMEMBER_DAYS * 86400}
    _rm_store(data)


def _rm_lookup(token_hash):
    record = _rm_load().get(token_hash)
    if not isinstance(record, dict) or record.get("expires", 0) < _time.time():
        return None
    user_record = load_users().get(record.get("user"))
    if user_record and hmac.compare_digest(user_record.get("hash", ""), str(record.get("stamp", ""))):
        return record["user"]
    return None


def _rm_delete(token_hash):
    data = _rm_load()
    if data.pop(token_hash, None) is not None:
        _rm_store(data)


def _rm_ident(user):
    return user.casefold()


def _rm_name(user):
    return user


def _sign_in(user):
    st.session_state[_SESSION_KEY] = user
    st.session_state[_IDLE_KEY] = _time.time()

def require_login():
    """แสดงหน้า Login จนกว่าจะเข้าสู่ระบบสำเร็จ แล้วคืนชื่อผู้ใช้ที่ล็อกอินอยู่"""
    users = load_users()
    current = st.session_state.get(_SESSION_KEY)
    if current in users:
        if not idle_expired():
            return current
        st.session_state[_IDLE_NOTICE_KEY] = True
    st.session_state.pop(_SESSION_KEY, None)
    st.session_state.pop(_IDLE_KEY, None)  # ผู้ใช้ถูกลบ/เปลี่ยนชื่อไปแล้ว

    st.markdown(LOGIN_CSS, unsafe_allow_html=True)
    _, middle, _ = st.columns([1, 1.1, 1])
    with middle:
        st.markdown(
            f'<div class="login-head"><div class="login-logo">{LOGO_SVG}</div>'
            '<div class="login-title">รายงานสถานการณ์การรับสินค้า</div>'
            '<div class="login-desc">สรุปงานรับ · งานค้างส่ง · สถานการณ์กะเช้า<br>ศูนย์กระจายสินค้า DCSB</div>'
            '<div class="login-sub">🔒 กรุณาเข้าสู่ระบบเพื่อใช้งาน</div></div>',
            unsafe_allow_html=True,
        )
        show_idle_notice()
        render_quick_login(_sign_in)
        with st.form("login_form"):
            username = st.text_input("ชื่อผู้ใช้ (User)")
            password = st.text_input("รหัสผ่าน (Password)", type="password")
            remember_me = remember_supported() and st.checkbox(
                f"จดจำฉันในเครื่องนี้ ({REMEMBER_DAYS} วัน)", value=True)
            submitted = st.form_submit_button("🔐 เข้าสู่ระบบ", use_container_width=True)
        if submitted:
            key = _find_user(users, username)
            if key is not None and _verify_password(password, users[key]):
                _sign_in(key)
                if remember_me:
                    remember_login(key)
                st.rerun()
            _time.sleep(1)  # ชะลอการเดารหัสผ่าน
            st.error("ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง")
    write_remember_cookie()
    st.stop()


# =========================================================================
# แถบข้าง: ออกจากระบบ + จัดการ User / Password
# =========================================================================
def render_user_admin():
    me = st.session_state.get(_SESSION_KEY)
    sb = st.sidebar
    sb.markdown(f'<div class="sb-label">ระบบ · 👤 {html.escape(str(me))}</div>', unsafe_allow_html=True)
    is_open = st.session_state.get("_show_user_admin", False)
    with sb.container(key="sys_tiles"):
        col_user, col_out = st.columns(2)
        with col_user.container(key="sys_user_on" if is_open else "sys_user"):
            if st.button("🔐  \nUser / Password", key="user_admin_toggle", use_container_width=True):
                st.session_state["_show_user_admin"] = not is_open
                st.rerun()
        with col_out.container(key="sys_logout"):
            if st.button("🚪  \nออกจากระบบ", key="auth_logout", use_container_width=True):
                st.session_state.pop(_SESSION_KEY, None)
                st.session_state.pop("_show_user_admin", None)
                st.rerun()
    with sb:
        idle_watch()
        write_remember_cookie()

    if not is_open:
        return
    with sb.container(border=True):
        flash = st.session_state.pop(_FLASH_KEY, None)
        if flash:
            getattr(st, flash[0])(flash[1])

        users = load_users()
        names = list(users)
        st.caption(f"ผู้ใช้ทั้งหมด {len(names)} คน: " + ", ".join(names))
        tab_edit, tab_add, tab_del = st.tabs(["แก้ไข", "เพิ่ม", "ลบ"])

        # ---------- แก้ไขชื่อผู้ใช้ / รหัสผ่าน ----------
        with tab_edit:
            with st.form("auth_edit_form", clear_on_submit=True):
                target = st.selectbox("เลือกผู้ใช้", names, index=names.index(me) if me in names else 0)
                new_name = st.text_input("ชื่อผู้ใช้ใหม่", placeholder="เว้นว่างถ้าไม่เปลี่ยน")
                new_pw = st.text_input("รหัสผ่านใหม่", type="password", placeholder="เว้นว่างถ้าไม่เปลี่ยน")
                new_pw2 = st.text_input("ยืนยันรหัสผ่านใหม่", type="password")
                my_pw = st.text_input(f"รหัสผ่านของคุณ ({me}) เพื่อยืนยัน", type="password")
                if st.form_submit_button("💾 บันทึกการแก้ไข", use_container_width=True):
                    new_name = new_name.strip()
                    if not _verify_password(my_pw, users.get(me, {})):
                        st.error("รหัสผ่านยืนยันของคุณไม่ถูกต้อง")
                    elif not new_name and not new_pw:
                        st.warning("ยังไม่ได้กรอกชื่อหรือรหัสผ่านใหม่")
                    elif new_name and new_name != target and (err := _username_error(users, new_name, ignore=target)):
                        st.error(err)
                    elif new_pw and (err := _password_error(new_pw, new_pw2)):
                        st.error(err)
                    else:
                        record = _hash_password(new_pw) if new_pw else users[target]
                        final_name = new_name or target
                        users = {(final_name if u == target else u): (record if u == target else r)
                                 for u, r in users.items()}
                        save_users(users)
                        if target == me:
                            st.session_state[_SESSION_KEY] = final_name
                        _flash("success", f"แก้ไขผู้ใช้ {final_name} เรียบร้อย")

        # ---------- เพิ่มผู้ใช้ ----------
        with tab_add:
            with st.form("auth_add_form", clear_on_submit=True):
                add_name = st.text_input("ชื่อผู้ใช้")
                add_pw = st.text_input("รหัสผ่าน", type="password")
                add_pw2 = st.text_input("ยืนยันรหัสผ่าน", type="password")
                my_pw = st.text_input(f"รหัสผ่านของคุณ ({me}) เพื่อยืนยัน", type="password")
                if st.form_submit_button("➕ เพิ่มผู้ใช้", use_container_width=True):
                    add_name = add_name.strip()
                    if not _verify_password(my_pw, users.get(me, {})):
                        st.error("รหัสผ่านยืนยันของคุณไม่ถูกต้อง")
                    elif err := (_username_error(users, add_name) or _password_error(add_pw, add_pw2)):
                        st.error(err)
                    else:
                        users[add_name] = _hash_password(add_pw)
                        save_users(users)
                        _flash("success", f"เพิ่มผู้ใช้ {add_name} เรียบร้อย")

        # ---------- ลบผู้ใช้ ----------
        with tab_del:
            if len(names) <= 1:
                st.info("ต้องมีผู้ใช้อย่างน้อย 1 คน จึงลบไม่ได้ · เพิ่มผู้ใช้ใหม่ก่อน")
            else:
                with st.form("auth_del_form", clear_on_submit=True):
                    target = st.selectbox("เลือกผู้ใช้ที่จะลบ", names)
                    my_pw = st.text_input(f"รหัสผ่านของคุณ ({me}) เพื่อยืนยัน", type="password")
                    sure = st.checkbox("ยืนยันการลบ (ย้อนกลับไม่ได้)")
                    if st.form_submit_button("🗑️ ลบผู้ใช้", use_container_width=True):
                        if not _verify_password(my_pw, users.get(me, {})):
                            st.error("รหัสผ่านยืนยันของคุณไม่ถูกต้อง")
                        elif not sure:
                            st.warning("กรุณาติ๊กยืนยันการลบก่อน")
                        else:
                            users.pop(target, None)
                            save_users(users)
                            if target == me:
                                st.session_state.pop(_SESSION_KEY, None)
                            _flash("success", f"ลบผู้ใช้ {target} เรียบร้อย")

# =========================================================================
# จำตัวเลขไว้ในเบราว์เซอร์ด้วย: แอปรีสตาร์ตแล้วเติมกลับให้อัตโนมัติ
# =========================================================================
BROWSER_MEMORY_HTML = """<!DOCTYPE html><html><body><script>
const KEY = "dcsb_report_store";
const send = (type, extra) => window.parent.postMessage({isStreamlitMessage: true, type, ...extra}, "*");
window.addEventListener("message", (event) => {
  if (event.data.type !== "streamlit:render") return;
  const args = event.data.args;
  if (args.mode === "read") {
    let text = "";
    try { text = window.localStorage.getItem(KEY) || ""; } catch (e) {}
    send("streamlit:setComponentValue", {value: {text}, dataType: "json"});
  } else {
    try { window.localStorage.setItem(KEY, args.text); } catch (e) {}
  }
});
send("streamlit:componentReady", {apiVersion: 1});
send("streamlit:setFrameHeight", {height: 0});
</script></body></html>"""


def _browser_memory(**kwargs):
    folder = Path(tempfile.gettempdir()) / "dcsb_browser_memory"
    folder.mkdir(exist_ok=True)
    page = folder / "index.html"
    if not page.exists() or page.read_text(encoding="utf-8") != BROWSER_MEMORY_HTML:
        page.write_text(BROWSER_MEMORY_HTML, encoding="utf-8")
    return components.declare_component("dcsb_browser_memory", path=str(folder))(**kwargs)


def _merge_browser_copy(text):
    """เติมวันที่ที่หายไปจากสำเนาในเบราว์เซอร์ เมื่อไฟล์ข้อมูลของแอปถูกสร้างใหม่"""
    try:
        copy = json.loads(text)
        incoming = {
            k: v for k, v in copy["records"].items()
            if isinstance(v, dict) and date.fromisoformat(_record_date(k))
        }
    except (ValueError, KeyError, TypeError, AttributeError):
        return 0
    store = _load_report_store_for_save()
    # รหัสตรงกัน = แอปยังไม่ถูกล้าง ข้อมูลของแอปถูกต้องที่สุด (รวมถึงรายการที่ตั้งใจลบ)
    if not incoming or (store.get("store_id") and store.get("store_id") == copy.get("store_id")):
        return 0
    records = store.setdefault("records", {})
    added = 0
    for key, record in incoming.items():
        added += key not in records
        records[key] = {**record, **records.get(key, {})}
    for pointer, is_morning in (("latest_date", False), ("morning_latest_date", True)):
        store[pointer] = max(
            (_record_date(k) for k in records if k.startswith("morning:") == is_morning), default=""
        )
    _write_report_store(store)
    return added


def _load_browser_memory():
    """ต้องทำก่อนอ่านหรือบันทึกข้อมูลใด ๆ ของรอบการเปิดหน้า"""
    if st.session_state.get("_browser_checked"):
        return
    reply = _browser_memory(mode="read", key="browser_memory_read", default=None)
    if reply is None:
        st.info("กำลังโหลดตัวเลขที่จำไว้…")
        if not st.button("ข้าม (ไม่โหลดจากเบราว์เซอร์)"):
            st.stop()
    else:
        try:
            added = _merge_browser_copy(reply.get("text") or "")
        except OSError as exc:
            st.error(f"โหลดตัวเลขที่จำไว้ไม่สำเร็จ: {exc}")
            st.stop()
        if added:
            st.toast(f"เติมข้อมูลที่จำไว้กลับมา {added} รายการ")
    st.session_state["_browser_checked"] = True


def _save_browser_memory():
    store = _load_report_store()
    if store.get("records") or store.get("store_id"):
        text = json.dumps(store, ensure_ascii=False, default=_json_default)
        with st.sidebar:
            _browser_memory(mode="write", text=text, key="browser_memory_write")


require_login()
_load_browser_memory()

REPORT_STORE = _load_report_store()

# ชุดสีโทนน้ำเงิน-เทาฟ้า ตามธีม Soft UI
RAINBOW = [
    "#3a3dff", "#2e8bff", "#7b6cff", "#8d9bb3",
    "#27b3d6", "#5b6b8c", "#9aa8ff", "#b4bfd0",
]
DEFAULT_RAINBOW = list(RAINBOW)
INK = "#2d3650"
MUTED = "#8590a6"
FONT = "IBM Plex Sans Thai, sans-serif"
CHART_TRACK = "rgba(200,209,222,0.55)"
CHART_INNER = "rgba(255,255,255,0.7)"
CHART_GAP = "#eef2f8"
CHART_LEGEND_BORDER = "#9aaccb"
BAR_TEXT = "white"
BUBBLE_TEXT = None

BASE_CSS = r"""
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@400;500;600;700&display=swap');
:root {
    --ink:#2d3650; --muted:#8590a6; --bg:#e4e9f1; --bg2:#eef2f8;
    --blue:#3a3dff; --blue2:#2e8bff; --rose:#e0536a;
    --sh: 8px 8px 18px rgba(163,177,198,.55), -8px -8px 18px rgba(255,255,255,.95);
    --sh-sm: 5px 5px 11px rgba(163,177,198,.5), -5px -5px 11px rgba(255,255,255,.95);
    --sh-in: inset 4px 4px 9px rgba(163,177,198,.45), inset -4px -4px 9px rgba(255,255,255,.9);
    --grad: linear-gradient(135deg,#3a3dff,#2e8bff);
    --line:#9aaccb; --line-strong:#5f77a6;
}
html, body, [class*="css"], [data-testid="stAppViewContainer"] { font-family:'IBM Plex Sans Thai',sans-serif; color:var(--ink); }
[data-testid="stAppViewContainer"] { background: linear-gradient(145deg,#e9eef5,#dde4ee); }
[data-testid="stHeader"] { background:transparent; height:2.2rem; }
[data-testid="stToolbar"], [data-testid="stDecoration"], footer { display:none !important; }
.block-container { padding:.6rem 1.4rem 1rem; max-width:1700px; }
h1,h2,h3 { color:var(--ink); letter-spacing:-.02em; }
[data-testid="stVerticalBlock"] { gap:.55rem; }

/* ---------- HERO ---------- */
.hero { background:linear-gradient(145deg,#eef2f8,#e1e7f0); border-radius:26px; padding:14px 26px 12px; text-align:center; box-shadow:var(--sh); border:2px solid var(--line-strong); margin:0 auto 8px; max-width:1000px; }
.hero-kicker { color:var(--blue2); font-size:.68rem; font-weight:600; letter-spacing:.2em; }
.hero-title { color:var(--ink); font-size:1.5rem; font-weight:700; margin:2px 0 0; }
.hero-subtitle { color:var(--muted); font-size:.82rem; }
.hero-bar { height:4px; border-radius:4px; margin:9px auto 0; max-width:200px; background:var(--grad); box-shadow:0 3px 8px rgba(58,61,255,.3); }
.hero.with-date { display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:10px 24px; }
.hero-main { flex:1 1 320px; min-width:0; }
[data-testid="stMarkdownContainer"] .hero.with-date { margin-bottom:1.1rem !important; }
.hero-date { flex:none; margin-left:auto; text-align:center; background:var(--grad); border:2px solid rgba(255,255,255,.85); border-radius:18px; padding:8px 26px 9px; box-shadow:0 8px 20px rgba(31,45,90,.28),inset 0 1px 0 rgba(255,255,255,.35); }
.hero-date-label { color:#fff; font-size:.9rem; font-weight:600; line-height:1.2; }
.hero-date-value { color:#fff; font-size:2.2rem; font-weight:700; line-height:1.15; letter-spacing:.02em; white-space:nowrap; font-variant-numeric:tabular-nums; text-shadow:0 2px 4px rgba(0,0,0,.28); }
.page-sub { display:none; }
.section-title { display:flex; align-items:center; gap:10px; color:var(--ink); font-size:1rem; font-weight:700; margin:14px 0 4px; padding-bottom:6px; border-bottom:2px solid var(--line); }
.section-title::before { content:""; width:5px; height:20px; border-radius:5px; background:var(--grad); box-shadow:0 2px 7px rgba(58,61,255,.3); }

/* ---------- FOCUS CARDS ---------- */
.focus-grid { display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:18px; margin:6px 0 6px; }
.focus-card { background:linear-gradient(145deg,#eef2f8,#e1e7f0); border-radius:24px; padding:16px 24px 14px 30px; box-shadow:var(--sh); border:2px solid var(--line-strong); position:relative; overflow:hidden; }
.focus-card::before { content:""; position:absolute; left:0; top:16px; bottom:16px; width:5px; border-radius:0 5px 5px 0; background:var(--grad); }
.focus-card.alert::before { background:linear-gradient(180deg,#ffb35c,#e0536a); }
.focus-label { font-size:.82rem; font-weight:600; color:var(--muted); }
.focus-value { font-size:2.1rem; font-weight:700; color:var(--blue); line-height:1.25; margin:6px 0 4px; font-variant-numeric:tabular-nums; }
.focus-card.alert .focus-value { color:var(--rose); }
.focus-value span { font-size:.95rem; font-weight:600; color:var(--muted); }
.focus-unit { font-size:.74rem; color:var(--muted); font-weight:500; }

/* ---------- REPORT TABLE ---------- */
.report-wrap { background:linear-gradient(145deg,#eef2f8,#e1e7f0); border-radius:20px; overflow:hidden; box-shadow:var(--sh); border:2px solid var(--line-strong); padding:5px 7px 8px; }
.report-head { color:var(--ink); text-align:left; padding:5px 10px 6px; margin-bottom:2px; border-bottom:2px solid var(--line); font-size:.98rem; font-weight:700; }
.report-date { font-size:.82rem; font-weight:500; color:var(--muted); margin-left:5px; }
.report-grid { display:grid; gap:7px; padding:2px 3px; }
.report-group { grid-column:1 / -1; color:var(--ink); font-size:.9rem; line-height:1.2; font-weight:700; padding:3px 3px 2px; border-bottom:1px solid var(--line); letter-spacing:.01em; }
.report-cell { border-radius:12px; padding:6px 6px; text-align:center; background:#f1f4f9; box-shadow:var(--sh-sm); border:1.5px solid var(--line); min-height:68px; box-sizing:border-box; display:flex; flex-direction:column; justify-content:space-between; gap:4px; }
.report-label { color:#4d5a78; font-size:.78rem; line-height:1.25; font-weight:500; }
.report-value { color:var(--ink); font-size:1.22rem; font-weight:700; line-height:1.2; overflow-wrap:anywhere; font-variant-numeric:tabular-nums; }
.report-wrap.compact { padding:4px 6px 6px; border-radius:16px; }
.report-wrap.compact .report-head { padding:4px 8px 5px; margin-bottom:1px; }
.report-wrap.compact .report-grid { gap:5px; padding:2px; }
.report-wrap.compact .report-group { font-size:.82rem; padding:2px 2px 1px; }
.report-wrap.compact .report-cell { min-height:58px; padding:4px 5px; border-radius:10px; gap:3px; }
.report-wrap.compact .report-label { font-size:.72rem; line-height:1.16; }
.report-wrap.compact .report-value { font-size:1.1rem; }
.report-value.alert { color:var(--rose); }

/* ---------- CHART CARDS ---------- */
[class*="st-key-card"] { background:linear-gradient(145deg,#eef2f8,#e1e7f0); border-radius:26px; box-shadow:var(--sh); padding:.8rem .9rem .6rem; border:2px solid var(--line-strong); }
.chart-title { color:var(--ink); font-size:.92rem; font-weight:700; margin:0 0 4px; text-align:center; }
.chart-sub { color:var(--muted); font-size:.7rem; text-align:center; margin-bottom:6px; padding-bottom:6px; border-bottom:1.5px dashed var(--line); }
@media (max-width:1200px) { .report-grid:not(.compact-grid) { grid-template-columns:repeat(4,minmax(0,1fr)) !important; } .report-grid.compact-grid { grid-template-columns:repeat(6,minmax(0,1fr)) !important; } .focus-grid { grid-template-columns:1fr; } }
@media (max-width:900px) { .report-grid.compact-grid { grid-template-columns:repeat(3,minmax(0,1fr)) !important; } }
@media (max-width:700px) { .hero-title{font-size:1.25rem} .report-grid:not(.compact-grid){grid-template-columns:repeat(2,minmax(0,1fr)) !important} .report-grid.compact-grid{grid-template-columns:repeat(2,minmax(0,1fr)) !important} .focus-value{font-size:1.8rem} }

/* ---------- EXPANDER + INPUTS ---------- */
[data-testid="stExpander"] { background:linear-gradient(145deg,#eef2f8,#e1e7f0); border:2px solid var(--line-strong) !important; border-radius:22px; box-shadow:var(--sh-sm); }
[data-testid="stExpander"] summary p { font-weight:700; color:var(--ink); }
[data-testid="stNumberInput"] > label p { font-size:.8rem; font-weight:600; color:#56627d; }
[data-testid="stNumberInput"] [data-baseweb="input"], [data-testid="stNumberInput"] [data-baseweb="base-input"] { background:#e6ebf3 !important; border:1.5px solid var(--line) !important; border-radius:12px; box-shadow:var(--sh-in); }
[data-testid="stNumberInput"] input { color:var(--ink); background:transparent !important; }
[data-testid="stNumberInput"] button { background:transparent; color:var(--blue); }
.stButton > button { background:var(--grad); color:#fff; border:0; border-radius:14px; font-weight:600; padding:.55rem 1.1rem; box-shadow:0 8px 16px rgba(58,61,255,.28); }
.stButton > button:hover { color:#fff; filter:brightness(1.07); }

/* ---------- SIDEBAR (soft light) ---------- */
[data-testid="stSidebar"] { background:linear-gradient(185deg,#eaeff6,#dde4ee); border-right:2px solid var(--line-strong); box-shadow:8px 0 24px rgba(163,177,198,.35); }
[data-testid="stSidebarContent"] { padding:0 1rem 1rem; }
[data-testid="stSidebarHeader"] { position:relative; top:auto; right:auto; z-index:10001; height:2.5rem; padding:.35rem .4rem; width:100%; display:flex; justify-content:flex-end; background:transparent; box-sizing:border-box; }
[data-testid="stSidebarHeader"] button { color:var(--muted); }
/* Keep Streamlit's reopen control visible when the sidebar is collapsed. */
[data-testid="collapsedControl"], [data-testid="stSidebarCollapsedControl"],
[data-testid="stSidebarCollapsedControl"]:has(button[aria-label="Open sidebar"]),
button[aria-label="Open sidebar"] {
    display:flex !important; visibility:visible !important; opacity:1 !important;
    position:fixed !important; top:.55rem !important; left:.55rem !important;
    z-index:10000 !important; pointer-events:auto !important;
}
button[aria-label="Open sidebar"] { background:linear-gradient(145deg,#2027c8,#397dff) !important; border:2px solid #fff !important; border-radius:10px !important; box-shadow:0 3px 10px rgba(25,48,140,.4),0 0 0 1px rgba(43,83,220,.45) !important; color:#fff !important; }
button[aria-label="Open sidebar"] svg { color:#fff !important; fill:#fff !important; stroke:#fff !important; }
button[aria-label="Open sidebar"]:hover { background:linear-gradient(145deg,#161da8,#2368e8) !important; box-shadow:0 5px 14px rgba(25,48,140,.5),0 0 0 2px rgba(58,61,255,.22) !important; }
[data-testid="stSidebarUserContent"] { padding-top:1rem; }
[data-testid="stSidebar"] [data-testid="stVerticalBlock"] { gap:.45rem; }
[data-testid="stSidebar"] hr { display:none; }
.sb-brand { display:flex; align-items:center; gap:12px; padding:4px 6px 14px; margin-bottom:8px; border-bottom:2px solid var(--line); }
.sb-logo { width:46px; height:46px; border-radius:15px; display:grid; place-items:center; flex:none; background:linear-gradient(145deg,#4a4dff,#2e8bff); border:2px solid #2a2cc9; box-shadow:0 8px 16px rgba(58,61,255,.35), inset 2px 2px 4px rgba(255,255,255,.35), inset -3px -3px 6px rgba(20,30,160,.35); }
.sb-logo svg { width:27px; height:27px; display:block; filter:drop-shadow(0 2px 2px rgba(20,30,160,.4)); }
.sb-name { color:var(--ink); font-weight:700; font-size:1rem; line-height:1.2; }
.sb-sub { color:var(--muted); font-size:.68rem; letter-spacing:.08em; }
.sb-label { color:var(--muted); font-size:.72rem; font-weight:600; letter-spacing:.05em; text-transform:uppercase; margin:14px 4px 0; padding-bottom:.5rem; }
[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] { gap:.5rem; }
[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] > div { width:100%; }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-testid="stRadioOption"],
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] { width:100%; margin:0; padding:.65rem .8rem; border-radius:16px; background:#f1f4f9; box-shadow:var(--sh-sm); border:1.5px solid var(--line); transition:all .16s ease; cursor:pointer; box-sizing:border-box; }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-testid="stRadioOption"] > div > div:first-child,
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] > div:first-child { display:none; }
[data-testid="stSidebar"] [data-testid="stRadio"] label p { color:#56627d; font-weight:600; font-size:.78rem; line-height:1.4; margin:0; }
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-testid="stRadioOption"]:has(input:checked),
[data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) { background:var(--grad); border-color:#2a2cc9 !important; box-shadow:0 9px 18px rgba(58,61,255,.3); }
[data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) p { color:#fff; }
[data-testid="stSidebar"] label p, [data-testid="stSidebar"] [data-testid="stWidgetLabel"] p { color:#56627d; font-size:.78rem; font-weight:500; }
[data-testid="stSidebar"] [data-baseweb="input"], [data-testid="stSidebar"] [data-baseweb="base-input"] { background:#e6ebf3 !important; border-radius:12px; border:0 !important; box-shadow:var(--sh-in); }
[data-testid="stSidebar"] [data-baseweb="input"] input { color:var(--ink) !important; -webkit-text-fill-color:var(--ink); background:transparent !important; }
[data-testid="stSidebar"] [data-testid="stDateInputField"] { background:#e6ebf3 !important; border:1.5px solid var(--line) !important; border-radius:12px; box-shadow:var(--sh-in); }
[data-testid="stSidebar"] [data-testid="stDateInputField"] * { color:var(--ink) !important; -webkit-text-fill-color:var(--ink); }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { background:#e6ebf3; border:1.5px dashed var(--line-strong); border-radius:14px; box-shadow:var(--sh-in); padding:.5rem .7rem; display:flex; flex-direction:column; align-items:flex-start; gap:.3rem; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] * { color:#6a7690; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] small, [data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] span { font-size:.66rem !important; line-height:1.3; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button { font-size:.76rem; background:var(--grad); border:0; border-radius:10px; color:#fff; padding:.22rem .7rem; box-shadow:0 5px 10px rgba(58,61,255,.25); }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button * { color:#fff; }
[data-testid="stSidebar"] [data-testid="stFileUploaderFile"] * { color:var(--ink); }
/* Compact report import controls so every uploader uses less vertical space. */
[data-testid="stSidebar"] [data-testid="stExpander"] { margin:0 0 .25rem !important; }
[data-testid="stSidebar"] [data-testid="stExpander"] details summary { padding:.4rem .65rem !important; }
[data-testid="stSidebar"] [data-testid="stExpander"] details > div { padding:.3rem .5rem .4rem !important; }
[data-testid="stSidebar"] [data-testid="stFileUploader"] { margin:0 !important; padding:0 !important; }
[data-testid="stSidebar"] [data-testid="stFileUploader"] label { margin-bottom:.12rem !important; font-size:.72rem !important; line-height:1.15 !important; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { min-height:3.2rem; padding:.22rem .4rem; flex-direction:row; align-items:center; gap:.4rem; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] { margin:0 !important; line-height:1.15 !important; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button { padding:.16rem .5rem; white-space:nowrap; }
.sb-foot { display:flex; gap:8px; flex-wrap:wrap; justify-content:center; margin-top:14px; padding-top:12px; border-top:2px solid var(--line); }
.sb-chip { font-size:.7rem; font-weight:600; padding:5px 13px; border-radius:999px; background:#f1f4f9; border:1.5px solid var(--line); box-shadow:var(--sh-sm); color:var(--muted); }
.sb-chip.on { background:var(--grad); color:#fff; box-shadow:0 5px 12px rgba(58,61,255,.3); }

/* Shared 3D finish for every report page */
.hero, .focus-card, .report-wrap, [class*="st-key-card"], [data-testid="stExpander"] {
    box-shadow:0 2px 4px rgba(43,57,78,.08),0 12px 24px rgba(87,103,129,.16),0 24px 42px rgba(87,103,129,.07),inset 0 2px 0 rgba(255,255,255,.72),inset 0 -2px 5px rgba(79,95,119,.06);
    transition:transform .18s ease,box-shadow .18s ease;
}
.focus-card:hover, [class*="st-key-card"]:hover { transform:translateY(-3px); box-shadow:0 4px 7px rgba(43,57,78,.1),0 17px 30px rgba(87,103,129,.2),0 30px 48px rgba(87,103,129,.09),inset 0 2px 0 rgba(255,255,255,.86); }
.report-cell { box-shadow:0 2px 4px rgba(43,57,78,.09),0 7px 13px rgba(87,103,129,.12),inset 0 2px 0 rgba(255,255,255,.86),inset 0 -2px 4px rgba(79,95,119,.05); transition:transform .16s ease,box-shadow .16s ease; }
.report-cell:hover { transform:translateY(-2px); box-shadow:0 4px 6px rgba(43,57,78,.1),0 11px 18px rgba(87,103,129,.17),inset 0 2px 0 rgba(255,255,255,.92); }
.hero { border-top-color:rgba(255,255,255,.95); }
[data-testid="stExpander"] { border-top-color:rgba(255,255,255,.92) !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] label,
[data-testid="stSidebar"] [data-testid="stDateInputField"],
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"],
[data-testid="stNumberInput"] [data-baseweb="input"],
[data-testid="stNumberInput"] [data-baseweb="base-input"] { box-shadow:var(--sh-sm),inset 0 1px 0 rgba(255,255,255,.8); }
[data-testid="stSidebar"] [data-testid="stRadio"] label { transition:transform .16s ease,box-shadow .16s ease; }
[data-testid="stSidebar"] [data-testid="stRadio"] label:hover { transform:translateY(-2px); box-shadow:0 7px 14px rgba(87,103,129,.16),inset 0 1px 0 rgba(255,255,255,.86); }
.stButton > button, [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button { box-shadow:0 4px 0 rgba(50,58,174,.5),0 8px 15px rgba(58,61,255,.22),inset 0 1px 0 rgba(255,255,255,.45); transition:transform .14s ease,box-shadow .14s ease; }
.stButton > button:hover, [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover { transform:translateY(-2px); box-shadow:0 6px 0 rgba(50,58,174,.48),0 12px 19px rgba(58,61,255,.26),inset 0 1px 0 rgba(255,255,255,.5); }
.sb-chip { box-shadow:0 3px 6px rgba(87,103,129,.12),inset 0 1px 0 rgba(255,255,255,.82); }
.sb-chip.on { box-shadow:0 5px 12px rgba(58,61,255,.28),inset 0 1px 0 rgba(255,255,255,.45); }
.report-cell.status-complete { background:linear-gradient(160deg,#fff,#f8fbf8) !important; border-color:#e0e8e1 !important; border-top-color:#5d9568 !important; }
.report-cell.status-complete .report-value { color:#477d52; }
.report-cell.status-progress { background:linear-gradient(160deg,#fff,#fcf9f3) !important; border-color:#ebe4d7 !important; border-top-color:#c4832d !important; }
.report-cell.status-progress .report-value { color:#9d6925; }
.report-cell.status-transit { background:linear-gradient(160deg,#fff,#f7f9fc) !important; border-color:#dde5ed !important; border-top-color:#5d8fba !important; }
.report-cell.status-transit .report-value { color:#4a779c; }
.report-cell.status-alert { background:linear-gradient(160deg,#fff,#fcf7f7) !important; border-color:#ecdede !important; border-top-color:#bc5a5c !important; }
.report-cell.status-alert .report-value { color:#a64d4f; }
.report-cell.status-special { background:linear-gradient(160deg,#fff,#f9f7fc) !important; border-color:#e5dfed !important; border-top-color:#896eb0 !important; }
.report-cell.status-special .report-value { color:#765d99; }
.report-cell.status-neutral { background:linear-gradient(160deg,#fff,#f8f9fa) !important; border-color:#e1e4e6 !important; border-top-color:#9ba2a7 !important; }
.report-cell.status-neutral .report-value { color:#626a70; }
.focus-card.status-complete { background:linear-gradient(145deg,#fff,#f4faf5) !important; border-color:#d8e5da !important; }
.focus-card.status-complete .focus-value { color:#477d52 !important; }
"""
MORNING_THEME_CSS = r"""
body:has(.morning-theme) {
    --ink:#1f2527; --muted:#8a9296; --blue:#5b8fc0; --blue2:#8ab4d8;
    --rose:#e0707f; --grad:linear-gradient(120deg,#cdeed7,#f7e6bd);
    --line:#eceff0; --line-strong:#e8ecee;
    --sh:0 1px 2px rgba(31,37,39,.03), 0 10px 28px rgba(31,37,39,.05);
    --sh-sm:0 1px 2px rgba(31,37,39,.03), 0 4px 14px rgba(31,37,39,.04);
    --sh-in:none;
}
body:has(.morning-theme) [data-testid="stAppViewContainer"] { background:#fcfcfc; }

/* hero: left-aligned greeting, no card */
body:has(.morning-theme) .hero { background:transparent; border:0; box-shadow:none; text-align:left; max-width:none; padding:6px 4px 2px; margin:0 0 4px; border-radius:0; }
body:has(.morning-theme) .hero-kicker { color:var(--muted); font-size:.62rem; font-weight:500; letter-spacing:.14em; }
body:has(.morning-theme) .hero-title { color:var(--ink); font-size:1.85rem; font-weight:700; letter-spacing:-.025em; margin:2px 0 0; }
body:has(.morning-theme) .hero-subtitle { color:var(--muted); font-size:.82rem; }
body:has(.morning-theme) .hero-bar { display:none; }
body:has(.morning-theme) .hero-date { background:linear-gradient(120deg,#8f1820 0%,#c8321f 58%,#dc6012 100%); box-shadow:0 8px 20px rgba(177,66,35,.34),inset 0 1px 0 rgba(255,255,255,.35); }
body:has(.morning-theme) .section-title { border-bottom:0; font-size:.95rem; margin:12px 0 4px; padding-bottom:0; }
body:has(.morning-theme) .section-title::before { width:8px; height:8px; border-radius:50%; background:#83c89d; box-shadow:none; }

/* focus cards: pastel gradient */
body:has(.morning-theme) .focus-card { background:linear-gradient(145deg,#fff 0%,#e4f5e9 48%,#d2ebda 100%); border:1px solid #c1dfca; border-radius:22px; box-shadow:0 2px 3px rgba(36,65,45,.08),0 12px 24px rgba(73,120,88,.17),0 22px 38px rgba(73,120,88,.08),inset 0 2px 0 rgba(255,255,255,.96),inset 0 -2px 4px rgba(83,136,98,.08); transition:transform .18s ease,box-shadow .18s ease; padding:12px 20px 11px 22px; }
body:has(.morning-theme) .focus-card:hover { transform:translateY(-3px); box-shadow:0 3px 5px rgba(36,65,45,.1),0 16px 28px rgba(73,120,88,.21),0 28px 42px rgba(73,120,88,.1),inset 0 2px 0 rgba(255,255,255,.98); }
body:has(.morning-theme) .focus-card::before { display:none; }
body:has(.morning-theme) .focus-card::after { content:""; position:absolute; right:-34px; top:-34px; width:140px; height:140px; border-radius:50%; background:radial-gradient(circle,rgba(255,255,255,.95),rgba(255,255,255,0) 70%); pointer-events:none; }
body:has(.morning-theme) .focus-card .focus-value { color:var(--ink); }
body:has(.morning-theme) .focus-card.alert { background:linear-gradient(145deg,#fff 0%,#fde8e9 48%,#f8d9dc 100%); border-color:#edc3cb; box-shadow:0 2px 3px rgba(83,42,48,.08),0 12px 24px rgba(166,88,98,.17),0 22px 38px rgba(166,88,98,.08),inset 0 2px 0 rgba(255,255,255,.96),inset 0 -2px 4px rgba(166,88,98,.07); }
body:has(.morning-theme) .focus-card.alert .focus-value { color:var(--rose); }

/* report table */
body:has(.morning-theme) .report-wrap { background:linear-gradient(150deg,#fff,#f8fbf9); border:1px solid #d8e3dc; border-radius:24px; box-shadow:0 2px 4px rgba(37,57,43,.06),0 12px 28px rgba(50,70,58,.14),0 24px 44px rgba(50,70,58,.06),inset 0 2px 0 #fff,inset 0 -2px 5px rgba(86,117,95,.04); }
body:has(.morning-theme) .report-head { border-bottom:0; color:var(--ink); }
body:has(.morning-theme) .report-group { border-bottom:1px solid #f0f2f3; color:var(--muted); font-size:.74rem; font-weight:600; letter-spacing:.04em; }
body:has(.morning-theme) .report-cell { border:1px solid rgba(90,112,99,.18) !important; box-shadow:0 2px 3px rgba(43,60,49,.07),0 6px 12px rgba(43,60,49,.1),inset 0 2px 0 rgba(255,255,255,.94),inset 0 -2px 3px rgba(70,94,76,.04); border-radius:16px; background:#fff; }
body:has(.morning-theme) .report-label { color:#6b7478; }
body:has(.morning-theme) .report-value { color:var(--ink); }
body:has(.morning-theme) .report-value.alert { color:var(--rose); }
body:has(.morning-theme) .report-cell.tone0 { background:linear-gradient(160deg,#dcf2e3,#f6fbf8); }
body:has(.morning-theme) .report-cell.tone1 { background:linear-gradient(160deg,#e1edf9,#f7fbff); }
body:has(.morning-theme) .report-cell.tone2 { background:linear-gradient(160deg,#ebe5f7,#faf8fe); }
body:has(.morning-theme) .report-cell.tone3 { background:linear-gradient(160deg,#fde8cd,#fff8ee); }
body:has(.morning-theme) .report-cell.tone4 { background:linear-gradient(160deg,#fbe2e8,#fff7f9); }
body:has(.morning-theme) .report-cell.tone5 { background:linear-gradient(160deg,#faf0c8,#fffcec); }
body:has(.morning-theme) .report-cell.tone6 { background:linear-gradient(160deg,#fadfd5,#fff6f2); }
body:has(.morning-theme) .report-cell.tone7 { background:linear-gradient(160deg,#d9efec,#f5fbfa); }

/* chart cards, expander, inputs, buttons */
body:has(.morning-theme) [class*="st-key-card"] { background:linear-gradient(150deg,#fff,#f7fafb); border:1px solid #d9e2e8; border-radius:22px; box-shadow:0 2px 4px rgba(38,56,68,.07),0 12px 26px rgba(45,63,78,.15),0 22px 38px rgba(45,63,78,.06),inset 0 2px 0 #fff,inset 0 -2px 5px rgba(60,87,105,.04); transition:transform .18s ease,box-shadow .18s ease; }
body:has(.morning-theme) [class*="st-key-card"]:hover { transform:translateY(-3px); box-shadow:0 4px 6px rgba(38,56,68,.08),0 16px 30px rgba(45,63,78,.2),0 28px 44px rgba(45,63,78,.09),inset 0 2px 0 #fff; }
body:has(.morning-theme) .chart-sub { border-bottom:1px dashed #e6eaeb; }
body:has(.morning-theme) [data-testid="stExpander"] { background:#fff; border:1px solid #eceff0 !important; border-radius:20px; box-shadow:var(--sh-sm); }
body:has(.morning-theme) [data-testid="stNumberInput"] [data-baseweb="input"],
body:has(.morning-theme) [data-testid="stNumberInput"] [data-baseweb="base-input"] { background:#fff !important; border:1px solid #e6eaeb !important; box-shadow:none; }
body:has(.morning-theme) [data-testid="stNumberInput"] button { color:var(--muted); }
body:has(.morning-theme) .stButton > button { background:#1f2527; box-shadow:none; border-radius:12px; }

/* sidebar: white, light-grey active pill */
body:has(.morning-theme) [data-testid="stSidebar"] { background:#fff; border-right:1px solid #eef0f1; box-shadow:none; }
body:has(.morning-theme) .sb-brand { background:transparent; border-bottom:1px solid #eef0f1; border-radius:0; padding:5px 6px 14px; margin-bottom:8px; }
body:has(.morning-theme) .sb-name { color:var(--ink); }
body:has(.morning-theme) .sb-sub, body:has(.morning-theme) .sb-label { color:var(--muted); }
body:has(.morning-theme) .sb-logo { background:linear-gradient(145deg,#21110d 0%,#791b12 26%,#e43a19 52%,#ff851f 76%,#ffd653 100%); border:1px solid #ffc15b; border-radius:14px; box-shadow:0 0 0 2px rgba(255,105,35,.18),0 0 12px rgba(239,65,25,.58),0 0 24px rgba(255,117,28,.38),0 0 32px rgba(255,193,66,.24),inset 0 2px 0 rgba(255,245,211,.6),inset 0 -3px 7px rgba(91,24,8,.38); }
body:has(.morning-theme) .sb-logo svg { stroke:#fff9e7; filter:drop-shadow(0 0 3px rgba(255,255,237,.98)) drop-shadow(0 0 7px rgba(255,158,48,.9)) drop-shadow(0 0 10px rgba(255,71,25,.62)); }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-testid="stRadioOption"],
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] { background:transparent; border:1px solid transparent; box-shadow:none; border-radius:12px; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-testid="stRadioOption"]:hover,
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:hover { background:#f7f8f8; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label p { color:#62696d; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-testid="stRadioOption"]:has(input:checked),
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) { background:#f1f3f3; border-color:#f1f3f3 !important; box-shadow:none; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) p { color:var(--ink); }
body:has(.morning-theme) [data-testid="stSidebar"] [data-baseweb="input"],
body:has(.morning-theme) [data-testid="stSidebar"] [data-baseweb="base-input"],
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stDateInputField"] { background:#fff !important; border:1px solid #e6eaeb !important; box-shadow:none; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { background:#fafbfb; border:1px dashed #dde3e4; box-shadow:none; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button { background:#1f2527; box-shadow:none; }
body:has(.morning-theme) .sb-foot { border-top:1px solid #eef0f1; }
body:has(.morning-theme) .sb-chip { background:#fff; border:1px solid #e6eaeb; box-shadow:none; color:var(--muted); }
body:has(.morning-theme) .sb-chip.on { background:#e4f4e9; border-color:#d3ead9; color:#3f7a56; box-shadow:none; }

/* consistent soft 3D depth across the entire morning report page */
body:has(.morning-theme) .section-title { text-shadow:0 1px 0 #fff; }
body:has(.morning-theme) .section-title::before { box-shadow:0 2px 4px rgba(83,136,98,.22),inset 0 1px 0 rgba(255,255,255,.7); }
body:has(.morning-theme) .hero-title { text-shadow:0 1px 0 #fff,0 2px 5px rgba(31,37,39,.08); }
body:has(.morning-theme) .report-cell { transition:transform .16s ease,box-shadow .16s ease; }
body:has(.morning-theme) .report-cell:hover { transform:translateY(-2px); box-shadow:0 3px 5px rgba(43,60,49,.08),0 10px 17px rgba(43,60,49,.13),inset 0 2px 0 rgba(255,255,255,.98); }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stExpander"] { box-shadow:0 2px 4px rgba(37,57,43,.06),0 8px 18px rgba(50,70,58,.11),inset 0 1px 0 #fff; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stDateInputField"],
body:has(.morning-theme) [data-testid="stSidebar"] [data-baseweb="input"] { box-shadow:0 2px 4px rgba(37,57,43,.06),0 5px 10px rgba(50,70,58,.08),inset 0 1px 0 #fff; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { box-shadow:0 2px 4px rgba(37,57,43,.05),0 7px 14px rgba(50,70,58,.09),inset 0 1px 0 #fff; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button,
body:has(.morning-theme) .stButton > button { box-shadow:0 3px 0 #b8c0c2,0 6px 12px rgba(31,37,39,.16),inset 0 1px 0 rgba(255,255,255,.45); transition:transform .14s ease,box-shadow .14s ease; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover,
body:has(.morning-theme) .stButton > button:hover { transform:translateY(-2px); box-shadow:0 4px 0 #b8c0c2,0 9px 16px rgba(31,37,39,.2),inset 0 1px 0 rgba(255,255,255,.5); }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) { box-shadow:0 2px 4px rgba(37,57,43,.06),0 5px 10px rgba(50,70,58,.08),inset 0 1px 0 #fff !important; }
body:has(.morning-theme) .sb-chip { box-shadow:0 2px 4px rgba(37,57,43,.06),inset 0 1px 0 #fff; }
body:has(.morning-theme) .sb-chip.on { box-shadow:0 2px 5px rgba(73,120,88,.12),inset 0 1px 0 rgba(255,255,255,.9); }
body:has(.morning-theme) [data-testid="stNumberInput"] [data-baseweb="input"],
body:has(.morning-theme) [data-testid="stNumberInput"] [data-baseweb="base-input"] { box-shadow:0 2px 4px rgba(37,57,43,.05),0 5px 10px rgba(50,70,58,.08),inset 0 1px 0 #fff; }

/* warm magma palette matched to the morning page logo */
body:has(.morning-theme) {
    --ink:#302019; --muted:#8b7568; --blue:#c13a27; --blue2:#e86d25;
    --rose:#b92325; --grad:linear-gradient(120deg,#a91e24 0%,#e94f24 52%,#ffc642 100%);
    --line:#f0d9c8; --line-strong:#d99a65;
    --sh:0 2px 4px rgba(115,53,26,.08),0 12px 26px rgba(155,72,31,.15),0 24px 42px rgba(155,72,31,.07);
    --sh-sm:0 2px 4px rgba(115,53,26,.07),0 6px 13px rgba(155,72,31,.11);
    --sh-in:inset 0 2px 4px rgba(115,53,26,.08),inset 0 1px 0 rgba(255,255,255,.9);
}
body:has(.morning-theme) [data-testid="stAppViewContainer"] { background:linear-gradient(145deg,#fffdf9,#fff6ed 58%,#fffaf2); }
body:has(.morning-theme) .hero-kicker { color:#c9572d; }
body:has(.morning-theme) .hero-title { color:#302019; }
body:has(.morning-theme) .section-title { color:#51271e; }
body:has(.morning-theme) .section-title::before { background:linear-gradient(160deg,#b51e24,#ee5926 60%,#ffc642); box-shadow:0 2px 6px rgba(208,74,35,.28),inset 0 1px 0 rgba(255,255,255,.7); }
body:has(.morning-theme) .focus-card { background:linear-gradient(145deg,#fffdf9 0%,#fff0dc 52%,#ffe3bf 100%); border-color:#efc394; box-shadow:0 2px 3px rgba(100,43,22,.08),0 12px 24px rgba(177,84,35,.17),0 22px 38px rgba(177,84,35,.08),inset 0 2px 0 rgba(255,255,255,.97),inset 0 -2px 4px rgba(177,84,35,.08); }
body:has(.morning-theme) .focus-card:hover { box-shadow:0 3px 5px rgba(100,43,22,.1),0 16px 28px rgba(177,84,35,.22),0 28px 42px rgba(177,84,35,.11),inset 0 2px 0 rgba(255,255,255,.98); }
body:has(.morning-theme) .focus-card.alert { background:linear-gradient(145deg,#fff9f3 0%,#ffe3d7 48%,#ffc9b5 100%); border-color:#e9a185; box-shadow:0 2px 3px rgba(108,34,22,.08),0 12px 24px rgba(180,49,31,.18),0 22px 38px rgba(180,49,31,.08),inset 0 2px 0 rgba(255,255,255,.96),inset 0 -2px 4px rgba(180,49,31,.08); }
body:has(.morning-theme) .focus-card.alert .focus-value,
body:has(.morning-theme) .report-value.alert { color:#b92325; }
body:has(.morning-theme) .report-wrap { background:linear-gradient(150deg,#fffefa,#fff8ef); border-color:#e9c9ad; box-shadow:0 2px 4px rgba(91,52,27,.07),0 12px 28px rgba(133,75,36,.15),0 24px 44px rgba(133,75,36,.07),inset 0 2px 0 #fff,inset 0 -2px 5px rgba(133,75,36,.05); }
body:has(.morning-theme) .report-group { border-color:#efd8c3; color:#87523a; }
body:has(.morning-theme) .report-cell { border-color:rgba(164,91,48,.2) !important; box-shadow:0 2px 3px rgba(91,52,27,.07),0 6px 12px rgba(133,75,36,.1),inset 0 2px 0 rgba(255,255,255,.95),inset 0 -2px 3px rgba(133,75,36,.05); }
body:has(.morning-theme) .report-cell.tone0 { background:linear-gradient(160deg,#fff2dd,#fffaf1); }
body:has(.morning-theme) .report-cell.tone1 { background:linear-gradient(160deg,#ffe7d5,#fff8f0); }
body:has(.morning-theme) .report-cell.tone2 { background:linear-gradient(160deg,#ffe1d8,#fff7f2); }
body:has(.morning-theme) .report-cell.tone3 { background:linear-gradient(160deg,#ffebe0,#fff9f4); }
body:has(.morning-theme) .report-cell.tone4 { background:linear-gradient(160deg,#fff0d2,#fffaf0); }
body:has(.morning-theme) .report-cell.tone5 { background:linear-gradient(160deg,#fff4cb,#fffdf3); }
body:has(.morning-theme) .report-cell.tone6 { background:linear-gradient(160deg,#ffe5c8,#fff8ea); }
body:has(.morning-theme) .report-cell.tone7 { background:linear-gradient(160deg,#f8e5d4,#fff8f1); }
body:has(.morning-theme) [class*="st-key-card"] { background:linear-gradient(150deg,#fffefa,#fff7ed); border-color:#e8cbb2; box-shadow:0 2px 4px rgba(91,52,27,.07),0 12px 26px rgba(133,75,36,.16),0 22px 38px rgba(133,75,36,.07),inset 0 2px 0 #fff,inset 0 -2px 5px rgba(133,75,36,.05); }
body:has(.morning-theme) [class*="st-key-card"]:hover { box-shadow:0 4px 6px rgba(91,52,27,.09),0 16px 30px rgba(133,75,36,.22),0 28px 44px rgba(133,75,36,.1),inset 0 2px 0 #fff; }
body:has(.morning-theme) .chart-sub { border-color:#edd5bf; }
body:has(.morning-theme) [data-testid="stSidebar"] { background:linear-gradient(180deg,#fffaf4,#fff4e8); border-color:#efd6c0; }
body:has(.morning-theme) .sb-brand { border-color:#eed2b7; }
body:has(.morning-theme) .sb-name { color:#38231a; }
body:has(.morning-theme) .sb-sub, body:has(.morning-theme) .sb-label { color:#967463; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-testid="stRadioOption"]:has(input:checked),
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"]:has(input:checked) { background:linear-gradient(120deg,#a91e24,#e94f24 58%,#f6a22c); border-color:#d6552d !important; box-shadow:0 5px 12px rgba(177,66,35,.22),inset 0 1px 0 rgba(255,255,255,.55); }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) p { color:#fffaf3; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label:hover { background:#fff1e4; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-baseweb="input"],
body:has(.morning-theme) [data-testid="stSidebar"] [data-baseweb="base-input"],
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stDateInputField"],
body:has(.morning-theme) [data-testid="stNumberInput"] [data-baseweb="input"],
body:has(.morning-theme) [data-testid="stNumberInput"] [data-baseweb="base-input"] { background:#fffdf9 !important; border-color:#e8c9ad !important; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { background:linear-gradient(145deg,#fffaf3,#fff0df); border-color:#e6b98c; }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button,
body:has(.morning-theme) .stButton > button { background:linear-gradient(120deg,#a91e24 0%,#e94f24 55%,#f6a22c 100%); color:#fffaf1; box-shadow:0 3px 0 #a64228,0 7px 14px rgba(177,66,35,.24),inset 0 1px 0 rgba(255,255,255,.48); }
body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover,
body:has(.morning-theme) .stButton > button:hover { background:linear-gradient(120deg,#b91f25 0%,#f05a24 55%,#ffb331 100%); box-shadow:0 4px 0 #a64228,0 10px 18px rgba(177,66,35,.29),inset 0 1px 0 rgba(255,255,255,.52); }
body:has(.morning-theme) .sb-foot { border-color:#eed2b7; }
body:has(.morning-theme) .sb-chip { background:#fffaf4; border-color:#ecd4be; color:#8a6350; }
body:has(.morning-theme) .sb-chip.on { background:linear-gradient(120deg,#a91e24,#e94f24 58%,#f6a22c); border-color:#d6552d; color:#fffaf3; }
body:has(.morning-theme) .report-cell.status-complete { background:linear-gradient(160deg,#fff,#f8fbf8) !important; border-color:#e0e8e1 !important; border-top-color:#5d9568 !important; }
body:has(.morning-theme) .report-cell.status-complete .report-value { color:#477d52; }
body:has(.morning-theme) .report-cell.status-progress { background:linear-gradient(160deg,#fff,#fcf9f3) !important; border-color:#ebe4d7 !important; border-top-color:#c4832d !important; }
body:has(.morning-theme) .report-cell.status-progress .report-value { color:#9d6925; }
body:has(.morning-theme) .report-cell.status-transit { background:linear-gradient(160deg,#fff,#f7f9fc) !important; border-color:#dde5ed !important; border-top-color:#5d8fba !important; }
body:has(.morning-theme) .report-cell.status-transit .report-value { color:#4a779c; }
body:has(.morning-theme) .report-cell.status-alert { background:linear-gradient(160deg,#fff,#fcf7f7) !important; border-color:#ecdede !important; border-top-color:#bc5a5c !important; }
body:has(.morning-theme) .report-cell.status-alert .report-value { color:#a64d4f; }
body:has(.morning-theme) .report-cell.status-special { background:linear-gradient(160deg,#fff,#f9f7fc) !important; border-color:#e5dfed !important; border-top-color:#896eb0 !important; }
body:has(.morning-theme) .report-cell.status-special .report-value { color:#765d99; }
body:has(.morning-theme) .report-cell.status-neutral { background:linear-gradient(160deg,#fff,#f8f9fa) !important; border-color:#e1e4e6 !important; border-top-color:#9ba2a7 !important; }
body:has(.morning-theme) .report-cell.status-neutral .report-value { color:#626a70; }
body:has(.morning-theme) .report-group,
body:has(.morning-theme) .report-cell .report-label,
body:has(.morning-theme) .report-cell .report-value { color:#171717 !important; }
body:has(.morning-theme) .focus-card.status-complete { background:linear-gradient(125deg,#101713 0%,#142d20 48%,#176743 100%) !important; border-color:#63f5a6 !important; box-shadow:0 0 0 1px rgba(99,245,166,.3),0 0 12px rgba(70,255,160,.24),0 12px 26px rgba(10,57,34,.3),0 24px 42px rgba(10,57,34,.18),inset 0 2px 0 rgba(218,255,235,.24),inset 0 -3px 6px rgba(0,0,0,.32) !important; }
body:has(.morning-theme) .focus-card.status-complete::after { background:radial-gradient(circle,rgba(116,255,181,.5),rgba(116,255,181,0) 72%); }
body:has(.morning-theme) .focus-card.status-complete .focus-label,
body:has(.morning-theme) .focus-card.status-complete .focus-unit { color:#d9ffea !important; }
body:has(.morning-theme) .focus-card.status-complete .focus-value { color:#7dffb5 !important; text-shadow:0 0 8px rgba(94,255,170,.5); }
body:has(.morning-theme) .focus-card.alert { background:linear-gradient(115deg,#21110d 0%,#791b12 34%,#d52f20 67%,#f47725 100%) !important; border-color:#f18a52 !important; box-shadow:0 2px 4px rgba(75,24,14,.16),0 12px 24px rgba(163,48,22,.25),0 22px 38px rgba(163,48,22,.12),inset 0 2px 0 rgba(255,230,199,.55),inset 0 -3px 6px rgba(44,13,9,.3) !important; }
body:has(.morning-theme) .focus-card.alert .focus-label,
body:has(.morning-theme) .focus-card.alert .focus-unit { color:#fff1e5 !important; }
body:has(.morning-theme) .focus-card.alert .focus-value { color:#ffe08a !important; text-shadow:0 1px 2px rgba(58,13,7,.5); }

"""
MORNING_COMPACT_CSS = r"""
/* compact sizing for the morning page */
.focus-grid { gap:10px; margin:3px 0; }
.focus-label { font-size:.76rem; }
.focus-value { font-size:1.7rem; margin:2px 0; }
.focus-unit { font-size:.68rem; }
.report-wrap.compact { padding:3px 5px 5px; }
.report-wrap.compact .report-head { padding:3px 7px 4px; font-size:.9rem; }
.report-wrap.compact .report-grid { gap:4px; }
.report-wrap.compact .report-group { font-size:.74rem; padding:1px 2px; }
.report-wrap.compact .report-cell { min-height:50px; padding:3px 4px; gap:2px; }
.report-wrap.compact .report-label { font-size:.72rem; line-height:1.14; }
.report-wrap.compact .report-value { font-size:1.02rem; }
[class*="st-key-card"] { padding:.4rem .5rem .25rem; }
.chart-title { font-size:.82rem; margin-bottom:2px; }
.chart-sub { font-size:.64rem; margin-bottom:3px; padding-bottom:3px; }
"""
HISTORY_CSS = r"""
        body:has(.history-theme) [data-testid="stMainBlockContainer"] { padding-top:.35rem; padding-bottom:.4rem; }
        body:has(.history-theme) [data-testid="stVerticalBlock"] { gap:.42rem; }
        body:has(.history-theme) [data-testid="stAppViewContainer"] { background:linear-gradient(145deg,#f4f8ff 0%,#e9f1fc 55%,#f8faff 100%); }
        body:has(.history-theme) .hero { background:transparent; border:0; box-shadow:none; text-align:left; max-width:none; padding:1px 4px 0; margin:0; border-radius:0; }
        body:has(.history-theme) .hero-kicker { color:#48658b; font-size:.55rem; }
        body:has(.history-theme) .hero-title { color:#172c4b; font-size:1.45rem; margin:0; }
        body:has(.history-theme) .hero-subtitle { color:#48658b; font-size:.68rem; margin:0; }
        body:has(.history-theme) .hero-bar { display:none; }
        body:has(.history-theme) .hero-date { background:linear-gradient(125deg,#0b1426 0%,#14294a 48%,#285a9c 100%); border-color:#6e9ed8; box-shadow:0 8px 20px rgba(18,48,88,.32),inset 0 1px 0 rgba(210,231,255,.3); }
        body:has(.history-theme) .section-title { color:#172c4b; font-size:.88rem; margin:5px 0 2px; padding-bottom:0; }
        body:has(.history-theme) .section-title::before { background:linear-gradient(160deg,#101b32,#24579b 65%,#80b5f2); box-shadow:0 2px 7px rgba(31,75,135,.3); }
        body:has(.history-theme) .focus-card { background:linear-gradient(125deg,#0b1426 0%,#14294a 48%,#285a9c 100%); border:1px solid #6e9ed8; box-shadow:0 0 0 1px rgba(83,142,216,.2),0 8px 18px rgba(18,48,88,.22),0 18px 32px rgba(18,48,88,.14),inset 0 2px 0 rgba(210,231,255,.28),inset 0 -3px 6px rgba(0,0,0,.28); }
        body:has(.history-theme) .focus-card::after { content:""; position:absolute; right:-34px; top:-34px; width:140px; height:140px; border-radius:50%; background:radial-gradient(circle,rgba(150,197,255,.38),rgba(150,197,255,0) 72%); pointer-events:none; }
        body:has(.history-theme) .focus-card .focus-label { color:#e1efff; }
        body:has(.history-theme) .focus-card .focus-value { color:#fff !important; text-shadow:0 0 10px rgba(111,174,255,.32); }
        body:has(.history-theme) .focus-card .focus-unit,
        body:has(.history-theme) .focus-card .focus-value span { color:#b7d5f8 !important; }
        body:has(.history-theme) .focus-grid { gap:8px; margin:1px 0 2px; }
        body:has(.history-theme) .focus-card { padding:8px 16px 7px; border-radius:18px; }
        body:has(.history-theme) .focus-label { font-size:.72rem; }
        body:has(.history-theme) .focus-value { font-size:1.8rem; line-height:1.15; margin:1px 0; }
        body:has(.history-theme) .focus-unit { font-size:.62rem; }
        body:has(.history-theme) .focus-card.status-complete { background:linear-gradient(125deg,#0b1426 0%,#14294a 48%,#285a9c 100%) !important; border-color:#6e9ed8 !important; box-shadow:0 0 0 1px rgba(83,142,216,.22),0 8px 18px rgba(18,48,88,.24),0 18px 32px rgba(18,48,88,.15),inset 0 2px 0 rgba(210,231,255,.28),inset 0 -3px 6px rgba(0,0,0,.28) !important; }
        body:has(.history-theme) .focus-card.alert { background:linear-gradient(135deg,#fff 0%,#eaf3ff 58%,#d8e9ff 100%) !important; border-color:#eaa341 !important; box-shadow:0 0 0 1px rgba(234,163,65,.18),0 7px 17px rgba(54,82,118,.16),0 0 16px rgba(245,178,63,.2),inset 0 2px 0 rgba(255,255,255,.98),inset 0 -3px 5px rgba(64,91,127,.08) !important; }
        body:has(.history-theme) .focus-card.alert::after { background:radial-gradient(circle,rgba(255,197,76,.62),rgba(255,146,45,0) 72%); }
        body:has(.history-theme) .focus-card.alert .focus-label { color:#142a49 !important; }
        body:has(.history-theme) .focus-card.alert .focus-unit,
        body:has(.history-theme) .focus-card.alert .focus-value span { color:#354b67 !important; text-shadow:none; }
        body:has(.history-theme) .focus-card.alert .focus-value .focus-number { color:transparent !important; -webkit-text-fill-color:transparent !important; font-size:inherit !important; font-weight:inherit !important; line-height:inherit !important; background:linear-gradient(100deg,#171717 0%,#a94316 48%,#e3a11b 78%,#f2c94c 100%); -webkit-background-clip:text; background-clip:text; filter:drop-shadow(0 1px 2px rgba(176,92,22,.2)); }
        body:has(.history-theme) .report-wrap { background:linear-gradient(150deg,#fff,#edf4ff); border-color:#b8cce5; box-shadow:0 2px 4px rgba(27,54,89,.07),0 12px 28px rgba(34,73,122,.15),0 24px 44px rgba(34,73,122,.07),inset 0 2px 0 #fff,inset 0 -2px 5px rgba(45,83,130,.05); }
        body:has(.history-theme) .report-head { border-color:#c6d7ec; color:#172c4b; }
        body:has(.history-theme) .report-date,
        body:has(.history-theme) .report-group { color:#294d7d; }
        body:has(.history-theme) .report-group { border-color:#c6d7ec; }
        body:has(.history-theme) .report-wrap.compact { padding:2px 4px 4px; border-radius:18px; }
        body:has(.history-theme) .report-wrap.compact .report-head { padding:2px 6px 3px; margin-bottom:0; font-size:.82rem; }
        body:has(.history-theme) .report-wrap.compact .report-grid { gap:3px; padding:1px; }
        body:has(.history-theme) .report-wrap.compact .report-group { font-size:.68rem; line-height:1.08; padding:0 2px 1px; }
        body:has(.history-theme) .report-wrap.compact .report-cell { min-height:46px; padding:2px 3px; border-radius:8px; gap:1px; }
        body:has(.history-theme) .report-wrap.compact .report-label { font-size:.66rem; line-height:1.08; }
        body:has(.history-theme) .report-wrap.compact .report-value { font-size:.95rem; }
        body:has(.history-theme) .report-cell { background:linear-gradient(145deg,#fff 0%,#eaf2fd 100%) !important; border-color:#c2d3e9 !important; border-top-color:#477bb9 !important; box-shadow:0 3px 7px rgba(27,54,89,.12),inset 0 2px 0 rgba(255,255,255,.96); }
        body:has(.history-theme) .report-label { color:#233d60 !important; }
        body:has(.history-theme) .report-value { color:#142a49 !important; }
        body:has(.history-theme) [class*="st-key-card"] { background:linear-gradient(145deg,#fff 0%,#e9f2ff 100%); border-color:#b7cce6; box-shadow:0 3px 8px rgba(27,54,89,.11),0 12px 24px rgba(34,73,122,.12),inset 0 2px 0 rgba(255,255,255,.96); }
        body:has(.history-theme) .chart-title { color:#172c4b; }
        body:has(.history-theme) .chart-sub { color:#48658b; border-color:#c6d7ec; }
        body:has(.history-theme) [class*="st-key-card_hist"] { padding:.35rem .45rem .2rem; border-radius:20px; }
        body:has(.history-theme) .chart-title { font-size:.8rem; margin-bottom:1px; }
        body:has(.history-theme) .chart-sub { font-size:.62rem; margin-bottom:2px; padding-bottom:2px; }
"""
st.markdown("<style>" + BASE_CSS + "</style>", unsafe_allow_html=True)


# =========================================================================
# ฟังก์ชันวาดกราฟ
# =========================================================================
def _pct(value, base):
    return (value / base * 100) if base and base > 0 else 0.0


def radial_chart(labels, values, base=None, height=300, palette=None):
    """กราฟพัดครึ่งวงกลม + ฟองเปอร์เซ็นต์ครึ่งซ้าย"""
    n = len(labels)
    base = base if base else sum(values)
    maxv = max(values) if max(values) > 0 else 1
    width = 180 / n
    chart_palette = palette or RAINBOW
    colors = [chart_palette[i % len(chart_palette)] for i in range(n)]

    fig = go.Figure()

    fig.add_trace(
        go.Barpolar(
            r=[1.12], theta=[180], width=[180],
            marker=dict(color=CHART_TRACK, line=dict(width=0)),
            hoverinfo="skip", showlegend=False,
        )
    )
    fig.add_trace(
        go.Barpolar(
            r=[0.72], theta=[180], width=[180],
            marker=dict(color=CHART_INNER, line=dict(width=0)),
            hoverinfo="skip", showlegend=False,
        )
    )

    for i, (lb, v) in enumerate(zip(labels, values)):
        center = 90 - width * (i + 0.5)
        r = 0.6 + 0.4 * (v / maxv)
        fig.add_trace(
            go.Barpolar(
                r=[r], theta=[center], width=[width], name=lb,
                marker=dict(color=colors[i], line=dict(color=CHART_GAP, width=2)),
                hovertemplate=f"{lb}<br>{v:,} Pallets<extra></extra>",
            )
        )
        fig.add_trace(
            go.Scatterpolar(
                r=[r - 0.12], theta=[center], mode="text",
                text=[f"{v:,}"],
                textfont=dict(color=BAR_TEXT, size=13, family=FONT),
                hoverinfo="skip", showlegend=False,
            )
        )

    angles = [180] if n == 1 else [100 + (160 / (n - 1)) * i for i in range(n)]
    fig.add_trace(
        go.Scatterpolar(
            r=[0.9] * n, theta=angles, mode="markers+text",
            text=[f"{_pct(v, base):.0f}%" for v in values],
            marker=dict(size=40, color="white", line=dict(color=colors, width=3)),
            textfont=dict(color=BUBBLE_TEXT or colors, size=11, family=FONT),
            hovertext=labels, hoverinfo="text", showlegend=False,
        )
    )

    fig.update_layout(
        height=height,
        margin=dict(t=10, b=46, l=10, r=10),
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT, color=INK),
        polar=dict(
            bgcolor="rgba(0,0,0,0)",
            hole=0.16,
            radialaxis=dict(visible=False, range=[0, 1.12]),
            angularaxis=dict(visible=False, rotation=0, direction="counterclockwise"),
        ),
        legend=dict(
            orientation="h", yanchor="top", y=-0.04, xanchor="center", x=0.5,
            font=dict(size=11), bgcolor="rgba(255,255,255,.6)", bordercolor=CHART_LEGEND_BORDER, borderwidth=1,
        ),
        annotations=[
            dict(
                x=0.5, y=0.5, xref="paper", yref="paper",
                text="<b>REPORT</b>", showarrow=False,
                font=dict(size=10, color=MUTED),
            )
        ],
    )
    return fig


def tube_chart(labels, values, base, height=320, palette=None):
    """กราฟหลอดแท่งเงา + เส้นประเปอร์เซ็นต์ด้านบน"""
    n = len(labels)
    chart_palette = palette or RAINBOW
    colors = [chart_palette[i % len(chart_palette)] for i in range(n)]
    xs = list(range(n))
    maxv = max(values) if max(values) > 0 else 1
    bg_max = maxv * 1.08
    pcts = [_pct(v, base) for v in values]

    fig = go.Figure()

    fig.add_trace(
        go.Bar(
            x=xs, y=[bg_max] * n, width=0.68,
            marker=dict(color="rgba(255,255,255,0.95)", line=dict(color="#d8dde1", width=3)),
            hoverinfo="skip", showlegend=False,
        )
    )
    fig.add_trace(
        go.Bar(
            x=xs, y=values, width=0.52,
            marker=dict(color=colors, line=dict(color="rgba(255,255,255,.7)", width=1)),
            text=[f"{v:,}" for v in values],
            textposition="inside", insidetextanchor="middle", textangle=-90,
            textfont=dict(color="white", size=13, family=FONT),
            customdata=[[lb, p] for lb, p in zip(labels, pcts)],
            hovertemplate="%{customdata[0]}<br>%{y:,} Pallets (%{customdata[1]:.1f}%)<extra></extra>",
            showlegend=False,
        )
    )
    fig.add_trace(
        go.Bar(
            x=[x - 0.17 for x in xs], y=[v * 0.95 for v in values], width=0.07,
            marker=dict(color="rgba(255,255,255,0.38)", line=dict(width=0)),
            hoverinfo="skip", showlegend=False,
        )
    )

    fig.add_trace(
        go.Scatter(
            x=xs, y=pcts, yaxis="y2", mode="lines+markers",
            line=dict(color="#929ba3", width=2, dash="dash"),
            marker=dict(size=12, symbol="square", color=colors, line=dict(color="white", width=2)),
            hovertemplate="%{y:.1f}%<extra></extra>", showlegend=False,
        )
    )
    lo, hi = min(pcts), max(pcts)
    span = max(hi - lo, 10)
    annotations = [
        dict(
            x=x, y=p, xref="x", yref="y2", text=f"<b>{p:.0f}%</b>",
            showarrow=False, yshift=28, bgcolor="white",
            bordercolor="#c7cdd2", borderwidth=1.5, borderpad=3,
            font=dict(size=11, color=INK, family=FONT),
        )
        for x, p in zip(xs, pcts)
    ]

    fig.update_layout(
        height=height, barmode="overlay",
        margin=dict(t=24, b=14, l=14, r=14),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT, color=INK), showlegend=False,
        annotations=annotations,
        xaxis=dict(
            tickmode="array", tickvals=xs,
            ticktext=[lb.replace(" ", "<br>", 1) if len(lb) > 12 else lb for lb in labels],
            tickfont=dict(size=11), range=[-0.6, n - 0.4],
            showgrid=False, zeroline=False,
        ),
        yaxis=dict(domain=[0, 0.62], range=[0, bg_max], showgrid=False, showticklabels=False, zeroline=False),
        yaxis2=dict(
            domain=[0.74, 0.96], range=[lo - span * 0.6, hi + span * 0.9],
            showgrid=False, showticklabels=False, zeroline=False,
        ),
    )
    try:
        fig.update_traces(marker_cornerradius=18, selector=dict(type="bar"))
    except Exception:
        pass
    return fig


def pending_donut_chart(hist_not_billed, hist_not_po, hist_not_recv, height=250):
    """Flat, readable donut chart highlighting the total work not received."""
    values = [max(0, float(hist_not_billed)), max(0, float(hist_not_po))]
    raw_labels = ["ยังไม่ยื่นบิล", "Reject / ส่งไม่ครบ PO"]
    colors = ["#fff9e8", "#ffd43b"]
    active = [(label, value, color) for label, value, color in zip(raw_labels, values, colors) if value > 0]
    if active:
        raw_labels, values, colors = map(list, zip(*active))
    else:
        raw_labels, values, colors = ["ไม่มีงานค้าง"], [1], ["#e6eaf0"]
    display_labels = [f"{label} · {int(value):,}" for label, value in zip(raw_labels, values)]

    fig = go.Figure(go.Pie(
        labels=display_labels, values=values, customdata=raw_labels,
        hole=.64, sort=False, direction="clockwise",
        textinfo="none", marker=dict(colors=colors, line=dict(color="#c62828", width=2.5)),
        hovertemplate="%{customdata}<br>%{value:,.0f} Pallets (%{percent})<extra></extra>",
        showlegend=bool(active),
    ))
    fig.add_annotation(
        x=.5, y=.68, xref="paper", yref="paper", text="⚠ งานไม่ได้รับทั้งหมด",
        showarrow=False, font=dict(size=13, color="#c62828", family=FONT),
    )
    fig.add_annotation(
        x=.5, y=.51, xref="paper", yref="paper", text=f"<b>{hist_not_recv:,}</b>",
        showarrow=False, font=dict(size=32, color="#c92f25", family=FONT),
    )
    fig.add_annotation(
        x=.5, y=.39, xref="paper", yref="paper", text="Pallets",
        showarrow=False, font=dict(size=13, color="#402c28", family=FONT),
    )
    fig.update_layout(
        height=height, margin=dict(t=2, b=38, l=12, r=12),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT, color="#172c4b"),
        legend=dict(
            orientation="h", yanchor="top", y=-.02, xanchor="center", x=.5,
            font=dict(size=12, color="#34241f"), bgcolor="rgba(255,250,246,.92)",
            bordercolor="#c6d7ec", borderwidth=1,
        ),
        showlegend=bool(active),
    )
    return fig


def _shade_hex(color, factor=0.68):
    color = color.lstrip("#")
    channels = [int(color[i:i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{max(0, min(255, round(channel * factor))):02x}" for channel in channels)


def metric_bar_3d_chart(labels, values, palette, reference=None, height=240):
    """Raised horizontal bars with a shaded extrusion and a reference track."""
    values = [max(0, float(value)) for value in values]
    colors = [palette[i % len(palette)] for i in range(len(values))]
    denominator = float(reference) if reference and reference > 0 else sum(values)
    denominator = denominator if denominator > 0 else 1
    track_max = max(max(values, default=0), float(reference or 0), 1) * 1.08
    track_colors = ["#edf0f2"] * len(values)
    percentages = [value / denominator * 100 for value in values]
    value_text = [f"{int(v):,} · {p:.0f}%" if v.is_integer() else f"{v:,.1f} · {p:.0f}%" for v, p in zip(values, percentages)]
    shadow_colors = [_shade_hex(color, .48) for color in colors]

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=[track_max] * len(values), y=labels, orientation="h", width=.72,
        marker=dict(color=track_colors, line=dict(color="#fff", width=2)),
        hoverinfo="skip", showlegend=False,
    ))
    fig.add_trace(go.Bar(
        x=values, y=labels, orientation="h", width=.66, offset=.08,
        marker=dict(color=shadow_colors, line=dict(color="rgba(40,45,50,.16)", width=1)),
        hoverinfo="skip", showlegend=False,
    ))
    # Stack narrow adjacent sections inside each bar to create a dark-to-light
    # gradient that follows the dashboard card accent color.
    segment_count = 32
    for segment in range(segment_count):
        progress = segment / max(segment_count - 1, 1)
        shade_factor = .13 + progress * 1.35
        segment_colors = [_shade_hex(color, shade_factor) for color in colors]
        fig.add_trace(go.Bar(
            x=[value / segment_count for value in values],
            base=[value * segment / segment_count for value in values],
            y=labels, orientation="h", width=.5, offset=0,
            marker=dict(color=segment_colors, line=dict(width=0)),
            hoverinfo="skip", showlegend=False,
        ))
    fig.add_trace(go.Scatter(
        x=[value + track_max * .025 for value in values], y=labels,
        mode="text", text=value_text,
        textfont=dict(color="#17212b", size=17, family=FONT),
        customdata=[[label, value, pct] for label, value, pct in zip(labels, values, percentages)],
        hovertemplate="%{customdata[0]}<br>%{customdata[1]:,.0f} Pallets · %{customdata[2]:.1f}%<extra></extra>",
        cliponaxis=False, showlegend=False,
    ))
    fig.update_layout(
        height=height, barmode="overlay", bargap=.28,
        margin=dict(t=10, b=8, l=138, r=148),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT, color=INK), showlegend=False,
        xaxis=dict(range=[0, track_max * 1.48], visible=False, fixedrange=True),
        yaxis=dict(autorange="reversed", fixedrange=True, tickfont=dict(size=15, color="#17212b"),
                   showgrid=False, zeroline=False, ticks=""),
    )
    return fig


def report_table(title, date_str, time_str, items, cols, compact=False, accent_colors=None):
    rendered_cells = []
    metric_index = 0
    colors = accent_colors or RAINBOW
    for item in items:
        if len(item) == 2 and item[0] == "group":
            rendered_cells.append(f'<div class="report-group">{item[1]}</div>')
            continue
        label, value, alert = item
        label_key = label.casefold()
        if "นอกรอบ" in label_key or "rp03" in label_key:
            status_class = "status-special"
        elif "complete" in label_key:
            status_class = "status-complete"
        elif "receiving started" in label_key or "กำลังลงสินค้า" in label_key:
            status_class = "status-progress"
        elif "intransit" in label_key or "check-in แล้ว" in label_key:
            status_class = "status-transit"
        elif (
            "supplier" in label_key or "reject" in label_key or "ไม่ได้รับ" in label_key
            or "ยังไม่ยื่นบิล" in label_key or "ส่งไม่ครบ" in label_key
        ):
            status_class = "status-alert"
        elif "เลื่อนส่ง" in label_key:
            status_class = "status-progress"
        else:
            status_class = "status-neutral"
        classes = f"report-cell tone{metric_index % len(colors)} {status_class}".strip()
        rendered_cells.append(
            f'<div class="{classes}" style="border-top:4px solid {colors[metric_index % len(colors)]};">'
            f'<div class="report-label">{label.replace(chr(10), "<br>")}</div>'
            f'<div class="report-value{" alert" if alert else ""}">{value}</div></div>'
        )
        metric_index += 1
    cells = "".join(rendered_cells)
    return (
        f'<div class="report-wrap{" compact" if compact else ""}"><div class="report-head">{title} {date_str}'
        f' <span class="report-date">{time_str}</span></div>'
        f'<div class="report-grid{" compact-grid" if compact else ""}" style="grid-template-columns: repeat({cols}, minmax(0, 1fr));">'
        f"{cells}</div></div>"
    )


def chart_card_title(title, sub=""):
    sub_html = f'<div class="chart-sub">{sub}</div>' if sub else ""
    st.markdown(
        f'<div class="chart-title">{title}</div>{sub_html}',
        unsafe_allow_html=True,
    )


# =========================================================================
# ส่วนช่วยแสดงผลรายงาน
# (ใช้ HTML ชุดเดียวกันทั้งพรีวิวในแอปและไฟล์ที่ดาวน์โหลด)
# =========================================================================


def _hero_html(sheet_name, date_text=""):
    badge = (
        '<div class="hero-date"><div class="hero-date-label">📅 ประจำวันที่</div>'
        f'<div class="hero-date-value">{date_text}</div></div>'
    ) if date_text else ""
    return (
        f'<div class="hero{" with-date" if date_text else ""}"><div class="hero-main">'
        '<div class="hero-kicker">DCSB DISTRIBUTION CENTER · REPORT SYSTEM</div>'
        f'<div class="hero-title">{NAV_ICON[sheet_name]} {sheet_name}</div>'
        '<div class="hero-subtitle">ระบบสรุปยอดงานรับสินค้าและงานค้างรับคงเหลือ</div>'
        f'<div class="hero-bar"></div></div>{badge}</div>'
    )


# สไตล์ปุ่มไอคอนในแถบข้าง (สีของเมนูใช้ธีมเดิมของแต่ละหน้า)
SIDEBAR_TILE_CSS = r"""
/* ล็อกแถบข้างให้แสดงตลอด: ซ่อนปุ่มพับ « และปุ่มเปิด » */
html body [data-testid="stSidebarCollapseButton"], html body [data-testid="stSidebarCollapsedControl"],
html body [data-testid="collapsedControl"], html body button[aria-label="Open sidebar"],
html body button[aria-label="Close sidebar"] { display:none !important; }
[data-testid="stSidebar"] { transform:none !important; min-width:244px; visibility:visible !important; }
[data-testid="stSidebar"] [data-testid="stElementContainer"]:has([data-testid="stRadio"]),
[data-testid="stSidebar"] [data-testid="stRadio"], [data-testid="stSidebar"] [data-testid="stRadio"] > div { width:100% !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] { display:grid !important; grid-template-columns:repeat(2,minmax(0,1fr)); width:100%; }
[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label { width:100% !important; min-height:72px; justify-content:center; text-align:center; padding:.45rem .2rem !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label > div { justify-content:center; }
[data-testid="stSidebar"] [data-testid="stRadio"] label p { text-align:center; font-weight:700 !important; }
[data-testid="stSidebar"] [data-testid="stRadio"] label p::first-line,
[data-testid="stSidebar"] [class*="st-key-sys_"] button p::first-line { font-size:1.45rem; }
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) p,
html body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) p { color:#fff !important; -webkit-text-fill-color:#fff !important; }
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:not(:has(input:checked)) p { color:#2d3650 !important; }
html body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:not(:has(input:checked)) p { color:#4a2c1f !important; }
/* กรอบปุ่มเมนูที่ยังไม่ได้เลือก: ขอบ + แสงเงาให้มองเห็นชัด */
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label {
  background:#f1f4f9 !important; border:2px solid #8fa3c9 !important; border-radius:16px !important;
  box-shadow:0 5px 0 #aebbd6, 0 10px 16px rgba(60,80,140,.28), inset 0 2px 0 rgba(255,255,255,.95), inset 0 -3px 6px rgba(60,80,140,.12) !important; }
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:hover { transform:translateY(-2px); }
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) {
  background:linear-gradient(135deg,#4f5bff,#2a2cc9) !important; border-color:#1d2290 !important; box-shadow:0 5px 0 #14196b, 0 10px 18px rgba(30,40,160,.4), inset 0 2px 0 rgba(255,255,255,.4), inset 0 -4px 8px rgba(0,0,0,.25) !important; }
html body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label {
  background:#fffaf4 !important; border-color:#d9a679 !important;
  box-shadow:0 5px 0 #e3bf9b, 0 10px 16px rgba(160,80,35,.28), inset 0 2px 0 #fff, inset 0 -3px 6px rgba(160,80,35,.12) !important; }
html body:has(.morning-theme) [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) {
  background:linear-gradient(120deg,#a91e24,#e94f24 58%,#f6a22c) !important; border-color:#a64228 !important; box-shadow:0 5px 0 #a64228, 0 10px 18px rgba(177,66,35,.4), inset 0 2px 0 rgba(255,255,255,.5), inset 0 -4px 8px rgba(80,10,10,.3) !important; }
[data-testid="stSidebar"] [class*="st-key-imp_hide"] { display:none !important; }
[data-testid="stSidebar"] .st-key-sys_tiles [data-testid="stHorizontalBlock"] { flex-wrap:nowrap !important; gap:.5rem; }
[data-testid="stSidebar"] .st-key-sys_tiles [data-testid="stColumn"] { min-width:0 !important; flex:1 1 0 !important; }
[data-testid="stSidebar"] .st-key-sys_tiles button { width:100%; min-height:72px; padding:.45rem .2rem !important; border-radius:16px !important;
  background:#f1f4f9 !important; border:1.5px solid var(--line) !important; box-shadow:var(--sh-sm) !important; }
[data-testid="stSidebar"] .st-key-sys_tiles button p { color:#56627d !important; font-size:.76rem; font-weight:700; line-height:1.4; text-align:center; }
[data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_user_on button { background:var(--grad) !important; border-color:var(--line-strong) !important; }
[data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_user_on button p { color:#fff !important; }
body:has(.morning-theme) [data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_user button,
body:has(.morning-theme) [data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_logout button { background:#fffaf4 !important; }
body:has(.morning-theme) [data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_user button p,
body:has(.morning-theme) [data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_logout button p { color:#62493c !important; }
"""

# --- Service Level: lookup rules and UI ---
SERVICE_LEVEL_FILES = [("rp42", "RP42 - ASN Status")]
SUP_CROSS_DOCK_IDS = set("""91 132 186 390 630 887 1588 1852 1883 2272 2743 12331 12741 12748 12796
2014165 2014343 2014373 2014405 2014406 2014528 2014544 2014550 2014681 2014695 2014696 2014795 2014809
2026635 2026663 2027045 2027048 2027079 2027406 2027501 2027534 2027722 2027734 2029496 2029509 2029571
2034903 2035040 2035097 2035230 2035261 2036085 2036436 2036549 2036717 2037068 2037101-01 2037241
2037418 2037685 2037875 2037881 2037882 2038026 2038050 2038344 2038889 2039179 2039189 2039227 2039293
2039676 2039752 70073 70140 70175 70319 70321 70418 70529 70562 70881 70884 71049 71122 71197 71213
71257 71483 71604 71712 71714 71789 71792 71797 71887 71924 71975 71976 71978 71989 72012 72023 72060
72108 72145 72148 72190 72230 72298 72370 72403 72410 72411 72420 72427 72441 72460 72469 72470 72483
72499 72533 72665 72677 72689 72750 72753 72801 72869 72974 72978 73056 73075 73077 73146 73147 73153
73169 73263 73305 73313 73349 73361 73378 73382 73421 73432 73434 73457 73474 73520 73547 73584 73591
73593 73596 73598 73655 73706 73763 73821 73822 73877 73929 73956 73988 74003 74029 74032 74060 74092
74118 74124 74137 74140 74195 74198 74214 74232 74259 74283 74288 74297 74307 74308 74329 74390 74396
43 72153 73178 2046534 2048261 72195 2048179 2048685 73612 2037169 2048981 2049201 2050399 2050363
2039683 71648 2051568 2052795 2051651 2053134 2052318 2056264 73748""".split())

MASTER_REASON_DATA = [
    ("CN - ตราแดง / สินค้าชำรุด", "เปียก , แตก , บวม , บุบ , ขาด , รั่วซึม , ไม่มีลม , ปนเปื้อน , ปลอมปน , เสีย , ไม่ได้คุณภาพ , มีคราบสกปรก\n"
     "เปียก แตก บวม บุบ ขาด รั่วซึม ไม่มีลม ปนเปื้อน ปลอมปน เสีย ไม่ได้คุณภาพ มีคราบสกปรก\n"
     "แพ็กเกจชำรุด , ฉีก , แพ็กเกจชำรุด บุบ ฉีก ขาด แตก , แพ็กเกจไม่เหมือนกัน"),
    ("CN - ตราแดง / สินค้าสลับตัว", "สลับตัว , ผิดตัว , สลับตัว ผิดตัว , ผิดรายการ"),
    ("CN - ตราแดง / เกี่ยวกับ Barcode", "Barcodeไม่ชัดเจน , ไม่ชัดเจน , เลือนลาง , ขาด , สลับ Bar , ไม่มี Bar , สแกนไม่ได้ , Barcodeผิด"),
    ("CN - ตราแดง / สินค้าขาดส่ง", "สินค้าขาดส่ง , สินค้าไม่มาส่ง , สินค้าไม่มาส่ง ตัดรายการ"),
    ("CN - ตราแดง / สินค้าขาดบรรจุ", "สินค้าบรรจุไม่เต็มปริมาณ cc. , สินค้าบรรจุไม่เต็มแพ็ก (Shot pack)"),
    ("CN - ตราแดง / วันผลิต-วันหมดอายุมีปัญหา", "ไม่ถูกต้อง , ไม่ถูกต้อง เลือนลาง , ระบุวันผลิตผิด , ไม่มีวันหมดอายุ , พิมพ์วันที่ผลิตล่วงหน้าก่อนวันปัจจุบัน"),
    ("CN - ตราแดง / Information ไม่ถูกต้อง", "Pack Size ผิด , ปน Pack Size"),
    ("CN - ตราแดง / Invoice มีปัญหา", "ปริมาณกรัมใน PO ไม่ตรงกับ Invoice , Invoice ไม่เปิดส่งตามรายการใน PO , ส่งสินค้ามาไม่ครบตาม Invoice , รายการใน PO มากกว่า Invoice , จำนวนใน PO มากกว่า Invoice , เปิดบิลส่งไม่ครบ(หีบ)"),
    ("CN - ตราแดง / อายุไม่ได้ตามเกณฑ์", "อายุต่ำกว่าเกณฑ์ , อายุเกินเกณฑ์ , อายุสินค้าขาด , สินค้าอายุขาด"),
    ("จัดซื้อ - แจ้ง Reject", "สินค้า Stock day สูง , สินค้าไม่มี Barcode pack , ทีมวางแผนแจ้งจัดซื้อ Reject"),
    ("จัดซื้อ - แจ้งเลื่อนส่ง", "สินค้าเลื่อน Promotion"),
    ("จัดซื้อ - แจ้งยกเลิก PO", "เปลี่ยน-แก้ไข Product code และ Pack size , Packaging ผิด /สินค้าพบปัญหาคุณภาพสินค้า"),
    ("Supplier - แจ้ง Reject", "Supplier - แจ้ง Reject"),
    ("Supplier - แจ้งเลื่อนส่ง", "ขอเลื่อนส่ง"),
    ("Supplier - แจ้งส่งล่าช้า", "ส่งล่าช้า ส่งไม่ตรงตาม Window time , มาไม่ทันเวลา"),
    ("Supplier - ไม่มายื่นบิล ไม่มาส่งสินค้า", "ไม่ทราบสาเหตุ"),
    ("Supplier - ส่งไม่ครบตาม PO สั่ง", "แก้จำนวน , แก้ไขจำนวน , ตัดรายการ"),
    ("Hero - แจ้งยกเลิก PO", "เปลี่ยน-แก้ไข Product code และ Pack size , Packaging ผิด /สินค้าพบปัญหาคุณภาพสินค้า"),
    ("คลัง - แจ้งรับล่าช้า", "Supplier มาส่งตรง Window time รอลงสินค้า"),
    ("คลัง - รอสินค้าจากคลัง All Now (กรณี Xdock)", "ไม่ทราบสาเหตุ ,Vendor Type ไม่ตรงประเภทจัดส่ง(แจ้งจัดซื้อตรวจสอบ)"),
    ("Supplier - ยังไม่ถึงรอบส่งตาม Window time", "มีรอบส่งสินค้าแต่ไม่มีรอบสั่ง,ไม่ทราบสาเหตุ,คลังไม่ได้ set Windows Time ในระบบ"),
    ("Supplier - มายื่นบิลแล้ว", "อยู่ระหว่างรับสินค้า/รับสินค้าเข้าระบบเรียบร้อยแล้ว"),
]


def _sl_norm_text(value):
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\u00a0", " ").strip()).casefold()


def _sl_key(value):
    if pd.isna(value):
        return ""
    value = str(value).strip()
    value = (value[:-2] if value.endswith(".0") else value).casefold()
    return value.lstrip("0") or value


def _sl_has_value(value):
    if pd.isna(value):
        return False
    return str(value).strip().casefold() not in {"", "nan", "none", "nat"}


def _sl_read_reject(text, main_items):
    """Return (frame[Item, Reason], note). Works with or without a header row."""
    rows = [[cell.strip() for cell in line.split("\t")] for line in text.splitlines() if line.strip()]
    width = max((len(row) for row in rows), default=0)
    if width < 2:
        raise ValueError("ข้อมูล Reject ต้องคัดลอกจาก Excel อย่างน้อย 2 คอลัมน์ คือ Item และ Reason Desc.")
    rows = [row + [""] * (width - len(row)) for row in rows]
    item_col = reason_col = None
    for index, row in enumerate(rows[:10]):
        labels = [_clean_header(cell).rstrip(". ") for cell in row]
        items = [i for name in ("item", "item code", "item name") for i, label in enumerate(labels) if label == name]
        reasons = [i for i, label in enumerate(labels) if label.startswith("reason")]
        if items and reasons:
            item_col, reason_col, rows = items[0], reasons[0], rows[index + 1:]
            break
    if item_col is None:
        # No header: pick columns by their contents.
        known = {
            _sl_norm_text(token)
            for _, allowed in MASTER_REASON_DATA
            for token in re.split(r"[,;\n]+", allowed) if token.strip()
        }
        reason_hits = [sum(_sl_norm_text(row[i]) in known for row in rows) for i in range(width)]
        if not max(reason_hits):
            raise ValueError("หาคอลัมน์ Reason Desc. ไม่พบ กรุณาคัดลอกข้อมูล Reject พร้อมหัวตาราง")
        reason_col = reason_hits.index(max(reason_hits))
        item_hits = [
            sum(_sl_key(row[i]) in main_items for row in rows) if i != reason_col else -1
            for i in range(width)
        ]
        # ถ้าไม่มี Item ตรงกับไฟล์หลักเลย ใช้คอลัมน์แรก
        item_col = item_hits.index(max(item_hits)) if max(item_hits) > 0 else 0
    frame = pd.DataFrame([(row[item_col], row[reason_col]) for row in rows], columns=["Item", "Reason"], dtype=object)
    note = f"Reject: ใช้คอลัมน์ที่ {item_col + 1} เป็น Item และคอลัมน์ที่ {reason_col + 1} เป็น Reason Desc."
    return frame, note


def _sl_read_main(text):
    """Read the two pasted columns (Vendor, Item Name), keeping blank rows in place."""
    rows = [line.split("\t") for line in text.rstrip("\r\n").splitlines()]
    if rows and "vendor" in rows[0][0].casefold():
        rows = rows[1:]
    pairs = []
    for number, row in enumerate(rows, start=1):
        if not any(cell.strip() for cell in row):
            pairs.append(("", ""))
        elif len(row) == 2:
            pairs.append((row[0].strip(), row[1].strip()))
        else:
            raise ValueError(f"ข้อมูลหลักแถวที่ {number} ต้องมี 2 คอลัมน์ คือ Vendor และ Item Name")
    return pd.DataFrame(pairs, columns=["Vendor", "Item Name"], dtype=object)


def _sl_read_rp42(file_record):
    """Find the sheet and header row of RP42 and return the four columns used."""
    wanted = ["Item Name", "CHECK_IN_DTTM", "VERIFIED_DTTM"]
    data = io.BytesIO(file_record["data"])
    if Path(file_record["name"]).suffix.casefold() == ".csv":
        sheets = [pd.read_csv(data, header=None, dtype=object)]
    else:
        sheets = list(pd.read_excel(data, sheet_name=None, header=None, dtype=object).values())
    for raw in sheets:
        for position in range(min(30, len(raw))):
            labels = [_clean_header(v) if pd.notna(v) else "" for v in raw.iloc[position]]
            if all(_clean_header(name) in labels for name in wanted):
                frame = raw.iloc[position + 1:, [labels.index(_clean_header(name)) for name in wanted]].copy()
                frame.columns = wanted
                return frame.dropna(how="all")
    raise ValueError("ไฟล์ RP42 ต้องมีหัวคอลัมน์ " + ", ".join(wanted))


def _sl_match_reason(subreason):
    """Return (matching main reasons, exact?). Falls back to partial text matching."""
    def squash(value):
        return re.sub(r"\s+", "", _sl_norm_text(value))

    wanted = squash(subreason)
    if not wanted:
        return [], False
    pairs = [
        (main_reason, squash(token))
        for main_reason, allowed in MASTER_REASON_DATA
        for token in re.split(r"[,;\n]+", allowed) if token.strip()
    ]
    matches = [main_reason for main_reason, token in pairs if token == wanted]
    if matches:
        return matches, True
    # คำใน Master อยู่ในข้อความ Reason Desc. → ใช้คำที่ยาวที่สุด
    inside = [(len(token), main_reason) for main_reason, token in pairs if token in wanted and token not in {"ขาด", "เสีย"}]
    if not inside and len(wanted) >= 4:
        # Reason Desc. เป็นส่วนหนึ่งของวลีใน Master
        inside = [(1, main_reason) for main_reason, token in pairs if wanted in token]
    best = max((length for length, _ in inside), default=0)
    return [main_reason for length, main_reason in inside if length == best], False


def _sl_lookup_main_reason(subreason, vendor_is_crossdock):
    matches, _ = _sl_match_reason(subreason)
    crossdock_main = "คลัง - รอสินค้าจากคลัง All Now (กรณี Xdock)"
    # ใช้กับรายการ Reject เท่านั้น: ไม่เปลี่ยนเป็นสาเหตุ Cross dock แม้ Vendor เป็น Cross dock
    matches = [main_reason for main_reason in matches if main_reason != crossdock_main]
    return matches[0] if matches else ""


def _sl_build_results(main_frame, reject_frame, rp42_frame, columns, crossdock_wins):
    main_item, main_vendor, reject_item, reject_reason, rp42_item, checkin, verified = columns
    reject_lookup = {}
    duplicate_reject_items = set()
    for _, row in reject_frame.iterrows():
        key = _sl_key(row.get(reject_item))
        reason = row.get(reject_reason)
        if not key or not _sl_has_value(reason):
            continue
        reason = str(reason).strip()
        if key in reject_lookup and _sl_norm_text(reject_lookup[key]) != _sl_norm_text(reason):
            duplicate_reject_items.add(key)
        else:
            reject_lookup.setdefault(key, reason)

    checked_items = set()
    for _, row in rp42_frame.iterrows():
        key = _sl_key(row.get(rp42_item))
        if key and (_sl_has_value(row.get(checkin)) or _sl_has_value(row.get(verified))):
            checked_items.add(key)

    crossdock_main = "คลัง - รอสินค้าจากคลัง All Now (กรณี Xdock)"
    crossdock_sub = "ไม่ทราบสาเหตุ ,Vendor Type ไม่ตรงประเภทจัดส่ง(แจ้งจัดซื้อตรวจสอบ)"
    submitted_main = "Supplier - มายื่นบิลแล้ว"
    submitted_sub = "อยู่ระหว่างรับสินค้า/รับสินค้าเข้าระบบเรียบร้อยแล้ว"
    missing_main = "Supplier - ไม่มายื่นบิล ไม่มาส่งสินค้า"
    missing_sub = "ไม่ทราบสาเหตุ"
    results, stats = [], {
        "reject": 0, "rp42": 0, "crossdock": 0, "missing": 0,
        "unmapped_reject": 0, "duplicate_reject_items": len(duplicate_reject_items),
    }
    partial_matches = {}
    for _, row in main_frame.iterrows():
        item_key = _sl_key(row.get(main_item))
        vendor_key = _sl_key(row.get(main_vendor))
        if not item_key and not vendor_key:
            results.append(("", ""))
            continue
        vendor_is_crossdock = vendor_key in {_sl_key(v) for v in SUP_CROSS_DOCK_IDS}
        reject_sub = reject_lookup.get(item_key)
        if reject_sub:
            main_reason = _sl_lookup_main_reason(reject_sub, vendor_is_crossdock)
            subreason = reject_sub
            stats["reject"] += 1
            stats["unmapped_reject"] += int(not main_reason)
            if main_reason and not _sl_match_reason(reject_sub)[1]:
                partial_matches[reject_sub] = main_reason
        elif item_key in checked_items and not (vendor_is_crossdock and crossdock_wins):
            main_reason, subreason = submitted_main, submitted_sub
            stats["rp42"] += 1
        elif vendor_is_crossdock:
            main_reason, subreason = crossdock_main, crossdock_sub
            stats["crossdock"] += 1
        else:
            main_reason, subreason = missing_main, missing_sub
            stats["missing"] += 1
        results.append((main_reason, subreason))
    stats["partial_matches"] = list(partial_matches.items())
    return pd.DataFrame(results, columns=["สาเหตุหลัก", "สาเหตุย่อย"]), stats


def _sl_output_workbook(main_frame, results):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Service Level"
    side = Side(style="thin", color="D0D0D0")
    border = Border(left=side, right=side, top=side, bottom=side)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def put(ref, value, fill=None, color="000000", bold=False):
        cell = sheet[ref]
        cell.value = value
        cell.font = Font(bold=bold, color=color)
        cell.alignment = center
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
            cell.border = border

    for column in "ABMN":
        put(f"{column}1", "เพิ่มคอลัมน์", color="00A650", bold=True)
    put("A2", "dd.mm.yyyy")
    put("B2", "DCSB")
    for column in "MN":
        put(f"{column}2", "คลังกรอก", fill="D0CECE", color="FF0000")
    for column, title, fill in (
        ("A", "วันที่ดึงข้อมูล", "D9D9D9"), ("B", "ชื่อคลัง", "D9D9D9"),
        ("C", "Delivery Date", "BFBFBF"), ("D", "Vendor", "BFBFBF"), ("G", "Item Name", "BFBFBF"),
        ("M", 'สาเหตุหลัก\n( เน้นย้ำ! ต้อง copy จาก "Master สาเหตุหลัก " เท่านั้น )', "FFC000"),
        ("N", "สาเหตุย่อย\n( กรอกตามหน้างานที่เกิดจริง )", "FFD966"),
    ):
        put(f"{column}3", title, fill=fill, bold=True)
    sheet.row_dimensions[3].height = 36

    row_number = 4
    for (vendor, item), (main_reason, subreason) in zip(
        main_frame[["Vendor", "Item Name"]].itertuples(index=False, name=None),
        results.itertuples(index=False, name=None),
    ):
        if vendor or item:
            values = {
                "A": None, "B": "DCSB", "C": None,
                "D": vendor, "G": item, "M": main_reason, "N": subreason,
            }
            for column, value in values.items():
                cell = sheet[f"{column}{row_number}"]
                cell.value = value
                cell.border = border
                if column in "DGMN":
                    cell.data_type = "s"  # keep leading zeros, never a formula
            sheet[f"N{row_number}"].font = Font(color="FF0000")
        row_number += 1

    for column, width in {"A": 16, "B": 12, "C": 16, "D": 16, "G": 16, "M": 52, "N": 68}.items():
        sheet.column_dimensions[column].width = width
    for column in "EFHIJKL":
        sheet.column_dimensions[column].hidden = True
    sheet.freeze_panes = "A4"
    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def _sl_clear_upload():
    st.session_state.pop("service_level_file_rp42", None)
    st.session_state.pop("service_level_uploader_rp42", None)


def _sl_render_download(main_text, reject_text, rp42_file, crossdock_wins):
    if not main_text.strip() or not reject_text.strip() or not rp42_file:
        st.info("ใส่ข้อมูลข้อ 1–3 ให้ครบก่อน")
        return
    try:
        main_frame = _sl_read_main(main_text)
        main_items = {_sl_key(v) for v in main_frame["Item Name"]} - {""}
        reject_frame, reject_note = _sl_read_reject(reject_text, main_items)
        rp42_frame = _sl_read_rp42(rp42_file)
    except Exception as exc:
        st.error(f"อ่านข้อมูลไม่สำเร็จ: {exc}")
        return

    try:
        results, stats = _sl_build_results(
            main_frame, reject_frame, rp42_frame,
            ("Item Name", "Vendor", "Item", "Reason", "Item Name", "CHECK_IN_DTTM", "VERIFIED_DTTM"),
            crossdock_wins,
        )
        excel_bytes = _sl_output_workbook(main_frame, results)
    except Exception as exc:
        st.error(f"จับคู่ข้อมูลไม่สำเร็จ: {exc}")
        return
    if stats["unmapped_reject"]:
        st.warning(f"มี Reject {stats['unmapped_reject']:,} รายการที่หาสาเหตุหลักไม่ได้ ช่องสาเหตุหลักในไฟล์จึงเว้นว่าง")
    st.download_button(
        "Run · ดาวน์โหลด Excel Service Level",
        data=excel_bytes,
        file_name="Service_Level.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        key="service_level_download_reasons",
    )


# ไอคอน Service Level (ออกแบบด้วย Canva)
SERVICE_LEVEL_ICON = (
    "iVBORw0KGgoAAAANSUhEUgAAAJAAAACQCAYAAADnRuK4AABybUlEQVR42pX9d7Qt+XXfB37271dV55yb7333xX7vdb/u1zmiG+hu"
    "oJFBgKRIMIqjIS1pbNOWvUbyaEmUzKE91lhhLVuWls2RyaEpiUPatMQgiabAABICyUYiMjqgkTq+7n453XByhd+ePyr9qk7dptxY"
    "B/e+c0+s2rXDd3/3d4t95MuIWABQRcQAkv9bAJHiX1LcNP8pgpT3ickfUTwNEaT6B/Xr1f9UoXgfyV9PRFAFQRsP91+n/BxipH4z"
    "zR+j/r/LB6ugaHV//ofy/fC+T8dnpP33/7P/aeup3mcpP0N50LT+4FreXz6/+lgG1KHFY9V/n8YHFsB5X6v1/arnC8WL5f+u3i5/"
    "bSmO3+J7SHXeRCAQTP6RpT7AUp+98gxVRoNSvLFU94tIbXPliZH6DnmLs1AZiCptmxOV6mQrAuIa71s+TgEpjoAKuTEpiGh+v3cs"
    "xD8m0jTW/DNIcYy1daK1eoo2bMszsvJXleriq60gNw3tMtXimOV/9Y+t/2hXXJhaX2jFl9f6uCuqxekRalvU9kHPj4tU5lJ8Plc8"
    "wdRGXV+l3mfR6mWD/AVccbKKFxVFMDTOaHX1elZbGZurXlyrq7vDaKS2emkdRZXawyDqGXVxtUn9bqgWnsrUV2510LRhKbroF7xr"
    "teVhSuNZcJye75AuryWNx9ZX/eJPKY5alxFpdQ48I9KDXsu7QAW0NPjqhR2oqHoOI3f92vzo6p8a/z21Zexd31sJUFfGlNxovJMI"
    "pnEFNWKElIaiVQgrXqZ+fJcBStfVV1xRWhuA+hdhpwnI4utJ8yurfzK1eZIrA/XDNV0RTYsrtm1K0IqNi5FQ8U5ul0G3voM0/ybS"
    "fDdVbUaGlidXLxTWZ0I6Yqq24n3zdNVR1ftuqo0UoHytwItX3rVRnkyXG5HULr6MdSKm9gBaGo80wp5w8LGtw+JiDpKHxMalU5x/"
    "aT3fNwD1D713sry/q+95FkNIFaNaZ1obxunnLNq8WNTzRqr1Qxt5nHRclAtXU52n+Ce4DB3t3Kl1SOrz7qUdorUB1ie4FR2qd/WO"
    "YXH88WO3q17e+PmKeE/VRf/a9Hci9eGU9pHQzmu1Gbc6Dp4sHtfcUEsPkBuudCa8/if33lu1mQPoW3jEduiR1tXuX5Ftz1V9hWYo"
    "qVIH/2nlBSLS/Df1XQvHSGh4fvk/m9KLX5BoKx/RRh6oqoX39j62+GlM/X0CkcKbqFJGMMUUbyZe4SXVJykrtdyM6yuq/v9mYlqa"
    "q7aqqvYHr97DSMcJLyu7RpnV+KlVKqr160nLR2sRwJRWjuFHFamNofJOUuRhulBhNryjf3L9oqSV9Gnroq09lnZdR8Xrmcb5l6rS"
    "bD5a8LyfKqirvnfD8P04VTgI31eqauvyLM+RyaOTSp5EC4AxLVP3D3R9v+SP046Q7VVgfhZSeg/vpDbCIn61lruzypa0w+j8/8yC"
    "+9c8eTygJG87EO3KYrwU0Cwkj7LwDG16DFEvzPnHQzrCeX0BlJeA0DZs70JpfFDxqkT1Ul6BApbx7xdpRq8qX6rirfqJbfPkuKa3"
    "zp+Rf1oj2iquvAui6bqLK1O7qytZPDsHJL/tN/Rcp/93PSi/lLd4fe0MhdI+c9KMKdJ1v3TkSX7saFV7Tc94UJg+6Hi0Q51fNuti"
    "iG18NLdg0Avv4X2XstKShSvGUCWcIs2XMrWNtbO5wHf+C3hRFXbKKku0zpda5XAb8BNpYCmIabn2xYRYWiev4fpFWhWHdgBcLJTl"
    "tApSKSs931i07YuERgTX5mfUhsHoW3s6zzoa9aG2kvuOC0+kA3soQ3Sr4qxfxg/tpsCNPPC3AWS1Ksm2e+2oUrUKuoqKEEgnUqzF"
    "m0vzkmkAiO3YpU0j0QMOZst1l89tGI905mu1s9Y/Cy1eNKZm0eZXioopCkr/wnNOimTSz2XkLfDprjDTrgu7SnSpQVOpwdDGl2yU"
    "VwXYWWaffpqqjmZg9qra0rFLfVUIsoD2FOGnyBxkAQBoVLgKgYpnKNUPU7cGxIA69UOcHJCDyIGnsf0BC28psohKtxLSBvLZKDCl"
    "daC0WTCVL2CkQqNLoFEQjMkPZpwKs7mQZfVREmvoRzCI8m+YZSUAr3XbxA/xfjlvZKG7IGVe1v6+5XfSZtipYBzt8BDazoH9Foks"
    "hDBthfHKJ0uNK0lHQ6Rwc+IlQZ0Vb1D3s/zWQn6QpbRGKZJedZ5XK9280J0TSQMW6Uwixa9ApAH4NartMoR69y6kYiI+pN9sGlRo"
    "bZ4XC8LuxGCM45Zt4e5TwqljlrUliGPh0g58+1zGKxeVJDNsLOXvmGV1oqsNvEhacEeX49aFgqQZJXQxfLeq0TaKIOoh9V693jap"
    "Zs63iLlqV2Xv4xZivIScxqsHi2lRGyuQZhkp0kpGu2KEeNiUNMtwVe8DmIZXaKMS0sgfOqqSdmOSA0Jr8f9BALPYMk8zvudJy1/+"
    "nlXe+0jE1mpZXebPtwaG44ynvzbj//e7M37/C0oUCks9SDPF+BWQ73DUu0/1wEJw8bLvCIqNvFA9qEDpeun8TBWtCpUGNto4v1Lk"
    "X9LEtUR8sLDVA/av/lb/T4JHv1Z142tDlfI+LbvdjYDbSJy9DEWklVi3ejYduEYjjOmCo6oSeD+z08qlevnTArzvAXUo1sJwFnBs"
    "c8bf/ysDfuK710gSYTwFE0RkDlyWIgLzeUo/EtZXAsLA8WsfH/G3fn7CztiyPHC4jDoP6UoTPXdRJvzSwH48bE11Een3yv5mJNOO"
    "pL+do/jGW34eWSjlc3jIdQAZ2lHJlQCaLqQuEj76jHfiPZqGGG2eINPoI+Uh3TS+qG/NvgcQH/dpWIrUFZ628YqmASHSODBvDSNo"
    "oxViRRnFIU/dM+Vn/+YS95xZ441LMRhDGMBXvvQsz7zwOi7Y4O2P3MYTb7uVLBPixBEGhtPHQp77zpQ//zNDzu8YlvuKy/IQ439c"
    "I3XPyjmtj6XqQjKsPjCnreS+nQpUNACtS/EuwNYP75qnHNrV9K1epwAZW2i1NtB77SgvvfQ7ePRrSFlxlQ1VQWuDoW4fiHZ3oKWZ"
    "3LYBxcqA2siveAZSHBSRNiTQ7MVpR0NVaOUWJccIwVhlEoc8ddeQ/+9PBWwfP8LFK1MG/ZDQOH7+l/6QX/zVr7J37Qosr3P07J38"
    "Zz96P//Rj74NVYNzShwrZ071+OoLMz760xPUGMLAK48RUiekWZ4nhRbCwOHSdoonHh+nDOFFvimthime1/cxrkYYa3citEVHarZg"
    "lJoOUv3VaavcLRkgrqvKFKka7PlzrD3+n9fld0X7Mf+t1wms2hqNsOUjX1Xi6nsw8bxMO6yUuJB0QyjSlet09M0aibw06BwiBmOV"
    "xAUcWRrx//yxG9xz/0kuXJkRBbA06PHMM9/gv/2VkNnWD7Ny6kP0Nk+zM7zIV7/8de6+JeSuO88wmcwIQ+X6zZQH7uwRiPK7T2fM"
    "HExmMJvnhtMLHVtrhhPbhiTJuL4n9CNZbNhWwKF46aR0gLBSlfvS6JstQHIeK6LN+WpBI61j5hsu0gx9hXU1cSqRv9s4JwpBMwSK"
    "x7J6q46d/Hvc0+peS+sqkoPboYsH00/28m6wtj2i1KV808UL9x95mbvP3sbuULHiSFIBN+f6ZJNJdJp+WJT2yw+zkk7ZP/cFLl56"
    "EJclpFmKYLEGzp2f8R99NCJOlW+/kXDrUcsthw2njhoOrxuObFk210OGY+Xn/vWMX/hYSmQzRD0IzeTuv5H6qeLUZwlJF1HqAMDR"
    "K0pUFhP1TiaMD0PUSX/NCl3sn9c4thE/bwpqaEYQRLuvhvKDmiZYKc3KSRq5rDSAtQaJSpr9U2GxKtAGQ4+CQiCtlk0dH+oGd/m7"
    "IiZC5vvce3LI2sYWO8MpRiBzSpLCoN8nTWJsv4/LHFmyjwQniNa2GSyFJGlGkubQhbWCOuXmruO/+LEAY6Ii1xHSDNIM4kTZ2Zsx"
    "6AX8o7++Qpzs8vO/DRsrkCTgVMmckDlD5srj4wgsRKESmNywnKvhFPVKB+0CSD24RttkEdHKC3Xiuo0qzTSKLm3jUg0MXUSL8Bto"
    "qyJv9rXbzbsDylG/baDaBBWlyceTFi1CnfrFXWWUIgcx8JrhQAxYC4olzZQ0zW/OZaSpcsfGBd7/5DESJ8RxTBjkif/ufsIDdwTc"
    "cXTOt887jm0bnBr2xgFPvu0Mb3/4NkaTGJdlxJphncGI4Jzh3MWsQndLgNEawRaoxN7+nDie85e+O+AX/82M0ThgeQD9UNlYVbZW"
    "lLVlRz8S5onh+p7l3BXh+hBCqyz3BOeagI2q5xJEFjv0Xi5Ytcy0ZiBWybzqYsWqTbigjobicSjxUKC68S3B255BTJkDGaX4XVq8"
    "5k6Dko4SUX3qhXSw7HyL1wbdQypWZJt5VybYpmFL1iiZWvYngpWM5QGsLyuH14Qjm8KxQ8IPPDHmoXtXuXRtShAYjMlfP0thfcXy"
    "0pvCT/1sxstXAQ14++1X+Ac/OeP4qdOMJnNsAVBaa7EiGCOdHXzV+vMJDoPgFH79E3u4zLC+FmB7hnkixFhSEzLXPE9aCRWZp7z5"
    "puOPng95+RJsLHmv2whputB3XGAPtuJG2+2rV7Xlv3uUZC9u+ViWNF+tRoeCR58pQ4hW5C1/0qJshLZ7SbKYAYlfuXU2Fc1BjEzP"
    "Hs1Cb6xB8i9xHQPTNCSUOT/6HscPfWCTtaWUlX7GoJcRBQ40ZTJX9saOwJqquhDAGiFLYWMtYByH/OnzShynvP9RZWlgub43JRCp"
    "cxMBIwZTlu7eMdGig4FqXtQUR3epB//qcwl/+vIqsQsYpn1mJiBODSKGAINkKYMo4/gJx33HJpw2I/7kmYjf+VLAauQaZbfPG1pI"
    "M/zG9SKTuzFhoV7frTmV4TMhtAWGNlmXihOpcqAufq82TxgNqutB6bM3IiDaGeukE+5vvnW7K69eiwXyUDGJLffcMuenfmTIj/y5"
    "07z2xnV292ZMxsJwX0kzoSDkEvUCEs2KqqMYA1AwolzbiYnCGR95ewgi7AwTLl3LsAbmWl/xRgQkwxTeVSr+Uj2hIEUyjOavHyHs"
    "xn2+Mdni2CEhXBLWt4RoE+hBgpIlhviy8MZLKW9c3uD225Z4z9sus77S41/8ccjKQMFJa8xH/j0Hjxb/qgsMgDrLEa//sAiSSyOR"
    "qsqd8LFny3JRPV5I/r+qF2Na5XWT1tpFXygJ+gvMfh/bWOA5a4FJmQb/RSiqF8k9xzwz3H4EfujBr/Ljf/5+Lt1IuHRlh7XV5eIx"
    "Bmulctc5+clhjMGKwakrvKBWxpS53DtZU1clqpBlWiXnVakhgrXFnFbF3Mt/ZvkLocBAlFfTAf9Ob6XXDzE9wYXC3MIshUkGsUC6"
    "AvNEGX86xr1iOH6b4yOHz/OV5wb8289bNlfzz9H0Nl3MA795WjZqfd5Qa2RJa4C2ZHE2eWxeiqFNsn6JcAbVeBDSaEJKRwNOy+S2"
    "0dyUBkdkgf7Vdrl6wHSG9+5GCopFkd07p3mrAcHFELsIM/o0n3/mBd733rNc39lj0AtIkxhBSAvs0UiLRlvQN8QYXOZQcsRY0CJB"
    "dmRi859OgQx1UhhvfqCNCMYYnHN5/6zwOJnLq0SnDpc5HDBTpRc4ruzD3txgLRij9EOIwpwV6lJlLzGkhwX5/h58NuHKMwF/Gp7g"
    "PQ9e45tvWs5dVpb7UoHG2uH921RYbU1dLNhcRdFtc7fKdzALzM2GW9Icag9EW1TUhRDVohI0RkfaZG3pYEFpNy9IF8mFYgQr+dU4"
    "j/NUFCAMLcsDYSXIWFuBI4fm2P0rnL8oXLmygwTKdOYQI5jCA9VgnSzyFp1WXJ8syzCAMaZo/CWoyw2rpjvU3KDyNY01aOaqKzr3"
    "PLmnSzOXtzJUiSLHPW7MyrGQO7YdR9eEI8twaAlWe8I4Ub5yw/Hr31G+8zWLfTxEhgmvX+xx6+oa3/W2Kf/s98v3F6/B3GzPy0Jb"
    "p9mbqwNuk+nY+C2n7ixaXEfOVD4lKPsm0iCIs5AHic/ykjYV1edVS0dndHEEpXrNwkNZa5jHECfCkcPC2VuEE9uOY1tC387pRxn9"
    "SJjuz0jmGVfevI+vfuE53jy/z+nblpnNMsLQIkbICnddURA0nz8pT6oAWTnJWvy79CqZc15IcpU3ds4V10dhQCJkzlUejIqbU+RF"
    "zpFmkMwT/tqTu9x//1aLP1X/d9cGfPCk47/5UsqfvBaw8nhA9LTj5eGAD55KOHXEcfmGEoVlwaStFodX1S60xzrCnTaf0wT+O1ol"
    "DQfTxI2CtgvsdhMeaaJzqiKnN3Yzlesx2o7iN+92GdgfwfHjhu95wnF6KyYdC9PryvQ14erEsr9nmA5hnPQwM+HWYcItV0MuXNrl"
    "9K3LzOdZbiDkHkjVoc4VjBFTJcPqXJ7oikGdq6YzVB1Z5orcR/OQVACgRmpoIs+xgvz1i9I9yzLUOdI0YTKZEc9jxpMJszjl6vUR"
    "g5WIM3fdjhElsItKA5nCsZ7h7z2m/OXPpVyYBRw9K6RXQuIw4K7TCecuOvoRZAcOimvn2Lhqe+y6K2S1G63SObDS7peJ5IOF2pwS"
    "UC/pqgcHRUwT1BNpTD+I73kaHOKuCdXCcwkEVtgbGd7zDsP3vyPl0ksBL31jHTcPCK0F57DGsDUI0J4ym2VEw2scme9xPMx47dxF"
    "3vnkcabzGUqEOsWYJp0hz020Mo4yHBhKQ8lPp1PXgPnz7+zIUFzmSJKULEtJ0ozZdMZ0Nmc2nTOPY+bzhDjJclTaKcYEhEFAJI7D"
    "25sVz8h2tP+MQOLg+JLlz59I+R9fgsAIpi9cmxlOHyt5PHRPCtMavarwNld5xcXZN1nIprSYusm9sjuQd+TFSw3KfKnwBZWX0YaC"
    "hTTm3xu4QqOD28FDWhhQpCK1Bxb2hsr3vB/+wpMZn3t6g+mVPqs9IVg2xPMUB1inBPOUIHMMpgmX3nydl65/kxvTMcmFKbM4Jssc"
    "8yQpRBbqsOoyV1STgkOrnk/OPs1ZCInLE191jjhJmM/mxPOY2TxmNp+RpAnTaUycpGSuSJhVEBNgbYARQxD2WVsO6Vmlb5VIHMzH"
    "3H7fXTz4wB1YPOEGuo1IgXcehtVnHXFq6Fm4PrWcXhV6PSnaH7UIxOJkrjYKqAanyKuiKkZl10hcFYlMzuipjicdlJRytLn9gdQs"
    "UC9VDx4KlDY78CCcyPs1sDAaGx553PKTH8j4vd9cJ7ve4/hSynbPstKHwaZhpW/pW7AK2Tjh0qWAm+4QzHpshEI8HjEezwBI5vOC"
    "72wa3WV1+ZXoNCOexcRpQpqmzGZz5vOEeWEo8zglSR1plodkI5YwCDDGYoJlwr7Fap6vZVmGpnnoytKMdDYiE0fWj0itMFiKuOOu"
    "u3jqA+9me2M5r/4KUrtol+JNfju2JGzh2B0J231hTEDYg41VYW9XCaM/S3DGmx4R9Qj3bRqwLOBBC7FOPbEL9dml3lhPyc4vAr3X"
    "xDRt1LxuqrdGftUr5OUtO/ZSVVtpKvSPhPzkhxzf+WSPM+kS73rCsL01oG9zXCaZw3BfkV5GuOHIrGPlIcfJjx6H/vu4uj/kC898"
    "nmQ6wgarzKeKc7lxzOOY2XTKbJbkniSOSVNHHKekmSvyHgFrMBJigx5BtEyvH9AvcocsSUnThDhR4vGcJMkT5l4/Ym25x8bmCmtr"
    "K2yur3L08AZHttc5tLnG5uYqm2tLrK+EhMutcSBXH682rKYK6z3h5JLjjcvCpsCIEHqWwxsp164r/Z6QKt0KIVUKL536RCUNBI8q"
    "2JgrbL2m4EvF+DMcNSMiWBglbuUsTTESXayoRJoY0VsMFdaJOKTO8MTtypGrypFwk/vfGZElMN6FG7OcxDWdp5x5n3L7+yy95YAg"
    "DLEWYJVxepivPn+BP34244vPX2RlAKPRKM9DUiVTcGoIgghMgNgeIhbtCUHxFZMkKQ6oEs9mxDNX9MoMQRCwtDTg0NY6W5sbbB8q"
    "b6tsb6yyuT5gebnPoB/S70EY1PmNurzic5HgLl9D9t6AgcBgA7Zvy0FW9Uata1koeqFwxwY87WAeKxIYxpnh2Ba8oA6wB7NsWiJa"
    "7eMvLWEq8fOjTi2pxcKnfI4UXzSokuH2TIzQPZdUiBKJLg4EykEyLKqeGBU4FY5sRDxwKOEWu4rZ6HHtmjKdQhzDPM0Y7qW84y8J"
    "D32kx0zBZTDLwMX5mM10mtIPepy+9RRffv5NYrPK0qCH6eV4jlMliROSOH+Cy1KmszmBzbvqURSxvrrMyvISmxtrbG9tcGh7nUOb"
    "GxzaWGF9fZm15QFLSxG9KA+5pTCa8wBapyUOVE4AKwbF9SzZxz6NOf8FzPsfw0RH0N03yF79Euah78UM1nM3a+rS3ilYEe7dzgkT"
    "8wQigd25cHgj99wqb9G8aOBDRaXpsTilwepseyfnU/hb0jPS4GuL1l4uaIzQ+o1UOaALLG03x6KKWdcXK8r8zMHSwDLYHbLVD5Dp"
    "Mleu5Q+JY2WWOPauJxx7LOO+jywznBe4aPHyxuY/+4OAI9srvOPtD3Lt+g4XLu2gQYZLZzljxVoGgz5ba2tsbqyxdWiDrc31/PfN"
    "VTbXV1ldXWJp0GPQM0RRTgsxnhfRCs3PXXnq9RPLVrO1dWKaH29HGlmSX/8s/e/8IfYHTqPJRfTcy8jJe7HbR0n/5FfgfX8Js7wF"
    "rs4/y0N3egMGgTKeCKEKN5zl1AoM+oYs0zzhVjk4B5K25/HqLK8+X0ykSzimBi7br6kl/6qYkQpqJTDTmGToYsdJe5bcRzPKoSu6"
    "VAq8ZDywDHZiThpY6ht2LgmTWX7GZnPHdJ5yYzTj8aciQMi05Ps0lVCMheXliAfvPMnW2p/j9TcvEs9nLC8vcWhzg431ZdZXl1le"
    "6tHvWaIwfx3fmWrpQZziXHGNmObUVtl/UxqDtLSkewqPlBvP+H//NMuvfoHgPRu4r34RiYcQGXj+E8ijHyU4ey/Jv/sXBN/zH2Oi"
    "pbKzW73e8VVhq6dc3s8bwsM0pL9lWVvJ2N11RKEsTDhJQ03DTzr0AJ1GaY3yVNIWLefQDHzi6xPVHsg0L/OFQdxS+kXrcRzfxTUQ"
    "zEUliEYj1sGhOGMvnDOeRsymymSag3aTecr+KGUnnTE41iPtGvcpqRMGotCwsdZnY+0YD959jDCsRI+qVE0dFeKcZbo46KjkFA3v"
    "Oqr4/641rdzKV6vC2eX5Xxoapr/8KZZf/RK9J0PcC9/MD39/Pc+1rIOnP4Y++RGC1R7pxz+G+eEfJ0hdBcSqwpEVOLXqOHfFkCXK"
    "RA0Y2FpTrt9QeqHXdaxm7RwHKAs1DEl86b9yvNlXcaOWsNHGl2xKT2nRkDYNNYu2KFMjwzLFFIFpii806Kst42mzEkUIFUwy5V4X"
    "cvkiZD1lNnfM04zJzDGNM964OWR3NC9gTO1kQIrkeUkY5gmsmNxAskzJil4Wmrt7Y3LA0lqDNTmpzBipqBnaNR3TEvro0kMtQ53g"
    "yEJh/1c+y9KrX6f3thXcC68hswC0h8yBGTAVCNeQTz+Nuf4C8o3niC/vkVmDuPx7pgphYLh1XUmy/PXjxDBVy5FNcixIupTWDtQO"
    "fAsaqZ8btXQJ/Ll98fmJzcEHcxAG0K0FqK28x7vSlWrgTztoBlWpmsGZCLQfsbtiyEhIEmWeZEznCeM44ebenEsXpgQtxZOuprAx"
    "voEI1kjhUWrOzoFVRvtQCl2aXbVheeq5qhQtkdzzXP7fvkjv1ZeJHt4ie/4NmIaQDmASwTSCSYRMApgahCXk+avoM5dILu2Qls1t"
    "74udPZyH71QBZ9idBBw+ZJrTvl0Vj08ZPKAmOnCmQTs63Mhb4k1BI+JVpaVWwgTd5HoqbyNKm/HsIZrNGXCHEhlhYg0nH14lOCnM"
    "Xs/AKWmak9KnScI0Trl2ae5LfrZmuA+c8mk2kbXmxLUJe9oxnV2+ltPFC7dS73UtFCMSXv+1Z9g4d561+w+Rfu3rSBIhvQCyJG8N"
    "mAAkQzVFU8EOLBc+t8PwO8qhXo8sKThL3vvetS1ERpllwrIq18eGM6tCGElbi6F5scviZ5dKjcPPLKRBIKvUQpSDK7wOBQaDP/sg"
    "0sFEpFu0qOWFKmBuYc7eT+yExCmnbj3Ez/yVTe5Yc4xMhjjNh/KckhZSGBffnJF2qN2pNm90GJce8HHVew0/vEtbwMB7rGu9T00+"
    "UyQQXvg33yB4/RqH7j7M8NlzpHFEZpZx8x5u1kNnPZhGyDRExwGGiPmlgJc/dQl96mHmhzeQeVYpfpRvdecRYX0AezEEAjf2A3o9"
    "w6AnOJXOFkatyiV1pdTFPZN6gKFLqLZ8HWkZXZdXMv4kWIPg3uj6+nJhps7y1VfYVE+8yBfNlEbylglsHO6ztG3Z3g6Z9zI0dbgs"
    "w2VKkqYY4NL53IB8rWylmZp1DBcs5DKuOOlOO8QztCV+S7NC8w3KtRguJhQ+/7HvMHtjyKE7jnH5+fNMkz5zs0ySRiRZjzTtkcR9"
    "sriHm4RI1iPeH6CfyXjsB38U/uoP4VyKEVN9xnKC+dCycHpd2U+FOFVm84CEgK1NIU0cxqinlSSN8KM+k9AfClXxtBI7hQoPyF29"
    "ka0y7BQ5mKnKlOpoltRI7UCfGxpZ1QRCQweoPVtCLfViDMwzZReQEDYGFg0UGyguLaqnoqK5fnnOZJZiDVWJ3TiLXshu5/wd12Rz"
    "7GxRSKRTjtrnJRQUH0QUG8AnfvdFrl2ZcPjsMV77+nlGacQ0WGHs+sx0wNz1iV2fLIvI4hDnesymA+w3+7gfeh+f/Q/fw2RrldUw"
    "Qqw0jDfJ8pzuzq2MWeKIVZimhllm2No0+Vz+gtb0Iv9CG4xnLxf1KB7qn1Vts3X8MayiwVqeUS3lWNVDLhvjsdroddUSsK45EuJZ"
    "crMCW0QijOZ4y75z9BK4/AkY7ccQOMTlnV1TVCG71zOuXZtibD4IqAeoynRdPNIptdT0YHqQCrDWHsv/fq7IE6wR/o8/eIU3dhKO"
    "3nGCl59/k6ELGYVL7OmAEUuMWGKqS8x1iXk2IKHPJF4meKVP/KFH+c3jy6Qm4uThTYIobORp5fsD3Hc0/7LTFLJMuD4NObwh1d//"
    "TPJ8pxBXM4z70r6L1Fdt7fdY9E6mxnJ04YhWcrkt8lGNIRy0Q6B9iWtBwMoFRK/vpnzyf5zysd9KmWCIIsXFruhYG0ILe9dTblyL"
    "MSbPOUqP4KhlJf0v3JCnK24p+eRDqpCiZK0Q1Tac8uQ1wmWZ86BYEX71k6/y8shx6+3HefUbF9iVgGF/wJ7pM7J9xjJgJEsMZZmx"
    "GzC1S+zHK/Rfi4jfcx+/EiUMNrZ45JGzRMt9rDWLax+KC/KeY4aeUWYZpAlc3jVsbhlsuDByfMA6Cml0NLXliWp+1GIvv81ezJN8"
    "XcgRTHtco1nSLFovrWE61W6aaxeUrpqTyV+5kvCxP95jNnUMb4BdUjStnWRghckk48KFcbNZ/Bbip9oqv1OUJQObRlixsG6EnkDS"
    "0onVNirtiaaVbEFFCUX450+/xndmyp13HOPVb19kaITxUo/dMGQ36LNr+uyaJYa6xMj1GZklbibLrJyLSN99J//Ujlk5epx3PfkA"
    "S6tL9KOgaEt090NPbgnbS8owzft/V/YNvYEtWhrSUnaVbtH2gwry0ussOAd5i4ngphR+rtK6QIrvigvmAO1IOUA17CCcQrDAJFAm"
    "NmbJBYz3wW1nWCwZWuE4SZJx8fzEV5htT1F3LgxwBVywYYWvJFO+moxZNsLAWB40y9xhQvYLVQnpSCP88r+coeqJ8E8+/xqvpo53"
    "nDnGS8+/CeLo9wOyOCHJApLMkGaG2GXM04CBDSHLuPfNCebxw/xCcJ3t07fx/nc/yNJKn14vaMoq0xSPTR0cWYUTa3DxmtA3jp19"
    "g7OWtVXh+jWX9wU9mRictHqjkk+WqHTwD2nhG23OlzTDmrCgjpZPs3g5DdVskJcP+ROqBwJPfjmj3aCjNywyFUGC/KCMbmSYgVZM"
    "JIsQGMGlyuWLM29PRTf3SX2pRcmNZ8sI/5/Rdf7a8HX2goTVKCCwys/Nr/FbszGHDCTaCoU0R8fLd+wZ4R9/6TWezVLuOXuEb7x0"
    "nn1S4p5lZpS5NcwCYWoNQxswImQ/HHBJVjl5YcDqoyf4+egqh87cygff+zCDlR5RP2x0kLoqySSD1YFw24YjnjuSLGM6g915wNaG"
    "EGc0xsdF2yGsSBuc34Fvlf8enqG+wpy2xpqlK5UpacEsys37ioQNTTzVltH4Z7KBKh44I2nI+b9zKyyHCvOQkcsnPlVzAxJVxAhv"
    "vjFh5oqx5A4JQfGgqzK+ryP8d3tX+TvpVc5sLfO5IOG/111+h5R3La3xu+mQXxgP2Q4gFcjKKssrVcskdSDCP/rKOb4kCXfdeYQv"
    "vXyJ6yZl1jPMLPnNCHMxTIxlIpZhFHIh6HH7G5ZjZ1b4ufAc23ee4YNPPUR/KSIqkmY/TDaqyBI2yHIe+t2HHDrJck72VNkZCWvr"
    "Bm1Mg3REBR/rMXLAyij/nLfvkgbX66CCJahYhqY1tqG6OAniS7ZJx56gDkyhbK6qP0Aryr4xnDCGZKpMMkcvFOZxOTKTNw8vXpww"
    "m6SEQZQT1b0GqN/g1MJ7D5zwD/ev8V+ba9y5scy/iyfsuJQQ5Us65DNmjZ9aP8Rn9sbc3FP+6/U1bro8z7HF6xbKdUQKf+eFc3w5"
    "jHno1BE+852rBJKy2heYOVIV+lme5KZGCUVJQ8tVEd77rZj7Tln+59XvcPze2/nAO+6nvxQShUFDnOHAOOwdynuOg00z0hREM67d"
    "EO45ZDCSS8u0xzLbG4qEpg53t8R2B0Tfnu5oo7VSIdGe69PFTL4JSHclZ9qBwLUFI+sQaMj7O/uiDCKBqTBxStjPSWCBFUJj6Ich"
    "N2/M2d2fY4NWjiLNsJMBUQqfHI74O9klVldDLiUx48yxqoa+GjbUci4b8XemV3l4fcA3ZM5P7+yyWkzAZgXICbCk8F++/iYfW0o4"
    "efsRnj53k111zHvCyCqjEEbGMTVS3Wah4WJgeNs3M544Ivzs6jc5fPdpPvj4A/SXQnq9EGula/HfwmHzr/i7bjGsrEKc5pMSe/uw"
    "tGyIfAmYAzaZ0dj/1r3iQNpKZQe0MQ5aNWEqDUL14maZC+EqNr80ZPL5M3ZAaIceIA1a5L5VMnWsScDMZUiQz2iJAauGfhQw3FN2"
    "duZ5t72t4eDhns7B/sTxL69eJ3vjOslwylwzrEKqeRkfoyypYSed8w+G17l9rceVKOFv3LhOj9wDOZRBBn/r4gV+tz/n7mPbfOrV"
    "XXYTR2yFocBIhKGBoYWhKGOUeShcEMPDX094zxb87Oo3OXLvbXz4yYeIBgG9KFqckNVFwNO5pmeaJ3D2mOH4thKrYEXZGzqMNSwv"
    "F3P7b7nztY2ctpfE6OKmRnMAtN+aeC29mvHPhmgtTikitcZeQzdGF5eWyALevajs0Jg2U8ZGsAH0E8NsKvRXDZoKBoMRQy8IGO6l"
    "3LgRE7TRDW8sTRWms4zzezGvX5ggn79KOkmKaVJQNdUtUeipYZol/KO966wOQoYDx3+xe4VUlV4q/PXL5/k3vSl3b2zz6deH7GVK"
    "YoWxwhhhZGAkhj1r2LMwjgwXMuHRZ+Z81wb83OoLHHvwDN/9zofpL/foRVFNZBNaAk7NiwFpzv7FKSwvCffekueHgWSMJ5CKZWPd"
    "kmUd6i1vlYRWWommurWrdF+eWaTVGGzrghcDvyz20wv3Z6TFFJA/Y5pEWmMGdZLS3AygjB1oBCtiSMcW6WdYlXxsBkNgDFkacOH8"
    "hPZuk6pwLLzPaJpy4+aMMOuh39rBffMqaRigTgoALL85Z0hcThPVNOPnbt7Ehj1u9FP+9s5F/tb1N/m3dsKdK9t85vUxe5mSWcME"
    "mCJMEcYI+wJDVSah4bKDh74+54OHLL+w/A2OP3Q7H3nyIfpLPaIwIDCttWX/Pnt8GuPphruP5mhmEEA6z9ifCFuHLJmfcqjyZ1Yw"
    "2qX239QQV6VpjdLevuGDjIJprK2seED+xmJpSrlUl5JpSfy3STveHglv95eqYhRiq0wkYwUhngWkNi2EEQQrhtAaklg5f35UkyFb"
    "Pj+ffoAkU6azhOPTHva247iPX4LX9skiS5YJmglZKnkPKc1RXZMJYar88uUdxtmAMxvLrG4PeGz9KF98fcY0yQ157iAujGfihIkK"
    "E4VpaLmawV0vDHnyiPDPw+c4ff8ZvvedDzFYiYjKnMcsDpJqKwQvMA1a5/qBU2UPWyF13NyD9XXbuRx4YaWorwInXRIxzZ6lFHz4"
    "2iVKc0zUJ52JFghhmzxfnp2WMWjn4jY5eEpbujYB5TqfEwcTo6xFymjfoT2hFwlGBWsMkbEYFS6enxJrvYiucTUVHzMQQxYZDl+Z"
    "c/LEGYIf/SD6rRBe28VZcr5NCloaUWbIEgOJJUiFT16a8omblm+Nl/jU+YRpoliEtECA41SYZ7kXyo0n4GainH1hyJMnVviY+ya3"
    "33sbH35XXqr3ojDXSzStIkcXlzTSgle0A2K773RAr5+Di8Y4rtwUNtdrDaTuJqE2YRU94ELvPFeyIF3YWAzjPTVYdFXmLbYESsfs"
    "kXRsFaZz9ZF4G5ozlD1RokAZZBETnVcUhcAYArEs9XtcOD9jNHf1yoPWghwRGESWtUHA2maPW754maGbMf3eh5i98CYy28HdtoHE"
    "UsgeG9QJZAaXGSQ12NTw2UujHAsQwaohzTIkLXIopzg1ZM6RBSHJOOGJb4x56tQGX7j6LA+cvY3vevcjDJZCoiioRKoWrq+OeT/p"
    "WI3qH9l5Asc2hZOb8NoFCI1jZ0+xoWGwBFmMrwnfWhbnmnvn1bTSleYqdThgX0YFbS9+J6MNyzWF4GbOFa00EysSvfhSex41QLtV"
    "yzp6Z6UFK8puQWczsWEuigQ5smBNfusFlisX58xnDmO8DrmP2gv0QsOJzT63H404eWabrT+5RP9//zQr996C7m3Dt3byFkdmcLHg"
    "EoNLBFLBFTebGYJMMHPBzYFY0DQ3ssxZ0tSQmoB4knDqlSlvu2ubb++9wAOnT/KBdz/C0nLueUqcp90adK4FrbXyU+1CQTRPpDeW"
    "DbdvZbhEiCLHzd2MzMHqipCkurCvo45gbVH4Fr24q8t+ICPRVOok6nWijSzs9tTWvIhpKTs0l7DpgYLjLdpfe0bSwQ5KZh3x1DFO"
    "BDso0GhrCMXSC0N29zKuXR9jw1rLpxoRLtFQK6wvhzx46ypPnl3mwcfv5vQrCWv//I9YuX0TkZPIt/cRdblHiQVN8huJgQRcImSx"
    "oAlQ3p8WtwQwAW4U07+acOaRo1y59ByPHjvB+9/9NlaWQqLQVtMdC/Rb7T4cehAt2ftD5mDQg7tPGnC5AFeWKtO5cGjDkKZuYdHx"
    "AqCo/Htl8OUmRG1g++1ulbSQJmmqOFQyvWqa2Xkz1WrF8johKWkbjWVhvhxw8XUtMAyUnTghTZWdDDKTS6qYIoT1QsveTsyVq2OC"
    "oO5dNbrnJXIcGA6tRbzz7k0+eNcqDz12ltP7AzZ+8Y9YPRZhNm5DXxgi8ySP3HFtSBS3+vccVdSsaJrZEBlOYZxx2zuOsfqNL/Hk"
    "5lHe+55HWB5YoiDAGLPQW3aU9FcP+/EGFssvpK61dtVLQ1xRid132iBR0ZZIHftDYfOQzel8QsXTkmq3aTE93Oj4tbnSsjh87u0b"
    "U20MvRXhzTWCrPFJ9OrvthBdmCxd3IbjL0zxrc0trl1s4aUW2FXYM450nHBzDHbV5Oiq5HhQYA2zCVy5PKs2BzqPm5wP/eW3wMBS"
    "aDm20eedd23xgTvXuP/h09xuttn8uT9iLZoS3XYH+q0xMp6DBjA3eahKDJqApJKTiNI8vJFoPle/M0TjjDNvP8J9n/0871u/hafe"
    "9zZW+rmXNFYWujn+StQDsdaG5KB3qjsETe46IaytBxAEBAJX95WNVUMQmKLb7ik8if57LP+VBSGFaut113Jk1RbspyUjsbkgrn0k"
    "pDM0dWtwNBa2tCDXNl/OCMwQLpCSpDCfGLJ+QS43gjWWwAhowJuvjxbI8O2lxEYgsjAIDdurPR47e4gP3b3JQw+f4p6jZzj8v3yO"
    "7ek1+g/dib4yQYYz0BDmAjFIIhArxOS3ee4n5eY+Ctz5xFEe++Tned/6KR5/70MsB0IQBNW8vM8IVp/V9meIibW1LbVFVhLyNQmn"
    "tg0nNiDDEEnGjR1YW80r11xmr2t8RVuNjuZUapdIRid3yBMFa0+/BG32oLSXx7UBZTUNP6v+WoL29uWGvnRLa0GFLFB2rTJAiceQ"
    "HUkRCRFjMNbQNyE4ePPNSRWqOrZDNliJgREGocUa4aHT6yxFlqVeQDiIOPe/PoP8yJwbbz/L7AvnkDXQwWpuOBl5Zl7ERQ0scnMH"
    "7Qmn3r7NQx//U963eYon3n0fa1bpldVWexpUO/aBdIwRuWImXmRhrVvhhWunP09zAzq9rbx+0RBaZTxSrDGsrcDNHeiFXaQ7bR0r"
    "Lw44P5N23uOauGCT6lVbTvm5g/wO0zHB2KHvo6296Sqt1E2a2/f8GbPGlFv+IROXz9/1AmV/P8P1LCbMT6QxBmstUdDj8uWUeayE"
    "tpVatXGx4n5joC8G6YfcfWKVXmSJrBCEAed+61u47xqz+66HmH72PIyHsLKWd3hdHkfUGuTGDroWcOodGzz6h3/KezZO8e4P3Mu5"
    "V67zugS85/5tslTLIZWDGtkLX728q9/PcaY0a44uScsbCZCksLJquONIxqdcviRvOFLGc9hYF65eV3phe8u1NoxyUTFXFvaudWF2"
    "tZ43C6l6gQNpawdDqwpr7CTVxcy+WtvoDRKWKgXa0cxrgAgwFOiTksWWSZblTsCYQjrO0otCrl+ZM53GLPV6xEmTebJADJC8H6iS"
    "k/NXCLn98DKRNYRWCIJ7MZ98EYYzzLsfZ/zZC3DlJqys199p9zq6EXLi7Rs89skv8IHtW3ni8TtZEcfp7SWGM5jGjp41ONVKH9V4"
    "UatamiWLYn9OHZ//6kXOnD7E4a1BUYpL5ySpCNUUxh1HlDQDkYwsTtkbR2xt5DqS6qkQaovpKtCZRvgUED+JRharOVVd7IuIEDRW"
    "LzZ2Th20iVgWQQ6p30QaiubiIaIeiCWKKdpwsTVIBPsjxzgVBksB2ThFAkNgLEFguHptxniUsDLo5SfMM8Kygy0dtG4DREG+//Xk"
    "oSXeZ4XICDa4B77yIjr+LOZ73sno+Ztw82Z+DIYj5M5tbrl3mcc+8Xm+6+gZHn37Haxb6EUBq8spSZwgLmN5yeAKlVnpGlIsWi3O"
    "y22shSuX9sgmaa4tXRDWRQ72B6Y4nnccVaJQ0UzQdM7+TsDWep7GqmtPYbX1o/Fk6rTppxqKZertmG8NkDbmz/JzH/jIVrkJ6q3W"
    "xzVVWJtrGKUr829v6kPq4UlgapQ9mzGLA/ZiYdCHdCSoyUUsgzBgf6RcuDjm+LGV/ECZJqOvjVC7Fm0pMIalAE6s93nX2U16gWCC"
    "e7DfPMe1j38RvucRxv3DWBzJ9SGrOuLef/spPnD6Th59x+1sWcdaL2K5LwyCAZkJmYYhV3fhxs6U0TgmnqW4xBGKstQzbK722NyI"
    "WF8JWe4bwsI9jYcJs9GcB+47zPLaMklSbVRfmB6uSJ6ah7q7TgorYUqSCNY4rt9IOHkcgkC9segOUnzXvL8u6h+Iry0tByueqdZV"
    "WyCV89WGLG4lFyKL0+6LpbkrZuWLxyiVwGNTzXVxI1kaCjMjZFj2cWyHjrSQ3hBriaKAa/sply/P8hyoED5aWFrDItnMv4IDaxgg"
    "HF+Hd53dIgoMNjzD8oWb9H/ty1w7OiBmytK1azw8SvjoE4/y3ifOcmQlQELDjQl8+dyUF16+yquvXuXShZtMbu7Tm80ZJHOWspTI"
    "ZZhESeaQqWWwts7xM0e495GT3PPQcU6fXsEYx/rGEiYMvJ1gi5MlxtsEYAzMYzh+yHJsM+bFPUNgHDs7Cf0wotcT0tgVm4R0sckt"
    "LQpkF/qrLbHGxmJDT3TDk4DxQliHXGjDe2nH5p7mZ6qMh5bVtpYR1uaT/xY7g4SGeCpMYiVaheyqoMZgAksYhSSpcPnqdKFfqNqp"
    "Mdl5Qih2Z/QDy+FV4V13bLHaC3h2tcf1/Q3i3V2YTTi5dZz3fuQu7r7nFvZiwx+8ssefPvcGz3/7DfZv7LAsKbdtDnj7LRvc+cBR"
    "TixFHIqUDZuxpDM0HjOezri2O+LV1y/z7Zde4xOf+lP+eOUQ973nPt7+gdu57ew2g6UeLs0VPmyH/K8/TSuSk+xXBoZbD8PzL8Na"
    "6BiNU9I0Ym1VuHoFer0qHfVSVW+P/KKreQshBe0wsMWBiUBYHM2ptJTbGjTaKhVKHyt1qV7f1WyDdLJ3FTILI8l5xRMTMDcpans5"
    "vTQICIMQQ8jFixNPxa/VVGVxc3aDbO9ysLHXhyQ1SCJsLguP37HJ2SNLXJ8kYI9xaDVgeW2ZV0cJP/fHr/L0l7/DuWtXWD+yzL0P"
    "HOfJM7dzZm2FYyKszBJWp3OiyQw3mxNP5/TSGavZnG2TcuZoyONnt+D74I3rMz79uet8+vd/n6/+/iEe/77HeOr7H+bW27foBba5"
    "iafNWiwEs7Islxe++4TyO06xkTIcpsynjo0NuHLJSxHaAmayAOdUPcu2kn1Dgcy/QsU7ud6YUFAbQIfuoS7q7S0wDv2NPL7ag7Tc"
    "qTf0pGIa+1BHgSMWx8iFpGFGIqBGcNZgwwBsxNWrSS2Q4Dp2fmpzJ0jlfZwSBMLO7oynn73K+544xqHliFlsCYxhsGU4e3gJFxm+"
    "eC3mn/7RS/z+p77KzWDGkXfexiMPvodTh1bZSBx2b8614ZB0krKdZGSJsuZSwiwjw5GqMs8cTKcEyQRzcYyRCadXM/7iR5b5vu85"
    "zh/84S6/+xt/yItfeIUP/cWneNu772D70IA0baq7VbBES0zivtN5VzlTRcSxO0zZ3jB8I5PmPrqq1y5NRIXWlE1DUHOxYJJG6Fo0"
    "0KCBwsmiFkhb54dO42JBzLEhztNeVia1vpBzQtqDVBw7I0FPCFlPcspFYNAgIOz1uHI1YTxNMCasEs6FZUKd1M78AIah4cShJb7y"
    "jV3e88gWgQ0IFXqh5bkh/PNPfIvffvor7G33WfuRezj78DG2+pbBaMpkuA+zjPUUlqxge7bQ9M/QpFhHBTgpVFRtgMFiTYCoIRvu"
    "4/YusLmU8eMfOcS733mYf/ZLr/Jrf+8Cl3/i/bznh9/GyVvX85UMrrm8uLwYXOGFzp4wRH1HmioiKcP9jFuOB8WQoSxsxdQGEi3N"
    "/Rledtt0W/KWezT8pCrA58aWYzsL0xTtjYWysPhVOtYwqnoQQfsxleyvQC/AhRBHlkkYo4EjzgxZGKBxgA1Drl6fMB2nLC+HJK4V"
    "EttXa6sAzDJYXop47J4Nnn95j+dfGfLeeze47oSf//IV/tm/eZoLTJAffpi1d97GWpCS7k+Y7mb0M5dXhKGFYhdYhpKKkCI4ETJy"
    "zZ5Mc60SV66Ucrl3NsYgNiSL57hvvsSprfP83Z86y6/9nvKvf+UT7F3c4UN/+Sluv+cwxtjciMzid5zN4ZbDlqNLMRevQWAz9vdT"
    "zt4aEfXyPqLpTGi1zou0LeFrfIEerygXb+FvzUZU32tJueqgUwfOLCQW7Y2c/o5T/w0bWJG0XrPyTrb+PtZi+sIkgdmKIj1hPlWy"
    "wKDWYnoBV29k7O07VlcXE/nGWHAHcSsH4/LG6J0nl5jPlc9eV/77/+NLPP3FL8KH7iH64Q9jV0BHQ+bjlEhy7lMmQlosXMmk9DKG"
    "VFzecy26IBlaSdLljXGbe1FnGhsfTa9HsjtER8/yEx85xq1bm/zcL32eZG/CB/+T93Pnw8cJgyAHD03zUM5iOLxhuHXb8eaFlH7f"
    "sbMfE4UDBgOYjhUTtAEV7VAYW5zkaKx30nZrphWHvOLOyFsM3/ssw66d99qJ+0grRZKWSkeX8AJIqMymEAcGWYHEGAgFF1iCfsDe"
    "1HL+0gRrW9IrLVmWhU631rNjBsfG2oBP7qT83/7hb/L0S18n/JmPEvzlp1Cm6O5evnEwMHnIkHwcKKVmeaSa/4zVkaorFrjk7526"
    "vFqKMyF1NX2jGjpLFJ1nSDggmI04/5Uxb3t8k5/+m8orX32OP/6FP+GlZy4RJynG1MMDpSIaCqvLAbefyEc2RFPG44TZTNlYzbEi"
    "aeFA/vSqviU1qEUBaIuFlbhRo7TPRy861KA9vWjvp5QD3VVIkoqxSHETvy3rqWPVTVrjyQQXf7f5jGyaCLsquCgjCYUsMDhjILKM"
    "phmXLhe8oA55lnYbrrpJDiyGomANf+9zl/gb//hfcfXsMsE/+HHSM1twfQdxigYBmNJ48tCUijAHEqc4A6ZnsMshZqVHthSRhAHz"
    "0OKikKgfsNoPWO7lK8KzVArmY05M08Sg2iPY3eGlS7dw4wd/kedfXOeR1Rf4L/9GxLe/+hyf+eXPcu4b10gLiD3LlKBoOF3bmeCc"
    "cN+tBrIER8Z0GjOfpWxuSD7mU6WysiAvdfDAhlQjPfWqU6nOfSVQ7qv1FpLQQSfRtZVbNHsEPtG6LRcrbyXo2RpQq92UZg4TkosH"
    "TJWtTSG5mcvwapCTfVymXLgy7pZCaSlI+FMETiEyjgmGn/6db/Mvf/3j2J94EvNDT5ANdzCzGA0tKlnlIVWFTJXYOULnyCKLRiHj"
    "cczL18Y8//oe8aV9ZGdKuD8jihMGmWMrUO5YD3nkSI9HViO2ezNIlXRW5BpRD7t7k2eunWH9p/8JF//oTzn96z+P+/5buP/WN/mr"
    "P3mcf/S/PMvW9ir9lXdx8o5NAhF2dqecf/MGr18Ysb1xO/fd2sMGjjTLcJqxs5eyudovdEmo9ZtE3noES7Uj8jR50NJY1yut6kwI"
    "2tJf4lVfWq0+oKOLK4uNe39uXRTUFIP9utgoqrJeRTTf56TqmE8CtJeShWE+SREUm9p6A85fnBbDdFJ7WKnjt2pTFTZTcoEmDH/9"
    "Y9/it37zdwn+yodxH3wIvbqDCTQ3UM2KZmSe52Qu33uaRpZEAq5d2OfVZy8yeekG9vIeJ2zEmdVlTvd7HD+5zLIo8/GEvWv7fOvb"
    "1/nMF6asLQW8+3SPH7htwPFgDkmIu3yZLwxv48RP/V2G0x0u/s2/zVMfWCez6ySv3uCpO5d443tX+b2PP8PhWw4xWHsImHP+zZsc"
    "PbbObacOEYYht52IWF+37EwTrCbc2Im56+hSnv+oNEBEaYw4d40+a92FXdAqkppIVu0Za1JqAsVrTqp6ZXDb08hbagSJl/FJu7au"
    "Qow2F7t4wKQRUOPYHxvcikNDQyYGDWyx6STg0tUsH6bz5g3qDY7NT+bIw1Yswt/8nW/zW7/+e4T/j+8jffw+uLQDkcW5DMlyNlrO"
    "z8lr5dgKpt8ju7DL5U+/SvrsZW4PB/zAvad4/4cf58HThzm2ucQgsoS28JSZgzhhdHWXN194nS88/S0+/cVXePrZmB95ZJWPyGW+"
    "nt3G9t/6r1g/c4jfeff/lR9YjYnuu4dkrNggJHn5Bn/hXT1eOpfwqd9+hrVj6xx5bJt777+FIIzInBKncGy7x9YG3Bwb1KXs7k7o"
    "Rxv0B5YsUaxpS/PqW4lDHyi0WRZJimssq/MRx8BINweosQ6gYTw5VUM6d5d3VXPyFmLVBd3B5WuNrIWbO0p2mxD0hfkMJLSotRBZ"
    "Ll6fMx4l2CCs1hBQCH4baZO9FRsI/68/ep3f+Be/Q/SffoTk0fvQi0OkHxRtfFNTOHNQimw5QuKM0e+9QPbp17hn/RD/wfe/mx96"
    "9FbOHlnBSL5RKElhFOeajyXHyUif8MQx7rztGPd95O1835df4lP/+kv85h9+hS8/eg//+d//SU7esc2//Jl/wgNf/gq3/sW3kbgI"
    "mxb5Wuowl3b5Dz+wxs/8r5f5+sef5T2n3o892UPTvNeYpHBoLeTOU31ePhcjgbK7M8WiLC/Bzm7usOvcWVsZiq9H3c23XaRxtftk"
    "tZRw4GM6UtIupB22agRSPPleafCBGjBonQ/56tkdQ1Lq7SuzoWMyjRjFMRKluFggNEhgkEHEpZsTdvfnHN4OSVLFGMEaCEMhSXMx"
    "TiNChrIWCr/wzA3+6S/9DuEPvov0nQ/D+QnSs2iqXt1v6iH7tSXsuevE/+ZLbA4tf+l7nuI/e+ou7toaMI9hd1+L98gnaEWbF3nm"
    "HMnIMXKKscKh99zDj951guzUIe796Du4/Y5tPv6xLzD9n/4pTz1xN9mhdUzsIARJwYoj3ck4vX2NH3nXBr/9p69zx6dfpH9khWOn"
    "1siSfIVDFBnuuqXHx1MwPWEyi5lP56yt9bhxM/U8sta77T0ZNGGRqSPtiGLqYQnxxczFk8YVj4ooCwKZiye9Mdpc9bqkuemna31A"
    "B1btl5n5/lFBImE2UYZjxS5BFhTduiDA9gJ2R3BzN65KeWtgNEl47uU94jRjqZcv110J4POXEv7hL/4+3Hca9+eewl2c534pKdU3"
    "pSitBWJBllcxXzpH+ouf5t714/yzv/r9/A8ffZiTywOu7Dl2p7noVWRNsVLT45x6gJMNLDYMCKzh+rU5f/LSVR77sSe599ZNnn/l"
    "On/wX/1jPnR4k+iek7jYIlkIcQhpAHGAaIS7kvD9d844tD7ha595idE3rjKdp4jNT1eSwT235fupxOa7ZaeTmENrgrZGzsWfvhBd"
    "VKegSd8Ske6AUt1vvGJKCs+vHQBgMbBRGY3xRMZ9xNq/efdru/OuLemXVuqvZQ5ihNEoI1gSMmugZ5HQYnuWWWa5eHlMFBRd7ACG"
    "kzmvvDHi333pOl95cQ9wXI+F/+bXPs+N2YzoJz5MdiPLMZjMA3TifHiQGMxgBfNHL8C/fpbvfuoJfuM//gA/cOsWN/aV/ZlixRAU"
    "rqbibWXahAsKb5u6fE5NNeNb3znPkc0l1voB14cZv/qz/4o/+sY5Xj16CpaWIbEwtxDnxqNJgCQBLhZ6w4QfeSjlxfM7XP3aG4wu"
    "TxCb20CcwF1nBtiBwbkcIb95c8b6WrHf1FvG0l4eJw3JQM09jXg5LLRmAU1lLM0d8oaKDF0N1Isn7eLNDkupBNMYJpSKhC3l1GL1"
    "hgZD2SKx+d+9VVLVztASTyIfJhRVCISpMxBkaChoX5BeSBCFZKlw8WqMCXJqRpzA8e0VPvqe4zx6doVrN2ZcvDLnl79wkS9+9hss"
    "//AHSMIBjNL8KDWQQAMzRQbLyB89T/iJb/PnP/JefukHH+b2fo+LozxElobTnLbIv4FzuSiWQ3NtaQdRKMRJzHPPn2NrtcfG2jKZ"
    "C3j6U8+y3OvzF77vL/C75+acOzcjND2yeQCphSRACkMSF6J78PjGjNNbCc99/SLTl3aZzTNsANO5cuvxiGObIWlqIRCu35ixupyv"
    "rnIFGyJvh9SL5vLVTt45Nk28R8olNeXywVZ/tFpgUzhgY0y57kkOSISlW2ZG9S1mjZpAVAOMKjdOdTHBMrChwCBgMhGkL7hQ0Eig"
    "Z/PBLwznr84p1mkU/GLFYTh+ZInvfcc2QxPwS7/9ZaK7biO75w7clQyyYro09cLXLMOEA+xXXqT/9Df56Hc9xT/+yFlWxHJtmi+F"
    "6eJeqXSh8vmkbRga4nnM88++wtpKxGC5T5o5Xjl3iee+9gLv/7EP8jf+0X/CY0+9l9/+2jXSIRjN+30kNg9l8wCZWtKp0B9nfODE"
    "jIvXx1z/1mWmN2LEGtJE2d4IOHPEoKnBBMLuXkwoKYOBVNJ32hCTpLG6qYnL1R5GpTpLDf2nri1yBceqXAFo6pMtQueAt2oTqFoo"
    "+8TTnZLWbJh4iqvSALy15PAq2L5hMjcQZmhkcIFBQ4MJAoh6XLqakMZaFk259g+QZoKzln/1p69z6Y0hS+9+O/N9QcYu39c190aW"
    "Z4oEPcz5GwS/9zWeeuxt/L0P3c6aDbk5zZVZnSvI7K5DWJqmV1KnRJEwn8957rlXWVmO6A8i4lnMcDTls5/7Gvc9cC9HtzZJzqzx"
    "0b/6fcSHz/D5F65hbR83t2hs0cTk3igOkNigQ+HxlTkrNuXci9eYnB/i1JFlShRZ7jwZQgxhFHJzP0OylOXlAtI1frpazrV7uVvl"
    "bZrYXuVl2jvCPIm8+u9SLT9orLiUxlRyc4eYLNC1tdNpSTuJK79AA9SqH2VM3pmUAGJCklmCRobUgoYWCQMILJdupsSZr7ye94z6"
    "IXzzQswffPp1lm4/zWzrMHpVkbmBiSBTIVeKUsgEM1fMH3yJu245zd/+yF2cXu1xbZTRM7k3MZ5QT7U3lZZQreThotczTKdznn3u"
    "NZYGlv6gx2Q8xany+S+/gNiQtz92H0tLAaPdhLV33sa7f+ADfPGaYXItxpoInVsksZBaNAswaYCbCZuZcs9ywhuXR0xf22U+K3fa"
    "G24/HVVHcRYnDIcxa6uGzOXhqG43tQoY6ZC79VdeSscyEa814ndHTRv9qdcAmU6npS1nJgVSKZ4yh7TUf+v2h1+90dSgccXvA8PM"
    "GVIE7UMW5GFMIgu9iOt7jtF4nu9RdTVXRgQ+8dVrXLk2I7z/LMku2KnCGGQEjEDGkhsTA+RLL3F8GvAfvP8Bnji5zLWh0gvMwsZQ"
    "paNLXXgdzRz9njCezHjm2VfohUoUBYxHU6wxvPjyeV574xLvfPJR1lcHGBsgThiFAfd9z0Ms33qW517dxbgQTXLDIQvIRY0C1AUw"
    "g7f1Y/ZGc26+scPsxgyskCRw5609iHIj1jRjtD/n0HoewpoOoRunE/88lCO22txM2FS+N55TKSXuvLXf0uD5tEq+Mhsv5WMLy9Xq"
    "TalXgRdJc+02fX2+HG8Szx1icp6JyRxmIKSBZRIrMjAkVnChIYsC6Ifsjxx7+3G+hEWVzOVA9eXdjM997Sq6skS6cghzDYKREAwF"
    "MxTs0GCGgkwtcmnC2jcv8sS9d/ODD2wwnZVeXRpLT0qXk4dJqXZLCAUe0zPsD6c887VX6AcQhgGTyRSXJdy4OeFrz7/Egw/cy60n"
    "j+Tz/tZig4D5OCO69xh3P3E/L+5BspNg0wCdSTGvn3siyQKYC2dlxrImnL+4T3xlQlZUe6eO9VhbtmSatzT39xPWl2uhTFMmyv65"
    "LeV6pL6/bqSa2pD81NjXFpRavMp4alKdEw5+c1IKXfKGOnorXjY3/fgi1sarumpjbALWiliDSIYuhQynGbNAmYWGrGdwgSCRYTjO"
    "2B1lOd2hSKKtgRdem/DahRH26GGCcY/BjtLfF/r7QrQnBHuC3VOCeUjwwuuciAZ8+OEjHF0NmMT5igX19BebKqpNDUJV6A8Mu3sT"
    "nv3aKwRGUVFG4xmT0ZzJTPnyc99ma3uLRx++J5+WMLaAUYQ0VuJByO3vupf52hZXr00wEkISoGmApAbSAEktLjEspwmn+o6L10fM"
    "r05I5xlxAse2Ao4eCsgygUC4emPO2nIBI/jJbyN3wUsraq6EtNVXGh355kr3SicIJcCYYmRZ63DiT1NquZK6KNjUz5GkEUNlQWZL"
    "PVoHLQ/ndVzKL5UVKvVWiKeOrCfMjMGGigsNtmcZ3jRcuz7Ne2cOxOYo9NdeHLI/TYnWDmNvgIxzT+dKIpiBJDS4eUrv0k3uvu8E"
    "j57pMy+WluTK790b7MoVmNYKJoDQ5vNg3/z6a1hJiVPHNHa4VAmt5dVz55nMYj70gXcyGERYawvATap9FLMYVu86ztrJE7z26kvc"
    "ckTy0OVqXm5u0EKgjrNhwsvTlP0rQ9amGUk/YHM94sTRkJdeN9hAGE4SrGQs9S1porkEns8abbAWpDH6LDT7F/5qd3F53rXQOzMl"
    "ncO0NwwqIrYgy0tTJlx0QVvGz52a+nwd3NomC6WJT2e5QobpCfMJhIEjNQYNBO1ZTGSIVbhybZ6Lg6ujZy27w4zvvD4iMyHL6SZm"
    "DyTzRUqUDEc0CJlNr7HqlNuPrnB03TKNtVro0pwt9k+kEgSGWRwTD+fgHC+9dIHxaBcVIUny3YqBCbg2GvPGhYu8/71PcuTwRrUZ"
    "msZ+UiFLHL3Dy2zedpzL33oRZi6/SLN6OQrk0nrgOGnnqMvYuTbi1DQjXlc2QsPZ030+9YUxtmcYjxNckrC2FnHtWkoYtLcuNckU"
    "tjQirc9pe0qjNBRpT6UWDwhkQYG1Dlk1b9lLLdtCONKcwe5muHWsf2uzvos8TqcZekiYjQyaxWjQz8v1QDD9AFS4uptWV6g1cPlm"
    "wvnLY8j69Pd7MNZcek1rxRuVHInOdvbYWO1x+5GIXmiZxQ6xsjhoVgotFQvwbu4O2dvZJUsTUFhZEnZ2HLu7Y8LQ5nxHhRdfPc+d"
    "Z2/j3rtuzaF+a+iSp9cM3CBi7dRRLkrIfJYS2giNc/EkVxbJ+dIMDgUJAxw3dmcwz3BOMcZy9mRUVFsBcRwzGyesLsPVq1L3xBp4"
    "oORSicrClEVzAXPZ8tIqgVkcopDcgMSrkoTFtb9Ck0gv7bEeaoqGNMjZPneo2Xep/maksY/BOsX0hTQx9HJ5oFzbMDBIsSj+0rVp"
    "roxRLFy8eD3lyo0RJjlEbwQ612ppiyK58RhDGivRdMT2LUucPtyrl8u5mjsjnh6LihIYy/5wwvnXLzCbTQijgMceOYuxEadOHuPz"
    "X/g6l67uEgR9Lly9zMrqgMff/hDWCkFg862iDY8mVetGrWXlxDbJ2ho392KOL4ckGUjmeW+Xk/TXgpTNvrA/S8nmGaEIcQp33BJh"
    "IouKIVNlf3/G1rrlZXHeinBdkOupCPLeVGrjMi+Lo3ZJr021e4MHCsmCUbB4nw9LSseEhgd7N5tw4uViHdm6COKAucP0IEsMLk3R"
    "qJAkKpiJRCHXbiTM46xw8XB9JyZOlIFbJRpBb1rcZob+TOhNhf7M0psk9MSxvhyytWqJ07onpO1NhUWllaSOF1++wIXzV3nxlYvc"
    "c88dTGPDlav7TOaO2249hihcurrH3nCXJ97+EOurS5XkXdn4UW2JbaniBKIj67C6xn5S/C3TAi3XvPEbK9kM+g5WrTJLIcscgclb"
    "OaeORfT7Sqp5+NvfnzOIXNXw9RNmWo7AiDQpyO2xvyrxNo3ku07KITBlpq26ADaVPTHFNoom6UqopJ3b1IQykbZ0sFSc2qrpJyCB"
    "IHEhkWcsOonR5cIrWFvchKs3YuI4p1VkmbKzFzOfZqxqn2hatEUk379a7kjHCpqmRKtKPzBEQc7p0SpJLjp0rl46bI3hwqVdXn7l"
    "CpcvnufQ9jqXr+wznU5wacr+aMZ8NiPJMpyb8ujD93LrqeNN6kzxixY9JuORRVUh3FzCrq8z2tmBKEBnSbGiKfcqSJ4g62CJlZMb"
    "2CMbBH2LNTCbO45shRw7HPHqGzOwyo0bU267x2FDqRDpSnjGizJanhulCmlSQBVGJIflqlgn1eNEpWqSK6ZUKGtr/InHG/HmuaS7"
    "H9IlStLWPzbeG3RK6RUd4VBz5fkMg5s4zGo+fCgG1BjoRdyYGIbDmPXNZVymjKcp6TxlxQREmoOSgb+duDiGWeqYLGcExhFYIXPF"
    "QjbTTCYp9oM6VS5e3efNSze5+OYV3rw245Zb3mA2TUnTlGQ+4/rulPNvXuXUqWPcf88dhKEt9qDa5lrQAnB1VYBX0tjR215h7exp"
    "zl26ysOjhGgQFcWKzb3gPCMep3z9+Brh3Sc4sbXK5sllUnXECWyshZw+HPLqOYsJDJPRHENCL+zhErxdYbK4NlCkUTGXF3tdV9U8"
    "r6pGlXpuLJ+N9ykbaLM095mpC6rhi0s+fYZ/vUmvxeyXZrtE22te50XZGFiyUQbHyi+iub9c7nNzx7G7P2dja5nMQeoUdUIfoZ8U"
    "C3ILPK2Se5EceAysLeZkPNkTb4TJXz0Rxxl7oxmXrw9x2ZwvfvnbbB8+zvG1MWmaEeuAF1/ZIdQJUW/A8vIgv1C8qsufjnGqtVat"
    "EdJZxtqRPne99x6eHc75w698nTsuD8lUmafC0Fp2w4j944fpP3wPp4+uc9tjh+mvB9zYS6BQ9b/7dMTTXwoxFvZGCUmc0I/6jIoK"
    "s6G+4V2wqt5SFS2igEol0unPyUujBypVWR+0Ky1pl1XtRLnNOmz3UlpEfJED8qrCjRp/8sPkeZAmDl0KcCMHaa7tLLhcsaMXsjcX"
    "doYpt0tuPGmaW0nohCjJsRMLWK1zDYVcoUwMWZY/ryxNtTEKo1X1kTrHYKnH7iRlNVxns/8yv/PxT/Hw297GIBAuXTqHzM5zz733"
    "sLW1Qb/fq8r2pkShtvjaRehQZTZPOfvBk1hreemWw3z9/BWWo5D+5jpmY4nNwwNuP3WII4eXWDvZx673uHh1BtjCQA1nTkWFeJVl"
    "NJpAmjAYKMNhToLzd6E2Sh1/P2p5r78/trH+08P/tBZmCPxWfiMNlwP2T4kcKB0rC4hlE2CUhqG1GJDFpSK2GO8MIdtN85zEB7at"
    "IQuXuXp9VjX3bMGBMYkSxXkiainztwJuV8isRTJhHmekiTa+ijbGf4t8wCmb6wOOnTjMC8+9yPaJ+0lff5YXn9vDiLAUxJw5+wBz"
    "ZzhyZBNri1ZA6fU61AIbgiYWxuMUuxpw9/ee4sw7j5HGSm8QEkQmX2IW5EIKiSqT2HHz4gTFEEWCy5QkVW49FsFSjmIjynQSs7pi"
    "uXwl89IT0+RBqyyS7lsLVZqgYmFk2py5DhZCkvGK77LZpq4F9sgBq5/qJMlr8zcXdpRJs3q7PLXe3UAGppDv12mGZBmS1eOoBoF5"
    "xoXL40pqf6mfb6RzWYadu7y9gSKl9rLJK5r+uiEIAkLTVL0vY7qWzMjyUBhhbbnHA/ec5I3zV3ntlfOsrT/E5pIQSIqI4fyVPT7y"
    "4D3cduoYzjmsDXJOjSsmXJx4+ofaRLcVTGDZ2UsYjVNWVnOwdJxkpKOEJFGyTBu0lTC0hIGpJHiSFI5vhywNhGRswVhGoznrR0q1"
    "D2lO7C2sIO3ab1LyotXr4iwKM+Sz8R2a0A3joZA9beU/0rUSsaRGNtQ9PdkSkeo6EPH3ktUjuFYF3c+QQYjOFR0laBphUs0X0WYK"
    "sePKjTjnRVvlyGbEYBBwM3acWhLSnZgAS2jBBvkKArtqeO1QwubhiDOnB/SiXCBTPR2Vup2RHwVrLMuDiLtv3Wb8rvv40iDktVfe"
    "ZHxjjpCxvGz57g8+wYfe+44c8zGC8bEwbap6+XmR756CMCDJHNdvpHmxVEAAxhrECqG/sE6llq7JHFmqldB6ai1iAuazjFXjKt2C"
    "prquNAVYpVVASGsHekMmhMZm5+ZkaktV5mBV84MEN6U5F9ZQsm+PCXVFRy/nmikaKm4eY+ZJnhcVeY64fG/FlRtz4jgltIZH71nm"
    "wfsP8c1nLvPSdJ0z230UZSLKnIyZyxgtxZhjOzz5UJ8HzqyyuRYwTTxusHrQZ0VRgSiwHNla4e33n+booTXeuPdWhsMxK4MeZ88c"
    "567bjrAyiLDW5PNhSEdw1wWFufKklUm7MQYTVXUv1d630jN6EwplGpoVmtavnp8yjg2hDQmjiP0JHJcEY3peiDJVrqvamoqpgFxt"
    "bSaUxoyYdigDB+2x5Ia769rG3Fb3LsElf67aXzntN1IbsVaaAlElxUMFyTI0yfK+WJLiDLkROXAqYC2Xr6ckSd6VvvdMxI996AS/"
    "wUVefe6bvHYtwGgGQYLpKeGScvtdEe977yEePLPGO+5ZJnNaAXK+V3ZlRebyA20M9HohR7ZWWFvuccepQ4gK/X5IvxcQWCEwNnfS"
    "mocuWqFBSiPQ1vYlf8WA169yXvbqS+16GnIF8CmkqeP3vzgiwzIILS4ImMwd/bBAoheW6pYtDm22qcq8z5/cKB9Trq5QWRDfCBZ1"
    "oVvSX14JrqUouXqd+0b7v2scSJrbhhpTGUKr+5Z/oSTLJxBMgJlOMUsgLpcQzkfXDDf2HLM4IwgMe6OMH/+udY5sWr54/y47N0as"
    "L4Uc2lhlczXi8FaPU8cHHFrrcXjDMp05ru2mBKFd0EGvZ6DqK9IaQcIAay1L/SLUWlPtBTOdWsrNBL0TjW48rt7tpUV31yCV4mwJ"
    "RuaDlHkCvbFq+cPP7/Dxr8T0liKIA4zk+VGWZHmvUPJ8s3MAVRaXWPi7Uqss0Zj8Am4JJ4gKwaIytS4uLhNpuD2piNdN3k+d93Rx"
    "qlt6/mhLCs/U0wBJQTIzFsYzJCrI8E4qif79ccbNnRknTwzYGcaA8ueeXOX9b1slc9CPBFNsLsj5zY4kVS7fTJjMHL3Q5t5CCu+m"
    "bZDMK8ALVoKRQn5YWFjt1JTe0QYnvGFYDe2d5pK36qejUsw1NXMCY/LPEBihvxTwxa/f5L/73y4Spyss9Q2aCJkxRIFhNs7qPEy8"
    "bb9eU7yZEBffWRe05qrT1pDbK3CjoHlOSyygELwpls+pt2SjApxay1t9OLByzaUkrLYXdiwushePc21EMeLI1CLTGbKZ50A2K1xy"
    "YJkOHTu7MadOgrHCzki5OZqx3DMYI6RpruqeZVqvLkewVgit9VYweeW7W1RzV59E7++6qNBZbSCGZagu9XzKpmX+EVydUHs6dKbw"
    "vBWDsNAryI20kJtRQ+KU2cyxM0z59Bcv8Cv/6hWu6wYr6xYrhl4UsjMKObrVYzRMi4LGeYBObQWV11dtOY6mMrlUDWCX24U2m+eB"
    "f5AErRI38bctV8BYqdSgHuLcQp/87SIL+LVUe6fqIkQq9frqYnd5J93YHkx3sEmGy/IE2rkc95lN4dpOXNGrw8DgVJjOS0yyuFqD"
    "gkLbkG8sKjpPYb7kA4k376tedFFvzVTVXdLWdkmt95QaqeWPRXJyl4ViNZSpKjVHruszS5TxNGM4VXbHKTv7MXv7MTv7c27cnLJz"
    "c8Le7pjdnQkXL025dHlO//hRVg4t52vSxRC5gH60wvF1x7cv5VOyzRgt3VqAnavndUFjWhaUziBwzhXwe6FpqIKIwxUNtDpD94yk"
    "7GW5oqUmNWcYo5gCfymveleWkl6Iq5p5Ik0jRDCZorMsFxsfjbFxShYLZHmpbTDELuD5bw95/1PqudnCYFoocL6Lqx4HyKcaaKDQ"
    "5Z6yBfK8tlTaCg/qyGmweVgBE+STEoIWfHBDpkKSKfPYMZkq+2PHzv6MvVHM3ijjxs6M6ztTbu7OuLkzY2dnwv5eQYudxMwmM5hN"
    "Cx29BNI4lwPc2GbtlpNEq5vkcp+GowMhTQJWDkeEXOLScJtoWXEqLfHT5ron8YdFW2h8czBOaKq7lzlQ6WUyrSinThflPxQvgZam"
    "UTlKWqyDTMhau8PUXwulsqDl3MiJyh7WPMNhYX9ImCW4eYBRh6Z5T0us4ROfvcr3f/gktx5fYhY7QptzZ1pfoI6enjBA1tD+0zpM"
    "UxiE5CClMf6AQNkDEtJMiTOYxcp0nrE3jNkdJeyNM3b2ZtzcmbKzO2dnf87NmxNu3JyyvzdhPE6Yz1OyeYqm0JiXLrfI2FxkPej3"
    "CZb7Vf4jAibqEyytY8NVAhNhTYgFPnx/xie/ssqdpy/xjdcN2lvHEHuQjDa39iwkbl2L7etRH12QiymV6jVrLFhRj6nmKkZGGa7S"
    "IjGThVjZVKmXSgrft1zxZq9FWCCvlSWlOgeJw7kIyYTefESSrmPUFeW8YAYBr79yjZ//zdf5+//3u+lbmKYFE7Eowf2PaYsWgy20"
    "iIyh8CBgJAcBFcmFMrN82e10njEcJ+yP0zys7E65sTNnZ2/Ozl7M9Rtjdm5OGO7PGA4TxuM5s1mS80QypRIzskFBRTEQhhAsY1YD"
    "TBBgwgCxtqBwFBMt1lSEOIPDaIZo3iDO94cMiKJlbBCxuws/+V0OY1Y5cWLC3u5FXh8/wspqVkkGL8rfd4ltdlCQG3qW0iGfrHkI"
    "K3ECnyno8HZflKVgY+OdLDA5ZEEX2lc4r2c7RLJ6VruxT96rTEYOZIBzSwzm+wzTdUQdVvN1mBkBttfjE7/7Iv2VAX/t/3KK42uW"
    "LM1wxecoE9GSe+Q033I8TpTxNGE4SRlNHHvDGTd35uwME27sxty8OWJnZ8rOfsxwOGc2nDMdT5nPYjTLd5biAGNzSzQWoh4EfaS/"
    "hAwsagPEBmBNpQup1uaJlzWICSEMkSCsjqUpJliMSN4qVSUQR2SVEMfAOJasxRAwmhmGQ/iJ9wY8du8Sv/+5Ic69wpev3cVgZQXn"
    "4kIAQbvXtmtXsaAHrFX0mq3laxTtrUA9M/V3yC3mWOLtBKPB0i95t0a6eELakLmlMqJ2C0XI/NabM9hVyyzeoj+5Si84jZsqgUIo"
    "hkwCsv4KJp3ysV/9Mt/6zk1+4MOneeTOVZb7hlmcs/N29mJu7ifc3Jlx7caYmzdn7O7N2d+fMxrHjEZz4nma70dN0qL6DArDyEXD"
    "c4W0VWTFYExpGEEOM5RGJPlzVILC+5r8GEkOR4gpjMfkVaQJgnwXSGBzMNIaop4hiHKBhl4EgwCWLCyhDBwsu5QgUUYjodd3vP9x"
    "4Y7jCb/xu+d45dqQl8Z3Y4ND+TJ5I90L1TqMaHFthr8SoK4afeimkr/rP/Etzd13q4FhOg11AX/StlhjOcGoukBlqPIIree1mwVa"
    "bZRJEBHHK7BseWDlObKlezl/LaBvEuJ4zmw6Ip7u45IhMh+SjfbBOtYPrzIYWOLxnOlMmcUOnWd5OJHCW0jRPAos2AhCm/efTB5q"
    "RGxuOEUPUI0tjKEcvMsNR4zJQ1MRerA2/1vVEyxgB2OKPLAoHoq5OCNCFArRqmWwZhksG1ZWDUt9YUDGsjrWxBHECXYyI8oSJE2w"
    "WczR9Yx0lvDJL885H6zg+ifQYa5UJSaodA0bmV6Dmuya4GZZaZfbjNV58AcNOMNnZgROMxG3uCtPqtxOW8BSE+pWqZdXaHvMx++1"
    "eF5Lyl2/rS5wFQKNIgkERw2Dv73G1c/ezn3PXGWnd4JspkQYjI0wvSXmLiYLlWCzh8722bs+Zc9p7hHCCBNGmEGU5xnGosagNqy4"
    "wVoYQ/4Rysfk+YpYW3kgU1I1TDEmU+AHWi5xM9aj6baGLxUCo5gorxKDUOj3oRdAZJWlJUc/TJDMYYaK7DrSuXJzknJlkpBN58yG"
    "CcNhRjJXshj2dlPSeJXBI3ew2QvR3RhMUkiLuXoao2Z9V4lxAxnHE51EmxiWP3BgOkTxFAnUpV5fSluVrDRAMtdOvCrv5hZwgyYY"
    "Lt5r+/IhB1CQLDBJsB/ZQB6HvZeO8OaFyzx4/4ivfbNH3yiRCbG2j+1tENsJWRbjggFhIXWLCQpPESAmzOmwptColoJfbUweWsrR"
    "GyOFF8k53GpNbkxF3lLhALZoTJp8j2tglCCwmAiMUULrCIDAKgEJVh1WcjEnSR1ZnJGOMtJ5xnjuuDl1JE7IwpC0F5KuDtDbB+it"
    "Fr3okPMxKiloAtMpzBPscsj66TVWBLKdKWqLCeAS0W4sTtFu9fqOf6v6DWDteEhzX0agLisI1O0WlqeFV5qjKzcgCM1Nh665W7wy"
    "KtpRk7YeUePv5XsFBlKH+cp55J9vkP7qPi+9/DprS9d5+10P8fVv5AjrwIZExpCEfTKXkuHINF8YocVKAhGLisVJLlrujCXD4ozg"
    "xDQGKsVIPiMWSF44RYawD1FoCAMlNIoNFUtMqFk+Di2Ky5QsdSTq8ibtNK/kZg7SJJ/fT+N8fXfmCiEJFZAQbICE+XgDGz1kq4+5"
    "I0Lug2DqCCeC7PQwc4u4fCzWoNgw3xqdpll+wZWJcLVRorUCUbSpVrbQj9OGpmUVssTfWKDtTaqIfeSLiBRce9Fu2ZbKQFytkyet"
    "N/XcZA7ZewoF2obIF3cCVQtQG/s5hVCPEF+9ghs+Db0jPPTOu7j1zju58MYSV264XKpXlExqrCLFkBWezongTM6rUWOxPYONcupE"
    "ECpB4AgjJQwcgWQEIpjQgMkprYlCZpRUc/ZfgiMNAtKeJVs2pL2ALAhxYZEnZSZ3oXOFqUNSh8xSmGTILMsvwhTMPMt/KkjmEJd7"
    "ORsYbKCYTDBTReIyrSwULSvahb6lqHuDz7WwT95nuUtr/W5Xmd/R/C3OZJCjWQVLpOx/qfMybi0oCs6fdS16LF4hXkzo5TmZq1UK"
    "fI1Ez0BLD2Uaonn5gXE5NImizM2I3gCy8a3M5yNe/MyE7NI1tu8bcGhrlZ1hxHAiTDKDCcAaJQiVsAeRTYgkwVqXY0wm93KxE2YI"
    "ibEkmZCMHWMTEpuQuBcRh4akH5KtWHTNwIqFtRDWBdaAdbAruZ2YDOwEgpsp9nqKuTZFriS4mxnZTorbS2Ds8t30cwdpfoGJ1ov5"
    "rC3JaIUIhUoRZvPmLUUSXgGObfXcBm2kVpmvhm888DZvUWbVBeqKNk8l1i5eI1kPWPlUTCyqgJgHP4OnblbJlyjaQi0d7Q1UpVdS"
    "31MVN/W9lq/UVD02a/axfY9VeiKtPdoxWeZBPcV/+s7buOMHN/gf/vBNXroyJrSGYCkjsjEOh4gjzIRknuHUoi5kNrcM5yF7KYw0"
    "ILZ9krBHtrKErvZhw8J6CFuCHAJZBbMChGAkQU2CEGMmU9x0jkwSZC+B6zFcS9CbCTLKYJjh9hLcTApwsCDPF+Cg2MATrbRVRSfW"
    "YsqqTmxBzLfFrXis0FTMKDlW2pRhrgj0Ih163wdIFSzohGtrNZwvEN/cbBH4TG9thCLXWj6qDdeZd4O0udmErDYeP3yR5dBk0XVU"
    "p4hmdalYGU1pSFlxq3kwl2TMXccsG48d55F39/jlH7+L//eFhN9+ec72b0wYfGdMhGU8NeylkFkhSQzzxDKXjLk6JtaRDAwMAoJ1"
    "Q7ieov0d1CYwiWE0QV+OYW+K7s8gztBZghtOYZblDMDY5VOjmGr4T0wOCaghHz0KbFEJ5JsXc3RdEAlqZqAxedhC0LTI1wq8SCUo"
    "JOgCjLV5RYlUI0O5QXkkPqVRmNQ73fyFytKJEVYDBf5YV6sEqtcCaGMRfc5rf+gzxUu7Uk3Je4F211Yr/KD0LFqdcJf/rQx3zhVG"
    "WXqlrKQUki/BKIym/LvvwVzmeSivNHaw0jd8+PHT3P3nHuDFJ29hczbg7v95xvS1Ka9OR7w+2WWYTZllMXEyJSVh7hImLibFEQdK"
    "FjqcS8GloCmSpujc5SizLy5oiuoryCdbK/aYoZi2lSLxN02AjnIjUXG/zZ8kNvRk5wqEuuqOF4YoknsqzTEpW2FOQQFG5kZmxDS2"
    "H1UbkHxeutTj6NLR01CVhpaTtBmnDe5WS3uunLa1D32mTsykaF1Tzru6ek9UQ5m1VmKqDKTwPs0Q5hmDywqDKX6SFcaU1a/n/NfQ"
    "Bf1Fg8FlLt+8FvXoba9yTA0riWWMcnM6JibDKWSaokUuV8rs5TiN6RhpMXUj07RceaMfpC1Sc3mgTUtnu8CF/NAjARIE+c8ScDS1"
    "UHuDDtyQY8kBTgkixPYQ28PYEDERGIsxQSXaZbBNBTJ8KV/j8QNlkYmoLKiv1PxpX2NI8ScDA0zQoDFWHkYohtfK8tq1+my5YUg5"
    "P622ug/N8hy77ID7PNvKQ5VUQN8gXW1sbWkYJc9xLJiVEOdS5td2eJ2saDsEFT5TC2Tb2hFX75N5pGQPqk85oJHoHZO2EdXE5o78"
    "wp+fKrAlm2NTKrb2dP4G4crTeuHHGCTsI+EgvwUDjO0jQX5zhWfKQ5+tPFspaGq1/Cx1S8kZf++JNC4IVa3Yic75XYQCoPR0vsER"
    "iA38rnjNCi/z+ZIP4/FDpJpkyHObUielNCD1PY+kubeRrFp1qSYoxotTIMkfW1RJ1da0uuSoRTlNgBpDhgHj8jUI/kIQLfIyMs/T"
    "leWpeh6vFY6rg6jNWfEqB/QKgXKgS6VlWKZe/9nYm2QrzcL8ua6p/K8mR7uL0JT34aLqPoIQsX1M0M9/NxGYsOjDhUV4s94SwCLx"
    "LsKYNsZ56oGGBcUOf+zIJ/Frc2lvaSxa6wNFtfy9CKJaDBG4KgErrc2fFyu9Ull6q7q8/C+quGL9DOryWx3WMqQIZZqlkKXgkvyW"
    "xiBxTp5ySbObayyEfVhaRnr5Z86jZN7n0izNdwC4NH++SmHEaW0sjbAoNZ5VCCE0ZqeM9XZqUffQykarGq+JWoam4qSXSLeEede9"
    "rL6MQUrwsJjhoriJ1DlQpe5fjnsv7DGRhtx2SYWV1sxdY/2leqPlIgs7xLS9ghRv71tJ8/HLvkqhrGi8+bNcZuHl2kNpzdXPVSWl"
    "6jVlCxElrzJTP2l2uafS8ncX58aUpWhWGIJLCmOKc8+RKozH6GxWdL6tp3cTQC9sEvedX016iaupT3ppLKWaRhUOi5NIkYPkhlKe"
    "dG/tpwkquktZhpdltBGbz/+LqQW/jWkNRdQiT/VOFPVWQ2iLFiGeQrZZWNDVwGn90R1lQZKwvSG+7m3WYawJN/rGVIz1GBMsbDoQ"
    "pNIHoGX9Iq2s3ieQqS6stNQKlKyxHecR2UsBb1Q9Q/TASJdV4VH8yq5Qjc1PJsVVXJ5UW1wGUq90EuNVLFJp8EipoSOmbugWVAgj"
    "0ugi+UVWfsLrK7sMk+IlwmKkKWIpukA/Fn/jj68iVmozqTfT3sHlkc5lo/V2ni4+Ii0xXW3pHgji8eSr54qv612mNUFzy7L3u3iB"
    "sbw6yxBWWKcU/SZDXbgJB+wG89S6fKptZTx+6WikWQB5KZpIc5uMiKew0dB2rNHudpKaQyTqGVK9BENEq9eX1p5j9aYu/FWhFXYr"
    "hgXpUV8GudGNUm8os93elFqOmdaUxAHbaaWLNNa1nU0P5hjSkKNRb+S5BJukGZuUQiNRpWOtZscWw0psQRsca12QL6pHWkT8KUsa"
    "tuxPezS0OI3xmoPaujq8K8sXkZCOtY2lmHQDYKtFlBrqqaY0A+tda9rIp3WBD6Udo9le8tnYDChe38kbhFJprueu4d9WoPGXTOji"
    "dkmlkHJpHegyd63Z360epFQ6xtogj/kXelGMeBVjCT4GNRCtre5rc2S6PbKjjQODp7HjneyizSFFHlJC4v4JkIZ8hzQYbSKuomUK"
    "HeQz0xLyrKy6BUBSyuxpa50DLQjDHwGuUdk6OdXFAXF/PgzxBhr8K9WbQvGH+LquwmbY6B6z8WEGXwFXO6gXJVmsBQhrKxRoex22"
    "PzzmV7LaXAAR5OxnU9zvWlrC+aSYFGatYooeqp9AZ0UYMWjRYMW5iqRes9hcbWBlCeu03uq8sDJYq+0+pjEK7c2aOa8qMdry+YWu"
    "nxfopbFBiJZiWluaT+peVsMjNIE3j+ndksalnicXacrtaQenVBfZOs2peBpjOQt4lSpdsyhas96qu31NyPwzuwJVdxU6XTlbl8+1"
    "lcol1cVcxLqg0TFv0CBLYLoS9FFpcGRrQ8pXjmZeaSkF80NrYrc0Y3tlgGUPTOoEtATSBGklB67Bz8arBtTRUprV+qoqZt1KwW1p"
    "zelKY4637As2N1PVn1frxbQLcV8bm42bIUi9SdBSZlNaeVqjA3XAZuWDuM7NXpWqW1i1ro2+ptSN8HwWKg9UVTFTP9MV2kzlWJRS"
    "C0YEFcBlXKXKWY3xKN68NKKliHKZ35ReyrlmFF/4cloLd3conkmD6K2dGjqLLrwly+LvStcGabsVEForx/HErWjOqSm1QgatzT2q"
    "NPatd8SPhYE8bY3JaIt4UXv9ljF44ucLCVmj9SmtRFlp68poe15ftfkcrRU0VVvbnyuooeZeBSU8LS1xvK6t3qLGJ4sUiZRZYBzW"
    "LlwP3E/eXCSuTSWQLqEC9Zl0rlZOV/GOp9bVgzQyHu9oSNOYVA6YlfK8W4eHaBB2q11iHpbTaErqIshdrTJoz/G1jpmTWqJXDxoZ"
    "L+AQWaSg+lWuNIQc/GWA+J8xP3KOVtrtG14ZKTRPovEkzxblV7XdeGtom7cVHmqGv+fCtWtUTBaqiaYL9sDNokzvvLqlm+OrjZn7"
    "ZsWiXgIqDaEDaQL6qh071T09IR+lXRCS0mZFRs2rqTc3NhSCGsaurfDTQBT8Y6K6sGeiCy4pL/i20JXXq6CtjNwWxmqaRwEk+lt5"
    "VKSqmJr01uay3PxQGES0gYwtQm6e3as/YlzKg8jCVVSrebQIUerDWZ43EunmXvt0BGkCStKWnCs9gZ8aidYTtZV39sODNNRM8pzA"
    "FTS9fMRavJk738ikUTrTCHEl9pJz+PLcTfxNga7QLizzxzqlqgtRp02v7I/oan18yz0YoPWGB8m1JbWhI+Y7A2kUK0EzyevIEfzy"
    "XZpJoSoeYu0ZTzEnr52xutYilnY12khma0GlSr2sCq2uwVuRDs6uB4J1X1EVvNDUFGgXSLVAVOHWveTdR6CdNg2yPAzliEylx+N5"
    "/Jrp2RAJKCZstBasaLUjnGtlP9ryUtomFaqHOjfPr1YusYX96MI0ffNiLBD4hkaidkHjqouydgXsX16EzW1GUmEftCAKEdriwx7u"
    "JIuoamNJSau4LVHjVlbiZwj1tEcr3PkH05OcK/MmXye5xq9axbE2Da95oUgj3uNRIypGSwNTcx3YTpOP1M2h1+5+mUhrmEcbx3fh"
    "gHOgcnMXnO3xoCCoXFSxG0ELV60LFEit8aJivqdZEEgjla3+qXVroPy9vKq0kn2pj7aoL2zttWZbkx1SHRRpWVxH0PbtS9uNJG94"
    "QIuhx8YBd3W1WQ3HNcWlmtCC1hVkRQxznqCTJ7Gr2vI+eoAQgld6L7QgOnCg1kYdXZiw0A4lUH3LLkSzqCy6m+oISmOortkF3L6O"
    "fQ21WM99ShGEa28kTWhTXTWsV0Pc5WvqYh9GWuCidFHn2gdQGk/z83P1S3FpbfNcGF1xiyMtVY7h94Paw+B+paULr90hsNIxpNAS"
    "JlBfVtOvQqX75He4Ka0FNaXKHw+SdfHzv0abpK7QtbH+XQskWsU7IM2NX3UI0zpT0+bQsnrzYjWjrbHXQAXXvCpUWsLX3tqnyq17"
    "m9HU1Gs521eVq2SsfCJLzX4sR04KXrUHkdXKEyXls8ES9Htc2hiY9C8MPyw3vEBJJ/VBPG1dIAsSK9pMyDoAQ3XqUW+1RfprWIM0"
    "3k+lMW2jnRIuupA/0a4OPVsI1EEmWT1w76RaR1TxadtqGw2uR12paJW++6ZYpIB+MlrEAinJXI2lH3715GryVKUv6Brk7zK5boNx"
    "uUaQ0pVYSdeQY+kZS4V539Oq1JVRowiRzuNfwQ8FGu9EWnSMppyKSNOftU9al/CTuGabpt4up4tJizY3RGq7XdQe8FzQNfAxNa0+"
    "v4jj/w/hxMECuxErjAAAAABJRU5ErkJggg=="
)
# ไอคอนเมนูของอีก 3 โปรแกรม (ออกแบบด้วย Canva)
NIGHT_ICON = (
    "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"
    "kjEcY+bnFb18Yjhdr69rJQ2L2tfY8WecNP8AHL/jS4j2fYqe5Sbk+mfrj98GlD8G0qOZ1qiUVxeeHd8EcVair8NMMob9szbvuNPv"
    "NiJ/E74/BatdkkMb3TSGa7YPNYmd3cfRZJpPtExeGNjZslrGneviT5lIDou7bWlK3hinHHU8xti8tIN29hrHnLr25483x8kSCXmj"
    "aNrYPOAkn3SUkgEIQgEmhCAWkKQQoyRkSEIUkjSTCagEdaSUtIUgQQn3QQgEn2SUu6AQSICyQMZPYZXNmvXlkB8M2HFrXH02qfOw"
    "Z/FO1brfZ4z92WMczHfJymCUpbudTrWexLy7pKvTj8HX+alwylNOAWQSPB7Hl6fqtLIQQ0Xht1vgvPYP81X4DJ8RRSl2NszzNcff"
    "ie3xIXfMdm/ML0qpVlz1AtyOHENkHlMG/GY4fmYRsj6rmXt5c2VVb0U4eT+L0/ncy1aV5seanGriPPdliXpz/nA85F2KNwdWm5SP"
    "ULq8N7ROJcXF4dLiCauPJkTWghbEPskglsmQsssgcfdYXhrQf5j1WGxc4H4VsvqWK09q5EdGGvG9z9/zOHL+hWvW2jQr6QXi/wDy"
    "46/udGX4mu6sfDta85y6YTfz0MGY4lzvER3l85k77fJs85Lf0Cq2RtYNNaGj0Cy3eJqWRP8AscGazHHpJbnPOB8Gt6LCyVr/ALp+"
    "hW/a1fh3HT8Py0Xpg417V2hWSleOT7vP7tIyDojaELbOYCE0aQCT0jXZNQQLSSkUigIphGkaUkj2hJCgAhCCVIH5JbQhACEJ6QCT"
    "2khACYKSNIDm+LCCajSAfvFbPC3F2TxdiCp4v2rHyPDX1bHvtLfPW+y0uK3as1W/wEqppWPs1mGYt5vDcHa9VmdKNSnuyWT6JsSd"
    "SlYQdJ4eH9WfQXE/tF4fnnweOxWIp4/NXQ4GzZJjghYwdA5rdcxPkQuQ4g/6viB/1DJyspv+6/HMayFw/nA3/VeZ8TZJmZzuOnhj"
    "eIa8Dg/nHQOJ7fFb+P43zfDdOwKNxwi8M7hmHPH89FcG22TClvT3U9XpLL+/0ZTZ+yrSVHxLmlio8tvHD/y9PTB0+Jv5HBMMNO8Z"
    "q0jud9O7I6Vjye5DieYH5HS9J4ZxNLj2Q463DYx1zwjKKluMguYCAXxydi3ZHxXmfC/tNzEHD9EQV8dDZLPftCAOlkO+5J2P6JYn"
    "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"
)
MORNING_ICON = (
    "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"
)
CLOSE_JOB_ICON = (
    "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"
    "EBzSkEEISSggghC//9k="
)

SERVICE_LEVEL_TILE = (
    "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"
)

# ลำดับต้องตรงกับ NAV: Night, Morning, Close JOB, Service Level
# นำหน้าให้เฉพาะเจาะจงกว่ากฎเมนูเดิม (ซึ่งใช้ !important)
_TILE = ('html body:has(.st-key-nav_menu):has(.st-key-nav_menu) '
         '[data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"]')
SERVICE_LEVEL_NAV_CSS = "<style>" + f"""
{_TILE} > * {{ width:100%; }}
{_TILE} label {{ position:relative; width:100% !important; aspect-ratio:1/1; padding:0 0 .45rem !important; overflow:hidden;
  display:flex !important; align-items:flex-end !important; justify-content:center !important; border-radius:18px !important;
  border:2px solid #fff !important;
  box-shadow:0 6px 0 #9aa8c4, 0 12px 18px rgba(15,23,60,.3) !important; }}
{_TILE} label:has(input:checked) {{ border-color:#35ddb0 !important;
  box-shadow:0 6px 0 #14897f, 0 0 0 3px rgba(53,221,176,.45), 0 14px 22px rgba(15,23,60,.4) !important; }}
{_TILE} label p {{ color:#fff !important; font-size:.82rem !important; font-weight:800 !important; line-height:1.25;
  text-align:center; white-space:nowrap; text-shadow:0 2px 4px rgba(0,0,0,.85);
  -webkit-text-fill-color:#fff !important; }}
{_TILE} label p::first-line {{ font-size:.9rem !important; }}
""" + "".join(
    f'{_TILE} > *:nth-child({number}) label, {_TILE} > label:nth-child({number}) '
    '{ background:linear-gradient(180deg,rgba(8,14,50,0) 52%,rgba(8,14,50,.9) 100%),'
    f'url("data:image/jpeg;base64,{image}") center/cover no-repeat !important; }}\n'
    for number, image in enumerate((NIGHT_ICON, MORNING_ICON, CLOSE_JOB_ICON, SERVICE_LEVEL_TILE), start=1)
) + "</style>"

SERVICE_LEVEL_CSS = """<style>
/* Dashboard theme · ใช้เฉพาะหน้า Service Level */
[data-testid="stMain"] { background:radial-gradient(circle at 50% 30%,#2b6577 0%,#27455f 48%,#222c47 100%) !important; }
[data-testid="stHeader"] { background:transparent !important; }
[data-testid="stMain"] .sl-hero, [data-testid="stMain"] [class*="st-key-sl_card"] { background:#fff; border:none !important;
  border-radius:8px !important; box-shadow:0 10px 24px rgba(10,18,36,.28); }
[data-testid="stMain"] .sl-hero { display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:1rem;
  padding:1.2rem 1.5rem; margin-bottom:2rem; }
[data-testid="stMain"] .sl-hero-title { font-size:1.7rem; font-weight:800; color:#2c3654; line-height:1.25; }
[data-testid="stMain"] .sl-hero-sub { font-size:.9rem; color:#8a93a8; }
[data-testid="stMain"] .sl-pills { display:flex; gap:.5rem; flex-wrap:wrap; }
[data-testid="stMain"] .sl-pill { padding:.3rem .95rem; border-radius:999px; font-size:.75rem; font-weight:800; letter-spacing:.04em;
  border:1.5px solid #19b9a0; color:#14927f; }
[data-testid="stMain"] .sl-pill.fill { color:#fff; border-color:transparent; background:linear-gradient(90deg,#17a99a,#25d0a4); }
[data-testid="stMain"] [class*="st-key-sl_card"] { padding:1.15rem 1.3rem 1.3rem !important; position:relative; }
[data-testid="stMain"] .st-key-sl_card_rp42, [data-testid="stMain"] .st-key-sl_card_run { min-height:265px; }
[data-testid="stMain"] .sl-step { display:flex; align-items:center; gap:.8rem; padding-bottom:.7rem; margin-bottom:.9rem;
  border-bottom:4px solid transparent; border-image:linear-gradient(90deg,var(--c1),var(--c2)) 1; }
[data-testid="stMain"] .sl-num { flex:0 0 40px; height:40px; border-radius:50%; display:flex; align-items:center; justify-content:center;
  font-weight:800; color:#2c3654; border:4px solid var(--c2); border-left-color:var(--c1); border-bottom-color:var(--c1); }
[data-testid="stMain"] .sl-title { font-size:1.05rem; font-weight:800; color:#2c3654; line-height:1.3; }
[data-testid="stMain"] .sl-hint { font-size:.8rem; color:#8a93a8; }
[data-testid="stMain"] .sl-s1 { --c1:#149c9a; --c2:#27d3a2; }
[data-testid="stMain"] .sl-s2 { --c1:#4b4fa8; --c2:#b257d8; }
[data-testid="stMain"] .sl-s3 { --c1:#4b4fa8; --c2:#19b9a0; }
[data-testid="stMain"] .sl-s4 { --c1:#ef3f4f; --c2:#ff8a5c; }
[data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"] { border:1px solid #e3e7ef !important;
  border-radius:8px !important; background:#f5f7fb !important; }
[data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"]:focus-within { border-color:#19b9a0 !important; }
[data-testid="stMain"] [class*="st-key-sl_card"] textarea { background:transparent !important; color:#2c3654 !important;
  font-family:ui-monospace,Consolas,monospace; font-size:.85rem; }
[data-testid="stMain"] .sl-file { padding:.7rem 1.1rem; border-radius:999px; font-weight:700; margin-bottom:.9rem; overflow-wrap:anywhere; }
[data-testid="stMain"] .sl-file.ok { color:#0f7d6c; background:#e3f8f3; }
[data-testid="stMain"] .sl-file.wait { color:#c62f3f; background:#fdeaec; }
[data-testid="stMain"] .st-key-service_level_download_reasons button { width:100%; min-height:56px; border:none !important;
  border-radius:999px !important; background:linear-gradient(90deg,#4b4fa8,#19b9a0) !important;
  box-shadow:0 8px 18px rgba(31,95,130,.3) !important; }
[data-testid="stMain"] .st-key-service_level_download_reasons button p { color:#fff !important; font-size:1.05rem; font-weight:800; }
[data-testid="stMain"] .st-key-service_level_download_reasons button:hover { filter:brightness(1.08); }
/* แสงเงา 3 มิติ */
[data-testid="stMain"] [class*="st-key-sl_card"] textarea { border-radius:8px !important; background:#eef1f8 !important;
  box-shadow:inset 0 7px 14px rgba(35,48,80,.22), inset 0 1px 4px rgba(35,48,80,.25) !important; }
[data-testid="stMain"] .sl-hero, [data-testid="stMain"] [class*="st-key-sl_card"] {
  background:linear-gradient(160deg,#ffffff 0%,#f7f9fd 55%,#e6ebf5 100%);
  border-top:1px solid #fff !important; border-radius:14px !important;
  box-shadow:inset 0 2px 0 #fff, inset 0 -3px 8px rgba(70,85,130,.14),
    0 9px 0 var(--edge,#8796b8), 0 10px 8px rgba(5,10,28,.35), 0 26px 34px rgba(5,10,28,.45), 0 50px 70px rgba(5,10,28,.35);
  transition:transform .2s ease, box-shadow .2s ease; }
[data-testid="stMain"] [class*="st-key-sl_card"] { margin-bottom:1rem; }
[data-testid="stMain"] [class*="st-key-sl_card"]:hover { transform:translateY(-5px);
  box-shadow:inset 0 2px 0 #fff, inset 0 -3px 8px rgba(70,85,130,.14),
    0 11px 0 var(--edge,#8796b8), 0 16px 14px rgba(5,10,28,.36), 0 38px 48px rgba(5,10,28,.5), 0 66px 90px rgba(5,10,28,.38),
    0 0 36px rgba(73,224,196,.28); }
[data-testid="stMain"] .sl-hero-title { text-shadow:0 2px 0 #fff, 0 4px 8px rgba(44,54,84,.28); }
[data-testid="stMain"] .sl-pill { background:linear-gradient(180deg,#ffffff,#e8f1f4);
  box-shadow:inset 0 1px 0 #fff, 0 3px 0 #9fcfc6, 0 7px 12px rgba(20,60,80,.28); }
[data-testid="stMain"] .sl-pill.fill { background:linear-gradient(180deg,#35ddb0,#14998f);
  box-shadow:inset 0 2px 0 rgba(255,255,255,.45), 0 3px 0 #0d6f68, 0 7px 12px rgba(20,60,80,.35); }
[data-testid="stMain"] .sl-num { color:#fff; border:none; text-shadow:0 1px 2px rgba(0,0,0,.35);
  background:radial-gradient(circle at 32% 26%,rgba(255,255,255,.75),rgba(255,255,255,0) 42%),linear-gradient(145deg,var(--c2),var(--c1));
  box-shadow:inset 0 -4px 7px rgba(0,0,0,.25), 0 4px 0 var(--c1), 0 10px 16px rgba(10,18,36,.4); }
[data-testid="stMain"] .sl-step { filter:drop-shadow(0 3px 2px rgba(20,30,60,.12)); }
[data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"] { background:#eef1f8 !important;
  box-shadow:inset 0 6px 12px rgba(35,48,80,.2), inset 0 1px 3px rgba(35,48,80,.2), 0 2px 0 #fff; }
[data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"]:focus-within {
  box-shadow:inset 0 6px 12px rgba(35,48,80,.18), 0 0 0 3px rgba(25,185,160,.3), 0 0 18px rgba(25,185,160,.35); }
[data-testid="stMain"] .sl-file { box-shadow:inset 0 2px 0 rgba(255,255,255,.8), 0 4px 0 rgba(80,90,130,.2), 0 10px 16px rgba(20,30,60,.18); }
[data-testid="stMain"] .st-key-service_level_download_reasons { padding-bottom:8px; }
[data-testid="stMain"] .st-key-service_level_download_reasons button {
  box-shadow:inset 0 2px 0 rgba(255,255,255,.4), inset 0 -4px 8px rgba(0,0,0,.2), 0 7px 0 #2f3a72,
    0 16px 22px rgba(10,18,36,.4), 0 0 26px rgba(25,185,160,.35) !important;
  transition:transform .08s ease, box-shadow .08s ease; }
[data-testid="stMain"] .st-key-service_level_download_reasons button:active { transform:translateY(6px);
  box-shadow:inset 0 3px 8px rgba(0,0,0,.3), 0 1px 0 #2f3a72, 0 6px 10px rgba(10,18,36,.35) !important; }
/* โทนตามแบบ Canva */
[data-testid="stMain"] { background:linear-gradient(135deg,#0d1b38 0%,#10344f 52%,#0d5c63 100%) !important; }
[data-testid="stMain"] .st-key-sl_card_main { --edge:#0d7f7a; }
[data-testid="stMain"] .st-key-sl_card_reject { --edge:#5b21b6; }
[data-testid="stMain"] .st-key-sl_card_rp42 { --edge:#0e6f86; }
[data-testid="stMain"] .st-key-sl_card_run { --edge:#c2413b; }
[data-testid="stMain"] .sl-hero, [data-testid="stMain"] [class*="st-key-sl_card"] {
  background:linear-gradient(180deg,#eaf4f8 0,#f3f9fb 58px,#ffffff 59px,#ffffff 78%,#eef2f8 100%); }
[data-testid="stMain"] .st-key-service_level_download_reasons button {
  background:linear-gradient(180deg,rgba(255,255,255,.3),rgba(255,255,255,0) 45%),linear-gradient(90deg,#ff6b5b,#d9509c 50%,#7c3aed) !important;
  box-shadow:inset 0 2px 0 rgba(255,255,255,.45), inset 0 -4px 8px rgba(0,0,0,.18), 0 8px 0 #4c1d95,
    0 18px 24px rgba(10,18,36,.45), 0 0 30px rgba(255,107,91,.4) !important; }
</style>"""


def _sl_step(number, title, hint):
    st.markdown(
        f'<div class="sl-step sl-s{number}"><div class="sl-num">{number}</div><div>'
        f'<div class="sl-title">{title}</div><div class="sl-hint">{hint}</div></div></div>',
        unsafe_allow_html=True,
    )


def _render_service_level():
    st.markdown(SERVICE_LEVEL_CSS, unsafe_allow_html=True)
    st.markdown(
        '<div class="sl-hero"><div style="display:flex;align-items:center;gap:1rem">'
        f'<img src="data:image/png;base64,{SERVICE_LEVEL_ICON}" width="72" height="72" alt="" '
        'style="border-radius:18px;box-shadow:0 6px 0 #9aa8c4,0 12px 18px rgba(10,18,36,.35)"><div>'
        '<div class="sl-hero-title">Service Level</div>'
        '<div class="sl-hero-sub">วางข้อมูล · Import RP42 · ดาวน์โหลดไฟล์ Excel</div></div></div>'
        '<div class="sl-pills"><span class="sl-pill">SERVICE LEVEL</span><span class="sl-pill fill">DCSB</span></div></div>',
        unsafe_allow_html=True,
    )
    st.sidebar.markdown('<div class="sb-label">Import · Service Level</div>', unsafe_allow_html=True)
    uploaded = st.sidebar.file_uploader(
        "RP42 - ASN Status", type=["xlsx", "xls", "csv"], key="service_level_uploader_rp42"
    )
    if uploaded is not None:
        st.session_state["service_level_file_rp42"] = {"name": uploaded.name, "data": uploaded.getvalue()}
    rp42_file = st.session_state.get("service_level_file_rp42")
    if rp42_file:
        st.sidebar.button("ล้างไฟล์ RP42", key="service_level_clear_rp42", on_click=_sl_clear_upload)


    left, right = st.columns(2, gap="medium")
    with left, st.container(border=True, key="sl_card_main"):
        _sl_step(1, "Data Service Level", "Vendor และ Item Name · มีหรือไม่มีหัวตารางก็ได้")
        main_text = st.text_area(
            "Vendor และ Item Name", key="service_level_pasted_main_data", height=200,
            placeholder="73419\t6301609\n00571\t3200523", label_visibility="collapsed",
        )
    with right, st.container(border=True, key="sl_card_reject"):
        _sl_step(2, "Data Reject", "วางได้ทั้งช่วง · ใช้เฉพาะ Item และ Reason Desc.")
        reject_text = st.text_area(
            "ข้อมูล Reject", key="service_level_pasted_reject_data", height=200,
            placeholder="Item\tItem Description\tReason Desc.\n4200611\tตัวอย่างสินค้า\tแก้ไขจำนวน",
            label_visibility="collapsed",
        )

    bottom_left, bottom_right = st.columns(2, gap="medium")
    with bottom_left, st.container(border=True, key="sl_card_rp42"):
        _sl_step(3, "ไฟล์ RP42 - ASN Status", "Import จากแถบด้านซ้าย")
        if rp42_file:
            st.markdown(f'<div class="sl-file ok">✅ {html.escape(rp42_file["name"])}</div>', unsafe_allow_html=True)
        else:
            st.markdown('<div class="sl-file wait">⏳ ยังไม่ได้เลือกไฟล์ RP42</div>', unsafe_allow_html=True)
        both_rule = st.selectbox(
            "ถ้าเป็น Cross dock และ RP42 มีเวลา (ไม่มี Reject)",
            ["ใช้เวลา RP42 · Supplier - มายื่นบิลแล้ว", "ใช้ Cross dock · คลัง - รอสินค้าจากคลัง All Now (กรณี Xdock)"],
            key="service_level_crossdock_rp42_priority",
        )
    crossdock_wins = both_rule.startswith("ใช้ Cross dock")

    with bottom_right, st.container(border=True, key="sl_card_run"):
        _sl_step(4, "ดาวน์โหลดผลลัพธ์", "ปุ่มจะแสดงเมื่อข้อมูลครบ")
        _sl_render_download(main_text, reject_text, rp42_file, crossdock_wins)


# --- Sidebar เมนูเลือกชีตรายงาน ---
NAV = [
    "สรุปงานรับและงานค้างส่ง(ย้อนหลัง)",
    "สถานการณ์การรับ(Morning)",
    "Close JOB",
    "Service Level",
]
NAV_ICON = {NAV[0]: "🌙", NAV[1]: "☀️", NAV[2]: "⏻", NAV[3]: "📋"}
NAV_SHORT = {NAV[0]: "Night", NAV[1]: "Morning", NAV[2]: "Close JOB", NAV[3]: "Service Level"}

st.sidebar.markdown(
    '<div class="sb-brand"><div class="sb-logo"><svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2.8 20 7v10l-8 4.2L4 17V7z"/><path d="M4 7l8 4.2L20 7"/><path d="M12 11.2v10"/><path d="M8 4.9 16 9.1" stroke-opacity=".6"/></svg></div><div>'
    '<div class="sb-name">DCSB Distribution Center</div>'
    '<div class="sb-sub">REPORT SYSTEM</div></div></div>',
    unsafe_allow_html=True,
)
st.markdown("<style>" + SIDEBAR_TILE_CSS + "</style>", unsafe_allow_html=True)
st.sidebar.markdown('<div class="sb-label">เมนูรายงาน</div>', unsafe_allow_html=True)
sheet_selection = st.sidebar.radio(
    "เลือกชีต:",
    NAV,
    # รูปเมนูมาจาก SERVICE_LEVEL_NAV_CSS
    format_func=lambda s: NAV_SHORT[s],
    label_visibility="collapsed",
    key="nav_menu",
)
st.markdown(SERVICE_LEVEL_NAV_CSS, unsafe_allow_html=True)
if sheet_selection == NAV[1]:
    RAINBOW = ["#5d9568", "#c4832d", "#5d8fba", "#bc5a5c", "#896eb0", "#9ba2a7", "#75a982", "#a9666d"]
    CHART_TRACK = "rgba(236,239,240,0.9)"
    CHART_INNER = "rgba(255,255,255,0.95)"
    CHART_GAP = "#ffffff"
    CHART_LEGEND_BORDER = "#eceff0"
    BAR_TEXT = "#1f2527"
    BUBBLE_TEXT = "#1f2527"
    INK, MUTED = "#1f2527", "#8a9296"
    st.markdown("<style>" + MORNING_THEME_CSS + MORNING_COMPACT_CSS + "</style>", unsafe_allow_html=True)
    st.markdown('<div class="morning-theme" aria-hidden="true"></div>', unsafe_allow_html=True)

# Keep both page-specific upload sections mounted so Streamlit preserves each
# page's selected files while the user switches between reports.
_page_id = "morning" if sheet_selection == NAV[1] else "history"


def _render_upload_section(page_id, visible):
    day = _upload_slot(_page_date(page_id))
    with st.sidebar.container(key=f"imp_{'show' if visible else 'hide'}_{page_id}"):
        uploads = {
            "rp01_1610": st.file_uploader(
                "RP01 ประมาณการรับ", type=["xlsx", "xls"], key=f"{page_id}_rp01_1610_{day}"
            ),
        }
        if page_id == "history":
            uploads["rp01_2200"] = st.file_uploader(
                "RP01 หลัง 22.00", type=["xlsx", "xls"], key=f"{page_id}_rp01_2200_{day}"
            )
        else:
            uploads["rp01_2200"] = None
        uploads["rp03"] = st.file_uploader(
            "RP03 GRN", type=["xlsx", "xls"], key=f"{page_id}_rp03_{day}"
        )
        # RP42 ใช้คำนวณเฉพาะหน้ากะเช้า หน้าย้อนหลังจึงไม่มีช่อง import
        if page_id == "morning":
            uploads["rp42"] = st.file_uploader(
                "RP42 ASN Status", type=["xlsx", "xls"], key=f"{page_id}_rp42_{day}"
            )
        else:
            uploads["rp42"] = None
        return uploads


# Reserve the first sidebar slot for the active report date. The date is
# populated after reading the uploads, but remains visually above the importers.
report_date_slot = st.sidebar.empty()
IMPORT_NAMES = {"history": "🕘  \nNight", "morning": "🌅  \nMorning"}
# key แยกตามหน้า: เปลี่ยนหน้ารายงานแล้วปุ่ม Import จะเลือกหน้านั้นให้
if sheet_selection != NAV[3]:
    st.sidebar.markdown('<div class="sb-label">Import ไฟล์</div>', unsafe_allow_html=True)
    st.sidebar.caption("① เลือกวันที่รายงานให้ถูกก่อน ② แล้วจึง Import")
    import_pick = st.sidebar.radio(
        "Import ของหน้า", list(IMPORT_NAMES), index=list(IMPORT_NAMES).index(_page_id),
        format_func=IMPORT_NAMES.get, label_visibility="collapsed", key=f"import_pick_{_page_id}",
    )
else:
    import_pick = _page_id
_page_uploads = {
    page: _render_upload_section(page, page == import_pick and sheet_selection in (NAV[0], NAV[1]))
    for page in IMPORT_NAMES
}
close_job_uploads = {"close_rp01_new_day": None, "close_rp42": None}
if sheet_selection == NAV[2]:
    st.sidebar.markdown('<div class="sb-label">Import เฉพาะ Close JOB</div>', unsafe_allow_html=True)
    close_job_uploads["close_rp01_new_day"] = st.sidebar.file_uploader(
        "RP01 New Day", type=["xlsx", "xls"], key=f"close_job_rp01_new_day_{_upload_slot(_page_date('history'))}"
    )
    close_job_uploads["close_rp42"] = st.sidebar.file_uploader(
        "RP42", type=["xlsx", "xls"], key=f"close_job_rp42_{_upload_slot(_page_date('history'))}"
    )
_active_uploads = _page_uploads[_page_id]
uploaded_rp01_1610 = _active_uploads["rp01_1610"]
uploaded_rp01_2200 = _active_uploads["rp01_2200"]
uploaded_rp03 = _active_uploads["rp03"]
uploaded_rp42 = _active_uploads["rp42"]


def _import_for_date(page_id, files, chosen_date):
    """ตรวจวันที่ของรายงานก่อนอ่านยอดหรือบันทึกไฟล์ดิบ ป้องกันข้อมูลข้ามวัน"""
    if page_id == "history":
        date_errors = _validate_night_report_dates(files, chosen_date)
        if date_errors:
            st.sidebar.error(
                "⛔ ยกเลิกการ Import ชุดนี้: วันที่รายงานไม่ตรงกันหรือไม่ตรงกับวันที่เลือก "
                "ระบบจะไม่อ่านยอดและไม่บันทึกไฟล์ดิบ"
            )
            for message in date_errors:
                st.sidebar.warning(message)
            empty_uploads = (None, None, None, None)
            signature_key = f"_last_import_signature_{page_id}_{chosen_date}"
            return {}, None, empty_uploads, False, signature_key, ""
    _keep_raw_files(
        page_id, chosen_date.strftime("%Y-%m-%d"),
        {**files, **(close_job_uploads if page_id == "history" else {})},
    )
    loader = _load_morning_metrics if page_id == "morning" else _load_imported_metrics
    imported, import_error = loader(files)
    uploads = (files["rp01_1610"], files["rp01_2200"], files["rp03"], files["rp42"])
    signature = hashlib.sha256(
        "|".join(
            f"{f.name}:{hashlib.sha256(f.getvalue()).hexdigest()}" if f is not None else "-"
            for f in uploads
        ).encode("utf-8")
    ).hexdigest()
    signature_key = f"_last_import_signature_{page_id}_{chosen_date}"
    new_import = signature != st.session_state.get(signature_key)
    return imported, import_error, uploads, new_import, signature_key, signature


def _sync_page(page_id, files, date_slot):
    """Import one page's uploads, load/save its stored record, and show its sidebar notices.

    Returns (report date chosen in the sidebar, date-mismatch warnings).
    """
    global REPORT_STORE
    is_morning = page_id == "morning"
    if is_morning:
        if "m_date_input" not in st.session_state:
            st.session_state["m_date_input"] = _page_date(page_id)
        with date_slot.container():
            st.markdown('<div class="sb-label">วันที่รายงาน</div>', unsafe_allow_html=True)
            chosen_date = st.date_input(
                "ประจำวันที่ (กะเช้าปัจจุบัน)", key="m_date_input"
            )
        st.session_state["_remembered_m_date"] = chosen_date  # widget ถูกล้างเมื่อสลับหน้า จึงจำวันที่ไว้อีกชุด
        _require_download_before_new_day(chosen_date, "morning")
        imported, import_error, uploads, new_import, signature_key, signature = _import_for_date(page_id, files, chosen_date)
        selected_morning_date = chosen_date.strftime("%Y-%m-%d")
        record = _get_report_record(selected_morning_date, page="morning")
        for field, default_value in MORNING_DEFAULTS.items():
            value = record.get(field, default_value) if record else default_value
            if isinstance(value, float) and value.is_integer():
                value = int(value)
            st.session_state[field] = value
        st.session_state["_loaded_morning_date"] = selected_morning_date
        if new_import and any(uploads):
            for metric, value in imported.items():
                if metric in MORNING_DEFAULTS:
                    st.session_state[metric] = value
            values = {field: st.session_state.get(field, default) for field, default in MORNING_DEFAULTS.items()}
            values["total_remaining"] = sum(values[field] for field in ("recv_start", "in_transit", "sup_night_missing", "sup_morning_missing"))
            _save_report_record(selected_morning_date, values, page="morning")
            REPORT_STORE = _load_report_store()
            st.session_state[signature_key] = signature
            st.sidebar.success(f"จำข้อมูลหน้ากะเช้าของวันที่ {selected_morning_date} แล้ว")
        else:
            st.sidebar.caption("วันที่อิงจาก RP01 · ตัวเลขและข้อมูลหน้านี้จำอัตโนมัติ")
        if st.session_state.get("_morning_autosave_error"):
            st.sidebar.error(f"บันทึกอัตโนมัติไม่สำเร็จ: {st.session_state['_morning_autosave_error']}")
    else:
        if "h_date_input" not in st.session_state:
            st.session_state["h_date_input"] = _page_date(page_id)
        with date_slot.container():
            st.markdown('<div class="sb-label">วันที่รายงาน</div>', unsafe_allow_html=True)
            chosen_date = st.date_input(
                "ประจำวันที่ (ย้อนหลัง)", key="h_date_input"
            )
        st.session_state["_remembered_h_date"] = chosen_date
        _require_download_before_new_day(chosen_date)
        imported, import_error, uploads, new_import, signature_key, signature = _import_for_date(page_id, files, chosen_date)
        selected_report_date = chosen_date.strftime("%Y-%m-%d")
        record = _get_report_record(selected_report_date, page="history")
        # วันที่ยังไม่มีข้อมูลต้องเริ่มจากศูนย์ ห้ามใช้ค่าค้างจากวันที่ก่อนหน้า
        if not record and not new_import:
            for _field, _default in REPORT_DEFAULTS.items():
                st.session_state[_field] = _default
            for _field in CLOSE_CHECKLIST_FIELDS:
                st.session_state[_field] = False
        for field, default_value in REPORT_DEFAULTS.items():
            value = record.get(field, default_value) if record else default_value
            if isinstance(value, float) and value.is_integer():
                value = int(value)
            st.session_state[field] = value
        if st.session_state.get("_loaded_history_detail_date") != selected_report_date:
            st.session_state["hist_delayed_po_input"] = record.get("hist_delayed_po_input", "") if record else ""
            st.session_state["hist_reject_item_input"] = record.get("hist_reject_item_input", "") if record else ""
            st.session_state["hist_po_rp01_source"] = record.get("hist_po_rp01_source", "RP01 16.10") if record else "RP01 16.10"
            st.session_state["_loaded_history_detail_date"] = selected_report_date
        for field in CLOSE_CHECKLIST_FIELDS:
            st.session_state[field] = bool(record.get(field, False)) if record else False
        st.session_state["_loaded_report_date"] = selected_report_date
        if new_import:
            for metric, value in imported.items():
                if metric.startswith("hist_"):
                    st.session_state[metric] = value
            st.session_state[signature_key] = signature
        if new_import and any(key.startswith("hist_") for key in imported):
            _autosave_current_report()
            REPORT_STORE = _load_report_store()
            st.sidebar.success(f"นำเข้าและจำข้อมูลของวันที่ {selected_report_date} แล้ว")
        elif record:
            st.sidebar.caption("โหลดข้อมูลล่าสุดของวันที่เลือกแล้ว · บันทึกอัตโนมัติ")
        else:
            st.sidebar.caption("ข้อมูลที่แก้ไขจะถูกจำไว้โดยอัตโนมัติ")
        if st.session_state.get("_autosave_error"):
            st.sidebar.error(f"บันทึกอัตโนมัติไม่สำเร็จ: {st.session_state['_autosave_error']}")
    if import_error:
        st.sidebar.error(f"อ่านไฟล์ไม่สำเร็จ: {import_error}")
    if imported.get("extra_join") and sheet_selection != NAV[2]:
        st.sidebar.info(imported["extra_join"])
    warnings = _report_date_warnings(files, imported.get("report_date") or chosen_date)
    return chosen_date, warnings


def _chip_row(files, page_id):
    chips = [
        ("RP01 16.10", files["rp01_1610"]), ("RP01 22.00", files["rp01_2200"]),
        ("RP03", files["rp03"]),
    ]
    if page_id == "morning":
        chips.append(("RP42", files["rp42"]))
    return "".join(
        f'<span class="sb-chip{" on" if f is not None else ""}">{n}</span>' for n, f in chips
    )


CLOSE_CHECKLIST = [
    "Receiving report", "Onepage report", "Daily report",
    "สถานะการรับ MIS 22.00 PM", "ไฟฟ้า",
    "GRN W501 / UPไฟล์ + REJECT GRN", "MIS 02.00 AM", "รีพอร์ทประชุมตรงวัน",
    "7 ส จันทร์-พุธ & ส่ง KYT", "24Shopping",
]


def _optional_column(frame, aliases):
    aliases = {_clean_header(alias) for alias in aliases}
    return next((c for c in frame.columns if _clean_header(c) in aliases), None)


def _close_report_metrics(upload, required_headers, metric_columns=None, sum_metrics=None, summary_only=False, detail_start_row=None):
    if upload is None:
        return {"po": 0, "vendor": 0, "item": 0, "uom": 0, "pallet": 0}
    if summary_only:
        frame = _read_summary_report(upload, required_headers)
    elif detail_start_row:
        frame = _read_detail_from_row(upload, required_headers, detail_start_row)
    else:
        frame = _read_report(upload, required_headers)
    metric_columns = metric_columns or {}
    sum_metrics = set(sum_metrics or ())
    def unique(aliases):
        col = _optional_column(frame, (aliases,)) if isinstance(aliases, str) else _optional_column(frame, aliases)
        return int(frame[col].map(_norm_key).replace("", pd.NA).dropna().nunique()) if col else len(frame)
    def numeric(aliases):
        col = _optional_column(frame, (aliases,)) if isinstance(aliases, str) else _optional_column(frame, aliases)
        if not col:
            return 0
        value = pd.to_numeric(frame[col], errors="coerce").fillna(0).sum()
        return int(value) if float(value).is_integer() else float(value)
    return {
        "po": numeric(metric_columns["po"]) if "po" in sum_metrics else unique(metric_columns.get("po", ("P/O", "PO", "Purchase Order"))),
        "vendor": numeric(metric_columns["vendor"]) if "vendor" in sum_metrics else unique(metric_columns.get("vendor", ("Vendor", "Vendor Name", "Supplier", "Supplier Name"))),
        "item": numeric(metric_columns["item"]) if "item" in sum_metrics else unique(metric_columns.get("item", ("Item", "Item Code", "Item Name", "SKU", "Item Number"))),
        "uom": numeric(metric_columns.get("uom", ("UOM", "Uom", "Total Case Qty (iLPNs)", "Total Pack Qty", "Case Qty"))),
        "pallet": numeric(metric_columns.get("pallet", ("Pallets Qty", "Pallet", "Pallet Qty", "Pallets"))),
    }


CLOSE_JOB_CSS = """<style>
body:has(.close-job-theme) [data-testid="stAppViewContainer"] { background:#EDF1F6; }
body:has(.close-job-theme) .block-container { padding-top:.4rem; }
body:has(.close-job-theme) [data-testid="stVerticalBlock"] { gap: .2rem !important; }
body:has(.close-job-theme) [data-testid="stElementContainer"] { margin-bottom: 0 !important; }
[data-testid="stElementContainer"]:has(.close-job-theme), [data-testid="stElementContainer"]:has(style) { display:none !important; }
/* ---------- header ---------- */
body:has(.close-job-theme) .hero { max-width:none; text-align:left; background:linear-gradient(115deg,#112240 0%,#1D3A63 58%,#0E7C86 130%); border:0; border-radius:16px; padding:9px 20px; box-shadow:0 1px 2px rgba(17,34,64,.08),0 8px 22px rgba(17,34,64,.14); }
body:has(.close-job-theme) .hero-main { display:grid; grid-template-columns:auto 1fr; column-gap:12px; align-items:baseline; }
body:has(.close-job-theme) .hero-kicker { grid-column:1 / -1; color:rgba(255,255,255,.68); letter-spacing:.14em; }
body:has(.close-job-theme) .hero-title { color:#fff; font-size:1.5rem; font-weight:700; text-shadow:none; margin:0; }
body:has(.close-job-theme) .hero-subtitle { color:rgba(255,255,255,.82); font-size:.94rem; }
body:has(.close-job-theme) .hero-bar { display:none !important; }
body:has(.close-job-theme) .hero-date { background:rgba(255,255,255,.12); border:1px solid rgba(255,255,255,.28); border-radius:12px; box-shadow:none; padding:3px 14px 4px; }
body:has(.close-job-theme) .hero-date-label { color:rgba(255,255,255,.75); font-size:.82rem; font-weight:500; }
body:has(.close-job-theme) .hero-date-value { color:#fff; font-size:1.45rem; text-shadow:none; }
/* ---------- sidebar ---------- */
body:has(.close-job-theme) [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) {
    background:linear-gradient(135deg,#112240 0%,#1D3A63 55%,#0E7C86 100%) !important; border-color:#0E7C86 !important;
    box-shadow:0 5px 0 #0A1A33,0 8px 16px rgba(17,34,64,.3),inset 0 2px 0 rgba(255,255,255,.25),inset 0 -4px 8px rgba(0,0,0,.25) !important; }
/* ---------- cards ---------- */
.st-key-close_job_report_card, .st-key-close_job_check_card { background:#fff; border:1px solid #D6DFEA; border-radius:14px; box-shadow:0 1px 2px rgba(17,34,64,.06),0 8px 22px rgba(17,34,64,.07); padding:12px 14px 10px !important; }
.close-job-head { display:flex; justify-content:space-between; align-items:flex-start; gap:10px; }
.close-job-title { color:#112240; font-size:1.18rem; font-weight:700; line-height:1.3; }
.close-job-subtitle { color:#46566C; font-size:.9rem; margin:1px 0 8px; }
/* summary table */
.close-sum-wrap { overflow-x:auto; }
.close-sum { width:100%; min-width:440px; border-collapse:separate; border-spacing:0; font-variant-numeric:tabular-nums; margin:0; }
.close-sum th { background:#1D3A63; color:#fff; font-size:.88rem; letter-spacing:.05em; text-transform:uppercase; font-weight:700; padding:7px 10px; text-align:right; border:0; }
.close-sum th:first-child { text-align:left; border-radius:9px 0 0 0; } .close-sum th:last-child { border-radius:0 9px 0 0; }
.close-sum td { padding:9px 10px; text-align:right; border:0; border-bottom:1px solid #D6DFEA; font-size:1.12rem; color:#112240; }
.close-sum td:first-child { text-align:left; font-weight:700; font-size:1.12rem; color:#16305A; }
.close-sum tr:nth-child(even) td { background:#F5F8FB; }
.close-sum tr:last-child td { border-bottom:0; }
/* checklist */
.st-key-close_job_check_card [data-testid="stCheckbox"] { padding:2px 8px !important; margin-bottom:1px; min-height:0 !important; border:1px solid #D6DFEA; border-radius:9px; background:#F5F8FB; }
.st-key-close_job_check_card [data-testid="stCheckbox"] label p { font-size:.94rem !important; font-weight:500 !important; line-height:1.2 !important; }
.st-key-close_job_check_card [data-testid="stCheckbox"]:has(input:checked) { background:#DDF1F2; border-color:transparent; }
.st-key-close_job_check_card [data-testid="stCheckbox"]:has(input:checked) label p { color:#0A5A62; text-decoration:line-through; text-decoration-color:rgba(14,124,134,.5); }
.st-key-close_job_check_card [data-testid="stCheckbox"]:has(input:checked) [data-baseweb="checkbox"] > span:first-child { background-color:#0E7C86 !important; border-color:#0E7C86 !important; }
.close-progress { display:flex; align-items:center; gap:10px; margin-top:6px; }
.close-progress-track { flex:1; height:7px; border-radius:999px; background:#DCE5EF; overflow:hidden; }
.close-progress-fill { height:100%; border-radius:999px; background:linear-gradient(90deg,#0E7C86,#1F9254); }
.close-progress-text { color:#112240; font-weight:700; font-size:.94rem; white-space:nowrap; font-variant-numeric:tabular-nums; }
.close-caption { color:#46566C; font-size:.84rem; margin-top:5px; }
/* ---------- report templates ---------- */
.close-template-grid { display:grid; grid-template-columns:minmax(0,1fr) minmax(0,1fr); gap:6px; align-items:stretch; margin-top:5px; }
.close-template-grid.nested { margin-top:0; }
.close-template-grid.single { grid-template-columns:minmax(0,1fr); margin-top:0; }
.bottom-report-grid { display:block; width:100%; margin-top:8px; position:relative; z-index:1; }
.bottom-report-grid .close-template-grid.single { margin-top:0 !important; min-width:0; }
.bottom-report-grid .close-template-grid.single + .close-template-grid.single { margin-top:8px !important; }
.bottom-report-grid .close-template { min-width:0 !important; max-width:100%; width:100% !important; table-layout:fixed; font-size:6px; }
.bottom-report-grid .close-template th, .bottom-report-grid .close-template td { padding:1px 1px; height:15px; line-height:.95; overflow-wrap:anywhere; }
.bottom-report-grid .close-template.pma-detail th:nth-child(1), .bottom-report-grid .close-template.pma-detail td:nth-child(1) { width:12%; }
.bottom-report-grid .close-template.pma-detail th:nth-child(2), .bottom-report-grid .close-template.pma-detail td:nth-child(2) { width:32%; }
.bottom-report-grid .close-template.pma-detail th:nth-child(3), .bottom-report-grid .close-template.pma-detail td:nth-child(3) { width:31%; }
.bottom-report-grid .close-template.pma-detail th:nth-child(4), .bottom-report-grid .close-template.pma-detail td:nth-child(4) { width:15%; }
.bottom-report-grid .close-template.pma-detail th:nth-child(5), .bottom-report-grid .close-template.pma-detail td:nth-child(5) { width:10%; }
.bottom-report-grid .tpl-wrap { width:100%; overflow:hidden; }
body:has(.close-job-theme) .st-key-close_job_check_card [data-testid="stCheckbox"] { padding:1px 5px !important; margin-bottom:0 !important; min-height:0 !important; }
body:has(.close-job-theme) .st-key-close_job_check_card [data-testid="stCheckbox"] label p { font-size:.78rem !important; line-height:1 !important; }
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma { table-layout:fixed; font-size:9px; }
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma th:nth-child(1),
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma td:nth-child(1) { width:7%; }
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma th:nth-child(2),
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma td:nth-child(2) { width:68%; }
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma th:nth-child(3),
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma td:nth-child(3) { width:13%; }
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma th:nth-child(4),
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma td:nth-child(4) { width:6%; }
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma th:nth-child(5),
body:has(.close-job-theme) .st-key-close_job_check_card .close-template.pma td:nth-child(5) { width:6%; }
@media (max-width:900px) { .close-template-grid { grid-template-columns:minmax(0,1fr); } }
.tpl-wrap { border:2px solid #AEBFD4; border-radius:14px; box-shadow:0 2px 3px rgba(17,34,64,.16),0 8px 18px rgba(17,34,64,.16),inset 0 1px 0 rgba(255,255,255,.95); overflow-x:auto; overflow-y:hidden; background:#fff; min-width:0; }
.close-template { width:100%; height:100%; margin:0; border-collapse:collapse; table-layout:fixed; font-size:15px; color:#112240; background:#fff; user-select:text; cursor:text; }
.close-template th, .close-template td { border:1px solid #D6DFEA; padding:4px 6px; text-align:center; height:36px; line-height:1.25; overflow-wrap:anywhere; }
.close-template tr:first-child > * { border-top:0; } .close-template tr > *:first-child { border-left:0; } .close-template tr > *:last-child { border-right:0; } .close-template tr:last-child > * { border-bottom:0; }
.close-template th { font-size:14px; font-weight:700; }
.close-template .main-head { color:#fff; font-size:16px; font-weight:700; letter-spacing:.05em; text-transform:uppercase; padding:6px; height:auto; border-color:transparent; }
.close-template .value-cell { background:#fff; }
.close-template .fixed-label { font-weight:700; }
.close-template .total-value { font-size:24px; font-weight:700; }
.close-template th.main-head, .close-template th.group-head { color:#fff !important; }
.close-template.onepage .main-head { background:#0E7C86; }
.close-template.onepage .fixed-label { background:#DDF1F2; color:#0A5A62; }
.close-template.onepage .total-label { background:#0E7C86; color:#fff; font-weight:700; }
.close-template.onepage .total-value { background:#DDF1F2; color:#0A5A62; }
.close-template.mis .main-head { background:#4A47B0; }
.close-template.mis th { background:#E6E5F8; color:#38358C; }
.close-template.mis td { height:34px; background:#fff; }
.close-template.receiving { min-width:720px; font-size:11px; }
.close-template.receiving th, .close-template.receiving td { padding:2px 4px; height:25px; line-height:1.05; }
.close-template.receiving .main-head { background:#1D3A63; }
.close-template.receiving .group-head { color:#fff; font-size:14px; letter-spacing:.1em; border-color:transparent; }
.close-template.receiving .group-head.a { background:#2C5489; } .close-template.receiving .group-head.b { background:#0E7C86; }
.close-template.receiving th { background:#E1E9F4; color:#16305A; }
.close-template.receiving .value-cell { height:40px; font-size:24px; font-weight:700; color:#16305A; }
.close-template.receiving .sep { border-left:2px solid #1D3A63; }
.close-template.pma { font-size:11px; }
.close-template.pma th, .close-template.pma td { padding:2px 4px; height:25px; line-height:1.05; }
.close-template.pma .main-head { background:#9D2F67; }
.close-template.pma th { background:#F8E4EE; color:#6F1D47; }
.close-template.pma .total-value { height:40px; background:#fff; color:#6F1D47; }
</style>"""


def _fmt_close_number(value):
    try:
        number = float(value)
    except (TypeError, ValueError):
        return html.escape(str(value))
    return f"{number:,.0f}" if number.is_integer() else f"{number:,.2f}"


def _one_page_shift_pallet(upload, shift):
    """รวม Pallets Qty ของ RP01 ตามเกณฑ์ One page: ดึก 00:00-04:59, เช้าคือเวลาที่เหลือ."""
    if upload is None:
        return 0
    frame = _read_report(upload, ["Pallets Qty", "Window Time"])
    minutes = frame[_column(frame, "Window Time")].map(_minutes_since_midnight)
    if shift == "night":
        mask = minutes.notna() & (minutes < 5 * 60)
    else:
        mask = minutes.notna() & (minutes >= 5 * 60)
    return _sum_numeric(frame, "Pallets Qty", mask)


def _pma_typ_summary(upload):
    """สรุปประเภท PMA และ Pallets จาก RP01 22.00."""
    if upload is None:
        return []
    frame = _read_report(upload, ["Pallets Qty"])
    type_col = _optional_column(frame, ("Pallets PMA TYP", "PMA TYP", "PMA TYPE", "PMA Type", "Product Type", "ประเภท PMA"))
    pallet_col = _column(frame, "Pallets Qty")
    pma_col = _optional_column(frame, ("PMA", "PMA Code", "PMA No", "PMA Number"))
    pma_type_map = {
        1: "Fresh RTE Food", 2: "Fresh RTE Food", 3: "Fresh RTE Food", 5: "Counter Drink",
        6: "Fresh RTE Food", 7: "Fresh RTE Food", 8: "Fresh RTE Food", 10: "Package Bev.",
        11: "Package Bev.", 12: "Non Food", 14: "Non Food", 16: "Fresh RTE Food",
        18: "Non Food", 19: "Fresh RTE Food", 20: "Fresh RTE Food", 21: "Fresh RTE Food",
        22: "Fresh RTE Food", 23: "Fresh RTE Food", 24: "Fresh RTE Food", 25: "Fresh RTE Food",
        27: "Non Food", 28: "Non Food", 29: "Package Bev.", 32: "Process Food",
        33: "Process Food", 34: "Process Food", 35: "Non Food", 36: "Fresh RTE Food",
        38: "Package Bev.", 39: "Non Food", 40: "Process Food", 41: "Process Food",
        42: "Package Bev.", 43: "Non Food", 44: "Package Bev.", 45: "Package Bev.",
        46: "Non Food", 49: "Package Bev.", 50: "Non Food", 51: "Non Food", 52: "Non Food",
        53: "Non Food", 54: "Non Food", 55: "Non Food", 56: "Non Food", 58: "Non Food",
        59: "Non Food", 60: "Fresh RTE Food", 61: "Fresh RTE Food", 62: "Counter Drink",
        63: "Process Food", 64: "Non Food", 66: "Non Food", 68: "Non Food", 69: "Non Food",
        70: "Non Food", 71: "Non Food", 72: "Non Food", 73: "Counter Drink", 74: "Non Food",
        75: "Counter Drink", 76: "Counter Drink", 78: "Fresh RTE Food", 79: "Counter Drink",
        80: "Fresh RTE Food", 82: "Fresh RTE Food", 83: "Fresh RTE Food", 85: "Fresh RTE Food",
        86: "Non Food", 87: "Counter Drink", 95: "Counter Drink",
    }
    if type_col is None and pma_col is None:
        return []
    def _mapped_type(value):
        try:
            return pma_type_map.get(int(float(value)), "ไม่พบประเภท")
        except (TypeError, ValueError):
            return "ไม่พบประเภท"
    work = pd.DataFrame({
        "type": frame[type_col].map(lambda value: str(value).strip() if pd.notna(value) else "ไม่พบประเภท") if type_col else frame[pma_col].map(_mapped_type),
        "pallet": pd.to_numeric(frame[pallet_col], errors="coerce").fillna(0),
    })
    if pma_col:
        work["pma"] = frame[pma_col].map(_norm_key)
    else:
        work["pma"] = ""
    if pma_col:
        work["pma"] = work["pma"].replace("", pd.NA).fillna("ไม่ระบุ PMA")
    pma_values = work["pma"].replace("ไม่ระบุ PMA", pd.NA).dropna().drop_duplicates()
    type_values = work["type"].drop_duplicates()
    return [{
        "type": ", ".join(str(value) for value in type_values),
        "pma": ", ".join(str(value) for value in pma_values),
        "pma_count": int(pma_values.nunique()) if pma_col else 0,
        "pallet": work["pallet"].sum(),
    }]


def _mis_0200_metrics(rp01_upload, rp42_upload):
    result = {"rp01_night_pallet": 0, "rp01_night_po": 0, "rp01_0205_pallet": 0, "rp01_0205_po": 0, "rp42_pallet": 0, "rp42_po": 0}
    if rp01_upload is not None:
        frame = _read_report(rp01_upload, ["Pallets Qty", "P/O", "Window Time"])
        minutes = frame[_column(frame, "Window Time")].map(_minutes_since_midnight)
        pallet = pd.to_numeric(frame[_column(frame, "Pallets Qty")], errors="coerce").fillna(0)
        night = minutes.notna() & (minutes < 5 * 60)
        early = minutes.notna() & (minutes >= 2 * 60) & (minutes < 5 * 60)
        po = frame[_column(frame, "P/O")].map(_norm_key)
        result["rp01_night_pallet"] = float(pallet[night].sum())
        result["rp01_night_po"] = int(po[night].replace("", pd.NA).dropna().nunique())
        result["rp01_0205_pallet"] = float(pallet[early].sum())
        result["rp01_0205_po"] = int(po[early].replace("", pd.NA).dropna().nunique())
    if rp42_upload is not None:
        frame = _read_detail_from_row(
            rp42_upload,
            ["Pallets Qty", "P/O", "Window Time", "ASN_STATUS_DESC"],
            5,
        )
        minutes = frame[_column(frame, "Window Time")].map(_minutes_since_midnight)
        status = frame[_column(frame, "ASN_STATUS_DESC")].astype(str).str.strip().str.casefold()
        valid_status = ~status.eq("receiving verified")
        early = minutes.notna() & (minutes >= 2 * 60) & (minutes <= 5 * 60) & valid_status
        pallet = pd.to_numeric(frame[_column(frame, "Pallets Qty")], errors="coerce").fillna(0)
        result["rp42_pallet"] = float(pallet[early].sum())
        po = frame[_column(frame, "P/O")].map(_norm_key)
        result["rp42_po"] = int(po[early].replace("", pd.NA).dropna().nunique())
    return result


def _checklist_changed(date_key):
    idle_expired()  # การติ๊กนับเป็นการใช้งาน
    try:
        _save_checklist(date_key)
        st.session_state.pop("_checklist_error", None)
    except OSError as exc:
        st.session_state["_checklist_error"] = str(exc)


def _checklist_panel(date_key, date_text):
    st.markdown('<div class="close-job-title">Check list</div><div class="close-job-subtitle">ติดตามความคืบหน้าการปิดงานประจำวัน</div>', unsafe_allow_html=True)
    for index, label in enumerate(CLOSE_CHECKLIST, 1):
        st.checkbox(label, key=f"close_check_{index}", on_change=_checklist_changed, args=(date_key,))
    total = len(CLOSE_CHECKLIST)
    completed = sum(bool(st.session_state.get(f"close_check_{i}", False)) for i in range(1, total + 1))
    if st.button("💾 บันทึก Checklist", key="save_checklist"):
        _checklist_changed(date_key)
        if not st.session_state.get("_checklist_error"):
            st.success(f"บันทึก Checklist แล้ว {completed}/{total} รายการ")
    if st.session_state.get("_checklist_error"):
        st.error(f"บันทึก Checklist ไม่สำเร็จ: {st.session_state['_checklist_error']}")
    st.markdown(
        f'<div class="close-progress"><div class="close-progress-track"><div class="close-progress-fill" style="width:{completed / total * 100:.0f}%"></div></div>'
        f'<div class="close-progress-text">ดำเนินการแล้ว {completed}/{total} รายการ</div></div>'
        f'<div class="close-caption">บันทึกอัตโนมัติสำหรับวันที่ {date_text}</div>',
        unsafe_allow_html=True,
    )
    # กล่องนี้รันแยก (fragment) จึงต้องส่งสำเนาไปเบราว์เซอร์เอง
    _browser_memory(
        mode="write", text=json.dumps(_load_report_store(), ensure_ascii=False, default=_json_default),
        key="browser_memory_write_check",
    )


# ติ๊กแล้วรันใหม่เฉพาะกล่องเช็คลิสต์ ไม่ต้องอ่านไฟล์ Excel ซ้ำ
if hasattr(st, "fragment"):
    _checklist_panel = st.fragment(_checklist_panel)


def _render_close_job(files, report_date):
    st.markdown('<div class="close-job-theme" aria-hidden="true"></div>', unsafe_allow_html=True)
    st.markdown(CLOSE_JOB_CSS, unsafe_allow_html=True)
    rows = []
    specs = (("RP03", files.get("rp03"),
              ("Purchase Order", "Vendor Code", "Item Code", "Total UOM", "Total Case Qty (iLPNs)"),
              {"po": "Purchase Order", "vendor": "Vendor Code", "item": "Item Code",
               "uom": "Total UOM", "pallet": "Total Case Qty (iLPNs)"}, 13),
             ("RP01 16.00", files.get("rp01_1610"),
              ("P/O", "Vendor", "Item Name", "UOM Qty", "Pallets Qty"),
              {"po": "P/O", "vendor": "Vendor", "item": "Item Name",
               "uom": "UOM Qty", "pallet": "Pallets Qty"}),
             ("RP01 22.00", files.get("rp01_2200"),
              ("P/O", "Vendor", "Item Name", "UOM Qty", "Pallets Qty"),
              {"po": "P/O", "vendor": "Vendor", "item": "Item Name",
               "uom": "UOM Qty", "pallet": "Pallets Qty"}, 5))
    metric_keys = ("po", "vendor", "item", "uom", "pallet")
    date_key = report_date.strftime("%Y-%m-%d")
    stored_record = _get_report_record(date_key, page="history") or {}
    stored_rows = {
        row.get("Report"): row for row in (stored_record.get("close_report") or []) if isinstance(row, dict)
    }

    def _stored_or_zero(label):
        saved = stored_rows.get(label) or {}
        return {"Report": label, **{key: saved.get(key, 0) for key in metric_keys}}

    computed_any = False
    for spec in specs:
        label, upload, required = spec[:3]
        if upload is None:
            # ไม่มีไฟล์ในรอบนี้ (เช่น เปิดวันที่ย้อนหลัง) ให้ใช้ตัวเลขที่บันทึกไว้ของวันนั้น
            rows.append(_stored_or_zero(label))
            continue
        try:
            metric_columns = spec[3] if len(spec) > 3 else None
            sum_metrics = {"uom", "pallet"} if metric_columns else None
            rows.append({"Report": label, **_close_report_metrics(upload, required, metric_columns, sum_metrics, detail_start_row=(spec[4] if len(spec) > 4 else None))})
            computed_any = True
        except Exception as exc:
            st.warning(f"อ่าน {label} ไม่สำเร็จ: {exc}")
            rows.append(_stored_or_zero(label))
    if computed_any:
        try:
            _save_close_report(date_key, rows)
        except OSError as exc:
            st.warning(f"บันทึกตารางสรุป Report ไม่สำเร็จ: {exc}")
    has_uploads = any(spec[1] is not None for spec in specs)
    if has_uploads:
        report_subtitle = "สรุปข้อมูลจากไฟล์รายงานที่นำเข้า · บันทึกอัตโนมัติ"
    elif stored_rows:
        report_subtitle = f"แสดงข้อมูลที่บันทึกไว้ของวันที่ {report_date.strftime('%d/%m/%Y')}"
    else:
        report_subtitle = "ยังไม่มีข้อมูลของวันนี้ · นำเข้าไฟล์รายงานเพื่อบันทึก"
    table = pd.DataFrame(rows).rename(columns={"po": "PO", "vendor": "VENDOR", "item": "Item", "uom": "uom", "pallet": "pallet"})
    table = table[["Report", "PO", "VENDOR", "Item", "uom", "pallet"]]
    sum_rows = "".join(
        f'<tr><td>{html.escape(str(r.Report))}</td><td>{_fmt_close_number(r.PO)}</td><td>{_fmt_close_number(r.VENDOR)}</td>'
        f'<td>{_fmt_close_number(r.Item)}</td><td>{_fmt_close_number(r.uom)}</td><td>{_fmt_close_number(r.pallet)}</td></tr>'
        for r in table.itertuples(index=False)
    )
    one_page = {"22_morning": 0, "22_night": 0, "16_morning": 0, "16_night": 0}
    try:
        one_page["22_morning"] = _one_page_shift_pallet(files.get("rp01_2200"), "morning")
        one_page["22_night"] = _one_page_shift_pallet(files.get("rp01_2200"), "night")
        one_page["16_morning"] = _one_page_shift_pallet(files.get("rp01_1610"), "morning")
        one_page["16_night"] = _one_page_shift_pallet(files.get("rp01_1610"), "night")
    except Exception as exc:
        st.warning(f"อ่านข้อมูล One page ไม่สำเร็จ: {exc}")
    pallet_rec_morning = one_page["16_morning"] - one_page["22_morning"]
    pallet_rec_night = one_page["16_night"] - one_page["22_night"]
    total_pallet_rec = pallet_rec_morning + pallet_rec_night
    one_page_values = {
        "22_morning": _fmt_close_number(one_page["22_morning"]),
        "22_night": _fmt_close_number(one_page["22_night"]),
        "16_morning": _fmt_close_number(one_page["16_morning"]),
        "16_night": _fmt_close_number(one_page["16_night"]),
        "rec_morning": _fmt_close_number(pallet_rec_morning),
        "rec_night": _fmt_close_number(pallet_rec_night),
        "total": _fmt_close_number(total_pallet_rec),
    }
    report_by_name = {row.get("Report"): row for row in rows}
    schedule = report_by_name.get("RP01 16.00", {})
    total_receiving = report_by_name.get("RP03", {})
    receiving_values = {
        "schedule_po": _fmt_close_number(schedule.get("po", 0)),
        "schedule_vendor": _fmt_close_number(schedule.get("vendor", 0)),
        "schedule_item": _fmt_close_number(schedule.get("item", 0)),
        "schedule_uom": _fmt_close_number(schedule.get("uom", 0)),
        "schedule_pallet": _fmt_close_number(schedule.get("pallet", 0)),
        "total_po": _fmt_close_number(total_receiving.get("po", 0)),
        "total_vendor": _fmt_close_number(total_receiving.get("vendor", 0)),
        "total_item": _fmt_close_number(total_receiving.get("item", 0)),
        "total_uom": _fmt_close_number(total_receiving.get("uom", 0)),
        "total_pallet": _fmt_close_number(total_receiving.get("pallet", 0)),
    }
    stored_dashboard = stored_record.get("close_dashboard") or {}
    stored_one_page = stored_dashboard.get("one_page") or {}
    # ส่วนไหนไม่มีไฟล์ในรอบนี้ ใช้ค่าที่บันทึกไว้ (ไม่เขียนทับด้วย 0)
    for prefix, key in (("22_", "rp01_2200"), ("16_", "rp01_1610")):
        if files.get(key) is None:
            one_page.update({k: v for k, v in stored_one_page.items() if k.startswith(prefix)})
    pma_rows = stored_dashboard.get("pma_rows") or []
    if files.get("rp01_2200") is not None:
        try:
            pma_rows = _pma_typ_summary(files.get("rp01_2200"))
        except Exception as exc:
            st.warning(f"อ่านข้อมูล PMA TYP ไม่สำเร็จ: {exc}")
    for row in pma_rows:
        row["pallet"] = float(row.get("pallet", 0))
    pallet_rec_morning = one_page["16_morning"] - one_page["22_morning"]
    pallet_rec_night = one_page["16_night"] - one_page["22_night"]
    delayed_pallet = float(st.session_state.get("hist_delayed", 0) or 0)
    pma_metrics = {
        "total_receive": pallet_rec_morning + pallet_rec_night,
        "morning_receive": pallet_rec_morning,
        "night_receive": pallet_rec_night,
        "finish_time": "22:00:00",
        "remaining": one_page["22_morning"] + one_page["22_night"] - delayed_pallet,
        "delayed": delayed_pallet,
    }
    if files.get("rp01_1610") is None and files.get("rp01_2200") is None:
        pma_metrics.update(stored_dashboard.get("pma_metrics") or {})
    mis_metrics = {**_mis_0200_metrics(None, None), **(stored_record.get("close_mis") or {})}
    mis_imported = False
    for upload_key, prefix in (("close_rp01_new_day", "rp01_"), ("close_rp42", "rp42_")):
        upload = files.get(upload_key)
        if upload is None:
            continue
        try:
            computed = _mis_0200_metrics(upload, None) if prefix == "rp01_" else _mis_0200_metrics(None, upload)
        except Exception as exc:
            st.warning(f"อ่านข้อมูล MIS 02.00 AM ไม่สำเร็จ: {exc}")
            continue
        mis_metrics.update({k: v for k, v in computed.items() if k.startswith(prefix)})
        mis_imported = True
    if mis_imported:
        try:
            _save_close_mis(date_key, {**mis_metrics, "_report_date": date_key})
        except OSError as exc:
            st.warning(f"บันทึกยอด MIS 02.00 AM ไม่สำเร็จ: {exc}")
    if files.get("rp01_1610") is not None or files.get("rp01_2200") is not None:
        try:
            _save_close_dashboard(date_key, {
                "_report_date": date_key,
                "one_page": one_page,
                "pma_metrics": pma_metrics,
                "pma_rows": pma_rows,
            })
        except OSError as exc:
            st.warning(f"บันทึกยอด One page/PMA TYP ไม่สำเร็จ: {exc}")
    # ต้องสร้างค่าที่ใช้แสดงผลใหม่หลังโหลดข้อมูลที่บันทึกไว้
    pallet_rec_morning = float(one_page.get("16_morning", 0)) - float(one_page.get("22_morning", 0))
    pallet_rec_night = float(one_page.get("16_night", 0)) - float(one_page.get("22_night", 0))
    one_page_values = {
        "22_morning": _fmt_close_number(one_page.get("22_morning", 0)),
        "22_night": _fmt_close_number(one_page.get("22_night", 0)),
        "16_morning": _fmt_close_number(one_page.get("16_morning", 0)),
        "16_night": _fmt_close_number(one_page.get("16_night", 0)),
        "rec_morning": _fmt_close_number(pallet_rec_morning),
        "rec_night": _fmt_close_number(pallet_rec_night),
        "total": _fmt_close_number(pallet_rec_morning + pallet_rec_night),
    }
    # ให้พาเลทรวมรับรวมเท่ากับ Total Pallet rec. one page เสมอ
    pma_metrics["total_receive"] = pallet_rec_morning + pallet_rec_night
    pma_metrics["morning_receive"] = pallet_rec_morning
    pma_metrics["night_receive"] = pallet_rec_night
    pma_total_pallet = sum(float(row.get("pallet", 0)) for row in pma_rows)
    pma_total_count = sum(int(row.get("pma_count", 0)) for row in pma_rows)
    pma_rows_html = "".join(
        f'<tr><td>{row.get("pma_count", 0):,}</td><td>{html.escape(row["type"])}</td><td>{html.escape(str(row["pma"]))}</td><td>{_fmt_close_number(row["pallet"])}</td>'
        f'<td>{(float(row["pallet"]) / pma_total_pallet * 100 if pma_total_pallet else 0):.1f}%</td></tr>'
        for row in pma_rows
    )
    left, right = st.columns([3.3, 1], gap="small")
    with left:
        with st.container(key="close_job_report_card"):
            st.markdown(
                '<div class="close-job-title">รายละเอียด Report สำหรับ Close JOB</div>'
                f'<div class="close-job-subtitle">{html.escape(report_subtitle)}</div>'
                '<div class="close-sum-wrap"><table class="close-sum"><thead><tr><th>Report</th><th>PO</th><th>Vendor</th>'
                '<th>Item</th><th>UOM</th><th>Pallet</th></tr></thead><tbody>' + sum_rows + '</tbody></table></div>',
                unsafe_allow_html=True,
            )
        st.markdown(
            '<div class="close-template-grid nested">'
            '<div class="tpl-wrap"><table class="close-template onepage">'
            '<tr><th class="main-head" colspan="4">One page report</th></tr>'
            f'<tr><td class="fixed-label">RP01 22.00 (เช้า)</td><td class="value-cell">{one_page_values["22_morning"]}</td><td class="fixed-label">RP01 22.00 (ดึก)</td><td class="value-cell">{one_page_values["22_night"]}</td></tr>'
            f'<tr><td class="fixed-label">RP01 16.00 (เช้า)</td><td class="value-cell">{one_page_values["16_morning"]}</td><td class="fixed-label">RP01 16.00 (ดึก)</td><td class="value-cell">{one_page_values["16_night"]}</td></tr>'
            f'<tr><td class="fixed-label">Pallet rec (เช้า).</td><td class="value-cell">{one_page_values["rec_morning"]}</td><td class="fixed-label">Pallet rec (ดึก).</td><td class="value-cell">{one_page_values["rec_night"]}</td></tr>'
            f'<tr><td class="total-label" colspan="3">Total Pallet rec. one page</td><td class="total-value">{one_page_values["total"]}</td></tr>'
            '</table></div>'
            '<div class="tpl-wrap"><table class="close-template mis">'
            '<tr><th class="main-head" colspan="3">MIS 02.00 AM.</th></tr>'
            '<tr><th>Pallets RP01 16.00 (ดึก)</th><th>Pallet 02.00-05.00 am.</th><th>Pallet 02.00-05.00 (RP42)</th></tr>'
            f'<tr><td>{_fmt_close_number(mis_metrics["rp01_night_pallet"])}</td><td>{_fmt_close_number(mis_metrics["rp01_0205_pallet"])}</td><td>{_fmt_close_number(mis_metrics["rp42_pallet"])}</td></tr>'
            '<tr><th>PO RP01 16.00 (ดึก)</th><th>PO 02.00-05.00 am.</th><th>PO 02.00-05.00 (RP42)</th></tr>'
            f'<tr><td>{_fmt_close_number(mis_metrics["rp01_night_po"])}</td><td>{_fmt_close_number(mis_metrics["rp01_0205_po"])}</td><td>{_fmt_close_number(mis_metrics["rp42_po"])}</td></tr>'
            '</table></div></div>',
            unsafe_allow_html=True,
        )
    with right:
        with st.container(key="close_job_check_card"):
            _checklist_panel(date_key, report_date.strftime("%d/%m/%Y"))
    st.markdown(
        '<div class="bottom-report-grid"><div class="close-template-grid single"><div class="tpl-wrap"><table class="close-template receiving">'
        '<tr><th class="main-head" colspan="10">Receiving report</th></tr>'
        '<tr><th class="group-head a" colspan="5">SCHEDULE</th><th class="group-head b" colspan="5">TOTAL RECEIVING</th></tr>'
        '<tr><th>Total purchase Orders</th><th>Total Vendors</th><th>Total Item</th><th>Total UOM Rec.</th><th>Total Case Rec.</th>'
        '<th class="sep">Total Orders</th><th>Total Vendors</th><th>Total Item</th><th>Total UOM Rec.</th><th>Total Case Rec.</th></tr>'
        f'<tr><td class="value-cell">{receiving_values["schedule_po"]}</td><td class="value-cell">{receiving_values["schedule_vendor"]}</td><td class="value-cell">{receiving_values["schedule_item"]}</td><td class="value-cell">{receiving_values["schedule_uom"]}</td><td class="value-cell">{receiving_values["schedule_pallet"]}</td>'
        f'<td class="value-cell sep">{receiving_values["total_po"]}</td><td class="value-cell">{receiving_values["total_vendor"]}</td><td class="value-cell">{receiving_values["total_item"]}</td><td class="value-cell">{receiving_values["total_uom"]}</td><td class="value-cell">{receiving_values["total_pallet"]}</td></tr>'
        '</table></div></div>'
        '<div class="close-template-grid single"><div class="tpl-wrap"><table class="close-template pma pma-detail">'
        '<tr><th class="main-head" colspan="5">PALLETS PMA TYP</th></tr>'
        '<tr><th>PMA</th><th>PMA TYP</th><th>PMA Number</th><th>Pallets</th><th>%</th></tr>'
        + pma_rows_html +
        '</table></div></div>'
        '<div class="close-template-grid single"><div class="tpl-wrap"><table class="close-template pma">'
        '<tr><th class="main-head" colspan="6">PMA TYP SUMMARY</th></tr>'
        '<tr><th>พาเลทรวมรับรวม</th><th>พาเลทรับกะเช้า</th><th>พาเลทรับกะดึก</th><th>เวลารับจบงาน</th><th>งานค้าง (พาเลท)</th><th>เลื่อนส่ง</th></tr>'
        f'<tr><td class="total-value">{_fmt_close_number(pma_metrics["total_receive"])}</td><td class="total-value">{_fmt_close_number(pma_metrics["morning_receive"])}</td><td class="total-value">{_fmt_close_number(pma_metrics["night_receive"])}</td><td class="total-value">{pma_metrics["finish_time"]}</td><td class="total-value">{_fmt_close_number(pma_metrics["remaining"])}</td><td class="total-value">{_fmt_close_number(pma_metrics["delayed"])}</td></tr>'
        '</table></div></div></div>',
        unsafe_allow_html=True,
    )


if sheet_selection != NAV[3]:
    _force_cycle_save()

if sheet_selection == NAV[3]:
    page_date = date.today()
    report_date_warnings = []
else:
    if sheet_selection == NAV[1]:
        morning_date, report_date_warnings = _sync_page("morning", _active_uploads, report_date_slot)
    else:
        hist_date, report_date_warnings = _sync_page("history", _active_uploads, report_date_slot)
    page_date = morning_date if sheet_selection == NAV[1] else hist_date
    st.sidebar.markdown(f'<div class="sb-foot">{_chip_row(_active_uploads, _page_id)}</div>', unsafe_allow_html=True)
render_user_admin()

# ใช้เฉพาะไฟล์ที่ผ่านการตรวจวันที่แล้ว
uploaded_rp01_1610 = _active_uploads["rp01_1610"]
uploaded_rp01_2200 = _active_uploads["rp01_2200"]
uploaded_rp03 = _active_uploads["rp03"]
uploaded_rp42 = _active_uploads["rp42"]
if sheet_selection != NAV[3]:
    _render_page_tools({NAV[0]: "night", NAV[1]: "morning", NAV[2]: "close"}[sheet_selection], page_date)
    st.markdown(
        _hero_html(sheet_selection, page_date.strftime("%d/%m/%Y")),
        unsafe_allow_html=True,
    )
    for warning in report_date_warnings:
        st.warning(warning)

# =========================================================================
# ชีตที่ 1: สถานการณ์การรับ (กะเช้าปัจจุบัน)
# =========================================================================
if sheet_selection == NAV[3]:
    _render_service_level()
elif sheet_selection == NAV[2]:
    _render_close_job({**_active_uploads, **close_job_uploads}, page_date)
elif sheet_selection == NAV[1]:
    inv_all = st.session_state.get("inv_all", 6058)
    night_received = st.session_state.get("night_received", 4240)
    morning_received = st.session_state.get("morning_received", 1818)
    complete_night = st.session_state.get("complete_night", 4475)
    complete_morning = st.session_state.get("complete_morning", 0)
    extra_work = st.session_state.get("extra_work", 0)
    complete_all = complete_night + complete_morning + extra_work
    pct_night_received = (complete_night / inv_all * 100) if inv_all > 0 else 0
    recv_start = st.session_state.get("recv_start", 473)
    in_transit = st.session_state.get("in_transit", 268)
    sup_night_missing = st.session_state.get("sup_night_missing", 239)
    sup_morning_missing = st.session_state.get("sup_morning_missing", 0)
    total_remaining = recv_start + in_transit + sup_night_missing + sup_morning_missing
    st.session_state["total_remaining"] = total_remaining
    pct_remaining = ((sup_night_missing + sup_morning_missing) / inv_all * 100) if inv_all > 0 else 0

    st.markdown(
        f"""
    <div class="focus-grid">
        <div class="focus-card status-complete">
        <div class="focus-label">📦 ยอดงาน Complete รวมทั้งหมด</div>
            <div class="focus-value">{complete_all:,} <span>Pallets</span></div>
            <div class="focus-unit">รวมกะดึก + กะเช้า + งานนอกรอบ</div>
        </div>
        <div class="focus-card alert">
            <div class="focus-label">🚨 Supplier ที่ยังไม่ Check-in</div>
            <div class="focus-value">{total_remaining:,} <span>Pallets</span></div>
            <div class="focus-unit">แยกช่วงเวลาไว้ในตารางสรุปด้านล่าง</div>
        </div>
    </div>
    """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="section-title">ตารางสรุปรายงาน</div>', unsafe_allow_html=True)
    report_values = [
        ("group", "ภาพรวมยอดประมาณการและงานรับ"),
        ("ยอดงานประมาณการรับทั้งหมด", f"{inv_all:,}", False),
        ("ยอดงานรับกะดึก (18.00-06.00)", f"{night_received:,}", False),
        ("ยอดงานรับกะเช้า (07.00-18.00)", f"{morning_received:,}", False),
        ("group", "งาน Complete"),
        ("ยอดงาน Complete รับกะดึก (18.00-06.00)", f"{complete_night:,}", False),
        ("ยอดงาน Complete รับกะเช้า (07.00-18.00)", f"{complete_morning:,}", False),
        ("งาน Complete นอกรอบ (RP03)", f"{extra_work:,}", False),
        ("(%) สรุปยอดงานรับกะดึก", f"{pct_night_received:.2f}%", False),
        ("group", "งานรับคงเหลือ"),
        ("สรุปงานรับคงเหลือทั้งหมด\n(Pallets)", f"{total_remaining:,}", False),
        ("งานรับคงเหลือทั้งหมด\nกำลังลงสินค้า (Receiving Start)", f"{recv_start:,}", False),
        ("งานรับคงเหลือทั้งหมด\nInTransit ที่ Check-in แล้ว", f"{in_transit:,}", False),
        ("งานรับคงเหลือทั้งหมด\nSupplier ที่ยังไม่มาส่งกะดึก (18.00-06.00)", f"{sup_night_missing:,}", False),
        ("งานรับคงเหลือทั้งหมด\nSupplier ที่ยังไม่มาส่งกะเช้า (07.00-18.00)", f"{sup_morning_missing:,}", False),
        ("(%) Supplier ค้างรับรวม", f"{pct_remaining:.2f}%", True),
    ]
    st.markdown(
        report_table(
            "รายงานการรับสินค้าประจำวันที่",
            morning_date.strftime("%d/%m/%Y"),
            "(ตาม Window Time 00.00-23.59 น.)",
            report_values,
            6,
            compact=True,
            accent_colors=["#83c89d", "#8eb7df", "#aa94d0", "#f1bd69", "#e789a9", "#efd479", "#e99c82"],
        ),
        unsafe_allow_html=True,
    )

    st.markdown('<div class="section-title">กราฟสรุปภาพรวม</div>', unsafe_allow_html=True)
    c1, c2 = st.columns([1.35, 1], gap="small")
    with c1:
        with st.container(key="card_radial_1"):
            chart_card_title("ประมาณการรับเทียบยอดงาน Complete", "เปรียบเทียบยอดรวม ไม่แยกกะ · Complete รวมงานนอกรอบ")
            st.plotly_chart(
                metric_bar_3d_chart(
                    ["ประมาณการรับทั้งหมด", "งาน Complete รวม"],
                    [inv_all, complete_all],
                    palette=["#8b9399", "#45d894"],
                    reference=inv_all,
                    height=250,
                ),
                use_container_width=True,
            )
    with c2:
        with st.container(key="card_radial_2"):
            chart_card_title("สรุปงานรับคงเหลือทั้งหมด", "หน่วย Pallets แยกตามสถานะ")
            st.plotly_chart(
                metric_bar_3d_chart(
                    ["กำลังลงสินค้า", "InTransit (Check-in แล้ว)", "Supplier กะดึก", "Supplier กะเช้า"],
                    [recv_start, in_transit, sup_night_missing, sup_morning_missing],
                    palette=["#e4a62e", "#5d9bcb", "#e63e2d", "#fa7a27"],
                    height=240,
                ),
                use_container_width=True,
            )

    with st.expander("✏️ ปรับปรุงข้อมูลรายงานประจำวัน", expanded=False):
        col_a, col_b, col_c = st.columns(3, gap="small")
        with col_a:
            inv_all = st.number_input(
                "ยอดงานประมาณการรับทั้งหมด", step=_step("inv_all"), key="inv_all", on_change=_autosave_morning_report
            )
            night_received = st.number_input(
                "ยอดงานรับกะดึก (ทั้งหมด)", step=_step("night_received"), key="night_received", on_change=_autosave_morning_report
            )
            morning_received = st.number_input(
                "ยอดงานรับกะเช้า (ทั้งหมด)", step=_step("morning_received"), key="morning_received", on_change=_autosave_morning_report
            )
        with col_b:
            complete_night = st.number_input(
                "ยอดงาน Complete รับกะดึก", step=_step("complete_night"), key="complete_night", on_change=_autosave_morning_report
            )
            complete_morning = st.number_input(
                "ยอดงาน Complete รับกะเช้า", step=_step("complete_morning"), key="complete_morning", on_change=_autosave_morning_report
            )
            extra_work = st.number_input(
                "งาน Complete - นอกรอบ", step=_step("extra_work"), key="extra_work", on_change=_autosave_morning_report
            )
        with col_c:
            recv_start = st.number_input(
                "กำลังลงสินค้า (Receiving Start)", step=_step("recv_start"), key="recv_start", on_change=_autosave_morning_report
            )
            in_transit = st.number_input(
                "InTransit ที่ Check-in แล้ว", step=_step("in_transit"), key="in_transit", on_change=_autosave_morning_report
            )
            sup_night_missing = st.number_input(
                "Supplier ยังไม่มาส่งกะดึก", step=_step("sup_night_missing"), key="sup_night_missing", on_change=_autosave_morning_report
            )
            sup_morning_missing = st.number_input(
                "Supplier ยังไม่มาส่งกะเช้า", step=_step("sup_morning_missing"), key="sup_morning_missing", on_change=_autosave_morning_report
            )
        if st.session_state.get("_morning_autosaved_at"):
            st.caption(f"จำข้อมูลล่าสุดอัตโนมัติ · {st.session_state['_morning_autosaved_at']}")

# =========================================================================
# ชีตที่ 2: สรุปงานรับและงานค้างส่ง(ย้อนหลัง)
# =========================================================================
elif sheet_selection == NAV[0]:
    # จองตำแหน่งตามลำดับบนหน้าจอ: รายงานอยู่บน ช่องวาง PO อยู่ล่างสุด
    report_area = st.container()
    po_area = st.container()

    # คำนวณจาก PO ก่อน เพื่อให้ยอดในรายงานเป็นค่าล่าสุด
    # (ต้องตั้งค่า hist_delayed / hist_not_po ก่อนสร้างช่องกรอกตัวเลข)
    with po_area:
        with st.expander("📋 วาง PO สำหรับคำนวณเลื่อนส่งและ Reject", expanded=False):
            st.caption("ใส่ PO สำหรับเลื่อนส่ง และใส่รหัส Item สำหรับ Reject ระบบจะเทียบกับไฟล์ที่เลือกและจำรายการแยกตามวันที่")
            source_name = st.selectbox(
                "เลือก RP01 สำหรับเทียบ PO และ Item",
                ["RP01 16.10", "RP01 22.00"],
                key="hist_po_rp01_source",
                on_change=_autosave_current_report,
            )
            po_col1, po_col2 = st.columns(2, gap="small")
            with po_col1:
                st.text_area(
                    "PO เลื่อนส่ง (หนึ่ง PO ต่อบรรทัด)",
                    key="hist_delayed_po_input",
                    height=110,
                    placeholder="ตัวอย่าง:\n5011110177\n5011110673",
                    on_change=_autosave_current_report,
                )
            with po_col2:
                st.text_area(
                    "Item สำหรับ Reject (หนึ่ง Item ต่อบรรทัด)",
                    key="hist_reject_item_input",
                    height=110,
                    placeholder="วางรหัส Item ที่ต้องตรวจ Reject",
                    on_change=_autosave_current_report,
                )

            rp01_source = uploaded_rp01_1610 if source_name == "RP01 16.10" else uploaded_rp01_2200
            delayed_pos = st.session_state.get("hist_delayed_po_input", "")
            reject_items = st.session_state.get("hist_reject_item_input", "")
            lookup_changed = False
            if rp01_source is None:
                st.info(f"กรุณา Import {source_name} ก่อน ระบบจึงจะเทียบ PO ได้")
            else:
                if _po_values(delayed_pos):
                    try:
                        delayed_value, delayed_missing = _lookup_delayed_pallets(rp01_source, delayed_pos)
                        if st.session_state.get("hist_delayed") != delayed_value:
                            st.session_state["hist_delayed"] = delayed_value
                            lookup_changed = True
                        delayed_count = len(_po_values(delayed_pos))
                        st.caption(f"เลื่อนส่ง: {delayed_value:,} Pallets · พบ PO {delayed_count - len(delayed_missing)}/{delayed_count}")
                        if delayed_missing:
                            st.warning("PO เลื่อนส่งที่ไม่พบใน RP01: " + ", ".join(delayed_missing))
                    except Exception as exc:
                        st.error(f"คำนวณเลื่อนส่งไม่สำเร็จ: {exc}")
                else:
                    st.caption("ยังไม่ได้วาง PO เลื่อนส่ง · ใช้ยอดที่บันทึกไว้หรือกรอกยอดเองในตัวแก้ไขด้านล่าง")

                if _po_values(reject_items):
                    if uploaded_rp03 is None:
                        st.info("กรุณา Import RP03 เพื่อคำนวณ Reject")
                    else:
                        try:
                            reject_value, reject_missing, reject_invalid = _lookup_reject_pallets(
                                rp01_source, uploaded_rp03, reject_items
                            )
                            if st.session_state.get("hist_not_po") != reject_value:
                                st.session_state["hist_not_po"] = reject_value
                                lookup_changed = True
                            reject_count = len(_po_values(reject_items))
                            st.caption(f"Reject: {_format_quantity(reject_value)} Pallets · พบ Item {reject_count - len(reject_missing)}/{reject_count}")
                            if reject_missing:
                                st.warning("Item Reject ที่ไม่พบใน RP01: " + ", ".join(reject_missing))
                            if reject_invalid:
                                st.warning("มี Item ที่ไม่มีค่า TI/HI สำหรับคำนวณ หรือมี TI/HI หลายชุด: " + ", ".join(reject_invalid))
                        except Exception as exc:
                            st.error(f"คำนวณ Reject ไม่สำเร็จ: {exc}")
                else:
                    st.caption("ยังไม่ได้วาง Item Reject · ใช้ยอดที่บันทึกไว้หรือกรอกยอดเองในตัวแก้ไขด้านล่าง")
            if lookup_changed:
                _autosave_current_report()

    with report_area:
        hist_inv = st.session_state.get("hist_inv", 6126)
        hist_total_recv = st.session_state.get("hist_total_recv", 5904)
        hist_complete = st.session_state.get("hist_complete", 5722)
        hist_extra = st.session_state.get("hist_extra", 138)
        hist_extra_chart = 0 if hist_extra is None else hist_extra
        hist_extra_label = "ตรวจสอบคีย์" if hist_extra is None else f"{hist_extra:,}"
        hist_delayed = st.session_state.get("hist_delayed", 0)
        hist_not_po = st.session_state.get("hist_not_po", 73)
        hist_not_billed = st.session_state.get("hist_not_billed", 250)

        hist_not_recv = hist_not_po + hist_not_billed
        hist_pct_not_recv = (
            (hist_not_recv / hist_total_recv * 100) if hist_total_recv > 0 else 0
        )
        # RP03 Total Case Qty includes off-cycle rows. Subtract that subset to get
        # the regular Complete amount, then add the two parts for the overall total.
        hist_complete_base = max(0, hist_complete - hist_extra_chart)
        hist_complete_base_label = "ตรวจสอบคีย์" if hist_extra is None else f"{hist_complete_base:,}"
        hist_complete_all = hist_complete_base + hist_extra_chart
        hist_complete_all_label = f"{hist_complete_all:,}"

        st.markdown(
            "<style>" + HISTORY_CSS + "</style>"
            '<div class="history-theme" aria-hidden="true"></div>',
            unsafe_allow_html=True,
        )

        st.markdown(
            f"""
            <div class="focus-grid">
                <div class="focus-card status-complete">
                    <div class="focus-label">📦 งาน Complete รวมทั้งหมด</div>
                    <div class="focus-value">{hist_complete_all_label} <span>Pallets</span></div>
                    <div class="focus-unit">ยอด Complete ปกติ + งานนอกรอบ จาก RP03</div>
                </div>
                <div class="focus-card alert">
                    <div class="focus-label">🌙 งานไม่ได้รับทั้งหมด</div>
                    <div class="focus-value"><span class="focus-number">{hist_not_recv:,}</span> <span>Pallets</span></div>
                    <div class="focus-unit">รวม Reject / ส่งไม่ครบ PO และยังไม่ยื่นบิล</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.markdown(
            '<div class="section-title">ตารางสรุปรายงาน</div>', unsafe_allow_html=True
        )
        hist_report_values = [
            ("group", "ภาพรวมยอดประมาณการและงานรับ"),
            ("ประมาณการรับ (Inventory)", f"{hist_inv:,}", False),
            ("งานรับทั้งหมด (ประมาณการรับ)", f"{hist_total_recv:,}", False),
            ("group", "งาน Complete"),
            ("งาน Complete ทั้งหมด(Total Case Qty)", hist_complete_all_label, False),
            ("งาน Complete จาก RP03 (หักงานนอกรอบแล้ว)", hist_complete_base_label, False),
            ("งานนอกรอบ Complete (ส่วนย่อย RP03)", hist_extra_label, False),
            ("group", "งานค้างส่ง"),
            ("งานไม่ได้รับ (%)", f"{hist_pct_not_recv:.2f}%", True),
            ("เลื่อนส่ง", _format_quantity(hist_delayed), False),
            ("Reject / ส่งไม่ครบตาม PO", _format_quantity(hist_not_po), False),
            ("ยังไม่ยื่นบิล", f"{hist_not_billed:,}", False),
            ("งานไม่ได้รับทั้งหมด", f"{hist_not_recv:,}", True),
        ]
        st.markdown(
            report_table(
                "สรุปงานรับและงานค้างส่ง ประจำวันที่",
                hist_date.strftime("%d/%m/%Y"),
                "(00.00-22.00 น.)",
                hist_report_values,
                6,
                compact=True,
            ),
            unsafe_allow_html=True,
        )

        st.markdown('<div class="section-title">กราฟสรุปภาพรวม</div>', unsafe_allow_html=True)
        col_chart1, col_chart2 = st.columns([1.35, 1], gap="small")
        with col_chart1:
            with st.container(key="card_hist_tube"):
                chart_card_title(
                    "📊 เปรียบเทียบยอดรับและงาน Complete",
                    "Complete ปกติ = RP03 Total Case Qty − งานนอกรอบ · เทียบกับ RP01 16.10",
                )
                st.plotly_chart(
                    metric_bar_3d_chart(
                        ["งานรับทั้งหมด RP01", "Complete หลังหักนอกรอบ", "งานนอกรอบ"],
                        [hist_total_recv, hist_complete_base, hist_extra_chart],
                        reference=hist_total_recv,
                        height=250,
                        palette=["#29476d", "#3d78bd", "#83a9d4"],
                    ),
                    use_container_width=True,
                )
        with col_chart2:
            with st.container(key="card_hist_radial"):
                chart_card_title(
                    "🚨 งานไม่ได้รับทั้งหมด · สัดส่วน",
                    f"เลื่อนส่ง {_format_quantity(hist_delayed)} Pallets แสดงแยกจากยอดนี้",
                )
                st.plotly_chart(
                    pending_donut_chart(
                        hist_not_billed,
                        hist_not_po,
                        hist_not_recv,
                        height=250,
                    ),
                    use_container_width=True,
                )

        with st.expander("✏️ ปรับปรุงข้อมูลสรุปงานรับและงานค้างส่ง(ย้อนหลัง)", expanded=False):
            hc1, hc2, hc3, hc4 = st.columns(4, gap="small")
            st.session_state["hist_delayed"] = float(hist_delayed)
            st.session_state["hist_not_po"] = math.ceil(float(hist_not_po))
            with hc1:
                hist_inv = st.number_input(
                    "ประมาณการรับ (Inventory)", step=_step("hist_inv"), key="hist_inv", on_change=_autosave_current_report
                )
                hist_total_recv = st.number_input(
                    "งานรับทั้งหมด (ประมาณการรับ)", step=_step("hist_total_recv"), key="hist_total_recv", on_change=_autosave_current_report
                )
            with hc2:
                hist_complete = st.number_input(
                    "งาน Complete ทั้งหมด(Total Case Qty)", step=_step("hist_complete"), key="hist_complete", on_change=_autosave_current_report
                )
                if hist_extra is not None:
                    hist_extra = st.number_input(
                        "งานนอกรอบ Complete", step=_step("hist_extra"), key="hist_extra", on_change=_autosave_current_report
                    )
                else:
                    st.caption("งานนอกรอบยังไม่แสดงยอดจนกว่าจะจับคู่คีย์ RP01/RP03 ได้")
            with hc3:
                hist_delayed = st.number_input(
                    "เลื่อนส่ง (Pallets)", step=1.0, key="hist_delayed", on_change=_autosave_current_report
                )
                hist_not_po = st.number_input(
                    "Reject / ส่งไม่ครบตาม PO (Pallets)", step=1, key="hist_not_po", on_change=_autosave_current_report
                )
            with hc4:
                hist_not_billed = st.number_input(
                    "ยังไม่ยื่นบิล", step=_step("hist_not_billed"), key="hist_not_billed", on_change=_autosave_current_report
                )
            if st.session_state.get("_autosaved_at"):
                st.caption(f"จำข้อมูลล่าสุดอัตโนมัติ · {st.session_state['_autosaved_at']}")

if sheet_selection != NAV[3]:
    _render_job_package("morning" if sheet_selection == NAV[1] else "history", page_date)

    # ต้องอยู่ท้ายสุด เพื่อให้ไฟล์ดาวน์โหลดมีข้อมูลที่เพิ่งบันทึกในรอบนี้ด้วย
    _render_cycle_tools()
_save_browser_memory()
