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
)
MORNING_ICON = (
    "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"
    "yhKbJRuWPFsauPTnZbhlgmXd+cb5q/P7l/sur12BrEhc0b3SdGXhysFVQav2r6asTlv9e4FDQVnBuzUxazoKDQpXFQ6sDVrbVKRS"
    "JC26s85zXc163Hrx+t4Nzht2bPhWLCy+VOJQUlHyZaNg46WfHH+q/Gl8U9Km3lLX0t2bCZslm29v8d6yv0y9bGnZwNbZW1vLWeXF"
    "5e+2Ldp2sWJaRc12ynb5dkXlrMr2HWY7Nu/4UpVSdavar7plp/7ODTs/7BLuur7bZ3dzjUFNSc3nPeI9d2uDalvrLOoq9hL25ux9"
    "Wh9d3/Mz5+fGBt2Gkoav+yT7FPsj9p9tdGtsPKB/oLQJbZI3DR+cf/DaL/6/tDezm2tbtFpKDsEh+aHnvyb8evtwyOHuI5wjzUfN"
    "j+48xjhW3Iq0LmkdaUtpU7THtfcdn3m8u8Oz49hvdr/t6zTurD6heaL0JOVk4cnxU0tPjXZldb08nXx6oHtR94MzsWdung0/23su"
    "5NyF84Hnz/T49py64HWh86LHxeOXOJfaLrtebr3icuXY7y6/H+t17W296na1/Zr7tY6+6X0nr3tfP33D/8b5m7ybl2/NudV3O+r2"
    "3Tvz7yjuCu8O3Uu/9/p+zv2xB6se4h8WP1J7VPFY/3HdH9Z/tChcFSf6/fuvPJn75MGAYODFn9l/fhksfEp/WvHM6FnjkNNQ53Dg"
    "8LXn854Pvsh6Mfay6C/1v3a+snp19G+fv6+MxI4Mvpa+Hn+z8a3O233vpr3rHg0bffw+4/3Yh+KPOh/3f+J86vkc8/nZWO4X4pfK"
    "r9ZfO76FfHs4njE+/kM2seMFcFnfc4m/KIkvT5exlIGFm5meKZey5mbxBSIWm6UMMf+3nJK4A6BtLYD2/e8cAIRNbpO5bQLIP1yj"
    "BPpdh2kBYM4AaP13LrMOgDMKgG3OFidPcNyISNYPPrAjREkiqUgiELGixaJcsSSZxc2UCMUycaaEJZaw/sumf9mGH3z4npllojzZ"
    "xJyZWUuk4uQUGYsnkYmkEr5yIn76xO9IlTNmZ0plYnnGVJaTg4M7QHaSs9OkUzR/APwf4+NvLQCI5QBfS8fHx2rHx7/WAWAPALrk"
    "/wEKP9n2cYUbIQAAUKBJREFUeNqVvXmYZddV3v1b+wx3qFtVXVU9z61uqdWSrNmyLHmUbTA24AEZHAhOIE4IJCFAgDjEMWMYkjiB"
    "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"
)
CLOSE_JOB_ICON = (
    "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"
    "yhKbJRuWPFsauPTnZbhlgmXd+cb5q/P7l/sur12BrEhc0b3SdGXhysFVQav2r6asTlv9e4FDQVnBuzUxazoKDQpXFQ6sDVrbVKRS"
    "JC26s85zXc163Hrx+t4Nzht2bPhWLCy+VOJQUlHyZaNg46WfHH+q/Gl8U9Km3lLX0t2bCZslm29v8d6yv0y9bGnZwNbZW1vLWeXF"
    "5e+2Ldp2sWJaRc12ynb5dkXlrMr2HWY7Nu/4UpVSdavar7plp/7ODTs/7BLuur7bZ3dzjUFNSc3nPeI9d2uDalvrLOoq9hL25ux9"
    "Wh9d3/Mz5+fGBt2Gkoav+yT7FPsj9p9tdGtsPKB/oLQJbZI3DR+cf/DaL/6/tDezm2tbtFpKDsEh+aHnvyb8evtwyOHuI5wjzUfN"
    "j+48xjhW3Iq0LmkdaUtpU7THtfcdn3m8u8Oz49hvdr/t6zTurD6heaL0JOVk4cnxU0tPjXZldb08nXx6oHtR94MzsWdung0/23su"
    "5NyF84Hnz/T49py64HWh86LHxeOXOJfaLrtebr3icuXY7y6/H+t17W296na1/Zr7tY6+6X0nr3tfP33D/8b5m7ybl2/NudV3O+r2"
    "3Tvz7yjuCu8O3Uu/9/p+zv2xB6se4h8WP1J7VPFY/3HdH9Z/tChcFSf6/fuvPJn75MGAYODFn9l/fhksfEp/WvHM6FnjkNNQ53Dg"
    "8LXn854Pvsh6Mfay6C/1v3a+snp19G+fv6+MxI4Mvpa+Hn+z8a3O233vpr3rHg0bffw+4/3Yh+KPOh/3f+J86vkc8/nZWO4X4pfK"
    "r9ZfO76FfHs4njE+/kM2seMFcFnfc4m/KIkvT5exlIGFm5meKZey5mbxBSIWm6UMMf+3nJK4A6BtLYD2/e8cAIRNbpO5bQLIP1yj"
    "BPpdh2kBYM4AaP13LrMOgDMKgG3OFidPcNyISNYPPrAjREkiqUgiELGixaJcsSSZxc2UCMUycaaEJZaw/sumf9mGH3z4npllojzZ"
    "xJyZWUuk4uQUGYsnkYmkEr5yIn76xO9IlTNmZ0plYnnGVJaTg4M7QHaSs9OkUzR/APwf4+NvLQCI5QBfS8fHx2rHx7/WAWAPALrk"
    "/wEKP9n2cYUbIQAAUsxJREFUeNqFvXmUJNl13ve7772IyMxau6rX6Z7u2TEz2HfQBEASXCWKkihaR6JF0bJEUpRJWdZqH/nIOvaR"
    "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"
    "RK5CYII="
)

# ลำดับต้องตรงกับ NAV: Night, Morning, Close JOB, Service Level
SERVICE_LEVEL_NAV_CSS = "<style>" + """
[data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > * p::before {
  content:""; display:block; width:46px; height:46px; margin:0 auto .3rem; border-radius:12px;
  background-position:center; background-size:cover; background-repeat:no-repeat;
  box-shadow:0 4px 0 rgba(30,35,110,.45), 0 9px 14px rgba(20,25,70,.35); }
""" + "".join(
    f'[data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child({number}) p::before '
    f'{{ background-image:url("data:image/png;base64,{image}"); }}\n'
    for number, image in enumerate((NIGHT_ICON, MORNING_ICON, CLOSE_JOB_ICON, SERVICE_LEVEL_ICON), start=1)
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
