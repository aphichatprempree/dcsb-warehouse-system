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
    # กะดึก 00:00–04:59 ส่วนกะเช้าคือแถวที่เหลือทั้งหมด (ตั้งแต่ 05:00
    # รวมถึงแถวที่อ่านเวลาไม่ได้) ทุกแถวจึงอยู่ในกะเดียวและยอดรวมตรงกับรายงาน
    night = minutes.notna() & ((minutes % (24 * 60)) < 5 * 60)
    return night if shift == "night" else ~night


def _load_morning_metrics(files):
    result = {}
    try:
        rp01_file = files["rp01_1610"] if files["rp01_1610"] is not None else files["rp01_2200"]
        if rp01_file is not None:
            rp01 = _read_report(rp01_file, ["Pallets Qty", "P/O", "Window Time"])
            result["report_date"] = _report_date_from_frame(rp01)
            result["inv_all"] = _sum_numeric(rp01, "Pallets Qty")
            # แยก Pallets Qty ของ RP01 ตาม Window Time: ดึก 00:00–04:59,
            # ที่เหลือทั้งหมดเป็นกะเช้า
            result["night_received"] = _sum_numeric(rp01, "Pallets Qty", _window_mask(rp01, "night"))
            result["morning_received"] = _sum_numeric(rp01, "Pallets Qty", _window_mask(rp01, "morning"))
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
    _apply_glass_theme()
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
            m("ยอดงานประมาณการรับทั้งหมด", "inv_all"), m("ยอดงานรับกะดึก (17.00-05.00)", "night_received"),
            m("ยอดงานรับกะเช้า (05.00-17.00)", "morning_received")]),
        ("งาน Complete", [
            m("ยอดงาน Complete รับกะดึก (17.00-05.00)", "complete_night"),
            m("ยอดงาน Complete รับกะเช้า (05.00-17.00)", "complete_morning"),
            m("งาน Complete นอกรอบ (RP03)", "extra_work"), m("(%) สรุปยอดงานรับกะดึก", "pct_night", "pct")]),
        ("งานรับคงเหลือ", [
            m("สรุปงานรับคงเหลือทั้งหมด", "left"), m("กำลังลงสินค้า (Receiving Start)", "recv_start"),
            m("InTransit ที่ Check-in แล้ว", "in_transit"),
            m("Supplier ที่ยังไม่มาส่งกะดึก (17.00-05.00)", "sup_night_missing"),
            m("Supplier ที่ยังไม่มาส่งกะเช้า (05.00-17.00)", "sup_morning_missing"),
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

# ธีมกระจกใสทั้งโปรแกรม (เรียกหลัง CSS อื่น เพื่อให้ทับสีเดิม)
GLASS_APP_CSS = r"""<style>
html body div[data-testid="stApp"][data-testid][data-testid][data-testid] { background:linear-gradient(150deg,var(--a),var(--b) 45%,var(--c)) !important; }
html body { --a:#dde9f8; --b:#eef4fb; --c:#d9e8f4; }
html body:has(.morning-theme) { --a:#e9eaf6; --b:#fbf1ee; --c:#e8e2f2; }
html body [data-testid="stApp"] [data-testid="stAppViewContainer"], html body [data-testid="stApp"] [data-testid="stMain"], html body [data-testid="stApp"] header { background:transparent !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"][data-testid][data-testid] { background:rgba(255,255,255,.45) !important; border-right:1px solid #fff !important; box-shadow:8px 0 30px rgba(40,45,90,.06) !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head { background:transparent; border:0; box-shadow:none; justify-content:flex-start; padding:.2rem; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .logo { background:#111218; box-shadow:none; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .t1, html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .t2 { color:#111218 !important; -webkit-text-fill-color:#111218 !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] { width:100% !important; display:flex !important; flex-direction:column !important; gap:6px !important; background:rgba(255,255,255,.6); border:1px solid #fff; border-radius:26px; padding:8px !important; margin:0 !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > * { width:100% !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] label { aspect-ratio:auto !important; height:46px !important; width:100% !important; padding:0 0 0 52px !important; align-items:center !important; justify-content:flex-start !important; border:0 !important; border-radius:40px !important; box-shadow:none !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] label p, html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] label p::first-line { font-size:.88rem !important; font-weight:600 !important; color:#3d4050 !important; -webkit-text-fill-color:#3d4050 !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] label:has(input:checked) p { color:#fff !important; -webkit-text-fill-color:#fff !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(1) label, html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(1) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%233d4050%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%22M20%2014.5A8.5%208.5%200%200%201%209.5%204a8.5%208.5%200%201%200%2010.500%2010.500z%22/%3E%3C/svg%3E") 18px center/20px no-repeat transparent !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(1) label:has(input:checked), html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(1):has(input:checked) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%23ffffff%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%22M20%2014.5A8.5%208.5%200%200%201%209.5%204a8.5%208.5%200%201%200%2010.500%2010.500z%22/%3E%3C/svg%3E") 18px center/20px no-repeat #111218 !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(2) label, html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(2) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%233d4050%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Ccircle%20cx%3D%2212%22%20cy%3D%2212%22%20r%3D%224%22/%3E%3Cpath%20d%3D%22M12%202v3M12%2019v3M2%2012h3M19%2012h3M5%205l2%202M17%2017l2%202M19%205l-2%202M7%2017l-2%202%22/%3E%3C/svg%3E") 18px center/20px no-repeat transparent !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(2) label:has(input:checked), html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(2):has(input:checked) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%23ffffff%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Ccircle%20cx%3D%2212%22%20cy%3D%2212%22%20r%3D%224%22/%3E%3Cpath%20d%3D%22M12%202v3M12%2019v3M2%2012h3M19%2012h3M5%205l2%202M17%2017l2%202M19%205l-2%202M7%2017l-2%202%22/%3E%3C/svg%3E") 18px center/20px no-repeat #111218 !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(3) label, html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(3) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%233d4050%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%22M12%203v9%22/%3E%3Cpath%20d%3D%22M6.5%207a8%208%200%201%200%2011%200%22/%3E%3C/svg%3E") 18px center/20px no-repeat transparent !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(3) label:has(input:checked), html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(3):has(input:checked) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%23ffffff%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%22M12%203v9%22/%3E%3Cpath%20d%3D%22M6.5%207a8%208%200%201%200%2011%200%22/%3E%3C/svg%3E") 18px center/20px no-repeat #111218 !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(4) label, html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(4) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%233d4050%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%22M5%2020v-8M12%2020V4M19%2020v-11%22/%3E%3C/svg%3E") 18px center/20px no-repeat transparent !important; }
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > *:nth-child(4) label:has(input:checked), html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] > label:nth-child(4):has(input:checked) { background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A//www.w3.org/2000/svg%27%20viewBox%3D%270%200%2024%2024%27%20fill%3D%27none%27%20stroke%3D%27%23ffffff%27%20stroke-width%3D%271.7%27%20stroke-linecap%3D%27round%27%20stroke-linejoin%3D%27round%27%3E%3Cpath%20d%3D%22M5%2020v-8M12%2020V4M19%2020v-11%22/%3E%3C/svg%3E") 18px center/20px no-repeat #111218 !important; }

html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"], html body [data-testid="stApp"] [data-testid="stSidebar"] [data-baseweb="input"], html body [data-testid="stApp"] [data-testid="stSidebar"] [data-baseweb="input"] * , html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stExpander"] details, html body [data-testid="stMain"] [data-testid="stExpander"] details { background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; box-shadow:0 8px 24px rgba(40,45,90,.08) !important; border-radius:18px !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [data-baseweb="input"] * { box-shadow:none !important; border:0 !important; background:transparent !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] button, html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stFileUploader"] button { background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; box-shadow:0 8px 24px rgba(40,45,90,.08) !important; color:#111218 !important; border-radius:40px !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] button * { color:#111218 !important; -webkit-text-fill-color:#111218 !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .st-key-sys_tiles button { border-radius:18px !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] [role="radiogroup"] { background:rgba(255,255,255,.6); border-radius:40px; padding:5px; gap:4px !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] [role="radiogroup"] label { flex:1; min-height:0 !important; height:44px !important; border:0 !important; box-shadow:none !important; border-radius:36px !important; background:transparent !important; justify-content:center; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label:has(input:checked) { background:#111218 !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label p { white-space:nowrap; color:#3d4050 !important; -webkit-text-fill-color:#3d4050 !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label p br { display:none; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label:has(input:checked) p { color:#fff !important; -webkit-text-fill-color:#fff !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .sb-chip, html body [data-testid="stApp"] [data-testid="stSidebar"] .sb-chip.on { background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; box-shadow:0 8px 24px rgba(40,45,90,.08) !important; color:#555866 !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .sb-chip.on { background:#111218 !important; color:#fff !important; }
body:has(.close-job-theme) .hero, html body .hero { background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; box-shadow:0 8px 24px rgba(40,45,90,.08) !important; border-radius:26px !important; }
body:has(.close-job-theme) .hero *, html body .hero * { color:#111218 !important; text-shadow:none !important; }
body:has(.close-job-theme) .hero-date { background:#fff !important; }
html body [class*="st-key-close_job"][class*="_card"] { background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; box-shadow:0 8px 24px rgba(40,45,90,.08) !important; border-radius:26px !important; }
html body .close-sum th { background:#111218 !important; }
html body .close-sum td, html body .close-sum tr:nth-child(even) td { background:rgba(255,255,255,.5) !important; color:#111218 !important; }
html body .close-progress-fill { background:#111218 !important; }
html body [data-testid="stMain"] button[kind], html body [data-testid="stMain"] [data-testid="stDownloadButton"] button { background:#111218 !important; border:0 !important; border-radius:40px !important; box-shadow:none !important; }
html body [data-testid="stMain"] button[kind] *, html body [data-testid="stMain"] [data-testid="stDownloadButton"] button * { color:#fff !important; -webkit-text-fill-color:#fff !important; }

html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label p, html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label p::first-line { font-size:.82rem !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label { padding:0 !important; min-width:0 !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-import_pick"] label p { filter:none; }
html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stExpander"] details, html body [data-testid="stMain"] [data-testid="stExpander"] details { border-color:#fff !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .st-key-sys_tiles button p::first-line { filter:grayscale(1); }
html body table.close-template, html body table.close-template * { border-color:#e3e5ee !important; }
html body table.close-template th, html body table.close-template th * { background:#f1f2f7 !important; color:#111218 !important; }
html body table.close-template th.group-head, html body table.close-template th.main-head[colspan] { background:#111218 !important; color:#fff !important; }
html body table.close-template td, html body table.close-template td * { background:rgba(255,255,255,.65) !important; color:#111218 !important; }
html body .tpl-wrap { border-color:#fff !important; border-radius:18px !important; box-shadow:0 8px 24px rgba(40,45,90,.08) !important; }
html body [data-testid="stMain"] .sl-step, html body [data-testid="stMain"] [class*="st-key-sl_card"] { border-color:#fff !important; }
html body [data-testid="stMain"] .sl-step { border-bottom-color:#111218 !important; border-image:none !important; }
html body [data-testid="stMain"] .sl-step::after, html body [data-testid="stMain"] .sl-hero::after { background:#111218 !important; }
html body [data-testid="stMain"] .sl-pill { background:#fff !important; color:#111218 !important; border:0 !important; box-shadow:none !important; }
html body [data-testid="stMain"] .sl-hero img, html body [data-testid="stMain"] .sl-hero svg { filter:grayscale(1) brightness(.35); }

html body [data-testid="stApp"] [data-testid="stSidebar"][data-testid][data-testid] [class*="st-key-import_pick"][class][class] [role="radiogroup"][role][role] label { background:transparent !important; box-shadow:none !important; border:0 !important; height:42px !important; min-height:42px !important; transform:none !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"][data-testid][data-testid] [class*="st-key-import_pick"][class][class] [role="radiogroup"][role][role] label:has(input:checked):has(input) { background:#111218 !important; box-shadow:none !important; }
html body table.close-template.onepage:not(#x) th, html body table.close-template.onepage:not(#x) th * { background:#e9f5f4 !important; color:#0f5257 !important; }
html body table.close-template.onepage:not(#x) th.group-head, html body table.close-template.onepage:not(#x) th.main-head[colspan] { background:#d5ecea !important; color:#0f5257 !important; }
html body table.close-template.onepage:not(#x) td.total-label, html body table.close-template.onepage:not(#x) td.total-value { background:#e9f5f4 !important; color:#0f5257 !important; }
html body table.close-template.mis:not(#x) th, html body table.close-template.mis:not(#x) th * { background:#f0eefb !important; color:#3a3270 !important; }
html body table.close-template.mis:not(#x) th.group-head, html body table.close-template.mis:not(#x) th.main-head[colspan] { background:#e3e0f6 !important; color:#3a3270 !important; }
html body table.close-template.mis:not(#x) td.total-label, html body table.close-template.mis:not(#x) td.total-value { background:#f0eefb !important; color:#3a3270 !important; }
html body table.close-template.receiving:not(#x) th, html body table.close-template.receiving:not(#x) th * { background:#e9f1fc !important; color:#1f3a66 !important; }
html body table.close-template.receiving:not(#x) th.group-head, html body table.close-template.receiving:not(#x) th.main-head[colspan] { background:#d8e6f8 !important; color:#1f3a66 !important; }
html body table.close-template.receiving:not(#x) td.total-label, html body table.close-template.receiving:not(#x) td.total-value { background:#e9f1fc !important; color:#1f3a66 !important; }
html body table.close-template.pma:not(#x) th, html body table.close-template.pma:not(#x) th * { background:#fbedf2 !important; color:#6e2346 !important; }
html body table.close-template.pma:not(#x) th.group-head, html body table.close-template.pma:not(#x) th.main-head[colspan] { background:#f5dde7 !important; color:#6e2346 !important; }
html body table.close-template.pma:not(#x) td.total-label, html body table.close-template.pma:not(#x) td.total-value { background:#fbedf2 !important; color:#6e2346 !important; }
html body table.close-sum:not(#x) th { background:#dce3f3 !important; color:#2a3560 !important; }
html body .close-progress-fill:not(#x) { background:#8fa6d6 !important; }
html body [data-testid="stMain"]:not(#x) .st-key-close_job_check_card button { background:#dce3f3 !important; }
html body [data-testid="stMain"]:not(#x) .st-key-close_job_check_card button * { color:#2a3560 !important; -webkit-text-fill-color:#2a3560 !important; }

html body [data-testid="stSidebar"] .st-key-sys_tiles button p { filter:grayscale(1); }
html body [data-testid="stSidebar"] [data-testid="stExpander"], html body [data-testid="stSidebar"] [data-testid="stExpander"] summary { border-color:#fff !important; box-shadow:none !important; outline:0 !important; }
html body [data-testid="stApp"] [data-testid="stForm"] { background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; border-radius:26px !important; box-shadow:0 12px 34px rgba(40,45,90,.09) !important; }
html body [data-testid="stApp"] [data-testid="stForm"] [data-testid="stFormSubmitButton"] button { background:#111218 !important; border:0 !important; border-radius:40px !important; box-shadow:none !important; }
html body [data-testid="stApp"] [data-testid="stForm"] [data-testid="stFormSubmitButton"] button * { color:#fff !important; -webkit-text-fill-color:#fff !important; }
html body .login-logo { background:#111218 !important; box-shadow:none !important; }
</style>"""


def _apply_glass_theme():
    st.markdown(GLASS_APP_CSS, unsafe_allow_html=True)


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
    _apply_glass_theme()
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
            _apply_glass_theme()
            st.stop()
    else:
        try:
            added = _merge_browser_copy(reply.get("text") or "")
        except OSError as exc:
            st.error(f"โหลดตัวเลขที่จำไว้ไม่สำเร็จ: {exc}")
            _apply_glass_theme()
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
    ("CN - ตราแดง / สินค้าชำรุด", "เปียก , แตก , บวม , บุบ , ขาด , รั่วซึม , ไม่มีลม , ปนเปื้อน , ปลอมปน , เสีย , ไม่ได้คุณภาพ , มีคราบสกปรก , แพ็กเกจชำรุด , ฉีก , แพ็กเกจไม่เหมือนกัน"),
    ("CN - ตราแดง / สินค้าสลับตัว", "สลับตัว , ผิดตัว , ผิดรายการ"),
    ("CN - ตราแดง / เกี่ยวกับ Barcode", "ไม่ชัดเจน , เลือนลาง , ขาด , สลับ Bar , ไม่มี Bar , สแกนไม่ได้ , Barcodeผิด"),
    ("CN - ตราแดง / สินค้าขาดส่ง", "สินค้าไม่มาส่ง , สินค้าขาดส่ง"),
    ("CN - ตราแดง / สินค้าขาดบรรจุ", "Shot pack , สินค้าบรรจุไม่เต็มปริมาณ cc. , สินค้าบรรจุไม่เต็มแพ็ก (Shot pack)"),
    ("CN - ตราแดง / วันผลิต-วันหมดอายุมีปัญหา", "ไม่ถูกต้อง เลือนลาง , ระบุวันผลิตผิด , ไม่มีวันหมดอายุ , พิมพ์วันที่ผลิตล่วงหน้าก่อนวันปัจจุบัน"),
    ("CN - ตราแดง / Information ไม่ถูกต้อง", "ผิดPack Size , Pack Size ผิด , ปน Pack Size"),
    ("CN - ตราแดง / Invoice มีปัญหา", "ปริมาณกรัมใน PO ไม่ตรงกับ Invoice , Invoice ไม่เปิดส่งตามรายการใน PO , ส่งสินค้ามาไม่ครบตาม Invoice , รายการใน PO มากกว่า Invoice , จำนวนใน PO มากกว่า Invoice , เปิดบิลส่งไม่ครบ(หีบ)"),
    ("CN - ตราแดง / อายุไม่ได้ตามเกณฑ์", "อายุต่ำกว่าเกณฑ์ , อายุสินค้าเกินเกณฑ์ , อายุสินค้าขาด , อายุเกินเกณฑ์ , สินค้าอายุขาด"),
    ('จัดซื้อ - แจ้ง Reject', 'สินค้า Stock day สูง , สินค้าไม่มี Barcode pack , ทีมวางแผนแจ้งจัดซื้อ Reject'),
    ('จัดซื้อ - แจ้งเลื่อนส่ง', 'สินค้าเลื่อน Promotion'),
    ('จัดซื้อ - แจ้งยกเลิก PO', 'เปลี่ยน-แก้ไข Product code และ Pack size , Packaging ผิด /สินค้าพบปัญหาคุณภาพสินค้า'),
    ('Supplier - แจ้ง Reject', 'Supplier - แจ้ง Reject'),
    ('Supplier - แจ้งเลื่อนส่ง', 'ขอเลื่อนส่ง'),
    ('Supplier - แจ้งส่งล่าช้า', 'ส่งล่าช้า ส่งไม่ตรงตาม Window time , มาไม่ทันเวลา'),
    ('Supplier - ไม่มายื่นบิล ไม่มาส่งสินค้า', 'ไม่ทราบสาเหตุ'),
    ('Supplier - ส่งไม่ครบตาม PO สั่ง', 'แก้จำนวน , แก้ไขจำนวน , ตัดรายการ'),
    ('Hero - แจ้งยกเลิก PO', 'เปลี่ยน-แก้ไข Product code และ Pack size , Packaging ผิด /สินค้าพบปัญหาคุณภาพสินค้า'),
    ('คลัง - แจ้งรับล่าช้า', 'Supplier มาส่งตรง Window time รอลงสินค้า'),
    ('คลัง - รอสินค้าจากคลัง All Now (กรณี Xdock)', 'ไม่ทราบสาเหตุ ,Vendor Type ไม่ตรงประเภทจัดส่ง(แจ้งจัดซื้อตรวจสอบ)'),
    ('Supplier - ยังไม่ถึงรอบส่งตาม Window time', 'มีรอบส่งสินค้าแต่ไม่มีรอบสั่ง,ไม่ทราบสาเหตุ,คลังไม่ได้ set Windows Time ในระบบ'),
    ('Supplier - มายื่นบิลแล้ว', 'อยู่ระหว่างรับสินค้า/รับสินค้าเข้าระบบเรียบร้อยแล้ว'),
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
                # คอลัมน์ PO (ถ้ามี) ใช้จับ PO เลื่อนส่งกับ Item
                po_index = next((labels.index(_clean_header(n)) for n in ("P/O", "PO", "PO Number", "Purchase Order")
                                 if _clean_header(n) in labels), None)
                if po_index is not None:
                    frame["P/O"] = raw.iloc[position + 1:, po_index]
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


def _sl_delayed_items(text, rp42_frame, main_items):
    """Return (item keys of delayed POs, lines that match nothing).

    A line may hold PO numbers (looked up in RP42) and/or item codes from the main data.
    """
    po_items = {}
    if "P/O" in rp42_frame.columns:
        for po, item in zip(rp42_frame["P/O"], rp42_frame["Item Name"]):
            po_key, item_key = _sl_key(po), _sl_key(item)
            if po_key and item_key:
                po_items.setdefault(po_key, set()).add(item_key)
    delayed, unmatched = set(), []
    for line in text.splitlines():
        line_items, missing = set(), []
        for token in re.split(r"[\s,;]+", line.strip()):
            key = _sl_key(token)
            if key in po_items:
                line_items |= po_items[key] & main_items
            elif key in main_items:
                line_items.add(key)
            elif any(ch.isdigit() for ch in key):
                missing.append(token)
        delayed |= line_items
        if not line_items and line.strip() and "po" not in line.casefold():
            unmatched.append(" ".join(missing) or line.strip())
    return delayed, unmatched


def _sl_build_results(main_frame, reject_frame, rp42_frame, columns, crossdock_wins, delayed_items=frozenset()):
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
        "reject": 0, "delayed": 0, "rp42": 0, "crossdock": 0, "missing": 0,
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
        elif item_key in delayed_items:
            main_reason, subreason = "จัดซื้อ - แจ้งเลื่อนส่ง", ""
            stats["delayed"] += 1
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
            # ไฮไลท์แถวที่สาเหตุหลักหรือสาเหตุย่อยว่าง
            if not main_reason or not subreason:
                for column in "ABCDGMN":
                    sheet[f"{column}{row_number}"].fill = PatternFill("solid", fgColor="FFFF00")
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


def _sl_render_download(main_text, reject_text, rp42_file, crossdock_wins, delayed_text=""):
    if not main_text.strip() or not reject_text.strip() or not rp42_file:
        st.info("วางข้อมูลข้อ 1–2 และ Import RP42 จากแถบด้านซ้ายก่อน")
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
        delayed_items, delayed_unmatched = _sl_delayed_items(delayed_text, rp42_frame, main_items)
        results, stats = _sl_build_results(
            main_frame, reject_frame, rp42_frame,
            ("Item Name", "Vendor", "Item", "Reason", "Item Name", "CHECK_IN_DTTM", "VERIFIED_DTTM"),
            crossdock_wins, delayed_items,
        )
        excel_bytes = _sl_output_workbook(main_frame, results)
    except Exception as exc:
        st.error(f"จับคู่ข้อมูลไม่สำเร็จ: {exc}")
        return
    if stats["unmapped_reject"]:
        st.warning(f"มี Reject {stats['unmapped_reject']:,} รายการที่หาสาเหตุหลักไม่ได้ ช่องสาเหตุหลักในไฟล์จึงเว้นว่าง")
    if delayed_text.strip():
        st.caption(f"เลื่อนส่ง: ลงสาเหตุ จัดซื้อ - แจ้งเลื่อนส่ง {stats['delayed']:,} รายการ")
        if "P/O" not in rp42_frame.columns:
            st.warning("ไม่พบคอลัมน์ P/O ในไฟล์ RP42 จึงจับคู่ด้วยเลข PO ไม่ได้")
        if delayed_unmatched:
            st.warning("PO เลื่อนส่งที่จับคู่ไม่ได้: " + ", ".join(delayed_unmatched))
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
    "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"
    "v4jj/w/hxMECuxErjAAAAABJRU5ErkJggg=="
)
# ไอคอนเมนูของอีก 3 โปรแกรม (ออกแบบด้วย Canva)
NIGHT_ICON = (
    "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"
    "8DdxpxTbx1+NT2nndUf841fSuEFJwuY8Vpy016fOP2XvQ84/Za9DV7xyr09tjs1M6tzSrHsh59909ZrU9VXUrLlt3fNmMjZJrtDp"
    "CyFK7xFs1j2TxT60WbC0dOfoL+ZZNgMc00gNyV8QjdjVZElTaOr3VJvQTWZ745bKY5iPfbdONjHYgTpeTdEzFn6sZ6peLD76D2/Z"
    "V+OxY2WgFI4/fk/UjagHn7frqqMxqT+gRmImN80tZPqWDzWHaajYRZEnZvNOwp7+F0SWg4up5RLP3OnMgOc7qDl9O3iBhu2Decd3"
    "Eq1ns8Cf5cYp7+uHzA9wp2e7inFmO0jacUjmp735iaXE2E+sWfcLoPFjB8rAkcuv/BXq48Fd/Zh29QGfs4+Djvz8VU+fyS1Pa4Nq"
    "UgeLYs7NdZRiz+YAL+VHLNkEEihIABR51wRi3OxfjaY5BL+zG05aYCmaKil6TqqxzG9x324Dehuzs32uw7r2N1WvFzFuUO0444gv"
    "fX9J6ZV3i/Pu14vrp60j8+X6KRPvfdinr1o6Uzuf1galqB+Sv9LFpnNz3mxuEgl0CQ06/HPGkU0jN775lp6t+s2bTWNOygm3h9YG"
    "/PtFgVV4R6L6the9xPwIBk7fX6eX8dlP6qnKWceHpZYvsLwuOHo6VOOxw2SgLCyfoj7ul/XA+XZ1ZiqwOHe/+IPvv2DBxMcprJiJ"
    "zVPx07Psw//sun0o7t2DooZmk3SbNN1tEUt508j7K4Itywvm2rXSnWtDXdLMD+vTRMqkYZBU6b9bJ2mr56QKtc6uo1iQYzF4O42/"
    "gR6sYdz6V+tPLQ6/fdd0jrGvmcrAEV/93p9y/k+g+Tjlth6YjdSdz72tiyh60iM+c+2fzES8dM30LLuoN3FQsKn+pmkStZebxD8D"
    "zZVaXsqclGSGjG/1nzex3N9dmeIvk2Y9utD+rRdg4EiTWi9dYZd6Ti56nb7lw3zbK/0HZlzYJYaG7bjzJjVGj309EsXxYw5nwD9S"
    "OeLMK/6/6MUfa3CunHbI9SHOWUN8ITGW+T2devR//Ogvj/vgVTtrO45pa1BNNgfKm/Om3BzeFFhgilsLGpKQWO1o8ZCef/6pxCgm"
    "FdbtKxzYTRVwnMxsNtQSQ+XBurbv9LzuVL3UR6/jq/VnO+HH8rSDn5R1O/4jf2vVsZpH4+Ffu/xXD7+o+yXmy2fNLzFvzREcvvz7"
    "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"
    "QmCC"
)
MORNING_ICON = (
    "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"
)
CLOSE_JOB_ICON = (
    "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"
    "8W2uu8rx7eniKSLh+Bjt7zCKPbmqlMK7J2Vr8ZOyVFPoQuZcHd7Cs9PjV+DxjVznjKjrV97+9vLIPVav+dx9/zr5+KMdruxwCXrA"
    "17++ZMOGa88h0r8/vOhSuyhDaH/Ah7HTiVLf/rbtWFivfl/fcvEtoVwvesmL7r3Q122h/5Au0S5Tgrm2cfScCVD044IBri3FsbV3"
    "+oEupBL3rt8B2h5t/5oGfbsQzakE/kgduW7dmi8evOIXizHvUMcOlaBOzolm3H9s7z6DRUqWgJinQC9igl4cUSqngkHYQ/WVGMzK"
    "/Zkn8EAlY/cklGChwX3MoQgDj5NbFPYAxuAU1hbZdE1Pn9IuUiLDX9CV+Tueoua4FZwaTzhRKu5A18WxGOB+kZRLG2fzoO449/Xw"
    "SfqWR0RdB+I/0LuzYj98QbPnefdZ8esltszCOStd7jAJ+ruXXrp8YozkjLh7tzheBLGoxuhwaHGsC7ix01VM1E5eM9aUDtzeuhAF"
    "LtoZYN4jRa9UQW/CoNZxoyh1s9GvdNF/PvrO38W0Sxz//uJbf4d4fMuBAgloO23ipaE41XgSH+zdugz00bYDSxK3Otq7XYCOc4dd"
    "vx3aXnV0Q8W86mUDF/eX97o2drvgridevRzDDnHsEAl6x3/7t1uMX3v9hQS9n5x1MxBjLzaL5+SISmEsBossaqKEEV6w07ectcQ7"
    "pG/9dXGDxRV+ALtr5T42m5PERTf0yl244s+0ixU+Ev6FHCnHxUh85QIPuD8zxjB34Fsu/F5PuVhPPEucqVsWwfpQVxtvFb3U8YAX"
    "Hf6CLRcot2ux6vLuzfXjF95zxepbaAco8z5B/W3tpoxzFXGX4WBLddFq0GEsjv3mFcUCsjrYvWgw9kDSqmuHBcdAH+ixocBMBV1P"
    "MDArquV9xC6KN59Qtu3++QePutPZ2sXKf7z01p9m/ueWaVMR8fA6GE0D3qHt5o6j/eYFia+xe4fS12MPUWygn6qvPOA2R6EJo5YC"
    "1V/Pqh+sI/3fZVOOffGAY+b/r2Dmd4JmxoLxhZ8g1Ic6yOGw81IdGDru5DBnTbCyCCymrJO44sER1Pr6lidoRUGSmOy1qixqFI63"
    "feU2L7qW46k6eNdvi9f1No69VLtoGYt8kTI2ypEkvjXuyRdrhCttZX0cSOryWeJHhcM8IoqQq5dDEa1eFGuEZwgD7u6morCX/kTp"
    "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"
    "RsdWRqDZynajZpMiEPnp9+/5zU9/YK83/cMH97rnxHj8Fvv1hWzxz7CZ14F1E7tN2dRYtohShP2gaoHRXpqMJSmwZ5tUcFHot7ES"
    "jIJSRBRdyD9wUVIwzhYZZ+EFQ62+QwzD/VlpnlqL59Ok5gsmNo7/1l9/btnvveXzy/+Mb2O/qfIeQqOyjRFotrH9qPk0EfjH9y3+"
    "+ac+uOR9n/zQXk+I9Xvtnf6HqBVnRC9528eW9ubuNnkf6ajYh1H2kizTIf1I+MHsMFtuFO2cvBVRFV5R6ATXEOJJ8xaHkrokrZVl"
    "fPFfKN7K+fB1v1i691+fveyJp35u2ftP30n+DSDNszJK0FlekLPOius/+TeLv/CJD+/1ir/7yJL9F/Sa2zbZPJJN/7pQfAz8D5Bf"
    "1EsRMUgaiScjl5IUxql8kHx4aZcKfuiPK7WUIvjO1OhTElZ0Rg1hYjcHo0WAp+JERFzG2/aPYX4dw3jkQo3/1mmfXXrAqZ9d+spT"
    "z172hfdcHBst3YnP7T61UYLO8RKceeain33szMWf+/iZS07+2Jl7/cHHPrrk4Kt+s3iR1Ps9TeTzG560JMe/khRXgyQPtRQodZzP"
    "efDOHryZdLIG/sRunXGIY4IN+dXqjHgyr+Z6AUn4Vvp+Pk/639tnjyV7vvWflt7ljH9Z9gen/8uyk9/62aWfW/XZxVdqVOY0As2c"
    "3m10s2kjcPbZcd3f/u2yiz/68SUf+MjH9nrFmR9b8oCPfGzJ8kYT++ZEPHhMegJJ84wIvVCZx0bEG8C/CsXpIb2Pb2D/Fv4Z6udQ"
    "P0cRnyEb/zYy3hup00nsv6L9G1jsY9G9MEJ/EL3eE5rMB2tT7w5v/6dly9/2T8uOfPs/LX3lGf+y/ANv/ZdlF6/gya9R2e4RYM22"
    "+xhGA9hCBD708eX//ZGz9jrvg3+35DMfOmvp34LvA0//wCeWnPDBTy594/vP2uvY939yyQvf9/dLn8H5hPf+/dKHvvdTnH+/5Anv"
    "+dTSZ7z7H5a86N2fXnos5xvf+ZllJ7zj00tPB98Hfuzt/7T8MyTleW//7M777/lsIaw7lHmUoDvUco0Gu6tFYBdO0F1tqUfz3REj"
    "MErQHXHVRmPeZSIwStBdZqlHE90RI/D/AQAA///Nax50AAAABklEQVQDABcfrmQWjdQjAAAAAElFTkSuQmCC"
)

SERVICE_LEVEL_TILE = (
    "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"
)

# ลำดับต้องตรงกับ NAV: Night, Morning, Close JOB, Service Level
# นำหน้าให้เฉพาะเจาะจงกว่ากฎเมนูเดิม (ซึ่งใช้ !important)
_TILE = ('html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) '
         '[data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"]')
SERVICE_LEVEL_NAV_CSS = "<style>" + f"""
{_TILE} > * {{ width:100%; }}
{_TILE} label {{ position:relative; width:100% !important; aspect-ratio:1/1; padding:0 0 .4rem !important; overflow:hidden;
  display:flex !important; align-items:flex-end !important; justify-content:center !important; border-radius:18px !important;
  border:2px solid #fff !important;
  box-shadow:0 6px 0 #9aa8c4, 0 12px 18px rgba(15,23,60,.3) !important; }}
{_TILE} label:has(input:checked) {{ border-color:#35ddb0 !important;
  box-shadow:0 6px 0 #14897f, 0 0 0 3px rgba(53,221,176,.45), 0 14px 22px rgba(15,23,60,.4) !important; }}
{_TILE} label p {{ color:#17224d !important; font-size:.82rem !important; font-weight:800 !important; line-height:1.25;
  text-align:center; white-space:nowrap; text-shadow:none !important;
  -webkit-text-fill-color:#17224d !important; }}
{_TILE} label p::first-line {{ font-size:.9rem !important; }}
""" + "</style>"

# ปรับเมนูและปุ่มระบบในแถบข้างให้กระชับและเรียงเป็นหมวด
_SYS = 'html body [data-testid="stSidebar"] .st-key-sys_tiles'
SMALL_TILE_CSS = "<style>" + f"""
{_TILE} {{ width:70% !important; margin:0 auto .3rem !important; gap:.75rem !important; }}
{_TILE} label {{ min-height:0 !important; padding:0 0 .25rem !important; border-width:1.5px !important; border-radius:14px !important;
  box-shadow:0 4px 0 #9aa8c4, 0 8px 12px rgba(15,23,60,.3) !important; }}
{_TILE} label:has(input:checked) {{ box-shadow:0 4px 0 #14897f, 0 0 0 2.5px rgba(53,221,176,.45), 0 9px 14px rgba(15,23,60,.4) !important; }}
{_TILE} label > div {{ padding:0 !important; margin:0 !important; }}
{_TILE} label p, {_TILE} label p::first-line {{ font-size:.6rem !important; letter-spacing:-.01em; }}
{_SYS} {{ width:70% !important; margin:0 auto !important; }}
{_SYS} [data-testid="stHorizontalBlock"] {{ gap:.75rem !important; }}
{_SYS} button {{ min-height:66px !important; height:66px; padding:.3rem .1rem !important; border-radius:14px !important; }}
{_SYS} button p {{ font-size:.6rem !important; line-height:1.35 !important; }}
{_SYS} button p::first-line {{ font-size:1.05rem !important; }}
{_SYS} button p, {_SYS} button p * {{ white-space:pre-wrap !important; overflow:visible !important; text-overflow:clip !important; }}

{_TILE} {{ width:100% !important; margin:0 auto .25rem !important; display:flex !important; flex-direction:column !important; gap:4px !important; background:rgba(255,255,255,.62); border:1px solid #fff; border-radius:16px; padding:6px !important; }}
{_TILE} > * {{ width:100% !important; }}
{_TILE} label {{ position:relative; width:100% !important; min-height:40px !important; height:40px !important; aspect-ratio:auto !important; padding:0 12px !important; overflow:hidden; display:flex !important; align-items:center !important; justify-content:flex-start !important; border-radius:11px !important; border:1px solid transparent !important; background:transparent !important; background-image:none !important; box-shadow:none !important; }}
{_TILE} > *:nth-child(1) label, {_TILE} > label:nth-child(1) {{ background:none !important; }}
{_TILE} > *:nth-child(2) label, {_TILE} > label:nth-child(2) {{ background:none !important; }}
{_TILE} > *:nth-child(3) label, {_TILE} > label:nth-child(3) {{ background:none !important; }}
{_TILE} > *:nth-child(4) label, {_TILE} > label:nth-child(4) {{ background:none !important; }}
{_TILE} label::before {{ content:none !important; display:none !important; }}
{_TILE} label p {{ color:#30384c !important; font-size:.78rem !important; font-weight:600 !important; line-height:1.2; text-align:left; white-space:nowrap; text-shadow:none !important; -webkit-text-fill-color:#30384c !important; }}
{_TILE} label:has(input:checked) {{ background:#20243a !important; border-color:#20243a !important; box-shadow:0 3px 8px rgba(25,35,70,.16) !important; }}
{_TILE} label:has(input:checked) p {{ color:#fff !important; -webkit-text-fill-color:#fff !important; }}
{_TILE} label:hover:not(:has(input:checked)) {{ background:rgba(232,237,247,.9) !important; }}
{_SYS} {{ width:100% !important; margin:4px auto 0 !important; }}
{_SYS} [data-testid="stHorizontalBlock"] {{ gap:.45rem !important; }}
{_SYS} button {{ min-height:44px !important; height:44px; padding:.2rem .1rem !important; border-radius:11px !important; }}
{_SYS} button p {{ font-size:.64rem !important; line-height:1.2 !important; }}
{_SYS} button p::first-line {{ font-size:.95rem !important; }}
{_SYS} button p, {_SYS} button p * {{ white-space:pre-wrap !important; overflow:visible !important; text-overflow:clip !important; }}

{_TILE} > *:nth-child(1) label, {_TILE} > *:nth-child(1) label:has(input:checked), {_TILE} > label:nth-child(1), {_TILE} > label:nth-child(1):has(input:checked),
{_TILE} > *:nth-child(2) label, {_TILE} > *:nth-child(2) label:has(input:checked), {_TILE} > label:nth-child(2), {_TILE} > label:nth-child(2):has(input:checked),
{_TILE} > *:nth-child(3) label, {_TILE} > *:nth-child(3) label:has(input:checked), {_TILE} > label:nth-child(3), {_TILE} > label:nth-child(3):has(input:checked),
{_TILE} > *:nth-child(4) label, {_TILE} > *:nth-child(4) label:has(input:checked), {_TILE} > label:nth-child(4), {_TILE} > label:nth-child(4):has(input:checked) {{ background-image:none !important; }}
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] label:hover {{ transform:none !important; background-image:none !important; }}
html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) [data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"] label {{ transition:none !important; }}
{_TILE} label::before {{ content:none !important; display:none !important; }}
{_TILE} label, {_TILE} label:hover, {_TILE} label:has(input:checked), {_TILE} label:has(input:checked):hover {{ background-image:none !important; }}
{_TILE} label {{ padding-left:12px !important; }}
html body [data-testid="stApp"] [data-testid="stSidebarContent"] {{ padding:.65rem .75rem .9rem !important; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head {{ gap:.55rem; margin:0 0 .2rem; padding:.15rem .2rem; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .logo {{ flex-basis:38px; height:38px; border-radius:11px; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .logo svg {{ width:23px; height:23px; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .t1 {{ font-size:1.1rem; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .t2 {{ font-size:.7rem; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .t3 {{ font-size:.52rem; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .sb-label {{ margin:9px 3px 3px; padding:0; font-size:.64rem; letter-spacing:.07em; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] [class*="st-key-imp_show_"] {{ padding:.45rem .5rem .15rem; border:1px solid rgba(255,255,255,.9); border-radius:13px; background:rgba(255,255,255,.32); }}
html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {{ padding:.35rem .45rem; gap:.2rem; border-radius:11px; min-height:54px; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] {{ gap:.15rem; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button {{ padding:.16rem .55rem; font-size:.7rem; }}
html body [data-testid="stApp"] [data-testid="stDateInput"] {{ margin-bottom:.15rem; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] [data-testid="stVerticalBlock"] {{ gap:.34rem !important; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .sb-foot {{ margin-top:.25rem; padding:.45rem; border-radius:12px; background:rgba(255,255,255,.42); }}
""" + "</style>"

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
[data-testid="stMain"] .sl-step { display:flex; align-items:center; gap:.8rem; padding-bottom:.7rem; margin-bottom:.9rem;
  border-bottom:4px solid transparent; border-image:linear-gradient(90deg,var(--c1),var(--c2)) 1; }
[data-testid="stMain"] .sl-num { flex:0 0 40px; height:40px; border-radius:50%; display:flex; align-items:center; justify-content:center;
  font-weight:800; color:#2c3654; border:4px solid var(--c2); border-left-color:var(--c1); border-bottom-color:var(--c1); }
[data-testid="stMain"] .sl-title { font-size:1.05rem; font-weight:800; color:#2c3654; line-height:1.3; }
[data-testid="stMain"] .sl-hint { font-size:.8rem; color:#8a93a8; }
[data-testid="stMain"] .sl-s1 { --c1:#149c9a; --c2:#27d3a2; }
[data-testid="stMain"] .sl-s2 { --c1:#4b4fa8; --c2:#b257d8; }
[data-testid="stMain"] .sl-s3 { --c1:#c2740c; --c2:#f5b93a; }
[data-testid="stMain"] .sl-s4 { --c1:#ef3f4f; --c2:#ff8a5c; }
[data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"] { border:1px solid #e3e7ef !important;
  border-radius:8px !important; background:#f5f7fb !important; }
[data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"]:focus-within { border-color:#19b9a0 !important; }
[data-testid="stMain"] [class*="st-key-sl_card"] textarea { background:transparent !important; color:#2c3654 !important;
  font-family:ui-monospace,Consolas,monospace; font-size:.85rem; }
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
[data-testid="stMain"] .st-key-sl_card_run { --edge:#c2413b; }
[data-testid="stMain"] .st-key-sl_card_delay { --edge:#a8620a; }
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


    left, right, third = st.columns(3, gap="medium")
    with left, st.container(border=True, key="sl_card_main"):
        _sl_step(1, "Data Service Level", "Vendor และ Item Name · มีหรือไม่มีหัวตารางก็ได้")
        main_text = st.text_area(
            "Vendor และ Item Name", key="service_level_pasted_main_data", height=200,
            placeholder="", label_visibility="collapsed",
        )
    with right, st.container(border=True, key="sl_card_reject"):
        _sl_step(2, "Data Reject", "Coppy file Reject ตั้งแต่ Item ถึง Reason Desc.")
        reject_text = st.text_area(
            "ข้อมูล Reject", key="service_level_pasted_reject_data", height=200,
            placeholder="",
            label_visibility="collapsed",
        )

    with third, st.container(border=True, key="sl_card_delay"):
        _sl_step(3, "PO เลื่อนส่ง", "หนึ่ง PO ต่อบรรทัด · ไม่มีให้เว้นว่าง")
        delayed_text = st.text_area(
            "PO เลื่อนส่ง", key="service_level_pasted_delayed_po", height=200,
            placeholder="", label_visibility="collapsed",
        )

    # ไฮไลท์ช่องที่วางข้อมูลแล้ว
    filled = [card for card, value in (("sl_card_main", main_text), ("sl_card_reject", reject_text),
                                       ("sl_card_delay", delayed_text)) if value.strip()]
    if filled:
        boxes = ",".join(f'html body [data-testid="stMain"] [class*="st-key-sl_card"].st-key-{c} [data-baseweb="textarea"]' for c in filled)
        areas = ",".join(f'html body [data-testid="stMain"] [class*="st-key-sl_card"].st-key-{c} textarea' for c in filled)
        st.markdown(
            f"<style>{boxes} {{ background:#fff3a3 !important; border:3px solid #f2b300 !important;"
            " box-shadow:0 0 0 4px rgba(255,204,0,.35), 0 0 18px rgba(255,190,0,.55) !important; }"
            f"{areas} {{ background:#fff3a3 !important; }}</style>",
            unsafe_allow_html=True,
        )

    with st.container(border=True, key="sl_card_run"):
        _sl_step(4, "ดาวน์โหลดผลลัพธ์", "Import RP42 จากแถบด้านซ้าย · ปุ่มจะแสดงเมื่อข้อมูลครบ")
        # Cross dock ที่มีเวลาใน RP42 (ไม่มี Reject) ใช้ "Supplier - มายื่นบิลแล้ว"
        _sl_render_download(main_text, reject_text, rp42_file, crossdock_wins=False, delayed_text=delayed_text)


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
    '''<style>
/* ชื่อปุ่มเมนูที่เลือกต้องเป็นสีเข้มบนการ์ดขาว (รวมหน้า Morning) */
html body:has(.morning-theme) [data-testid="stSidebar"] .st-key-nav_menu [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) p, html body:has(.morning-theme) [data-testid="stSidebar"] .st-key-nav_menu[data-testid] [role="radiogroup"][role] label:has(input:checked) p[class] { color:#17224d !important; -webkit-text-fill-color:#17224d !important; }
/* กันปุ่มเมนูทับหัวข้อ (หน้า Close JOB ระยะห่างแคบกว่าหน้าอื่น) */
html body [data-testid="stSidebar"] .st-key-nav_menu { margin-top:.5rem; }
.dcsb-head { display:flex; align-items:center; justify-content:center; gap:.7rem; padding:.8rem .5rem; margin-bottom:.9rem;
  border-radius:18px; background:#fff; border:2px solid #fff; box-shadow:0 6px 0 #9aa8c4, 0 12px 18px rgba(15,23,60,.3); }
.dcsb-head .logo { flex:0 0 46px; height:46px; border-radius:14px; display:flex; align-items:center; justify-content:center;
  background:linear-gradient(145deg,#20d6c7,#2f7cf6 55%,#8b35ee); box-shadow:0 4px 8px rgba(47,80,200,.35); }
.dcsb-head .logo svg { width:28px; height:28px; }
.dcsb-head .t1 { font-size:1.3rem; font-weight:800; line-height:1.1; letter-spacing:.06em; color:#17224d !important; -webkit-text-fill-color:#17224d !important; }
.dcsb-head .t2 { font-size:.8rem; font-weight:700; line-height:1.35; white-space:nowrap; color:#17224d !important; -webkit-text-fill-color:#17224d !important; }
.dcsb-head .t3 { font-size:.6rem; font-weight:800; letter-spacing:.18em; margin-top:.15rem; color:#8a93a8 !important; -webkit-text-fill-color:#8a93a8 !important; }
</style>''',
    unsafe_allow_html=True,
)
# แยกจาก <style> เพราะหน้า Close JOB ซ่อนทุกบล็อกที่มี <style>
st.sidebar.markdown(
    '<div class="dcsb-head"><div class="logo"><svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2.8 20 7v10l-8 4.2L4 17V7z"/><path d="M4 7l8 4.2L20 7"/><path d="M12 11.2v10"/><path d="M8 4.9 16 9.1" stroke-opacity=".6"/></svg></div><div>'
    '<div class="t1">DCSB</div><div class="t2">Distribution Center</div>'
    '<div class="t3">REPORT SYSTEM</div></div></div>',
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
st.markdown(SMALL_TILE_CSS, unsafe_allow_html=True)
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
if sheet_selection != NAV[3]:
    st.sidebar.markdown('<div class="sb-label">Import ไฟล์</div>', unsafe_allow_html=True)
    st.sidebar.caption("① เลือกวันที่รายงานให้ถูกก่อน ② แล้วจึง Import")
_page_uploads = {
    page: _render_upload_section(page, page == _page_id and sheet_selection in (NAV[0], NAV[1]))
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


# =========================================================================
# แดชบอร์ดการ์ดกระจก (หน้า Morning / Night) · วาดเป็น HTML ใน iframe แยกจากธีมเดิม
# =========================================================================
CARD_CSS = """
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@400;500;600;700&display=swap');
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:'IBM Plex Sans Thai',sans-serif;color:#111218;background:transparent;overflow:hidden}
#d{width:1600px;padding:12px;border-radius:22px;border:2px solid #fff;transform-origin:0 0;
 background:radial-gradient(900px 600px at 45% 8%,var(--glow),transparent 70%),linear-gradient(150deg,#e6eaf8,#f5f2f7 45%,#e4dcf0 85%,#e2eafb)}
#d.pm{background:radial-gradient(900px 600px at 45% 8%,var(--glow),transparent 70%),linear-gradient(150deg,#dde9f8,#eef4fb 45%,#d3e3f3 80%,#d9eef4)}
.ico{width:34px;height:34px;border-radius:50%;background:#fff;display:inline-flex;align-items:center;justify-content:center;flex:none;box-shadow:0 4px 12px rgba(40,45,90,.1);color:#111218}
.ttl{display:flex;align-items:center;gap:8px;font-size:19px;color:#3d4050;font-weight:600}
.head{display:flex;align-items:baseline;gap:10px;padding:0 0 10px}
.head h1{font-size:25px;line-height:1.15}.head span{font-size:14px;color:#6c6e7a}
.grid{display:grid;gap:10px;margin-bottom:10px}
.c{background:linear-gradient(145deg,rgba(255,255,255,.78),rgba(255,255,255,.48));border:1px solid rgba(255,255,255,.95);border-radius:14px;padding:9px;box-shadow:0 2px 4px rgba(35,42,74,.08),0 12px 24px rgba(40,45,90,.14),inset 0 1px 0 rgba(255,255,255,.98),inset 0 -2px 5px rgba(96,110,150,.08);min-width:0}
.top{display:flex;justify-content:space-between;align-items:center;gap:8px;font-size:16px;color:#555866}
.chip{border-radius:40px;padding:4px 11px;font-size:14px;font-weight:600;white-space:nowrap;background:#ecedf3;color:#222}
.g{background:#dcf2e4;color:#17663a}.r{background:#fbe0dc;color:#a52316}.w{background:#fff;color:#111}
.big{font-size:46px;font-weight:700;line-height:1.1}.num{font-size:44px;font-weight:700;line-height:1.1}
.unit{font-size:14px;color:#555866;margin-left:8px;font-weight:400}.mut{font-size:13px;color:#777a86}
h2{font-size:19px}
.spread{display:flex;justify-content:space-between;align-items:flex-end;gap:16px}
.hero{color:#fff;border:0}.hero .top,.hero .unit,.hero .mut{color:#fff}
.navy{background:linear-gradient(150deg,#343b4d,#4b5874)}.wine{background:linear-gradient(150deg,#7a4a55,#99636d)}
.two{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:10px 0}
.two div{background:rgba(255,255,255,.68);border:1px solid rgba(255,255,255,.9);border-radius:12px;padding:8px 10px;font-size:13px;line-height:1.2;min-width:0;overflow-wrap:anywhere;box-shadow:0 3px 8px rgba(35,45,75,.08),inset 0 1px 0 rgba(255,255,255,.9)}.two b{display:block;font-size:24px;line-height:1.08}
.two.light div{background:rgba(255,255,255,.75)}
.two.light .status-active { background:#e4efff; border-left:3px solid #3978c8; padding-left:7px; }
.two.light .status-waiting { background:#fff2d4; border-left:3px solid #d39a20; padding-left:7px; }
.two.light .status-missing-night { background:#ffe4e2; border-left:3px solid #d94b45; padding-left:7px; }
.two.light .status-missing-morning { background:#ffede6; border-left:3px solid #e77a50; padding-left:7px; }

.file{display:flex;align-items:center;gap:12px;border-radius:16px;padding:12px 16px;margin-top:10px;background:rgba(255,255,255,.65);font-size:16px}
.file.first{background:#111218;color:#fff}.file div{flex:1}.file small{display:block;font-size:13px;opacity:.65}
.bars{display:flex;align-items:flex-end;gap:7px;height:100%}
.col{flex:1;height:100%;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;gap:8px;min-width:0;font-size:12px;color:#666}
.col i{display:block;width:100%;max-width:34px;border-radius:8px 8px 4px 4px;background:linear-gradient(#98989e,#dddde3)}
.col:last-child i{background:#111218}.col:last-child{font-weight:700;color:#111}
.col em{font-style:normal;font-size:12px;white-space:nowrap}
.hero .col i{background:rgba(255,255,255,.34)}.hero .col:last-child i{background:#fff}.hero .col,.hero .col:last-child{color:#fff}
.track{height:8px;border-radius:9px;background:rgba(255,255,255,.85);overflow:hidden;flex:1;box-shadow:inset 0 0 0 1px #e3e3ea}
.track i{display:block;height:100%;border-radius:9px;background:linear-gradient(90deg,#111218,#666977)}
.row{margin-top:12px;font-size:14px;font-weight:600}.row .spread{margin-bottom:6px}
.line{display:flex;align-items:center;gap:8px;font-size:13px;font-weight:400;color:#777a86}
.tile{background:rgba(255,255,255,.82);border:1px solid rgba(255,255,255,.95);border-radius:14px;padding:11px 12px;margin-top:10px;box-shadow:0 4px 10px rgba(35,45,75,.08),inset 0 1px 0 rgba(255,255,255,.98)}
.stats{display:flex;margin:10px 0}.stats div{flex:1;border-left:1px solid #ddd;padding-left:9px;font-size:13px;color:#777a86}
.stats b{display:block;font-size:22px;color:#111218}
.tabs{display:flex;background:#fff;border-radius:40px;padding:5px}
.tabs button{border:0;background:none;font:600 13px 'IBM Plex Sans Thai',sans-serif;padding:6px 10px;border-radius:30px;cursor:pointer}
.tabs button.on{background:#111218;color:#fff}
.mini{width:90px;flex:none}.mini .bars{gap:4px}.mini i{border-radius:4px!important}
.empty{display:flex;align-items:center;justify-content:center;height:100%;font-size:14px;color:#888}
svg{display:block;overflow:visible}.lollipop{height:100px}
.head-meta { display:flex; align-items:baseline; gap:12px; flex-wrap:wrap; }
.head .head-date { color:#111218 !important; font-size:24px !important; font-weight:700; letter-spacing:.01em; }
.head .head-period { color:#6c6e7a !important; font-size:14px !important; font-weight:400; }
.am .head .head-date { font-size:23px !important; }
@media(max-width:800px){#d{width:760px}.grid{grid-template-columns:1fr!important}.grid>*{grid-column:auto!important;grid-row:auto!important}.head{flex-wrap:wrap}}
/* Morning dashboard: reduce the cards further. Keep the daily Complete chart compact and left aligned on both pages. */
.am .head { padding-bottom:8px; }
.am .head h1 { font-size:23px; }
.am .grid { gap:8px; margin-bottom:8px; }
.am .c { padding:8px; border-radius:12px; }
.am .big { font-size:38px !important; }
.am .unit { font-size:13px; }
.am .two { gap:6px; margin:7px 0; }
.am .two div { border-radius:10px; padding:6px 8px; font-size:12px; }
.am .two b { font-size:19px; }
.am .row { margin-top:8px; font-size:13px; }
.am .line { gap:6px; font-size:12px; }
.am .stats { margin:7px 0; }
.am .stats div { padding-left:6px; font-size:12px; }
.am .stats b { font-size:18px; }
.am .col { gap:3px; font-size:11px; }
.am .col em { font-size:10px; }
.am .tabs button { font-size:12px; padding:4px 8px; }
.daily-card { width:100%; max-width:520px; justify-self:start; text-align:left; }
.daily-card .stats { justify-content:flex-start; }
.am .daily-card { padding:12px; border-radius:16px; }
.am .daily-card .stats { margin:10px 0; }
.am .daily-card .stats div { padding-left:9px; font-size:13px; }
.am .daily-card .stats b { font-size:22px; }
.am .daily-card .col { gap:7px; font-size:12px; }
.am .daily-card .col em { font-size:12px; }
.am .daily-card .tabs button { font-size:13px; padding:6px 10px; }

"""

CARD_JS = """
function fit(){var d=document.getElementById('d'),w=document.documentElement.clientWidth,s=Math.min(1,w/(w<=800?760:1600));if(!w)return;
d.style.transform='scale('+s+')';var h=Math.ceil(d.offsetHeight*s)+4;
try{var f=window.frameElement;f.style.height=h+'px';f.height=h}catch(e){}}
function tab(b,id){var c=b.closest('.c');c.querySelectorAll('.tabs button').forEach(function(x){x.classList.toggle('on',x===b)});
c.querySelectorAll('[data-view]').forEach(function(x){x.style.display=x.dataset.view===id?'block':'none'});fit()}
window.addEventListener('resize',fit);window.addEventListener('load',fit);fit();
if(document.fonts)document.fonts.ready.then(fit);
"""


def _n(value):
    return _format_quantity(value or 0)


def _ratio(value, base):
    return (value / base * 100) if base else 0


def _day_record(page, day):
    """ยอดที่บันทึกไว้ของวันนั้น · ไม่มีข้อมูล (หรือเป็นศูนย์ทั้งหมด) คืน None"""
    record = _get_report_record(day.strftime("%Y-%m-%d"), page=page)
    fields = MORNING_DEFAULTS if page == "morning" else REPORT_DEFAULTS
    if not record or not any(record.get(f) for f in fields):
        return None
    return record


def _series(page, end, values_of, days=12):
    out = []
    for back in range(days - 1, -1, -1):
        day = end - timedelta(days=back)
        record = _day_record(page, day)
        out.append((day, None if record is None else values_of(record)))
    return out


def _delta_chip(series, css="g", neutral=False):
    """ปิดป้ายเปอร์เซ็นต์เปรียบเทียบเมื่อวานบนหัวการ์ด"""
    return ""


def _bars(series, height, labels=True, numbers=False):
    top = max([v for _, v in series if v] or [1])
    cols = []
    for day, value in series:
        h = 0 if not value else max(3, value / top * (78 if numbers else 88))
        number = f"<em>{_n(value)}</em>" if numbers and value is not None else ""
        label = f"<span>{day:%d/%m}</span>" if labels else ""
        cols.append(f'<div class="col" title="{day:%d/%m/%Y}: {"ไม่มีข้อมูล" if value is None else _n(value)}">'
                    f'{number}<i style="height:{h:.1f}%"></i>{label}</div>')
    return f'<div style="height:{height}px"><div class="bars">{"".join(cols)}</div></div>'


def _spark(series, width=300, height=90):
    values = [v for _, v in series if v is not None]
    if not values:
        return ""
    low, high = min(values), max(values)
    points = [
        (i * width / max(1, len(values) - 1),
         height - 8 - ((v - low) / (high - low) if high > low else 0) * (height - 16))
        for i, v in enumerate(values)
    ]
    path = " ".join(f"{x:.0f},{y:.0f}" for x, y in points)
    x, y = points[-1]
    return (f'<svg width="{width}" height="{height}"><polyline points="{path}" fill="none" stroke="#777a86" '
            f'stroke-width="4"/><circle cx="{x:.0f}" cy="{y:.0f}" r="8" fill="#111218"/></svg>')


def _daily_card(page, end, values_of, span):
    """การ์ด Complete รายวัน: สลับ 12 วันล่าสุด / รอบ 10 วันปัจจุบัน"""
    twelve = _series(page, end, values_of)
    offset = timedelta(days=1 if page == "morning" else 0)
    first = date.fromisoformat(_period(_job_date(page, end.strftime("%Y-%m-%d")))[0]) + offset
    cycle = _series(page, end, values_of, (end - first).days + 1)

    def view(key, series, shown):
        known = [(d, v) for d, v in series if v is not None]
        if known:
            total = sum(v for _, v in known)
            peak_day, peak = max(known, key=lambda x: x[1])
            body = (f'<div class="stats"><div>สะสม {len(known)} วันที่มีข้อมูล<b>{_n(total)}</b></div>'
                    f'<div>เฉลี่ยต่อวัน<b>{_n(round(total / len(known)))}</b></div>'
                    f'<div>สูงสุด<b>{peak_day:%d/%m} · {_n(peak)}</b></div></div>'
                    + _bars(series, 80, numbers=True))
        else:
            body = '<div style="height:120px"><div class="empty">ยังไม่มีข้อมูลที่บันทึกไว้</div></div>'
        return f'<div data-view="{key}" style="display:{"block" if shown else "none"}">{body}</div>'

    return (f'<div class="c daily-card" style="grid-column:span {span}"><div class="spread" style="align-items:center">'
            '<div><h2>Complete รายวัน</h2><div class="mut">วันที่ไม่มีข้อมูลจะเว้นว่าง</div></div>'
            '<div class="tabs"><button class="on" onclick="tab(this,\'d12\')">12 วัน</button>'
            '<button onclick="tab(this,\'d10\')">รอบ 10 วัน</button></div></div>'
            + view("d12", twelve, True) + view("d10", cycle, False) + '</div>')


_ICONS = {
    "in": '<path d="M12 3 20 7v10l-8 4-8-4V7z"/><path d="M4 7l8 4 8-4M12 11v10"/>',
    "warn": '<path d="M12 4 21 20H3z"/><path d="M12 10v4M12 17h.01"/>',
    "check": '<circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/>',
}


def _icon(name):
    return ('<span class="ico"><svg width="34" height="34" viewBox="0 0 24 24" fill="none" stroke="currentColor" '
            f'stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">{_ICONS[name]}</svg></span>')


def _lollipop(series, width=820, height=160, color=None):
    """กราฟเส้นจุดรายวัน: ป้ายดำคือวันที่เลือก ป้ายขาวคือค่าต่ำสุด"""
    known = [(i, v) for i, (_, v) in enumerate(series) if v is not None]
    step = (width - 40) / (len(series) - 1)
    base = height - 34
    parts = [f'<text x="{20 + i * step:.0f}" y="{height}" text-anchor="middle" font-size="16" fill="#777a86">{d:%d/%m}</text>'
             for i, (d, _) in enumerate(series)]
    if known:
        low = min(v for _, v in known)
        high = max(v for _, v in known)
        low_index = min(known, key=lambda x: x[1])[0]
        for i, v in known:
            x = 20 + i * step
            y = base - 60 - ((v - low) / (high - low) if high > low else 0.5) * 60
            last = i == len(series) - 1
            line_color = color or "#c9c9d2"
            point_color = color or "#111218"
            parts.append(f'<line x1="{x:.0f}" y1="{y:.0f}" x2="{x:.0f}" y2="{base}" stroke="{line_color}" stroke-opacity="{0.3 if color else 1}" stroke-width="2"/>'
                         f'<circle cx="{x:.0f}" cy="{y:.0f}" r="{8 if last else 5}" fill="{point_color}" stroke="#fff" stroke-width="{4 if last else 0}"/>')
            if last or (i == low_index and high > low):
                label = f"{_n(v)}{' วันที่เลือก' if last else ' ต่ำสุด'}"
                cx = min(max(x, 100), width - 100)
                parts.append(f'<rect x="{cx - 75:.0f}" y="{y - 44:.0f}" width="150" height="30" rx="15" fill="{(color or "#111218") if last else "#fff"}"/>'
                             f'<text x="{cx:.0f}" y="{y - 24:.0f}" text-anchor="middle" font-size="16" font-weight="600" fill="{"#fff" if last else (color or "#111218")}">{label}</text>')
    return f'<svg class="lollipop" viewBox="0 0 {width} {height}" width="100%">{"".join(parts)}</svg>'


def _main_card(icon, title, value, note, pairs, series, chip, chart_color=None):
    status_classes = {
        "กำลังลงสินค้า": "status-active",
        "InTransit Check-in แล้ว": "status-waiting",
        "Supplier กะดึก": "status-missing-night",
        "Supplier กะเช้า": "status-missing-morning",
    }
    boxes = "".join(
        f'<div class="{status_classes.get(label, "")}">{label}<b>{number if isinstance(number, str) else _n(number)}</b></div>'
        for label, number in pairs
    )
    return ('<div class="c" style="display:flex;flex-direction:column">'
            f'<div class="top"><div class="ttl">{_icon(icon)}{title}</div>{chip}</div>'
            f'<div><span class="big" style="font-size:48px">{_n(value)}</span><span class="unit">Pallets</span></div>'
            f'<div class="mut">{note}</div><div class="two light">{boxes}</div>'
            f'<div style="margin-top:auto">{_lollipop(series, color=chart_color)}</div></div>')


def _progress(label, value, share, sub=""):
    return (f'<div class="row"><div class="spread"><div>{label}<div class="mut">{sub}</div></div><b>{_n(value)}</b></div>'
            f'<div class="line"><div class="track"><i style="width:{min(share, 100):.1f}%"></i></div>'
            f'<span>{share:.0f}%</span></div></div>')


def _show_cards(greeting, window, body, glow):
    st.markdown(
        "<style>html body div[data-testid='stApp']{background:" + ("#fbf5f3" if "Window Time" in window else "#e8f1fb") + " !important}"
        "html body [data-testid='stMainBlockContainer']{max-width:100% !important}"
        "html body [data-testid='stElementContainer']:has(> iframe){height:auto !important;flex:0 0 auto !important}</style>",
        unsafe_allow_html=True,
    )
    components.html(
        f'<!DOCTYPE html><html><head><meta charset="utf-8"><style>{CARD_CSS}</style></head><body>'
        f'<div id="d" class="{"am" if "Window Time" in window else "pm"}" style="--glow:{glow}"><div class="head"><h1>{greeting}</h1>{window}</div>{body}</div>'
        f'<script>{CARD_JS}</script></body></html>',
        height=760,
        scrolling=False,
    )


def _render_morning_cards(day, v, files):
    complete = v["complete_night"] + v["complete_morning"] + v["extra_work"]
    missing = v["sup_night_missing"] + v["sup_morning_missing"]
    remaining = v["recv_start"] + v["in_transit"] + missing

    def done(r):
        return sum(r.get(f, 0) for f in ("complete_night", "complete_morning", "extra_work"))

    def received_of(r):
        return r.get("night_received", 0) + r.get("morning_received", 0)

    def remaining_of(r):
        return sum(r.get(f, 0) for f in ("recv_start", "in_transit", "sup_night_missing", "sup_morning_missing"))

    trend = _series("morning", day, done)
    received = v["night_received"] + v["morning_received"]
    got_series = _series("morning", day, received_of)
    left_series = _series("morning", day, remaining_of)

    top = (
        _main_card("in", "ยอดรับ", received,
                   f'ประมาณการรับ {_n(v["inv_all"])} Pallets · ตามไฟล์ RP01',
                   [("กะดึก 17.00-05.00", v["night_received"]), ("กะเช้า 05.00-17.00", v["morning_received"])],
                   got_series, _delta_chip(got_series))
        + _main_card("warn", "ยังไม่ได้รับ", remaining,
                     f'Supplier ค้างรับ {_n(missing)} Pallets · {_ratio(missing, v["inv_all"]):.2f}% ของประมาณการ',
                     [("กำลังลงสินค้า", v["recv_start"]), ("InTransit Check-in แล้ว", v["in_transit"]),
                      ("Supplier กะดึก", v["sup_night_missing"]), ("Supplier กะเช้า", v["sup_morning_missing"])],
                     left_series, _delta_chip(left_series, "r", True), chart_color="#d94b45")
    )
    share = _ratio(complete, v["inv_all"])
    complete_card = (
        f'<div class="c"><div class="top"><span>งาน Complete รวม</span>{_delta_chip(trend)}</div>'
        f'<div><span class="big">{_n(complete)}</span><span class="unit">Pallets</span></div>'
        f'<div class="line"><div class="track"><i style="width:{min(share, 100):.1f}%"></i></div>'
        f'<span>{share:.2f}% ของประมาณการ</span></div>'
        + _progress("กะดึก", v["complete_night"], _ratio(v["complete_night"], complete), "17.00-05.00")
        + _progress("กะเช้า", v["complete_morning"], _ratio(v["complete_morning"], complete), "05.00-17.00")
        + _progress("นอกรอบ (RP03)", v["extra_work"], _ratio(v["extra_work"], complete), "Schedule Date อื่น")
        + '</div>'
    )
    body = (
        f'<div class="grid" style="grid-template-columns:repeat(2,minmax(0,1fr))">{top}</div>'
        f'<div class="grid" style="grid-template-columns:minmax(0,1fr) minmax(0,2fr)">{_daily_card("morning", day, done, 1)}'
        f'{complete_card}</div>'
    )
    _show_cards("สถานการณ์งานรับกะเช้า", f'<div class="head-meta"><span class="head-date">ประจำวันที่ {day:%d/%m/%Y}</span><span class="head-period">Window Time 00.00-23.59 น.</span></div>', body, "#f7d9c4")


def _render_night_cards(day, v, files):
    total, inv = v["hist_total_recv"], v["hist_inv"]
    not_received = v["hist_not_po"] + v["hist_not_billed"]
    extra = v["hist_extra"]
    regular = max(0, v["hist_complete"] - extra)
    complete = regular + extra

    received = _series("history", day, lambda r: r.get("hist_total_recv", 0))
    missed = _series("history", day, lambda r: r.get("hist_not_po", 0) + r.get("hist_not_billed", 0))
    delayed = _series("history", day, lambda r: r.get("hist_delayed", 0))

    def done(r):
        return max(r.get("hist_complete", 0), r.get("hist_extra", 0) or 0)

    top = (
        _main_card("in", "ยอดรับทั้งหมด", total, "ตามไฟล์ RP01",
                   [("ประมาณการรับ (Inventory)", inv), ("รับได้ต่อประมาณการ", f"{_ratio(total, inv):.2f}%")],
                   received, _delta_chip(received))
        + _main_card("warn", "ยอดไม่ได้รับ", not_received, f"{_ratio(not_received, total):.2f}% ของยอดรับ",
                     [("ยังไม่ยื่นบิล", v["hist_not_billed"]), ("Reject / ส่งไม่ครบ PO", v["hist_not_po"])],
                     missed, _delta_chip(missed, "r", True), chart_color="#d94b45")
    )
    source = (
        '<div class="c"><h2>ที่มายอด Complete</h2>'
        + _progress("Complete ปกติ", regular, _ratio(regular, complete), "หักงานนอกรอบแล้ว")
        + _progress("นอกรอบ", extra, _ratio(extra, complete), "ส่วนย่อยของ RP03")
        + f'<div class="tile" style="margin-top:16px"><div class="spread" style="font-size:18px;margin-bottom:8px">'
          f'<b>Complete เทียบงานรับ</b><b>{_ratio(complete, total):.2f}%</b></div><div class="line"><div class="track">'
          f'<i style="width:{min(_ratio(complete, total), 100):.1f}%"></i></div></div></div></div>'
    )
    billed, rejected = v["hist_not_billed"], v["hist_not_po"]
    share = _ratio(billed, not_received)
    ring = ('<circle cx="150" cy="150" r="115" fill="none" stroke="#dfe1ea" stroke-width="44"/>' if not not_received else
            '<circle cx="150" cy="150" r="115" fill="none" stroke="#e5a832" stroke-width="44"/>'
            '<circle cx="150" cy="150" r="115" fill="none" stroke="#d94b45" stroke-width="44" pathLength="100" '
            f'stroke-dasharray="{share:.2f} 100" transform="rotate(-90 150 150)"/>')

    def legend(color, label, value):
        return (f'<div class="spread" style="align-items:center;margin-top:6px;font-size:14px"><span>'
                f'<i style="display:inline-block;width:12px;height:12px;border-radius:50%;background:{color};margin-right:8px"></i>{label}</span>'
                f'<b>{_n(value)} · {_ratio(value, not_received):.0f}%</b></div>')

    later = (
        '<div class="c"><h2>สัดส่วนยอดไม่ได้รับ</h2>'
        f'<svg viewBox="0 0 300 300" width="155" height="155" style="margin:12px auto 4px">{ring}'
        f'<text x="150" y="160" text-anchor="middle" font-size="40" font-weight="700" fill="#111218">{_n(not_received)}</text>'
        '<text x="150" y="196" text-anchor="middle" font-size="15" fill="#777a86">Pallets</text></svg>'
        + legend("#d94b45", "ยังไม่ยื่นบิล", billed) + legend("#e5a832", "Reject / ไม่ครบ PO", rejected)
        + f'<div class="tile spread" style="align-items:center;font-size:14px;border-left:3px solid #3978c8"><span><i style="display:inline-block;width:9px;height:9px;border-radius:50%;background:#3978c8;margin-right:7px"></i>เลื่อนส่ง (แยกยอด)</span><b>{_n(v["hist_delayed"])}</b></div></div>'
    )
    body = (
        f'<div class="grid" style="grid-template-columns:repeat(2,minmax(0,1fr))">{top}</div>'
        f'<div class="grid" style="grid-template-columns:1fr 1fr 1fr">{_daily_card("history", day, done, 1)}'
        f'{source}{later}</div>'
    )
    _show_cards("สถานการณ์งานรับกะดึก", f'<div class="head-meta"><span class="head-date">ประจำวันที่ {day:%d/%m/%Y}</span><span class="head-period">งานรับและงานค้างส่ง 00.00-22.00 น.</span></div>', body, "#c3dcfb")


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
    if sheet_selection == NAV[2]:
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

    _render_morning_cards(
        morning_date, {f: st.session_state.get(f, 0) for f in MORNING_DEFAULTS}, _active_uploads
    )

    report_values = [
        ("group", "ภาพรวมยอดประมาณการและงานรับ"),
        ("ยอดงานประมาณการรับทั้งหมด", f"{inv_all:,}", False),
        ("ยอดงานรับกะดึก (17.00-05.00)", f"{night_received:,}", False),
        ("ยอดงานรับกะเช้า (05.00-17.00)", f"{morning_received:,}", False),
        ("group", "งาน Complete"),
        ("ยอดงาน Complete รับกะดึก (17.00-05.00)", f"{complete_night:,}", False),
        ("ยอดงาน Complete รับกะเช้า (05.00-17.00)", f"{complete_morning:,}", False),
        ("งาน Complete นอกรอบ (RP03)", f"{extra_work:,}", False),
        ("(%) สรุปยอดงานรับกะดึก", f"{pct_night_received:.2f}%", False),
        ("group", "งานรับคงเหลือ"),
        ("สรุปงานรับคงเหลือทั้งหมด\n(Pallets)", f"{total_remaining:,}", False),
        ("งานรับคงเหลือทั้งหมด\nกำลังลงสินค้า (Receiving Start)", f"{recv_start:,}", False),
        ("งานรับคงเหลือทั้งหมด\nInTransit ที่ Check-in แล้ว", f"{in_transit:,}", False),
        ("งานรับคงเหลือทั้งหมด\nSupplier ที่ยังไม่มาส่งกะดึก (17.00-05.00)", f"{sup_night_missing:,}", False),
        ("งานรับคงเหลือทั้งหมด\nSupplier ที่ยังไม่มาส่งกะเช้า (05.00-17.00)", f"{sup_morning_missing:,}", False),
        ("(%) Supplier ค้างรับรวม", f"{pct_remaining:.2f}%", True),
    ]
    with st.expander("📄 ตารางสรุปรายงาน", expanded=False):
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

        _render_night_cards(
            hist_date,
            {f: st.session_state.get(f, 0) or 0 for f in REPORT_DEFAULTS},
            _active_uploads,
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
        with st.expander("📄 ตารางสรุปรายงาน", expanded=False):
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

# ธีมกระจกใส พื้นหลังทะเล หน้า Service Level (วางท้ายไฟล์เพื่อให้ทับสไตล์เดิม)
GLASS_THEME_CSS = """
@import url('https://fonts.googleapis.com/css2?family=Fraunces:wght@600&family=IBM+Plex+Sans+Thai:wght@500;700&family=Manrope:wght@500;700;800&display=swap');
html body div[data-testid="stApp"][data-testid][data-testid] { background:url(data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAxNjAwIDEwMDAiIHByZXNlcnZlQXNwZWN0UmF0aW89InhNaWRZTWlkIHNsaWNlIj48ZGVmcz48bGluZWFyR3JhZGllbnQgaWQ9InMiIHgxPSIwIiB5MT0iMCIgeDI9IjAiIHkyPSIxIj48c3RvcCBvZmZzZXQ9IjAiIHN0b3AtY29sb3I9IiNiZmU2ZmIiLz48c3RvcCBvZmZzZXQ9Ii41IiBzdG9wLWNvbG9yPSIjZTlmOGZmIi8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjZDVmMWYzIi8+PC9saW5lYXJHcmFkaWVudD48L2RlZnM+PHJlY3Qgd2lkdGg9IjE2MDAiIGhlaWdodD0iMTAwMCIgZmlsbD0idXJsKCNzKSIvPjxjaXJjbGUgY3g9IjEyMjAiIGN5PSIyMzAiIHI9IjEzMCIgZmlsbD0iI2ZmZjNjNCIgb3BhY2l0eT0iLjk1Ii8+PHBhdGggZD0iTTAgNTIwUTIwMCA0NjAgNDAwIDUyMFQ4MDAgNTIwVDEyMDAgNTIwVDE2MDAgNTIwVjEwMDBIMHoiIGZpbGw9IiNhOGUwZWEiIG9wYWNpdHk9Ii44Ii8+PHBhdGggZD0iTTAgNjQwUTIwMCA1ODAgNDAwIDY0MFQ4MDAgNjQwVDEyMDAgNjQwVDE2MDAgNjQwVjEwMDBIMHoiIGZpbGw9IiM2ZmMzZGQiIG9wYWNpdHk9Ii44Ii8+PHBhdGggZD0iTTAgNzcwUTIwMCA3MTAgNDAwIDc3MFQ4MDAgNzcwVDEyMDAgNzcwVDE2MDAgNzcwVjEwMDBIMHoiIGZpbGw9IiM0YTlmZDAiIG9wYWNpdHk9Ii44Ii8+PHBhdGggZD0iTTAgOTAwUTIwMCA4NDAgNDAwIDkwMFQ4MDAgOTAwVDEyMDAgOTAwVDE2MDAgOTAwVjEwMDBIMHoiIGZpbGw9IiNmN2UzYmQiIG9wYWNpdHk9Ii44Ii8+PC9zdmc+) center top/cover fixed !important; }
html body [data-testid="stAppViewContainer"][data-testid][data-testid], html body [data-testid="stMain"][data-testid][data-testid], html body [data-testid="stMainBlockContainer"][data-testid], html body [data-testid="stHeader"] { background:transparent !important; }
html body [data-testid="stMain"] p, html body [data-testid="stMain"] button, html body [data-testid="stMain"] textarea { font-family:'Manrope','IBM Plex Sans Thai',sans-serif; }
html body [data-testid="stMain"] .sl-hero, html body [data-testid="stMain"] [class*="st-key-sl_card"] { background:linear-gradient(140deg,rgba(255,255,255,.72),rgba(255,255,255,.34) 55%,rgba(255,255,255,.5)) !important; border:1.5px solid rgba(255,255,255,.95) !important; border-radius:24px !important; box-shadow:0 2px 0 rgba(255,255,255,.9) inset, 0 -3px 8px rgba(120,140,210,.2) inset, 0 8px 0 -3px rgba(255,255,255,.45), 0 24px 40px -8px rgba(40,80,130,.34) !important; }
html body [data-testid="stMain"] .sl-title, html body [data-testid="stMain"] .sl-hero h1, html body [data-testid="stMain"] h1, html body [data-testid="stMain"] h2, html body [data-testid="stMain"] h3 { font-family:'Fraunces','IBM Plex Sans Thai',serif !important; color:#1d2552 !important; -webkit-text-fill-color:#1d2552 !important; text-shadow:none !important; }
html body [data-testid="stMain"] .sl-hint { color:#46527a !important; }
html body [data-testid="stMain"] .sl-num { font-size:0 !important; border-radius:14px !important; border:1.5px solid #fff !important; text-shadow:none !important; background-color:rgba(255,255,255,.8) !important; background-repeat:no-repeat !important; background-position:center !important; background-size:auto 24px !important; box-shadow:0 5px 0 rgba(255,255,255,.55), 0 9px 16px rgba(40,70,130,.28) !important; }
html body [data-testid="stMain"] .sl-s1 .sl-num { background-image:url(data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAxMiAyOCIgZmlsbD0iIzFkMjU1MiI+PGNpcmNsZSBjeD0iNiIgY3k9IjIiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIyIiBjeT0iNiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjYiIGN5PSI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iNiIgY3k9IjEwIiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iNiIgY3k9IjE0IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iNiIgY3k9IjE4IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iNiIgY3k9IjIyIiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMiIgY3k9IjI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iNiIgY3k9IjI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTAiIGN5PSIyNiIgcj0iMS43NSIvPjwvc3ZnPg==) !important; }
html body [data-testid="stMain"] .sl-s2 .sl-num { background-image:url(data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyMCAyOCIgZmlsbD0iIzFkMjU1MiI+PGNpcmNsZSBjeD0iNiIgY3k9IjIiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxMCIgY3k9IjIiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxNCIgY3k9IjIiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIyIiBjeT0iNiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE4IiBjeT0iNiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE4IiBjeT0iMTAiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxNCIgY3k9IjE0IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTAiIGN5PSIxOCIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjYiIGN5PSIyMiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjIiIGN5PSIyNiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjYiIGN5PSIyNiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjEwIiBjeT0iMjYiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxNCIgY3k9IjI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTgiIGN5PSIyNiIgcj0iMS43NSIvPjwvc3ZnPg==) !important; }
html body [data-testid="stMain"] .sl-s3 .sl-num { background-image:url(data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyMCAyOCIgZmlsbD0iIzFkMjU1MiI+PGNpcmNsZSBjeD0iMiIgY3k9IjIiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSI2IiBjeT0iMiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjEwIiBjeT0iMiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE0IiBjeT0iMiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE4IiBjeT0iNiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE4IiBjeT0iMTAiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSI2IiBjeT0iMTQiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxMCIgY3k9IjE0IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTQiIGN5PSIxNCIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE4IiBjeT0iMTgiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxOCIgY3k9IjIyIiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMiIgY3k9IjI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iNiIgY3k9IjI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTAiIGN5PSIyNiIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE0IiBjeT0iMjYiIHI9IjEuNzUiLz48L3N2Zz4=) !important; }
html body [data-testid="stMain"] .sl-s4 .sl-num { background-image:url(data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCAyMCAyOCIgZmlsbD0iIzFkMjU1MiI+PGNpcmNsZSBjeD0iMTQiIGN5PSIyIiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTAiIGN5PSI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTQiIGN5PSI2IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iNiIgY3k9IjEwIiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTQiIGN5PSIxMCIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjIiIGN5PSIxNCIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE0IiBjeT0iMTQiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIyIiBjeT0iMTgiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSI2IiBjeT0iMTgiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxMCIgY3k9IjE4IiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTQiIGN5PSIxOCIgcj0iMS43NSIvPjxjaXJjbGUgY3g9IjE4IiBjeT0iMTgiIHI9IjEuNzUiLz48Y2lyY2xlIGN4PSIxNCIgY3k9IjIyIiByPSIxLjc1Ii8+PGNpcmNsZSBjeD0iMTQiIGN5PSIyNiIgcj0iMS43NSIvPjwvc3ZnPg==) !important; }
html body [data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"] { background:rgba(255,255,255,.55) !important; border:1.5px solid #fff !important; border-radius:18px !important; box-shadow:inset 0 4px 12px rgba(60,75,130,.14), 0 1px 0 #fff !important; }
html body [data-testid="stMain"] [class*="st-key-sl_card"] textarea { background:transparent !important; }
"""
if sheet_selection == NAV[3]:  # ธีมกระจกใสเฉพาะหน้า Service Level
    st.markdown(f"<style>{GLASS_THEME_CSS}</style>", unsafe_allow_html=True)

_apply_glass_theme()

IMPORT_FIELD_CSS = """<style>
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stWidgetLabel"] p,
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] > label p,
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] label p {
    color:#111218 !important;
    -webkit-text-fill-color:#111218 !important;
    font-size:.82rem !important;
    font-weight:700 !important;
    line-height:1.25 !important;
}
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] {
    border:1.5px solid #667085 !important;
    border-radius:14px !important;
    background:rgba(255,255,255,.96) !important;
    box-shadow:0 2px 7px rgba(28,38,62,.10), inset 0 1px 0 rgba(255,255,255,.98) !important;
}
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzoneInstructions"],
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzoneInstructions"] span,
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] small {
    color:#303744 !important;
    -webkit-text-fill-color:#303744 !important;
}
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] button {
    border:1px solid #667085 !important;
    background:#fff !important;
    color:#111218 !important;
    box-shadow:0 1px 3px rgba(28,38,62,.12) !important;
}
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] button * {
    color:#111218 !important;
    -webkit-text-fill-color:#111218 !important;
}
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] {
    border:1.5px solid #667085 !important;
    border-radius:11px !important;
    background:#fff !important;
    box-shadow:0 2px 7px rgba(28,38,62,.08) !important;
}
</style>"""
st.markdown(IMPORT_FIELD_CSS, unsafe_allow_html=True)
