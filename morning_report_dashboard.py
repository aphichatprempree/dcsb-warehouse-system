import base64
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
from PIL import Image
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
        rp01_file = files["rp01_1610"]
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


def _paste_table(text):
    """แปลงข้อความที่ copy จาก Excel เป็นตาราง · รองรับเซลล์หลายบรรทัด และช่องว่างเกินหน้า/หลัง"""
    text = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    # Excel ครอบ "..." ให้เซลล์ที่ขึ้นบรรทัดใหม่ข้างใน ต้องรวมกลับเป็นบรรทัดเดียว
    text = re.sub(r'(?<![^\t\n])"([^"\t]*\n[^"\t]*)"(?=\t|\n|$)', lambda m: m.group(1).replace("\n", " "), text)
    table = [[cell.strip() for cell in line.split("\t")] for line in text.split("\n") if line.strip()]
    if not table:
        return []
    width = max(len(row) for row in table)
    table = [row + [""] * (width - len(row)) for row in table]
    used = [i for i in range(width) if any(row[i] for row in table)]
    return [row[used[0]:used[-1] + 1] for row in table] if used else []


def _parse_reject_input(text):
    """คืน (รายการ Item, [(P/O, Item, สาเหตุ)])

    รับข้อมูลที่ copy จาก Excel ตั้งแต่คอลัมน์ P/O ถึง Reason Desc. (มีหรือไม่มีหัวตารางก็ได้)
    หรือรหัส Item อย่างเดียว (คำนวณพาเลทได้ แต่ไม่มีสาเหตุ)
    """
    text = str(text or "")
    if "\t" not in text:
        return _po_values(text), []
    table = _paste_table(text)
    for index, row in enumerate(table[:10]):
        labels = [_clean_header(cell).rstrip(". ") for cell in row]
        item_col = next((i for name in ("item", "item code") for i, x in enumerate(labels) if x == name), None)
        if item_col is None:
            continue
        po_col = next((i for i, x in enumerate(labels) if x in ("p/o", "po", "p/o no", "po no", "purchase order")), None)
        reason_col = next((i for i, x in enumerate(labels) if x.startswith("reason")), None)
        cell = lambda r, i: r[i] if i is not None and i < len(r) else ""
        items, rows = [], []
        for r in table[index + 1:]:
            item = _norm_key(cell(r, item_col)).casefold()
            if not item:
                continue
            items.append(item)
            rows.append((_norm_key(cell(r, po_col)).casefold(), item, cell(r, reason_col)))
        return list(dict.fromkeys(items)), rows
    # ไม่มีหัวตาราง: คอลัมน์แรกคือ P/O, คอลัมน์ที่สองคือ Item, คอลัมน์สุดท้ายคือสาเหตุ
    width = max(len(row) for row in table)
    if width < 3:
        raise ValueError("กรุณา copy ตั้งแต่คอลัมน์ P/O ถึง Reason Desc.")
    rows = [
        # ครบ 8 คอลัมน์: สาเหตุคือช่องที่ 8 (Reason Desc.) แม้ลากเกินไปทางขวา
        (_norm_key(row[0]).casefold(), _norm_key(row[1]).casefold(), row[7] if width >= 8 else row[-1])
        for row in table if len(row) > 1 and _is_po_item(row[0], row[1])
    ]
    return list(dict.fromkeys(item for _, item, _ in rows)), rows


def _is_po_item(po, item):
    return bool(re.fullmatch(r"\d{10}(\.0)?", po) and re.fullmatch(r"\d{4,10}(\.0)?", item))


def _reject_paste_check(text):
    """ตรวจข้อมูล Reject ที่วาง · คืน (ปัญหา, แถวที่ข้าม)

    ปัญหา = ใช้ไม่ได้ทั้งชุด (วางไม่ครบคอลัมน์) · แถวที่ข้าม = บางแถวผิดรูปแบบ แถวอื่นยังใช้ได้
    """
    text = str(text or "")
    if not text.strip():
        return "", []
    if "\t" not in text:
        return "ข้อมูลมีคอลัมน์เดียว ต้อง copy จาก Excel หลายคอลัมน์", []
    table = _paste_table(text)
    cell = lambda r, i: r[i] if i < len(r) else ""
    number_like = re.compile(r"-?[\d,]+(\.\d+)?")
    describe = lambda n, r: f"แถวที่ {n}: " + " | ".join(value for value in r if value)[:90]

    for index, row in enumerate(table[:10]):
        labels = [_clean_header(value).rstrip(". ") for value in row]
        po_col = next((i for i, x in enumerate(labels) if x in ("p/o", "po", "p/o no", "po no", "purchase order")), None)
        item_col = next((i for i, x in enumerate(labels) if x in ("item", "item code")), None)
        reason_col = next((i for i, x in enumerate(labels) if x.startswith("reason")), None)
        if item_col is None and reason_col is None and po_col is None:
            continue
        missing = [name for name, col in (("P/O", po_col), ("Item", item_col), ("Reason Desc.", reason_col)) if col is None]
        if missing:
            return "หัวตารางไม่มีคอลัมน์ " + ", ".join(missing), []
        data = table[index + 1:]
        good = [r for r in data if cell(r, po_col) and cell(r, item_col)]
        if not good:
            return "ไม่มีแถวที่มีทั้ง P/O และ Item", []
        if not any(cell(r, reason_col) for r in good):
            return "ไม่มีข้อมูลในคอลัมน์ Reason Desc.", []
        return "", [describe(n, r) for n, r in enumerate(data, 1) if not (cell(r, po_col) and cell(r, item_col))]

    # ไม่มีหัวตาราง: P/O, Item, ..., ตัวเลขจำนวน, ..., Reason Desc.
    def is_reason(value):
        return bool(value) and not number_like.fullmatch(value) and not re.fullmatch(r"[mM]\d+", value)

    po_rows = [r for r in table if _is_po_item(r[0], cell(r, 1))]
    if not po_rows:
        return "ไม่พบแถวที่เริ่มจาก P/O แล้วตามด้วย Item", []
    # ต้องมีอย่างน้อยหนึ่งแถวที่ไปถึง Reason Desc. จึงถือว่าลากครอบครบคอลัมน์
    if not any(is_reason(r[-1]) and any(number_like.fullmatch(v) for v in r[2:-1]) for r in po_rows):
        return "ข้อมูลไปไม่ถึงคอลัมน์ Reason Desc.", []
    return "", [describe(n, r) for n, r in enumerate(table, 1) if not _is_po_item(r[0], cell(r, 1))]


def _reject_paste_problem(text):
    return _reject_paste_check(text)[0]


def _mark_reject_pasted():
    """ข้อความ Reject ถูกเปลี่ยนโดยผู้ใช้: บันทึก และให้ตรวจเพื่อเด้ง pop up"""
    st.session_state["_reject_check_popup"] = True
    _autosave_current_report()


def _clear_reject_input():
    # ล้างเฉพาะข้อความในช่องวาง · สาเหตุที่คำนวณแล้วยังเก็บไว้
    st.session_state["hist_reject_item_input"] = ""
    _autosave_current_report()


def _delete_reject_breakdown():
    st.session_state["hist_reject_item_input"] = ""
    st.session_state["hist_reject_breakdown"] = ""
    _autosave_current_report()


@st.dialog("⚠️ ตรวจสอบวันที่รายงาน")
def _date_warning_dialog(warnings):
    for warning in warnings:
        st.warning(warning)
    if st.button("ปิด", key="date_warning_close", type="primary"):
        st.rerun()


@st.dialog("⚠️ วางข้อมูล Reject ไม่ครบ")
def _reject_paste_dialog(problem):
    st.error(problem)
    st.markdown(
        "**วิธีวางข้อมูล**\n\n"
        "1. เปิดไฟล์ Excel Reject\n"
        "2. คลิกช่องแรกของข้อมูลในคอลัมน์ **P/O**\n"
        "3. ลากไปทางขวาจนถึงคอลัมน์ **Reason Desc.** แล้วลากลงให้ครบทุกแถว\n"
        "4. กด **Ctrl+C** แล้วกลับมาคลิกในช่อง Reject กด **Ctrl+V**\n"
        "5. กด **Ctrl+Enter** หรือคลิกนอกช่อง"
    )
    st.markdown(REJECT_COLUMN_STRIP, unsafe_allow_html=True)
    st.markdown('<div style="height:.6rem"></div>', unsafe_allow_html=True)
    if st.button("เข้าใจแล้ว วางใหม่", key="reject_paste_retry", on_click=_clear_reject_input, use_container_width=True):
        st.rerun()


REJECT_COLUMN_STRIP = (
    '<div style="display:grid;grid-template-columns:1.3fr .8fr 1.3fr .4fr 1.7fr;gap:3px;'
    'font-size:15px;text-align:center;margin:0 0 .5rem">'
    + "".join(
        f'<div style="padding:8px 4px;border-radius:6px;white-space:nowrap;overflow:hidden;font-weight:700;'
        f'background:{background};color:{color};box-shadow:0 2px 5px rgba(35,45,75,.14),inset 0 1px 0 rgba(255,255,255,.7)">{label}</div>'
        for label, background, color in (
            ("เริ่ม: P/O", "#F58A07", "#000"),
            ("Item", "#FFF4DF", "#000"),
            ("ชื่อสินค้า", "#FFF4DF", "#000"),
            ("...", "#FFF4DF", "#000"),
            ("จบ: Reason Desc.", "#F58A07", "#000"),
        )
    )
    + "</div>"
)


# สี ความโค้ง และเงานูน ชุดเดียวกับการ์ดสรุปด้านบน
GLASS_BG = "linear-gradient(145deg,rgba(255,255,255,.96),rgba(236,245,255,.82))"
GLASS_SHADOW = ("0 2px 4px rgba(35,42,74,.08),0 12px 24px rgba(40,45,90,.14),"
                "inset 0 1px 0 rgba(255,255,255,.98),inset 0 -2px 5px rgba(96,110,150,.08)")
TILE_SHADOW = "0 3px 8px rgba(35,45,75,.12),inset 0 1px 0 rgba(255,255,255,.9),inset 0 -2px 4px rgba(96,110,150,.10)"


HISTORY_TABS = (
    ("po", "📋 วาง PO", "คำนวณเลื่อนส่งและ Reject"),
    ("table", "📄 ตารางสรุป", "ดูรายงานประจำวัน"),
    ("edit", "✏️ แก้ไขย้อนหลัง", "ปรับปรุงยอดงานรับและงานค้างส่ง"),
)


# โทนส้มของหน้า Morning (ชุดเดียวกับกราฟและปุ่ม "12 วัน" ในการ์ดด้านบน)
_M = 'html body [data-testid="stMain"] '
MORNING_THEME_CSS = (
    f'{_M}[class*="st-key-morning_tab_"] button {{ background:linear-gradient(180deg,#FFFFFF,#FFF5EC) !important;'
    ' border-top-color:#FFC796 !important; }'
    f'{_M}[class*="st-key-morning_panel_"][class*="st-key-morning_panel_"]:not([class*="_head"])'
    f' {{ background:linear-gradient(180deg,#FFFFFF,#FFF3E8) !important; border-color:#FBD9BD !important; }}'
    f'{_M}.st-key-morning_panel_table .report-wrap {{ background:linear-gradient(180deg,#FFFFFF,#FFF1E5) !important;'
    ' border:1px solid #F9C9A3 !important; box-shadow:0 3px 8px rgba(180,80,20,.12),inset 0 1px 0 #fff !important; }'
    f'{_M}.st-key-morning_panel_table .report-head, {_M}.st-key-morning_panel_table .report-group {{ border-bottom-color:#F9C9A3 !important; }}'
    f'{_M}.st-key-morning_panel_edit [data-testid="stNumberInput"] button,'
    f'{_M}.st-key-morning_panel_edit [data-testid="stNumberInput"] button * {{ color:#E8541C !important; -webkit-text-fill-color:#E8541C !important; }}'
)


MORNING_TABS = (
    ("table", "📄 ตารางสรุป", "ดูรายงานการรับสินค้าประจำวัน"),
    ("edit", "✏️ แก้ไขข้อมูล", "ปรับปรุงข้อมูลรายงานประจำวัน"),
)


def _select_history_tab(state, key):
    st.session_state[state] = key


def _render_history_tabs(tabs=HISTORY_TABS, prefix="hist", accent=("#0B6BD3", "#9CC2F5", "#CFE3FF")):
    """ปุ่มการ์ด 3 ใบ · เนื้อหาทุกส่วนยังถูกสร้างตามเดิม แค่ซ่อนส่วนที่ไม่ได้เลือก (ค่าที่กรอกไว้ไม่หาย)"""
    state = f"_{prefix}_tab"
    selected = st.session_state.get(state, tabs[0][0])
    hidden = ",".join(
        f'html body [data-testid="stMain"] .st-key-{prefix}_panel_{key}' for key, _, _ in tabs if key != selected
    )
    card = f'html body [data-testid="stMain"] [class*="st-key-{prefix}_tab_"] button'
    active = f'html body [data-testid="stMain"] .st-key-{prefix}_tab_{selected} button'
    ink = "color:#111218 !important; -webkit-text-fill-color:#111218 !important;"
    st.markdown(
        "<style>"
        f"{hidden} {{ display:none !important; }}"
        f'html body [data-testid="stMain"] [class*="st-key-{prefix}_panel_"]:not([class*="_head"]) {{ background:{GLASS_BG} !important;'
        f" border:1px solid rgba(255,255,255,.95) !important; border-radius:14px !important; box-shadow:{GLASS_SHADOW} !important; }}"
        f"{card} {{ width:100%; min-height:86px; background:{GLASS_BG} !important;"
        " border:1px solid rgba(255,255,255,.95) !important; border-top:5px solid #C5D6EE !important;"
        f" border-radius:14px !important; box-shadow:{GLASS_SHADOW} !important; }}"
        f"{card}:hover {{ transform:translateY(-2px); }}"
        f"{card} p {{ {ink} font-size:14px; }}"
        f"{card} p strong {{ font-size:19px; {ink} }}"
        f"{active} {{ background:linear-gradient(145deg,#FFFFFF,{accent[2]}) !important;"
        f" border-color:{accent[1]} !important; border-top-color:{accent[0]} !important; }}"
        "</style>",
        unsafe_allow_html=True,
    )
    if prefix == "morning":
        # ใส่ท้ายสุดเพื่อทับโทนฟ้าของชุดพื้นฐาน · ปุ่มที่เลือกไล่สีส้มเหมือนปุ่ม "12 วัน"
        st.markdown(
            f"<style>{MORNING_THEME_CSS}"
            f"{active} {{ background:linear-gradient(90deg,#F34D21,#FF851D) !important;"
            " border-color:#F34D21 !important; border-top-color:#FFD02E !important; }"
            f"{active} p, {active} p strong {{ color:#fff !important; -webkit-text-fill-color:#fff !important; }}</style>",
            unsafe_allow_html=True,
        )
    for column, (key, title, hint) in zip(st.columns(len(tabs), gap="small"), tabs):
        with column:
            st.button(
                f"**{title}**  \n{hint}", key=f"{prefix}_tab_{key}", on_click=_select_history_tab, args=(state, key),
                use_container_width=True,
            )


def _po_input_head(number, title, hint, accent, tint):
    return (
        f'<div style="background:{tint};border-top:5px solid {accent};border-radius:10px;padding:8px 14px 10px;'
        f'margin-bottom:.5rem;color:#000;box-shadow:{TILE_SHADOW}">'
        f'<div style="font-size:20px;font-weight:800;color:#000">{number}. {title}</div>'
        f'<div style="font-size:15px;font-weight:600;color:#000">{hint}</div></div>'
    )


PO_INPUT_CSS = """<style>
/* ซ่อนคำอธิบายและช่องเลือก RP01 (ค่าที่เลือกไว้ยังใช้งานตามเดิม) */
html body [data-testid="stMain"] .st-key-hist_panel_po_head { display:none !important; }
html body [data-testid="stMain"] [class*="st-key-po_card_"], html body [data-testid="stMain"] [class*="st-key-hist_panel_"] {
    background:linear-gradient(145deg,rgba(255,255,255,.96),rgba(236,245,255,.82)) !important;
    border:1px solid rgba(255,255,255,.95) !important; border-radius:14px !important;
    box-shadow:0 2px 4px rgba(35,42,74,.08),0 12px 24px rgba(40,45,90,.14),inset 0 1px 0 rgba(255,255,255,.98),inset 0 -2px 5px rgba(96,110,150,.08) !important; }
html body [data-testid="stMain"] [class*="st-key-po_card_"] { padding:12px !important; }
html body [data-testid="stMain"] [class*="st-key-po_card_"] [data-baseweb="textarea"], html body [data-testid="stMain"] [class*="st-key-po_card_"] [data-testid="stTextAreaRootElement"] { background:#fff !important;
    border:1px dashed #8FA6C4 !important; border-radius:12px !important; box-shadow:inset 0 2px 5px rgba(60,80,140,.12) !important; }
html body [data-testid="stMain"] [class*="st-key-po_card_"] [data-baseweb="textarea"]:focus-within,
html body [data-testid="stMain"] [class*="st-key-po_card_"] [data-testid="stTextAreaRootElement"]:focus-within {
    border:2px solid #111218 !important; }
html body [data-testid="stMain"] [class*="st-key-po_card_"] textarea { background:#fff !important;
    color:#111218 !important; -webkit-text-fill-color:#111218 !important; font-size:15px !important; }
html body [data-testid="stMain"] [class*="st-key-po_card_"] textarea::placeholder {
    color:#4B5563 !important; -webkit-text-fill-color:#4B5563 !important; opacity:1 !important; }
</style>"""


def _reject_reasons_from_rp03(rp03_file, item_text):
    """จับคู่ P/O ที่วางกับ RP03 แล้วนับจำนวน Item ต่อสาเหตุ (ไม่คิดพาเลท).

    จับคู่ระดับ P/O เพราะ Item ที่ไม่ได้รับเลยจะไม่มีแถวใน RP03
    คืน (ข้อมูลสำหรับการ์ด, รายการ P/O ที่ไม่พบ)
    """
    _, rows = _parse_reject_input(item_text)
    rows = [row for row in rows if row[2]]
    if not rows:
        return "", []
    if not any(po for po, _, _ in rows):
        raise ValueError("ไม่พบคอลัมน์ P/O กรุณา copy ตั้งแต่คอลัมน์ P/O ถึง Reason Desc.")
    frame = _read_report(rp03_file, ["Total Pack Qty"])
    po_col = _column(frame, "Purchase Order")
    found = set(frame[po_col].map(lambda value: _norm_key(value).casefold()))
    counts = {}
    for po, item, reason in dict.fromkeys(rows):
        if po in found:
            counts[reason] = counts.get(reason, 0) + 1
    missing = sorted({po for po, _, _ in rows if po and po not in found})
    ranked = sorted(counts.items(), key=lambda row: (-row[1], row[0]))
    return json.dumps({"input": item_text, "rows": ranked}, ensure_ascii=False), missing


def _reject_reason_panel(text):
    """กล่องสาเหตุ Reject ในการ์ด Not Received · เรียง 3 คอลัมน์ให้กระชับ."""
    try:
        data = json.loads(text or "{}")
    except (TypeError, ValueError):
        data = {}
    if "input" not in data:
        return ""
    chips = "".join(
        f'<div style="display:flex;align-items:center;justify-content:space-between;gap:6px;min-width:0;'
        f'background:#fff;border:1px solid #f3ddb5;border-radius:8px;padding:2px 8px;font-size:12px;line-height:1.35">'
        f'<span style="min-width:0;overflow-wrap:anywhere">{html.escape(str(reason))}</span>'
        f'<b style="font-size:14px;color:#000">{count}</b></div>'
        for reason, count in data["rows"]
    )
    body = (f'<div style="display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:4px">{chips}</div>'
            if chips else '<div style="font-size:13px">ไม่พบ P/O ที่ตรงกับ RP03</div>')
    return (f'<div style="margin-bottom:22px;padding:6px 8px 8px;border-radius:10px;background:#FFF4DF;'
            f'border-left:5px solid #F58A07;color:#000">'
            f'<div style="display:flex;justify-content:space-between;font-weight:700;font-size:13px;margin-bottom:4px">'
            f'<span>Reject Reasons</span><span style="font-weight:400;font-size:12px">จำนวน Item</span></div>{body}</div>')


def _reject_note_panel(note, not_po):
    """มียอด Reject แต่ยังแจงสาเหตุไม่ได้: บอกเหตุผลในการ์ดแทนการหายไปเฉยๆ"""
    if not note or not not_po:
        return ""
    return (f'<div style="margin-bottom:22px;padding:8px 10px;border-radius:10px;background:#FFF4DF;'
            f'border-left:5px solid #F58A07;color:#000;font-size:13px">'
            f'<b>Reject Reasons</b> · {html.escape(note)}</div>')


def _reject_panel_space(v):
    """ความสูงที่กล่อง Reject Reasons กินในการ์ดขวา (หน่วย viewBox กราฟ) · ใช้ยืดกราฟการ์ดซ้ายให้เต็มพอดี"""
    if _reject_reason_panel(v.get("reject_breakdown", "")):
        rows = len(json.loads(v["reject_breakdown"])["rows"])
        pixels = 46 + 21 * max(1, -(-rows // 3))
    elif _reject_note_panel(v.get("reject_note", ""), v["hist_not_po"]):
        pixels = 58
    else:
        return 0
    return round(pixels * 1.45)  # กราฟกว้าง 820 หน่วย แสดงจริงราว 560px


def _lookup_reject_pallets(rp01_file, rp03_file, item_text):
    requested = {value.casefold() for value in _parse_reject_input(item_text)[0]}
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
HISTORY_PO_FIELDS = ("hist_delayed_po_input", "hist_reject_item_input", "hist_po_rp01_source", "hist_reject_breakdown")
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
        return set(MORNING_DEFAULTS) | {"job_done", "pma_groups"}
    if page == "night":
        return set(REPORT_DEFAULTS) | set(HISTORY_PO_FIELDS) | {"pma_groups"}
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
            v["not_recv"] = v["hist_not_po"] + v["hist_not_billed"] + v["hist_delayed"]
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


# โลโก้โปรแกรม: ใช้ทั้งหน้า Login, แถบข้าง และไอคอนแท็บเว็บ
DCSB_LOGO_SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64" width="100%" height="100%"><defs><linearGradient id="dcsbg" gradientUnits="userSpaceOnUse" x1="10" y1="8" x2="56" y2="58"><stop stop-color="#42f5e0"/><stop offset=".5" stop-color="#3b8cff"/><stop offset="1" stop-color="#a259ff"/></linearGradient><linearGradient id="dcsbo" x1="0" x2="1"><stop stop-color="#ff7a1a"/><stop offset="1" stop-color="#ffd27a"/></linearGradient></defs><rect width="64" height="64" rx="16" fill="#080d1f"/><path d="M32 9 51 20 44 24 32 17 22 23V38L15 42V19Z" fill="url(#dcsbg)" transform="rotate(0 32 32)"/><path d="M32 9 51 20 44 24 32 17 22 23V38L15 42V19Z" fill="url(#dcsbg)" transform="rotate(120 32 32)"/><path d="M32 9 51 20 44 24 32 17 22 23V38L15 42V19Z" fill="url(#dcsbo)" transform="rotate(240 32 32)"/><path d="M32 26 38 32 32 38 26 32Z" fill="#fff"/></svg>'
DCSB_ICON = Image.open(io.BytesIO(base64.b64decode(
    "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"
)))

# ตั้งค่าหน้าเว็บแดชบอร์ดหลัก
st.set_page_config(
    page_title="DCSB Distribution Center Morning Report",
    page_icon=DCSB_ICON,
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
  filter:drop-shadow(0 10px 18px rgba(59,130,255,.4)); }
.login-logo svg { width:100%; height:100%; }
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

LOGO_SVG = DCSB_LOGO_SVG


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
html body [data-testid="stApp"] [data-testid="stAppViewContainer"], html body [data-testid="stApp"] [data-testid="stMain"], html body [data-testid="stApp"] header { background:transparent !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"][data-testid][data-testid] { background:rgba(255,255,255,.45) !important; border-right:1px solid #fff !important; box-shadow:8px 0 30px rgba(40,45,90,.06) !important; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head { background:transparent; border:0; box-shadow:none; justify-content:flex-start; padding:.2rem; }
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .logo { background:transparent; box-shadow:none; }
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
html body .hero { background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; box-shadow:0 8px 24px rgba(40,45,90,.08) !important; border-radius:26px !important; }
html body .hero * { color:#111218 !important; text-shadow:none !important; }
html body .hero-date { background:#fff !important; }
html body .hero-bar { background:#111218 !important; box-shadow:none !important; }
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
html body .login-logo { background:transparent !important; box-shadow:none !important; }
</style>"""


# ธีม Neon Dark เฉพาะหน้า Login (วางหลัง GLASS_APP_CSS เพื่อทับสีเดิม)
NEON_LOGIN_CSS = r"""<style>
html body div[data-testid="stApp"][data-testid][data-testid][data-testid] { color-scheme:dark;
  background:linear-gradient(rgba(90,170,255,.07) 1px,transparent 1px) 0 0/52px 52px,
    linear-gradient(90deg,rgba(90,170,255,.07) 1px,transparent 1px) 0 0/52px 52px,
    radial-gradient(700px 500px at 18% 20%,#123f7a,transparent),
    radial-gradient(700px 500px at 85% 85%,#3b1d72,transparent),#070b1a !important; }
html body [data-testid="stApp"] header { background:transparent !important; }
html body [data-testid="stApp"] .st-key-login_card { max-width:430px; margin:5vh auto 0; padding:34px 36px 30px !important;
  background:rgba(16,24,52,.84); border:1px solid rgba(110,190,255,.25); border-radius:30px; box-shadow:0 0 60px rgba(59,130,255,.25); }
html body .st-key-login_card * { font-family:'IBM Plex Sans Thai',sans-serif; }
html body .st-key-login_card [data-testid="stIconMaterial"] { font-family:'Material Symbols Rounded' !important; }
html body .st-key-login_card .login-head { margin:0 0 6px; }
html body .st-key-login_card .login-logo { width:92px; height:92px; margin:0 auto 16px; transform:scale(1.2); transform-origin:center bottom; }
html body .st-key-login_card .login-title { color:#eef4ff !important; }
html body .st-key-login_card .login-sub { color:#95a6cc !important; font-size:.9rem; }
html body [data-testid="stApp"] .st-key-login_card [data-testid="stForm"] { background:transparent !important; border:0 !important; box-shadow:none !important; padding:0 !important; }
html body .st-key-login_card label p, html body .st-key-login_card [data-testid="stCaptionContainer"] p { color:#eef4ff !important; -webkit-text-fill-color:#eef4ff !important; }
html body [data-testid="stApp"] .st-key-login_card [data-testid="stTextInputRootElement"][data-testid],
html body [data-testid="stApp"] .st-key-login_card [data-baseweb="input"] { background:rgba(255,255,255,.06) !important; border:1px solid rgba(110,190,255,.25) !important; border-radius:14px !important; min-height:48px; }
html body [data-testid="stApp"] .st-key-login_card [data-testid="stTextInputRootElement"][data-testid] *,
html body .st-key-login_card [data-baseweb="input"] * { background:transparent !important; border:0 !important; }
html body .st-key-login_card input { color:#eef4ff !important; -webkit-text-fill-color:#eef4ff !important; caret-color:#fff; }
html body .st-key-login_card input::placeholder { color:#95a6cc !important; -webkit-text-fill-color:#95a6cc !important; }
html body .st-key-login_card input:-webkit-autofill { -webkit-box-shadow:0 0 0 40px #17203f inset !important; }
html body .st-key-login_card button[kind] svg, html body .st-key-login_card [data-baseweb="input"] button { color:#95a6cc !important; fill:#95a6cc; }
html body .st-key-login_card [data-testid="stTextInputRootElement"] button, html body .st-key-login_card [data-testid="stTextInputRootElement"] button * { color:#c5d3f0 !important; -webkit-text-fill-color:#c5d3f0 !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-login_card [data-testid="stFormSubmitButton"] button { min-height:52px; border:0 !important; border-radius:16px !important;
  background:linear-gradient(100deg,#14b8e0,#3b6bff 55%,#8b5cf6) !important; box-shadow:0 12px 28px rgba(59,100,255,.35) !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-login_card [data-testid="stButton"] button { background:rgba(255,255,255,.08) !important; border:1px solid rgba(110,190,255,.3) !important; border-radius:14px !important; }
html body .st-key-login_card button p { color:#fff !important; -webkit-text-fill-color:#fff !important; font-weight:600; }
html body .st-key-login_card [data-testid="stExpander"] details { border-color:rgba(110,190,255,.25) !important; background:transparent !important; }
html body .st-key-login_card [data-testid="stExpander"] summary * { color:#95a6cc !important; }
html body .st-key-login_card [data-testid="stExpander"] summary:hover { background:rgba(255,255,255,.05) !important; }
</style>"""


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

    st.markdown(LOGIN_CSS + GLASS_APP_CSS, unsafe_allow_html=True)
    st.markdown(NEON_LOGIN_CSS, unsafe_allow_html=True)
    _, middle, _ = st.columns([1, 1.6, 1])
    with middle, st.container(key="login_card"):
        st.markdown(
            f'<div class="login-head"><div class="login-logo">{LOGO_SVG}</div>'
            '<div class="login-title">รายงานสถานการณ์การรับสินค้า</div>'
            '<div class="login-sub">ศูนย์กระจายสินค้า DCSB</div></div>',
            unsafe_allow_html=True,
        )
        show_idle_notice()
        render_quick_login(_sign_in)
        with st.form("login_form"):
            username = st.text_input("ชื่อผู้ใช้", placeholder="กรอกชื่อผู้ใช้")
            password = st.text_input("รหัสผ่าน", type="password", placeholder="••••••••")
            remember_me = remember_supported() and st.checkbox(
                f"จดจำฉันในเครื่องนี้ ({REMEMBER_DAYS} วัน)", value=True)
            submitted = st.form_submit_button("เข้าสู่ระบบ →", use_container_width=True)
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


# =========================================================================
# ธีมและสีทั้งหมด: ฉีดครั้งเดียวตอนเริ่มสคริปต์
# (ถ้าฉีดแยกหลายจุด หน้าจอจะโชว์สีเดิมก่อนที่ธีมท้ายไฟล์จะมาทับ = กระพริบ)
# =========================================================================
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
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:not(:has(input:checked)) p { color:#2d3650 !important; }
/* กรอบปุ่มเมนูที่ยังไม่ได้เลือก: ขอบ + แสงเงาให้มองเห็นชัด */
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label {
  background:#f1f4f9 !important; border:2px solid #8fa3c9 !important; border-radius:16px !important;
  box-shadow:0 5px 0 #aebbd6, 0 10px 16px rgba(60,80,140,.28), inset 0 2px 0 rgba(255,255,255,.95), inset 0 -3px 6px rgba(60,80,140,.12) !important; }
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:hover { transform:translateY(-2px); }
html body [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) {
  background:linear-gradient(135deg,#4f5bff,#2a2cc9) !important; border-color:#1d2290 !important; box-shadow:0 5px 0 #14196b, 0 10px 18px rgba(30,40,160,.4), inset 0 2px 0 rgba(255,255,255,.4), inset 0 -4px 8px rgba(0,0,0,.25) !important; }
[data-testid="stSidebar"] [class*="st-key-imp_hide"] { display:none !important; }
[data-testid="stSidebar"] .st-key-sys_tiles [data-testid="stHorizontalBlock"] { flex-wrap:nowrap !important; gap:.5rem; }
[data-testid="stSidebar"] .st-key-sys_tiles [data-testid="stColumn"] { min-width:0 !important; flex:1 1 0 !important; }
[data-testid="stSidebar"] .st-key-sys_tiles button { width:100%; min-height:72px; padding:.45rem .2rem !important; border-radius:16px !important;
  background:#f1f4f9 !important; border:1.5px solid var(--line) !important; box-shadow:var(--sh-sm) !important; }
[data-testid="stSidebar"] .st-key-sys_tiles button p { color:#56627d !important; font-size:.76rem; font-weight:700; line-height:1.4; text-align:center; }
[data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_user_on button { background:var(--grad) !important; border-color:var(--line-strong) !important; }
[data-testid="stSidebar"] .st-key-sys_tiles .st-key-sys_user_on button p { color:#fff !important; }
"""

# ลำดับต้องตรงกับ NAV: Night, Morning, Close JOB, Service Level
# นำหน้าให้เฉพาะเจาะจงกว่ากฎเมนูเดิม (ซึ่งใช้ !important)
_TILE = ('html body:has(.st-key-nav_menu):has(.st-key-nav_menu):has(.st-key-nav_menu) '
         '[data-testid="stSidebar"] .st-key-nav_menu [role="radiogroup"]')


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
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .logo {{ flex-basis:38px; height:38px; border-radius:11px; transform:scale(1.35); transform-origin:right center; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head {{ transform:scale(1.55); transform-origin:-10px bottom; }}
html body [data-testid="stApp"] [data-testid="stSidebar"] .dcsb-head .logo svg {{ width:100%; height:100%; }}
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


SERVICE_LEVEL_CSS = """<style>
/* ธีมกระจกใสของหน้า Service Level */
html body [data-testid="stMain"] .sl-hero, html body [data-testid="stMain"] [class*="st-key-sl_card"] {
  background:rgba(255,255,255,.62) !important; border:1px solid #fff !important; border-radius:26px !important;
  box-shadow:0 8px 24px rgba(40,45,90,.08) !important; }
html body [data-testid="stMain"] .sl-hero { display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:1rem;
  padding:1.2rem 1.5rem; margin-bottom:1.2rem; }
html body [data-testid="stMain"] .sl-hero-title { font-size:1.7rem; font-weight:800; color:#111218; line-height:1.25; }
html body [data-testid="stMain"] .sl-hero-sub { font-size:.9rem; color:#6b7080; }
html body [data-testid="stMain"] .sl-pills { display:flex; gap:.5rem; flex-wrap:wrap; }
html body [data-testid="stMain"] .sl-pill { padding:.3rem .95rem; border-radius:999px; font-size:.75rem; font-weight:800;
  letter-spacing:.04em; background:#fff; color:#111218; }
html body [data-testid="stMain"] [class*="st-key-sl_card"] { padding:1.15rem 1.3rem 1.3rem !important; margin-bottom:.6rem; }
html body [data-testid="stMain"] .sl-step { display:flex; align-items:center; gap:.8rem; padding-bottom:.7rem; margin-bottom:.9rem;
  border-bottom:1px solid #e3e5ee; }
html body [data-testid="stMain"] .sl-num { flex:0 0 38px; height:38px; border-radius:50%; display:flex; align-items:center;
  justify-content:center; font-weight:800; background:#111218; color:#fff; }
html body [data-testid="stMain"] .sl-title { font-size:1.05rem; font-weight:800; color:#111218; line-height:1.3; }
html body [data-testid="stMain"] .sl-hint { font-size:.8rem; color:#6b7080; }
html body [data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"] { background:rgba(255,255,255,.85) !important;
  border:1px solid #e3e5ee !important; border-radius:16px !important; }
html body [data-testid="stMain"] [class*="st-key-sl_card"] [data-baseweb="textarea"]:focus-within { border-color:#111218 !important; }
html body [data-testid="stMain"] [class*="st-key-sl_card"] textarea { background:transparent !important; color:#111218 !important;
  font-family:ui-monospace,Consolas,monospace; font-size:.85rem; }
html body [data-testid="stMain"] .st-key-service_level_download_reasons button { width:100%; min-height:52px; }
html body [data-testid="stMain"] .st-key-service_level_download_reasons button p { font-size:1.05rem; font-weight:800; }
</style>"""

CLOSE_JOB_CSS = """<style>
[data-testid="stElementContainer"]:has(style) { display:none !important; }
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

# --- Sidebar เมนูเลือกชีตรายงาน ---
NAV = [
    "สรุปงานรับและงานค้างส่ง(ย้อนหลัง)",
    "สถานการณ์การรับ(Morning)",
    "Close JOB",
    "Service Level",
]

SIDEBAR_HEAD_CSS = '''<style>
/* กันปุ่มเมนูทับหัวข้อ (หน้า Close JOB ระยะห่างแคบกว่าหน้าอื่น) */
html body [data-testid="stSidebar"] .st-key-nav_menu { margin-top:.5rem; }
.dcsb-head { display:flex; align-items:center; justify-content:center; gap:.7rem; padding:.8rem .5rem; margin-bottom:.9rem;
  border-radius:18px; background:#fff; border:2px solid #fff; box-shadow:0 6px 0 #9aa8c4, 0 12px 18px rgba(15,23,60,.3); }
.dcsb-head .logo { flex:0 0 46px; height:46px; border-radius:14px; display:flex; align-items:center; justify-content:center;
  background:linear-gradient(145deg,#20d6c7,#2f7cf6 55%,#8b35ee); box-shadow:0 4px 8px rgba(47,80,200,.35); }
.dcsb-head .logo svg { width:100%; height:100%; }
.dcsb-head .t1 { font-size:1.3rem; font-weight:800; line-height:1.1; letter-spacing:.06em; color:#17224d !important; -webkit-text-fill-color:#17224d !important; }
.dcsb-head .t2 { font-size:.8rem; font-weight:700; line-height:1.35; white-space:nowrap; color:#17224d !important; -webkit-text-fill-color:#17224d !important; }
.dcsb-head .t3 { font-size:.6rem; font-weight:800; letter-spacing:.18em; margin-top:.15rem; color:#8a93a8 !important; -webkit-text-fill-color:#8a93a8 !important; }
</style>'''


# พื้นหลังรอบการ์ดของหน้า Night
NIGHT_PAGE_CSS = ("<style>html body { --a:#ffffff; --b:#e8f4fd; --c:#dcecfb; }"
                  "html, [data-testid='stMain'] { scrollbar-gutter:stable; }</style>")

CLOSE_JOB_LOOK_CSS = """<style>
html body [data-testid="stApp"][data-testid][data-testid][data-testid][data-testid] { background:#eef2f7 !important; }
html body .hero[class] { background:linear-gradient(120deg,#13233f,#1f3a60) !important; border:0 !important; border-bottom:5px solid #7b8fd4 !important; }
html body .hero[class] * { color:#fff !important; }
html body .hero[class] .hero-date, html body .hero[class] .hero-date * { background:#fff !important; color:#13233f !important; }
html body .hero[class] .hero-bar { display:none; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_report_card[class] { background:#fff !important; border:1px solid #dde4ee !important; box-shadow:0 14px 28px rgba(20,35,65,.10) !important; }
html body .close-sum:not(#x):not(#y) th { background:#13233f !important; color:#fff !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class] { background:#fff !important; border:1px solid #dde4ee !important; border-top:6px solid #13233f !important; box-shadow:0 14px 28px rgba(20,35,65,.10) !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stElementContainer"], html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] { width:100% !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] label { width:100% !important; box-sizing:border-box; display:flex !important; flex-direction:row-reverse; justify-content:space-between; align-items:center; min-height:42px; padding:8px 12px !important; border-radius:12px !important; border:1px solid #e1e7f0 !important; border-left:5px solid #c3cede !important; background:#f8fafc !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] label:has(input:checked) { background:#e6f6ed !important; border-color:#bfe5cf !important; border-left-color:#2e9e68 !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] label:has(input:checked) p { color:#17663f !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"], html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stElementContainer"]:has([data-testid="stCheckbox"]), html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [class*="st-key-"]:has(> [data-testid="stElementContainer"] [data-testid="stCheckbox"]) { background:transparent !important; border:0 !important; box-shadow:none !important; padding:0 !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] label:has(input:checked) > span:first-of-type, html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] label:has(input:checked) > div:first-of-type:empty { background-color:#2e9e68 !important; border-color:#2e9e68 !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] label:not(#x):not(#y) { min-height:27px !important; height:27px !important; padding:0 10px !important; border-radius:9px !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stCheckbox"] label p { font-size:.78rem !important; line-height:1.1 !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class], html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class] [data-testid="stVerticalBlock"] { gap:4px !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class] { padding:8px 12px !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card .close-job-subtitle { display:none !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stMarkdownContainer"] { margin-bottom:0 !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card .close-job-title { padding-bottom:6px !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stElementContainer"]:has(.close-job-head), html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card [data-testid="stMarkdownContainer"]:has(.close-job-head) { margin:0 0 8px !important; min-height:34px !important; }
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card button { min-height:34px !important; height:34px !important; }
html body .close-progress-fill:not(#x):not(#y) { background:linear-gradient(90deg,#2e9e68,#5cc995) !important; }
html body [data-testid="stMain"]:not(#x):not(#y) .st-key-close_job_check_card button { background:#13233f !important; width:100%; }
html body [data-testid="stMain"]:not(#x):not(#y) .st-key-close_job_check_card button * { color:#fff !important; -webkit-text-fill-color:#fff !important; }
/* Check list: ตัวอักษรสีดำ */
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class]:not(#x):not(#y) .close-job-title,
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class]:not(#x):not(#y) [data-testid="stCheckbox"] label p,
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class]:not(#x):not(#y) [data-testid="stCheckbox"] label:has(input:checked) p,
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class]:not(#x):not(#y) .close-progress-text,
html body [data-testid="stApp"] [data-testid="stMain"] .st-key-close_job_check_card[class][class]:not(#x):not(#y) .close-caption { color:#000 !important; -webkit-text-fill-color:#000 !important; }
</style>"""


def _apply_theme():
    """รวม CSS ของหน้าที่เลือกเป็นบล็อกเดียว ลำดับมีผลต่อการทับกันของสี ห้ามสลับ"""
    page = st.session_state.get("nav_menu", NAV[0])
    tag = lambda css: "<style>" + css + "</style>"
    parts = [SIDEBAR_HEAD_CSS, tag(BASE_CSS), tag(SIDEBAR_TILE_CSS), SMALL_TILE_CSS]
    if page in (NAV[0], NAV[1]):  # จัดความกว้างของการ์ดแดชบอร์ด
        parts.append(tag(
            "html body [data-testid='stMainBlockContainer']{max-width:100% !important}"
            "html body [data-testid='stElementContainer']:has(> iframe){height:auto !important;flex:0 0 auto !important}"
        ))
    if page == NAV[1]:
        parts.append(tag(MORNING_COMPACT_CSS))
    elif page == NAV[2]:
        parts.append(CLOSE_JOB_CSS)
    elif page == NAV[3]:
        parts.append(SERVICE_LEVEL_CSS)
    parts += [GLASS_APP_CSS, IMPORT_FIELD_CSS]
    if page == NAV[0]:
        parts.append(NIGHT_PAGE_CSS)
    if page == NAV[2]:
        parts.append(CLOSE_JOB_LOOK_CSS)
    st.markdown("\n".join(parts), unsafe_allow_html=True)


require_login()
_apply_theme()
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






def _sl_step(number, title, hint):
    st.markdown(
        f'<div class="sl-step sl-s{number}"><div class="sl-num">{number}</div><div>'
        f'<div class="sl-title">{title}</div><div class="sl-hint">{hint}</div></div></div>',
        unsafe_allow_html=True,
    )


SERVICE_LEVEL_LOGO = "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA3MiA3MiI+PHJlY3Qgd2lkdGg9IjcyIiBoZWlnaHQ9IjcyIiByeD0iMjAiIGZpbGw9IiMxMTEyMTgiLz48ZyBmaWxsPSJub25lIiBzdHJva2U9IiNmZmYiIHN0cm9rZS13aWR0aD0iMy42IiBzdHJva2UtbGluZWNhcD0icm91bmQiIHN0cm9rZS1saW5lam9pbj0icm91bmQiPjxwYXRoIGQ9Ik0xOSA1NFY0Mk0zMSA1NFYzNE00MyA1NFYzOSIvPjxwYXRoIGQ9Ik0xOSAzMGwxMi0xMCAxMCA2IDEzLTEyIi8+PHBhdGggZD0iTTQ1IDE0aDl2OSIvPjwvZz48L3N2Zz4="


def _render_service_level():
    st.markdown(
        '<div class="sl-hero"><div style="display:flex;align-items:center;gap:1rem">'
        f'<img src="{SERVICE_LEVEL_LOGO}" width="72" height="72" alt="" '
        'style="border-radius:20px;box-shadow:0 8px 18px rgba(17,18,24,.18)"><div>'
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


NAV_ICON = {NAV[0]: "🌙", NAV[1]: "☀️", NAV[2]: "⏻", NAV[3]: "📋"}
NAV_SHORT = {NAV[0]: "Night", NAV[1]: "Morning", NAV[2]: "Close JOB", NAV[3]: "Service Level"}

# แยกจาก <style> เพราะหน้า Close JOB ซ่อนทุกบล็อกที่มี <style>
st.sidebar.markdown(
    '<div class="dcsb-head"><div class="logo">' + DCSB_LOGO_SVG + '</div><div>'
    '<div class="t1">DCSB</div><div class="t2">Distribution Center</div>'
    '<div class="t3">REPORT SYSTEM</div></div></div>',
    unsafe_allow_html=True,
)
st.sidebar.markdown('<div class="sb-label">เมนูรายงาน</div>', unsafe_allow_html=True)
sheet_selection = st.sidebar.radio(
    "เลือกชีต:",
    NAV,
    format_func=lambda s: NAV_SHORT[s],
    label_visibility="collapsed",
    key="nav_menu",
)
if sheet_selection == NAV[1]:
    RAINBOW = ["#5d9568", "#c4832d", "#5d8fba", "#bc5a5c", "#896eb0", "#9ba2a7", "#75a982", "#a9666d"]
    CHART_TRACK = "rgba(236,239,240,0.9)"
    CHART_INNER = "rgba(255,255,255,0.95)"
    CHART_GAP = "#ffffff"
    CHART_LEGEND_BORDER = "#eceff0"
    BAR_TEXT = "#1f2527"
    BUBBLE_TEXT = "#1f2527"
    INK, MUTED = "#1f2527", "#8a9296"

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
            try:
                pma_data = _morning_pma_from_rp42(files)
            except Exception as exc:
                pma_data = {"error": f"อ่านยอด PMA ไม่สำเร็จ: {exc}"}
            if pma_data:
                _save_pma("morning", selected_morning_date, pma_data, source="rp42")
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
        # Streamlit ลบค่าของช่องกรอกที่ไม่ได้แสดง (เช่น ตอนสลับไปหน้าอื่น) จึงต้องโหลดคืนจากที่บันทึกไว้
        date_changed = st.session_state.get("_loaded_history_detail_date") != selected_report_date
        for field in HISTORY_PO_FIELDS:
            if date_changed or field not in st.session_state:
                default = "RP01 16.10" if field == "hist_po_rp01_source" else ""
                st.session_state[field] = (record or {}).get(field) or default
        st.session_state["_loaded_history_detail_date"] = selected_report_date
        for field in CLOSE_CHECKLIST_FIELDS:
            st.session_state[field] = bool(record.get(field, False)) if record else False
        st.session_state["_loaded_report_date"] = selected_report_date
        if new_import:
            for metric, value in imported.items():
                if metric.startswith("hist_"):
                    st.session_state[metric] = value
            st.session_state[signature_key] = signature
            pma_data = _pma_groups_by_file(files)
            if pma_data:
                _save_pma("history", selected_report_date, pma_data)
                REPORT_STORE = _load_report_store()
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
svg{display:block;overflow:visible}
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
/* Morning graph palette only: flame / amber. */
.am .col i { background:linear-gradient(0deg,#f34d21 0%,#ff851d 55%,#ffd02e 100%) !important; }
.am .col:last-child i { background:linear-gradient(0deg,#f34d21 0%,#ff851d 55%,#ffd02e 100%) !important; }
.am .track i { background:linear-gradient(90deg,#f34d21 0%,#ff851d 55%,#ffd02e 100%) !important; }
.am .tabs button { font-size:12px; padding:4px 8px; }
.am .tabs button.on { background:linear-gradient(90deg,#f34d21 0%,#ff851d 100%); color:#fff; }
.daily-card { width:100%; max-width:520px; justify-self:start; text-align:left; }
.daily-card .stats { justify-content:flex-start; }
.am .daily-card { padding:12px; border-radius:16px; }
.am .daily-card .stats { margin:10px 0; }
.am .daily-card .stats div { padding-left:9px; font-size:13px; }
.am .daily-card .stats b { font-size:22px; }
.am .daily-card .col { gap:7px; font-size:12px; }
.am .daily-card .col em { font-size:12px; }
.am .daily-card .tabs button { font-size:13px; padding:6px 10px; }

/* ขอบนูน แสงเงา: ให้เห็นขอบการ์ดและกล่องย่อยชัดเจน (วางท้ายสุดเพื่อทับสไตล์ชุดก่อนหน้า) */
html #d { --edge:#8FB9DD; --edge-soft:#B3D0EA; --shade:23,70,130; border:2px solid var(--edge) !important;
 box-shadow:inset 0 2px 0 #fff,inset 0 -3px 6px rgba(var(--shade),.14); }
html #d.am { --edge:#C3AFCB; --edge-soft:#D8C9DC; --shade:100,60,110; }
html #d .c { border:1.5px solid var(--edge) !important;
 box-shadow:inset 0 2px 0 #fff,inset 2px 0 0 rgba(255,255,255,.8),inset 0 -4px 7px rgba(var(--shade),.14),
 0 2px 2px rgba(var(--shade),.22),0 8px 16px rgba(var(--shade),.20) !important; }
html #d .c.clear { border-top:6px solid #4f9a6b !important; }
html #d .tile, html #d .two > div, html #d .c div[style*="border-radius:8px"], html #d .c div[style*="border-radius:9px"],
html #d .c div[style*="border-radius:10px"], html #d .c div[style*="border-radius:12px"] {
 box-shadow:inset 0 1px 0 #fff,inset 0 -3px 5px rgba(var(--shade),.10),0 2px 2px rgba(var(--shade),.18),0 4px 8px rgba(var(--shade),.14) !important; }
html #d .tile, html #d .two > div:not([style*="border"]) { border:1px solid var(--edge-soft); }

"""

CARD_JS = """
var lastW=0;
function fit(){var d=document.getElementById('d'),w=document.documentElement.clientWidth;if(!w)return;
// กันจอสั่น: กว้างขึ้นเพียงเล็กน้อย (แถบเลื่อนหาย) ไม่ต้องย่อขยายใหม่
if(lastW&&w>lastW&&w-lastW<=24)w=lastW;lastW=w;var s=Math.min(1,w/(w<=800?760:1600))*(w<=800?1:0.95); // จอคอม: ย่อ 5% ให้ขอบล่างพ้นปุ่ม Manage app
d.style.transform='scale('+s+')';d.style.marginLeft=(w<=800?0:Math.max(0,(w-1600*s)/2))+'px';var h=Math.ceil(d.offsetHeight*s)+4;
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
    """กราฟเส้นพื้นที่โค้งรายวัน (เฉพาะวันที่มีข้อมูล) · ป้ายสีทึบคือวันที่เลือก"""
    known = [(day, value) for day, value in series if value is not None]
    if not known:
        return (f'<svg viewBox="0 0 {width} {height}" width="100%"><text x="{width / 2:.0f}" y="{height / 2:.0f}" '
                f'text-anchor="middle" font-size="16" fill="#777a86">ยังไม่มีข้อมูลที่บันทึกไว้</text></svg>')
    color = color or "#ff6a1f"
    low, high = min(v for _, v in known), max(v for _, v in known)
    step = (width - 60) / max(1, len(known) - 1)
    points = [
        (30 + i * step if len(known) > 1 else width / 2,
         118 - ((v - low) / (high - low) if high > low else 0.5) * 78)
        for i, (_, v) in enumerate(known)
    ]
    path = f"M{points[0][0]:.0f},{points[0][1]:.0f}"
    for (x0, y0), (x1, y1) in zip(points, points[1:]):
        middle = (x0 + x1) / 2
        path += f" C{middle:.0f},{y0:.0f} {middle:.0f},{y1:.0f} {x1:.0f},{y1:.0f}"
    gradient = "area" + color.strip("#")
    line, badge, extra = color, color, ""
    if color == "#0759c7":  # ไล่สีชุดเดียวกับปุ่ม "12 วัน" ของหน้า Night
        stops = ('<stop offset="0" stop-color="#0759c7"/><stop offset=".6" stop-color="#08a7e5"/>'
                 '<stop offset="1" stop-color="#35d6f0"/>')
        extra = (f'<linearGradient id="blueline" gradientUnits="userSpaceOnUse" x1="0" y1="0" x2="{width}" y2="0">{stops}</linearGradient>'
                 f'<linearGradient id="bluebadge" x1="0" y1="0" x2="1" y2="1">{stops}</linearGradient>')
        line, badge = "url(#blueline)", "url(#bluebadge)"
    parts = [
        f'<defs><linearGradient id="{gradient}" x1="0" y1="0" x2="0" y2="1">'
        f'<stop offset="0" stop-color="{color}" stop-opacity=".35"/>'
        f'<stop offset="1" stop-color="{color}" stop-opacity="0"/></linearGradient>{extra}</defs>',
        f'<path d="{path} L{points[-1][0]:.0f},130 L{points[0][0]:.0f},130 Z" fill="url(#{gradient})"/>',
        f'<path d="{path}" fill="none" stroke="{line}" stroke-width="4"/>',
    ]
    for (x, y), (day, v) in zip(points, known):
        selected = day == series[-1][0]
        parts.append(f'<circle cx="{x:.0f}" cy="{y:.0f}" r="{8 if selected else 5}" '
                     f'fill="{badge if selected else "#fff"}" stroke="{line}" stroke-width="3"/>')
        if selected:
            cx = min(max(x - 6, 38), width - 38)
            parts.append(f'<rect x="{cx - 36:.0f}" y="{y - 42:.0f}" width="72" height="28" rx="14" fill="{badge}"/>'
                         f'<text x="{cx:.0f}" y="{y - 22:.0f}" text-anchor="middle" font-size="17" font-weight="700" fill="#fff">{_n(v)}</text>')
        else:
            parts.append(f'<text x="{x:.0f}" y="{y - 12:.0f}" text-anchor="middle" font-size="16" fill="#333">{_n(v)}</text>')
        parts.append(f'<text x="{x:.0f}" y="154" text-anchor="middle" font-size="16" fill="#555">{day:%d/%m}</text>')
    return f'<svg viewBox="0 0 {width} {height}" width="100%">{"".join(parts)}</svg>'


def _main_card(icon, title, value, note, pairs, series, chip, chart_color=None, extra=""):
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
            f'<div style="margin-top:auto">{extra or _lollipop(series, color=chart_color)}</div></div>')


def _progress(label, value, share, sub=""):
    return (f'<div class="row"><div class="spread"><div>{label}<div class="mut">{sub}</div></div><b>{_n(value)}</b></div>'
            f'<div class="line"><div class="track"><i style="width:{min(share, 100):.1f}%"></i></div>'
            f'<span>{share:.0f}%</span></div></div>')


def _show_cards(greeting, window, body, glow):
    components.html(
        f'<!DOCTYPE html><html><head><meta charset="utf-8"><style>{CARD_CSS}</style></head><body>'
        f'<div id="d" class="{"am" if "Window Time" in window else "pm"}" style="--glow:{glow}"><div class="head"><h1>{greeting}</h1>{window}</div>{body}</div>'
        f'<script>{CARD_JS}</script></body></html>',
        height=760,
        scrolling=False,
    )


def _status_groups(v):
    """กล่องสถานะของการ์ด Not Received (Morning): แยก 2 กลุ่ม พร้อมยอดรวมกลุ่ม"""
    def group(title, color, tint, rows):
        boxes = "".join(
            f'<div style="flex:1;min-width:0;background:#fff;border-radius:9px;padding:5px 9px;border-left:4px solid {edge}">'
            f'<div style="font-size:12px;line-height:1.25;overflow-wrap:anywhere">{label}</div>'
            f'<b style="font-size:22px">{_n(qty)}</b></div>'
            for label, qty, edge in rows
        )
        return (f'<div style="flex:1;min-width:0;background:{tint};border:1px solid {color}55;border-radius:12px;padding:9px">'
                f'<div style="font-size:13px;font-weight:600">{title}</div>'
                f'<div style="font-size:38px;font-weight:700;line-height:1.15;color:{color}">{_n(sum(q for _, q, _ in rows))}</div>'
                f'<div style="display:flex;gap:6px">{boxes}</div></div>')

    return ('<div style="display:flex;gap:8px;margin:8px 0">'
            + group("Supplier ยังไม่มาส่ง", "#7c2d33", "#f5ebe9",
                    [("Supplier กะดึก", v["sup_night_missing"], "#7c2d33"),
                     ("Supplier กะเช้า", v["sup_morning_missing"], "#a95d55")])
            + group("รถมาถึงแล้ว รอรับเข้า", "#0f5c4c", "#e7f0ec",
                    [("กำลังลงสินค้า", v["recv_start"], "#0f5c4c"),
                     ("InTransit Check-in แล้ว", v["in_transit"], "#b39449")])
            + '</div>')


def _render_morning_cards(day, v, files):
    complete = v["complete_night"] + v["complete_morning"] + v["extra_work"]
    missing = v["sup_night_missing"] + v["sup_morning_missing"]
    remaining = v["recv_start"] + v["in_transit"] + missing

    def done(r):
        return sum(r.get(f, 0) for f in ("complete_night", "complete_morning", "extra_work"))

    def remaining_of(r):
        return sum(r.get(f, 0) for f in ("recv_start", "in_transit", "sup_night_missing", "sup_morning_missing"))

    pma_data = (_load_report_store().get("records", {}).get(f"morning:{day:%Y-%m-%d}") or {}).get("pma_groups")
    trend = _series("morning", day, done)
    left_series = _series("morning", day, remaining_of)

    top = (
        _main_card("in", "Total Complete", complete, "Complete รวมกะดึก กะเช้า และนอกรอบ",
                   [("ประมาณการรับทั้งหมด (RP01)", v["inv_all"]),
                    ("Complete เทียบประมาณการ", f"{_ratio(complete, v['inv_all']):.2f}%"),
                    ("กะดึก 17.00-05.00 (RP01)", v["night_received"]),
                    ("กะเช้า 05.00-17.00 (RP01)", v["morning_received"])],
                   trend, _delta_chip(trend), extra=_pma_block(pma_data, "done", "#F26A21", source="rp42"))
        + _main_card("warn", "Not Received", remaining,
                     f'Supplier ค้างรับ {_n(missing)} Pallets · {_ratio(missing, v["inv_all"]):.2f}% ของประมาณการ',
                     [],
                     left_series, _delta_chip(left_series, "r", True), chart_color="#7c2d33",
                     extra=_pma_block(pma_data, "left", "#7c2d33", source="rp42")
                     ).replace('<div class="two light"></div>', _status_groups(v), 1)
    )
    share = _ratio(complete, v["inv_all"])
    complete_card = (
        f'<div class="c"><div class="top"><span>แยกยอด Total Complete</span>{_delta_chip(trend)}</div>'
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


# โทนฟ้าน้ำเงิน (ชุดเดียวกับปุ่มโหมดการทำงาน) ใช้เฉพาะหน้า Night
NIGHT_CARD_CSS = """
#d.pm{background:radial-gradient(900px 600px at 45% 8%,var(--glow),transparent 70%),linear-gradient(180deg,#ffffff,#e8f4fd 60%,#dcecfb)}
.c{background:linear-gradient(180deg,#ffffff,#eef7fe);border:1px solid #a9d8f2;box-shadow:0 8px 18px rgba(7,89,199,.16),inset 0 2px 0 #fff}
.tile,.two.light div:not([class]),.two.light div[class=""]{background:#fff;border:1px solid #cde8f8}
.ttl,.top,h2,.big,.num,.stats b,.head h1,.head .head-date{color:#111218 !important}
.big{color:#111218 !important}
.mut,.unit,.head .head-period,.stats div,.col,.col:last-child,.line{color:#111218 !important}
svg text[fill="#777a86"]{fill:#111218}
.ico{background:#d6eefb;color:#111218;box-shadow:0 4px 10px rgba(7,89,199,.18)}
.tabs{background:#e8f4fd;border:1px solid #a9d8f2}.tabs button{color:#111218}
.tabs button.on{color:#fff;background:linear-gradient(135deg,#0759c7,#08a7e5 60%,#35d6f0);box-shadow:0 4px 10px rgba(8,167,229,.45)}
.col i{background:linear-gradient(#9fdcf6,#d6eefb)}
.col:last-child i{background:linear-gradient(180deg,#35d6f0,#08a7e5 40%,#0759c7)}
.c.miss{background:#fff;border:1px solid #d8e2ee;box-shadow:0 8px 20px rgba(17,34,64,.10)}
.c.miss .ico{background:#FBEBED}.c.miss .chip{background:#FBEBED;border:1px solid #C4606C;color:#000}
.c.clear{background:linear-gradient(180deg,#eef9f1,#fbfefc);border:1px solid #b5dfc2;border-top:6px solid #4f9a6b}
.c.clear .ico{background:#d9f0e0}.c.clear .chip{background:#cdebd6;color:#111218}
.track{background:#e8f4fd;box-shadow:inset 0 0 0 1px #cde8f8}
.track i{background:linear-gradient(90deg,#0759c7,#08a7e5 60%,#35d6f0)}
"""



def _render_night_cards(day, v, files):
    total, inv = v["hist_total_recv"], v["hist_inv"]
    not_received = v["hist_not_po"] + v["hist_not_billed"] + v["hist_delayed"]
    extra = v["hist_extra"]
    regular = max(0, v["hist_complete"] - extra)
    complete = regular + extra

    def done(r):
        return max(r.get("hist_complete", 0), r.get("hist_extra", 0) or 0)

    pma_data = (_load_report_store().get("records", {}).get(f"history:{day:%Y-%m-%d}") or {}).get("pma_groups")
    complete_series = _series("history", day, done)
    missed = _series("history", day, lambda r: r.get("hist_not_po", 0) + r.get("hist_not_billed", 0) + r.get("hist_delayed", 0))
    delayed = _series("history", day, lambda r: r.get("hist_delayed", 0))

    received_card = (
        _main_card("in", "Total Complete", complete, "ยอดรวมจากไฟล์ RP03",
                   [("ประมาณการรับทั้งหมด (RP01)", total), ("ประมาณการรับ (Inventory)", inv)],
                   complete_series, _delta_chip(complete_series), chart_color="#0759c7",
                   extra=_pma_block(pma_data, "done", "#0759c7", height=130 + _reject_panel_space(v)))
    )
    missed_card = _main_card(
        "warn" if not_received else "check", "Not Received", not_received,
        f"{_ratio(not_received, total):.2f}% ของยอดรับ",
        [],
        missed, '<span class="chip">ต้องติดตาม</span>' if not_received else f'<span class="chip">{"รับครบ" if total else "ยังไม่มีข้อมูล"}</span>',
        chart_color="#c4605a" if not_received else ("#4f9a6b" if total else "#8a8f98"),
        extra=_pma_block(pma_data, "left", "#c4605a", height=130))
    # แบบ C: แยกสาเหตุเป็น 3 ช่อง (ชื่อ, ยอด, สีเข้ม, สีพื้น, สีตัวอักษรบนป้าย %)
    tiles = "".join(
        f'<div style="flex:1;min-width:0;text-align:center;background:{tint};border-top:5px solid {dark};'
        f'border-radius:10px;padding:4px 6px 6px;color:#000">'
        f'<div style="font-size:13px;line-height:1.25">{label}</div>'
        f'<div style="display:flex;justify-content:center;align-items:baseline;gap:6px;white-space:nowrap">'
        f'<b style="font-size:26px;line-height:1.2;color:#000">{_n(qty)}</b>'
        f'<span style="font-size:12px">Pallets</span>'
        f'<span style="border-radius:99px;padding:0 7px;font-size:12px;background:{dark};color:{ink}">'
        f'{_ratio(qty, not_received):.0f}%</span></div></div>'
        for label, qty, dark, tint, ink in (
            ("ยังไม่ยื่นบิล", v["hist_not_billed"], "#5B0F1F", "#FBEBED", "#fff"),
            ("Reject / ไม่ครบ PO", v["hist_not_po"], "#F58A07", "#FFF4DF", "#000"),
            ("เลื่อนส่ง", v["hist_delayed"], "#115E59", "#E3F8F3", "#fff"),
        )
    )
    missed_card = missed_card.replace('<div class="two light"></div>',
                                      f'<div style="display:flex;gap:8px;margin:10px 0 12px">{tiles}</div>'
                                      + (_reject_reason_panel(v.get("reject_breakdown", ""))
                                         or _reject_note_panel(v.get("reject_note", ""), v["hist_not_po"])), 1)
    state = "miss" if not_received else ("clear" if total else "")
    top = received_card + missed_card.replace('<div class="c" ', f'<div class="c {state}" ', 1)
    source = (
        '<div class="c"><h2>ที่มายอด Complete</h2>'
        + _progress("Complete ปกติ", regular, _ratio(regular, complete), "หักงานนอกรอบแล้ว")
        + _progress("นอกรอบ", extra, _ratio(extra, complete), "ส่วนย่อยของ RP03")
        + f'<div class="tile" style="margin-top:16px"><div class="spread" style="font-size:18px;margin-bottom:8px">'
          f'<b>Complete เทียบงานรับ</b><b>{_ratio(complete, total):.2f}%</b></div><div class="line"><div class="track">'
          f'<i style="width:{min(_ratio(complete, total), 100):.1f}%"></i></div></div></div></div>'
    )
    parts = [  # (ชื่อ, ยอด, สีอ่อน, สีเข้ม)
        ("ยังไม่ยื่นบิล", v["hist_not_billed"], "#C4606C", "#5B0F1F"),
        ("Reject / ไม่ครบ PO", v["hist_not_po"], "#FFD895", "#F58A07"),
        ("เลื่อนส่ง", v["hist_delayed"], "#5EEAD4", "#115E59"),
    ]
    gap = 0.9 if sum(1 for _, q, _, _ in parts if q > 0) > 1 else 0
    arcs, start = "", 0.0
    for i, (label, qty, light, dark) in enumerate(parts):
        pct = _ratio(qty, not_received)
        if qty > 0:  # ไล่เฉดตามแนวโค้งของส่วนนั้น จากอ่อนไปเข้ม
            length = max(pct - gap, 0.6)
            steps = max(2, int(length * 2))
            for n in range(steps):
                t = n / (steps - 1)
                color = "#" + "".join(
                    f"{round(int(light[j:j + 2], 16) * (1 - t) + int(dark[j:j + 2], 16) * t):02x}" for j in (1, 3, 5))
                size = length / steps
                arcs += (f'<circle cx="150" cy="150" r="112" fill="none" stroke="{color}" stroke-width="40" pathLength="100" '
                         f'stroke-dasharray="{size + (0.08 if n < steps - 1 else 0):.3f} 100" '
                         f'stroke-dashoffset="-{start + n * size:.3f}" transform="rotate(-90 150 150)"/>')
        start += pct
    # ป้ายชื่อ ยอด และ % ชี้ที่ชิ้นของกราฟ (ไม่มีกล่องรายการ เพราะรายละเอียดอยู่ในการ์ดด้านบนแล้ว)
    labels, start = {1: [], -1: []}, 0.0
    for label, qty, _, dark in parts:
        pct = _ratio(qty, not_received)
        if qty > 0:
            angle = math.radians((start + pct / 2) * 3.6 - 90)
            side = 1 if math.cos(angle) >= 0 else -1
            labels[side].append([150 + 148 * math.sin(angle), angle, label, qty, pct, dark])
        start += pct
    callouts = ""
    for side, group in labels.items():
        group.sort()
        previous = -100
        for item in group:  # กันป้ายฝั่งเดียวกันซ้อนกัน
            item[0] = previous = max(item[0], previous + 56, 28)
        for y, angle, label, qty, pct, dark in group:
            y = min(y, 270)
            x1, y1 = 300 + 132 * math.cos(angle), 150 + 132 * math.sin(angle)
            x2, anchor = 300 + side * 154, "start" if side > 0 else "end"
            tx = x2 + side * 6
            callouts += (f'<polyline points="{x1:.0f},{y1:.0f} {x2 - side * 10:.0f},{y:.0f} {x2:.0f},{y:.0f}" fill="none" stroke="{dark}" stroke-width="2"/>'
                         f'<text x="{tx}" y="{y - 4:.0f}" text-anchor="{anchor}" font-size="16" fill="#333">{label}</text>'
                         f'<text x="{tx}" y="{y + 22:.0f}" text-anchor="{anchor}" font-size="24" font-weight="700" fill="#111218">'
                         f'{_n(qty)} <tspan font-size="16" font-weight="600" fill="{dark}">{pct:.0f}%</tspan></text>')
    later = (
        '<div class="c"><h2>Not Received Breakdown</h2>'
        '<svg viewBox="0 0 600 310" width="100%" style="margin-top:8px">'
        f'<g transform="translate(150 0)"><circle cx="150" cy="150" r="112" fill="none" stroke="#e9edf5" stroke-width="40"/>{arcs}'
        '<circle cx="150" cy="150" r="80" fill="#F8FAFF"/>'
        f'<text x="150" y="155" text-anchor="middle" font-size="52" font-weight="700" fill="#0F172A">{_n(not_received)}</text>'
        '<text x="150" y="188" text-anchor="middle" font-size="18" fill="#777a86">Pallets</text></g>'
        f'{callouts}</svg></div>'
    )
    body = (
        f'<style>{NIGHT_CARD_CSS}</style>'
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


PMA_TYPE_MAP = {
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


PMA_TYPE_ALIASES = ("Pallets PMA TYP", "PMA TYP", "PMA TYPE", "PMA Type", "Product Type", "ประเภท PMA")
PMA_CODE_ALIASES = ("PMA", "PMA Code", "PMA No", "PMA Number")


def _pma_groups_of(frame, by_item):
    """ชื่อกลุ่ม PMA ของแต่ละแถว: คอลัมน์ในไฟล์เอง ถ้าไม่มีให้เทียบรหัส Item กับ RP01 · คืน None ถ้าหาไม่ได้"""
    type_col = _optional_column(frame, PMA_TYPE_ALIASES)
    if type_col:
        return frame[type_col].map(lambda v: str(v).strip() if pd.notna(v) and str(v).strip() else "ไม่พบประเภท")
    code_col = _optional_column(frame, PMA_CODE_ALIASES)
    if code_col:
        def mapped(value):
            try:
                return PMA_TYPE_MAP.get(int(float(value)), "ไม่พบประเภท")
            except (TypeError, ValueError):
                return "ไม่พบประเภท"
        return frame[code_col].map(mapped)
    item_col = _item_column(frame, "Item Code")
    if item_col is None or not by_item:
        return None
    return frame[item_col].map(lambda v: by_item.get(_norm_key(v).casefold(), "ไม่พบประเภท"))


def _pma_groups_by_file(files):
    """ยอดพาเลทแยกกลุ่ม PMA · done = ยอดเต็ม RP01 16.00, left = คงเหลือ RP01 22.00 (การ์ด Complete ใช้ done - left)"""
    result = {}
    for side, key, label in (("done", "rp01_1610", "RP01 16.00"), ("left", "rp01_2200", "RP01 22.00")):
        if files.get(key) is None:
            continue
        try:
            frame = _read_report(files[key], ["Pallets Qty"])
            groups = _pma_groups_of(frame, {})
            if groups is None:
                result[side] = {"error": f"ไม่พบคอลัมน์ PMA ใน {label}"}
                continue
            qty = pd.to_numeric(frame[_column(frame, "Pallets Qty")], errors="coerce").fillna(0)
            ranked = qty.groupby(groups).sum().sort_values(ascending=False)
            result[side] = [[str(name), float(value)] for name, value in ranked.items() if value]
        except Exception as exc:
            result[side] = {"error": f"อ่านยอด PMA จาก {label} ไม่สำเร็จ: {exc}"}
    return result


def _morning_pma_from_rp42(files):
    """ยอด PMA หน้า Morning จาก RP42 · done = Verified + Receiving Started, left = InTransit + สถานะว่าง"""
    if files.get("rp42") is None:
        return {}
    frame = _read_report(files["rp42"], ["Pallets Qty", "ASN_STATUS_DESC"])
    # RP42 ที่ไม่มีคอลัมน์ PMA: เทียบรหัส Item กับ RP01 16.00
    by_item = {}
    if files.get("rp01_1610") is not None:
        rp01 = _read_report(files["rp01_1610"], ["Pallets Qty"])
        rp01_groups = _pma_groups_of(rp01, {})
        item_col = _item_column(rp01, "Item Name")
        if rp01_groups is not None and item_col is not None:
            by_item = {_norm_key(item).casefold(): group for item, group in zip(rp01[item_col], rp01_groups)
                       if _norm_key(item)}
    groups = _pma_groups_of(frame, by_item)
    if groups is None:
        error = {"error": "ไม่พบคอลัมน์ PMA ใน RP42 และเทียบ Item กับ RP01 ไม่ได้"}
        return {"done": error, "left": error}
    status = frame[_column(frame, "ASN_STATUS_DESC")].fillna("").astype(str).str.strip().str.casefold()
    # แถวสรุปยอดท้ายรายงานไม่มีทั้ง Item และ P/O จึงไม่นับเป็นสถานะว่าง
    detail = pd.Series(False, index=frame.index)
    for column in (_item_column(frame, "Item Name"), _optional_column(frame, ("P/O",))):
        if column is not None:
            detail |= frame[column].map(_norm_key).ne("")
    status = status.mask(status.eq("") & ~detail, "summary")
    qty = pd.to_numeric(frame[_column(frame, "Pallets Qty")], errors="coerce").fillna(0)
    result = {}
    for side, statuses in (("done", {"verified", "receiving verified", "receiving started"}),
                           ("left", {"intransit", ""})):
        mask = status.isin(statuses)
        ranked = qty[mask].groupby(groups[mask]).sum().sort_values(ascending=False)
        result[side] = [[str(name), float(value)] for name, value in ranked.items() if value]
    return result


def _save_pma(page, report_date, data, source="rp01"):
    store = _load_report_store_for_save()
    records = store.setdefault("records", {})
    key = f"{page}:{report_date}"
    saved = (records.get(key) or {}).get("pma_groups") or {}
    saved = saved if saved.get("source") == source else {}
    # Import ทีละไฟล์ได้ ฝั่งที่ไม่ได้ Import รอบนี้คงค่าเดิม
    records[key] = {**(records.get(key) or {}), "pma_groups": {**saved, **data, "source": source}}
    _write_report_store(store)


def _pma_block(data, side, accent, source="rp01", height=200):
    """กราฟเส้นยอดแยกกลุ่ม PMA ในการ์ดหน้า Morning / Night"""
    saved = data if data and data.get("source") == source else {}
    if source == "rp42":
        label, rows = "RP42", saved.get(side)
    elif side == "done":
        # RP01 16.00 คือยอดเต็ม · งานที่รับแล้วจะหายจาก RP01 22.00 จึงต้องลบยอดคงเหลือออก ไม่ให้นับซ้ำ
        label, full, left = "RP01 16.00 - 22.00", saved.get("done"), saved.get("left")
        if full is None or left is None:
            rows = None
        elif isinstance(full, dict) or isinstance(left, dict):
            rows = full if isinstance(full, dict) else left
        else:
            remaining = dict(left)
            rows = sorted(([name, value - remaining.get(name, 0)] for name, value in full),
                          key=lambda row: -row[1])
            rows = [row for row in rows if row[1] > 0.0001]
    else:
        label, rows = "RP01 22.00", saved.get("left")
    total = ""
    if rows is None:
        needed = "RP42" if source == "rp42" else "RP01 16.00 และ 22.00" if side == "done" else "RP01 22.00"
        body = f'<div class="mut">นำเข้าไฟล์ {needed} เพื่อดูยอดแยก PMA</div>'
    elif isinstance(rows, dict):
        body = f'<div class="mut">{html.escape(rows.get("error", ""))}</div>'
    elif not rows:
        body = '<div class="mut">ไม่มียอด</div>'
    else:
        total = f'รวม {_n(sum(value for _, value in rows))}'
        body = _pma_line(rows, accent, height=height)
    return (f'<div><div style="display:flex;justify-content:space-between;font-size:13px;font-weight:700">'
            f'<span>PMA จาก {label} (Pallets)</span><span>{total}</span></div>{body}</div>')


def _pma_line(rows, color, width=820, height=200):
    """กราฟเส้นพื้นที่โค้งแบบเดียวกับกราฟรายวัน แต่แกนล่างเป็นชื่อ PMA"""
    values = [value for _, value in rows]
    low, high = min(values), max(values)
    step = (width - 130) / max(1, len(rows) - 1)
    points = [
        (65 + i * step if len(rows) > 1 else width / 2,
         height - 52 - ((value - low) / (high - low) if high > low else 0.5) * (height - 102))
        for i, value in enumerate(values)
    ]
    path = f"M{points[0][0]:.0f},{points[0][1]:.0f}"
    for (x0, y0), (x1, y1) in zip(points, points[1:]):
        middle = (x0 + x1) / 2
        path += f" C{middle:.0f},{y0:.0f} {middle:.0f},{y1:.0f} {x1:.0f},{y1:.0f}"
    gradient = "pma" + color.strip("#")
    parts = [
        f'<defs><linearGradient id="{gradient}" x1="0" y1="0" x2="0" y2="1">'
        f'<stop offset="0" stop-color="{color}" stop-opacity=".35"/>'
        f'<stop offset="1" stop-color="{color}" stop-opacity="0"/></linearGradient></defs>',
        f'<path d="{path} L{points[-1][0]:.0f},{height - 32} L{points[0][0]:.0f},{height - 32} Z" fill="url(#{gradient})"/>',
        f'<path d="{path}" fill="none" stroke="{color}" stroke-width="4"/>',
    ]
    for (x, y), (name, value) in zip(points, rows):
        parts.append(f'<circle cx="{x:.0f}" cy="{y:.0f}" r="8" fill="{color}"/>'
                     f'<rect x="{x - 36:.0f}" y="{y - 42:.0f}" width="72" height="28" rx="14" fill="{color}"/>'
                     f'<text x="{x:.0f}" y="{y - 22:.0f}" text-anchor="middle" font-size="17" font-weight="700" fill="#fff">{_n(value)}</text>'
                     f'<text x="{x:.0f}" y="{height - 8}" text-anchor="middle" font-size="15" fill="#333">{html.escape(name)}</text>')
    return f'<svg viewBox="0 0 {width} {height}" width="100%">{"".join(parts)}</svg>'


def _pma_typ_summary(upload):
    """สรุปประเภท PMA และ Pallets จาก RP01 22.00."""
    if upload is None:
        return []
    frame = _read_report(upload, ["Pallets Qty"])
    type_col = _optional_column(frame, PMA_TYPE_ALIASES)
    pallet_col = _column(frame, "Pallets Qty")
    pma_col = _optional_column(frame, ("PMA", "PMA Code", "PMA No", "PMA Number"))
    if type_col is None and pma_col is None:
        return []
    def _mapped_type(value):
        try:
            return PMA_TYPE_MAP.get(int(float(value)), "ไม่พบประเภท")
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
    # แจ้งวันที่ไม่ตรงกันเป็น popup ครั้งเดียวต่อชุดข้อความ · เปิดได้ทีละ popup จึงรอให้ popup Reject ตรวจก่อน
    if report_date_warnings and not st.session_state.get("_reject_check_popup"):
        seen = st.session_state.setdefault("_date_warnings_seen", [])
        if report_date_warnings not in seen:
            seen.append(report_date_warnings)
            _date_warning_dialog(report_date_warnings)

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
    _render_history_tabs(MORNING_TABS, "morning", ("#F26A21", "#F7B98F", "#FFE3CF"))
    with st.container(border=True, key="morning_panel_table"):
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

    with st.container(border=True, key="morning_panel_edit"):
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
        with st.container(border=True, key="hist_panel_po"):
            with st.container(key="hist_panel_po_head"):
                st.caption("ใส่ PO สำหรับเลื่อนส่ง และวางข้อมูล Reject จาก Excel ระบบจะเทียบกับไฟล์ที่เลือกและจำรายการแยกตามวันที่")
                source_name = st.selectbox(
                    "เลือก RP01 สำหรับเทียบ PO และ Item",
                    ["RP01 16.10", "RP01 22.00"],
                    key="hist_po_rp01_source",
                    on_change=_autosave_current_report,
                )
            st.markdown(PO_INPUT_CSS, unsafe_allow_html=True)
            po_col1, po_col2 = st.columns([1, 2.6], gap="medium")
            with po_col1, st.container(border=True, key="po_card_delay"):
                st.markdown(_po_input_head(1, "PO เลื่อนส่ง", "หนึ่ง PO ต่อบรรทัด", "#115E59", "#E3F8F3"), unsafe_allow_html=True)
                st.text_area(
                    "PO เลื่อนส่ง",
                    key="hist_delayed_po_input",
                    height=186,
                    placeholder="ตัวอย่าง:\n5011110177\n5011110673",
                    on_change=_autosave_current_report,
                    label_visibility="collapsed",
                )
            with po_col2, st.container(border=True, key="po_card_reject"):
                st.markdown(
                    _po_input_head(2, "Reject", "Copy Excel Reject ตั้งแต่ P/O ถึง Reason Desc.", "#F58A07", "#FFF4DF"),
                    unsafe_allow_html=True,
                )
                st.markdown(REJECT_COLUMN_STRIP, unsafe_allow_html=True)
                st.text_area(
                    "Reject",
                    key="hist_reject_item_input",
                    height=145,
                    placeholder="คลิกตรงนี้ แล้วกด Ctrl+V เพื่อวางข้อมูลจาก Excel",
                    on_change=_mark_reject_pasted,
                    label_visibility="collapsed",
                )
                if st.session_state.get("hist_reject_breakdown"):
                    st.caption("สาเหตุบนการ์ดถูกบันทึกไว้แล้ว ลบข้อความในช่องได้โดยสาเหตุไม่หาย")
                    st.button("ลบสาเหตุ Reject บนการ์ด", key="reject_delete_reasons", on_click=_delete_reject_breakdown)

            rp01_source = uploaded_rp01_1610 if source_name == "RP01 16.10" else uploaded_rp01_2200
            delayed_pos = st.session_state.get("hist_delayed_po_input", "")
            reject_items = st.session_state.get("hist_reject_item_input", "")
            lookup_changed = False
            # สาเหตุที่คำนวณแล้วเก็บไว้ตามวันที่ ถูกแทนเมื่อวางชุดใหม่และจับคู่ได้ หรือกดลบเท่านั้น
            reject_problem, reject_skipped = _reject_paste_check(reject_items)
            show_popup = st.session_state.pop("_reject_check_popup", False)
            if reject_problem:
                st.error(f"ข้อมูล Reject ไม่ครบ ยังไม่นำไปคำนวณ · {reject_problem}")
                if show_popup:
                    _reject_paste_dialog(reject_problem)
            elif reject_skipped:
                st.warning(
                    f"อ่านข้อมูล Reject แล้ว แต่ข้าม {len(reject_skipped)} แถวที่ไม่มี P/O หรือ Item ครบ\n\n"
                    + "\n".join(f"- {line}" for line in reject_skipped[:10])
                    + ("\n- ..." if len(reject_skipped) > 10 else "")
                )
            # เหตุผลที่การ์ดไม่มีสาเหตุ Reject (ว่าง = ไม่มีปัญหา)
            reject_note = ""
            if not reject_items.strip():
                reject_note = "ยังไม่ได้วางข้อมูล Reject ที่เมนู วาง PO"
            elif reject_problem:
                reject_note = f"ข้อมูลที่วางไม่ครบ: {reject_problem}"
            elif uploaded_rp03 is None:
                reject_note = "ต้อง Import RP03 เพื่อจับคู่สาเหตุ"
            else:
                reject_note = "ไม่พบสาเหตุในคอลัมน์ Reason Desc. ของข้อมูลที่วาง"
            if uploaded_rp03 is not None and not reject_problem and reject_items.strip():
                try:
                    breakdown, po_missing = _reject_reasons_from_rp03(uploaded_rp03, reject_items)
                    if po_missing:
                        st.warning("P/O ที่ไม่พบใน RP03 (ไม่นำสาเหตุมาแสดง): " + ", ".join(po_missing))
                    if st.session_state.get("hist_reject_breakdown", "") != breakdown:
                        st.session_state["hist_reject_breakdown"] = breakdown
                        lookup_changed = True
                except Exception as exc:
                    reject_note = f"จับคู่สาเหตุ Reject ไม่สำเร็จ: {exc}"
                    st.error(reject_note)
            st.session_state["_reject_note"] = reject_note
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

                try:
                    reject_keys = [] if reject_problem else _parse_reject_input(reject_items)[0]
                except ValueError as exc:
                    st.error(str(exc))
                    reject_keys = []
                if reject_keys:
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
                            reject_count = len(reject_keys)
                            st.caption(f"Reject: {_format_quantity(reject_value)} Pallets · พบ Item {reject_count - len(reject_missing)}/{reject_count}")
                            if reject_missing:
                                st.warning("Item Reject ที่ไม่พบใน RP01: " + ", ".join(reject_missing))
                            if reject_invalid:
                                st.warning("มี Item ที่ไม่มีค่า TI/HI สำหรับคำนวณ หรือมี TI/HI หลายชุด: " + ", ".join(reject_invalid))
                        except Exception as exc:
                            st.error(f"คำนวณ Reject ไม่สำเร็จ: {exc}")
                elif not reject_problem:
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

        hist_not_recv = hist_not_po + hist_not_billed + (hist_delayed or 0)
        hist_pct_not_recv = (
            (hist_not_recv / hist_total_recv * 100) if hist_total_recv > 0 else 0
        )
        # RP03 Total Case Qty includes off-cycle rows. Subtract that subset to get
        # the regular Complete amount, then add the two parts for the overall total.
        hist_complete_base = max(0, hist_complete - hist_extra_chart)
        hist_complete_base_label = "ตรวจสอบคีย์" if hist_extra is None else f"{hist_complete_base:,}"
        hist_complete_all = hist_complete_base + hist_extra_chart
        hist_complete_all_label = f"{hist_complete_all:,}"


        _render_night_cards(
            hist_date,
            {**{f: st.session_state.get(f, 0) or 0 for f in REPORT_DEFAULTS},
             "reject_breakdown": st.session_state.get("hist_reject_breakdown", ""),
             "reject_note": st.session_state.get("_reject_note", "")},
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
        _render_history_tabs()
        with st.container(border=True, key="hist_panel_table"):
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

        with st.container(border=True, key="hist_panel_edit"):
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
# เว้นที่ท้ายหน้า ไม่ให้ปุ่ม Manage app ของ Streamlit Cloud บังขอบล่างของการ์ด
st.markdown('<div style="height:90px"></div>', unsafe_allow_html=True)

_save_browser_memory()
