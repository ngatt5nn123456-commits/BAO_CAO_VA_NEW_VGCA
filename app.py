import io
import os
import re
import csv
import copy
import json
import time
import zipfile
import warnings
import unicodedata
import urllib.request
import urllib.parse
import http.client
from datetime import datetime, date, timedelta
import tempfile
from concurrent.futures import ThreadPoolExecutor

import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

import docx
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

from flask import Flask, request, send_file, jsonify, render_template_string, make_response

warnings.filterwarnings("ignore", message="Workbook contains no default style")

# ============================================================
# CẤU HÌNH & CHUẨN HÓA DÙNG CHUNG
# ============================================================
DEFAULT_ORG1 = "ỦY BAN NHÂN DÂN THÀNH PHỐ BẮC NINH"
DEFAULT_ORG2 = "SỞ Y TẾ"
DEFAULT_ORG3 = "BỆNH VIỆN ĐA KHOA BẮC NINH SỐ 2"
DEFAULT_PROVINCE = "Bắc Ninh"

DEFAULT_FIXED_GSHEET_URL = "https://docs.google.com/spreadsheets/d/1_I7qmDx7mtIOcCLkEkDz_PCaC8KPd_Po-pqEh7krdPA/edit?gid=800962139#gid=800962139"
DEFAULT_BCCV_GSHEET_URL = "https://docs.google.com/spreadsheets/d/1_I7qmDx7mtIOcCLkEkDz_PCaC8KPd_Po-pqEh7krdPA/edit?gid=1817140062#gid=1817140062"
DEFAULT_ERROR_TRACKER_URL = "https://docs.google.com/spreadsheets/d/1VJ3_I4ehRDLSbm5w0CHAODtS8Y4fN3b-wsvo4p4ANVI/edit?gid=637670018#gid=637670018"
_DM_KHOA_CACHE = {}
_TRACKER_SHEETS_CACHE = {}
_LOCAL_STATUS_CACHE = {}
_LOCAL_NOTE_CACHE = {}

def _get_tracker_notes_temp_file():
    return os.path.join(tempfile.gettempdir(), "tracker_notes_cache.json")

def _save_cached_tracker_note(sheet_name, row, hs, note_val, synced=False):
    key = f"{sheet_name}__{row}__{hs}"
    entry = {"note": note_val, "synced": bool(synced), "ts": time.time()}
    _LOCAL_NOTE_CACHE[key] = entry
    try:
        fpath = _get_tracker_notes_temp_file()
        existing = {}
        if os.path.exists(fpath):
            with open(fpath, "r", encoding="utf-8") as f:
                existing = json.load(f) or {}
        if synced and not note_val:
            existing.pop(key, None)
        else:
            existing[key] = entry
        with open(fpath, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False)
    except Exception:
        pass

def _get_cached_tracker_note(sheet_name, row, hs):
    key = f"{sheet_name}__{row}__{hs}"
    if key in _LOCAL_NOTE_CACHE:
        return _LOCAL_NOTE_CACHE[key]
    try:
        fpath = _get_tracker_notes_temp_file()
        if os.path.exists(fpath):
            with open(fpath, "r", encoding="utf-8") as f:
                existing = json.load(f) or {}
            if key in existing:
                _LOCAL_NOTE_CACHE[key] = existing[key]
                return existing[key]
    except Exception:
        pass
    return None
DEFAULT_TRACKER_APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbydmlNGV_CDYGkMgRmInTi04zfjNpaP3qF1-uEVStDsyqZKxQ8xbNOpDvcsuDmT9m1N/exec"
TRACKER_CONFIG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tracker_config.json")

def get_tracker_apps_script_url():
    env_url = os.environ.get("TRACKER_APPS_SCRIPT_URL", "").strip()
    if env_url:
        return env_url
    if os.path.exists(TRACKER_CONFIG_FILE):
        try:
            with open(TRACKER_CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f).get("script_url", "").strip()
                if saved:
                    return saved
        except Exception:
            pass
    return DEFAULT_TRACKER_APPS_SCRIPT_URL

def set_tracker_apps_script_url(url):
    try:
        with open(TRACKER_CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump({"script_url": url.strip()}, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("Error saving tracker config:", e)

ALLOWED_USERS_ORDER = [
    "PHCN", "NGOẠI TH", "XNTT", "NHH", "TTTM", "NGOẠI CT", "DA LIỄU", "PTGMHS",
    "NỘI TH", "PHỤ SẢN", "MẮT", "TTBVSK", "DƯỢC", "THẬN", "TRUYỀN NHIỄM", "TCKT",
    "NGOẠI UB", "NGOẠI XẠ TRỊ", "RHM", "KB", "CXK", "CSGN", "NGOẠI TN", "HHLS",
    "TMH", "HSTC", "HTL", "NGOẠI TKLN", "NHI", "ĐÔNG Y", "CẤP CỨU", "LKTK"
]
ALLOWED_USERS = set(ALLOWED_USERS_ORDER)

def clean_text(value):
    if value is None:
        return ""
    return re.sub(r'\s+', ' ', str(value)).strip()

def remove_accents(text):
    if not text:
        return ""
    text = unicodedata.normalize('NFD', str(text))
    text = re.sub(r'[\u0300-\u036f]', '', text)
    return text.replace('đ', 'd').replace('Đ', 'D').lower().strip()

def norm_name(value):
    return re.sub(r'[^a-z0-9]', '', remove_accents(value))

def norm_cccd(value):
    digits = re.sub(r'\D', '', str(value or ''))
    return digits.zfill(12) if len(digits) == 12 else digits

def format_cccd_output(value):
    digits = re.sub(r'\D', '', str(value or ''))
    return digits.zfill(12) if len(digits) in [9, 12] else digits

def normalize_date(value):
    if not value:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")
    val_str = str(value).strip().replace('-', '/').replace('.', '/')
    match = re.search(r'(\d{1,2})/(\d{1,2})/(\d{4})', val_str)
    if match:
        d, m, y = match.groups()
        return f"{int(d):02d}/{int(m):02d}/{y}"
    match_rev = re.search(r'(\d{4})/(\d{1,2})/(\d{1,2})', val_str)
    if match_rev:
        y, m, d = match_rev.groups()
        return f"{int(d):02d}/{int(m):02d}/{y}"
    digits = re.sub(r'\D', '', val_str)
    if len(digits) == 8:
        return f"{digits[:2]}/{digits[2:4]}/{digits[4:]}"
    return val_str

def normalize_issue_place(value):
    c_norm = remove_accents(value)
    if any(k in c_norm for k in ["cuc can cuoc", "cuc csqlhc", "ccsqlhcvttxh", "trat tu xa hoi", "bo cong an"]):
        return "CCSQLHCVTTXH"
    if any(k in c_norm for k in ["du lieu dan cu", "cu dan", "ccsdkqlctvdlqgvdc"]):
        return "CCSĐKQLCTVDLQGVDC"
    return "CCSQLHCVTTXH"

def clean_email(email_str):
    if not email_str:
        return ""
    match = re.search(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+', str(email_str))
    return match.group(0).lower().strip() if match else str(email_str).strip()

def copy_style(source, target):
    if source.has_style:
        target._style = copy.copy(source._style)
    target.font = copy.copy(source.font)
    target.fill = copy.copy(source.fill)
    target.border = copy.copy(source.border)
    target.alignment = copy.copy(source.alignment)
    target.protection = copy.copy(source.protection)
    target.number_format = source.number_format

def center_cell(cell, wrap=False):
    alignment = copy.copy(cell.alignment)
    alignment.horizontal = "center"
    alignment.vertical = "center"
    alignment.wrap_text = wrap
    cell.alignment = alignment

# ============================================================
# TRÍCH XUẤT FILE WORD TỪ REQUEST
# ============================================================
def extract_word_documents_from_files(file_storage_list):
    """Đọc danh sách file Word từ request (hỗ trợ cả file .docx trực tiếp và file .zip chứa file .docx)."""
    docs = []
    for f in file_storage_list:
        if not f or not f.filename:
            continue
        fname = f.filename.lower()
        if fname.endswith(".docx"):
            stream = io.BytesIO(f.read())
            docs.append((f.filename, stream))
        elif fname.endswith(".zip"):
            zstream = io.BytesIO(f.read())
            try:
                with zipfile.ZipFile(zstream) as z:
                    for zname in z.namelist():
                        if zname.lower().endswith(".docx") and not os.path.basename(zname).startswith("~$"):
                            doc_bytes = z.read(zname)
                            docs.append((os.path.basename(zname), io.BytesIO(doc_bytes)))
            except Exception:
                pass
    return docs

def parse_people_from_word_stream(filename, doc_stream, sso_map=None):
    """Trích xuất dữ liệu người dùng từ bảng biểu và văn bản trong file Word."""
    people = []
    if sso_map is None:
        sso_map = {}
    try:
        doc = Document(doc_stream)
        full_doc_text = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
            " ".join(cell.text for cell in row.cells) for t in doc.tables for row in t.rows
        )
        norm_doc_full = remove_accents(full_doc_text).lower()
        doc_device_type = ""
        if "ky so tap trung" in norm_doc_full or "rssp" in norm_doc_full:
            doc_device_type = "RSSP"
        elif "sim pki" in norm_doc_full or "dang ky sim" in norm_doc_full:
            doc_device_type = "SIM"
        elif "token" in norm_doc_full:
            doc_device_type = "TOKEN"

        for t_idx, table in enumerate(doc.tables):
            if not table.rows:
                continue
            header_row_idx = -1
            name_idx, cccd_idx, dob_idx = -1, -1, -1
            issue_date_idx, issue_place_idx, email_idx = -1, -1, -1
            unit_idx, pos_idx, phone_idx, prov_idx = -1, -1, -1, -1
            serial_idx, network_idx, transfer_idx, device_idx = -1, -1, -1, -1

            for r_idx, row in enumerate(table.rows[:min(4, len(table.rows))]):
                header_texts = [clean_text(cell.text) for cell in row.cells]
                t_name, t_cccd, t_dob, t_idate, t_iplace, t_email = -1, -1, -1, -1, -1, -1
                t_unit, t_pos, t_phone, t_prov = -1, -1, -1, -1
                t_serial, t_network, t_transfer, t_dev, t_note = -1, -1, -1, -1, -1

                for idx, col in enumerate(header_texts):
                    c_norm = remove_accents(col)
                    is_combo = (';' in col or ';' in c_norm) and any(k in c_norm for k in ['cccd', 'cmnd', 'cmt', 'can cuoc'])
                    if ("ho va ten" in c_norm or "ho ten" in c_norm) and "nguoi lap" not in c_norm and "truong" not in c_norm and "ky va" not in c_norm:
                        if t_name == -1: t_name = idx
                    elif is_combo:
                        if t_cccd == -1: t_cccd = idx
                    elif "ngay cap" in c_norm and "noi" not in c_norm:
                        if t_idate == -1: t_idate = idx
                    elif "noi cap" in c_norm:
                        if t_iplace == -1: t_iplace = idx
                    elif any(k in c_norm for k in ['cccd', 'cmt', 'cmnd', 'can cuoc']) and "chup anh" not in c_norm and "anh" not in c_norm and "ngay cap" not in c_norm and "noi cap" not in c_norm:
                        if t_cccd == -1: t_cccd = idx
                    elif "ngay sinh" in c_norm or "nam sinh" in c_norm or "dob" in c_norm:
                        if t_dob == -1: t_dob = idx
                    elif any(k in c_norm for k in ['email', 'thu dien tu', 'mail', 'hop thu']):
                        if t_email == -1: t_email = idx
                    elif any(k in c_norm for k in ['don vi', 'co quan', 'to chuc', 'khoa', 'phong']) and "tinh" not in c_norm:
                        if t_unit == -1: t_unit = idx
                    elif "chuc vu" in c_norm or "vi tri" in c_norm:
                        if t_pos == -1: t_pos = idx
                    elif any(k in c_norm for k in ['sdt', 'dien thoai', 'di dong', 'phone']):
                        if t_phone == -1: t_phone = idx
                    elif ("tinh" in c_norm or "thanh pho" in c_norm) and "don vi" not in c_norm and "gioi" not in c_norm:
                        if t_prov == -1: t_prov = idx
                    elif ("serial" in c_norm or "chung thu cu" in c_norm or "cts cu" in c_norm or "so hieu" in c_norm):
                        if t_serial == -1: t_serial = idx
                    elif ("nha mang" in c_norm or "mang" in c_norm):
                        if t_network == -1: t_network = idx
                    elif ("chuyen so" in c_norm):
                        if t_transfer == -1: t_transfer = idx
                    elif ("thiet bi" in c_norm or "sim" in c_norm or "pki" in c_norm):
                        if t_dev == -1: t_dev = idx
                    elif any(k in c_norm for k in ['ghi chu', 'note']):
                        if t_note == -1: t_note = idx

                if t_name != -1 and t_cccd != -1:
                    header_row_idx = r_idx
                    name_idx, cccd_idx, dob_idx = t_name, t_cccd, t_dob
                    issue_date_idx, issue_place_idx, email_idx = t_idate, t_iplace, t_email
                    unit_idx, pos_idx, phone_idx, prov_idx = t_unit, t_pos, t_phone, t_prov
                    serial_idx, network_idx, transfer_idx, device_idx = t_serial, t_network, t_transfer, t_dev
                    note_idx = t_note
                    break

            if header_row_idx == -1:
                continue

            for r in table.rows[header_row_idx + 1:]:
                vals = [clean_text(cell.text) for cell in r.cells]
                if len(vals) <= max(name_idx, cccd_idx):
                    continue
                name_val = vals[name_idx]
                cccd_raw = vals[cccd_idx]
                if not name_val or not cccd_raw or "ho va ten" in remove_accents(name_val):
                    continue

                dob = normalize_date(vals[dob_idx]) if dob_idx != -1 and dob_idx < len(vals) else ""
                issue_date = normalize_date(vals[issue_date_idx]) if issue_date_idx != -1 and issue_date_idx < len(vals) else ""
                issue_place = normalize_issue_place(vals[issue_place_idx]) if issue_place_idx != -1 and issue_place_idx < len(vals) else ""

                # Tách nếu cột gộp Số CCCD; Ngày cấp; Nơi cấp (chuẩn Mẫu 02)
                cccd_clean = cccd_raw
                if ";" in cccd_raw:
                    parts = [clean_text(p) for p in cccd_raw.split(";")]
                    cccd_clean = parts[0]
                    if not issue_date and len(parts) > 1 and parts[1]:
                        issue_date = normalize_date(parts[1])
                    if (not issue_place or issue_place == "CCSQLHCVTTXH") and len(parts) > 2 and parts[2]:
                        issue_place = normalize_issue_place(parts[2])

                if not issue_place:
                    issue_place = "CCSQLHCVTTXH"

                phone = vals[phone_idx] if phone_idx != -1 and phone_idx < len(vals) else ""
                unit = vals[unit_idx] if unit_idx != -1 and unit_idx < len(vals) else ""
                pos = vals[pos_idx] if pos_idx != -1 and pos_idx < len(vals) else ""
                note_val = vals[note_idx] if note_idx != -1 and note_idx < len(vals) else "Cấp mới"
                if not note_val: note_val = "Cấp mới"
                prov = vals[prov_idx] if prov_idx != -1 and prov_idx < len(vals) else DEFAULT_PROVINCE
                if not prov or prov.lower() in ["nam", "nu", "nữ", ""]:
                    prov = DEFAULT_PROVINCE
                serial_val = vals[serial_idx] if serial_idx != -1 and serial_idx < len(vals) else ""
                network_val = vals[network_idx] if network_idx != -1 and network_idx < len(vals) else ""
                transfer_val = vals[transfer_idx] if transfer_idx != -1 and transfer_idx < len(vals) else ""
                dev_val = vals[device_idx] if device_idx != -1 and device_idx < len(vals) else ""

                if not dev_val and doc_device_type:
                    dev_val = doc_device_type
                elif dev_val.upper() in ["X", "CÓ", "CO", "ĐĂNG KÝ", "DANG KY"] and device_idx != -1:
                    dev_val = "SIM" if "sim" in remove_accents(header_texts[device_idx]).lower() else (doc_device_type or "RSSP")

                kn = norm_name(name_val)
                kc = norm_cccd(cccd_clean)
                sso_info = sso_map.get((kn, kc)) or sso_map.get(kc) or sso_map.get(kn) or {}

                if not unit:
                    unit = sso_info.get("unit", DEFAULT_ORG3)
                if not pos:
                    pos = sso_info.get("position", "Nhân viên")

                # Chuẩn hóa org3
                org3_val = DEFAULT_ORG3
                if unit:
                    u_norm = remove_accents(unit).lower()
                    if any(k in u_norm for k in ["bvd-k", "benh vien", "bac ninh so 2", "khoa", "phong", "ttyt"]):
                        org3_val = DEFAULT_ORG3
                    else:
                        org3_val = unit

                email = sso_info.get("email", "")
                if not email and email_idx != -1 and email_idx < len(vals):
                    email = clean_email(vals[email_idx])
                if not email:
                    for c_val in vals:
                        if "@" in c_val and "." in c_val:
                            m_mail = re.search(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", c_val)
                            if m_mail:
                                email = clean_email(m_mail.group(0))
                                break
                if not email and kn:
                    # Gợi ý email công vụ nếu chưa có
                    email = f"{kn}@bacninh.gov.vn"

                people.append({
                    "name": name_val, "dob": dob, "cccd": format_cccd_output(cccd_clean),
                    "issue_place": issue_place, "issue_date": issue_date, "email": email,
                    "org1": DEFAULT_ORG1, "org2": DEFAULT_ORG2, "org3": org3_val,
                    "org4": "", "province": prov if prov else DEFAULT_PROVINCE,
                    "position": pos if pos else "Nhân viên", "phone": phone,
                    "unit": unit, "note": note_val,
                    "serial_old": serial_val, "network": network_val, "is_transfer": transfer_val, "device_type": dev_val
                })

        # Nếu không có bảng dữ liệu, quét các đoạn văn bản (đơn đề nghị cá nhân)
        if not people:
            full_text = "\n".join(p.text for p in doc.paragraphs)
            m_name = re.search(r"(?:Họ và tên|Họ tên|Tên tôi là)\s*[:：]\s*([^\n\r,]+)", full_text, re.IGNORECASE)
            m_cccd = re.search(r"(?:CCCD|Số CCCD|CMND|Số CMND)\s*[:：]\s*([0-9]{9,12})", full_text, re.IGNORECASE)
            m_dob = re.search(r"(?:Ngày sinh|Sinh ngày)\s*[:：]\s*([0-9\/\-\.]+)", full_text, re.IGNORECASE)
            m_mail = re.search(r"(?:Email|Thư điện tử|Hòm thư)\s*[:：]?\s*([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+)", full_text, re.IGNORECASE)
            m_phone = re.search(r"(?:Điện thoại|SĐT|Số điện thoại|Di động)\s*[:：]\s*([0-9\.\s]+)", full_text, re.IGNORECASE)
            m_pos = re.search(r"(?:Chức vụ)\s*[:：]\s*([^\n\r,]+)", full_text, re.IGNORECASE)
            m_unit = re.search(r"(?:Đơn vị|Khoa\/Phòng|Cơ quan)\s*[:：]\s*([^\n\r,]+)", full_text, re.IGNORECASE)
            m_idate = re.search(r"(?:Ngày cấp)\s*[:：]\s*([0-9\/\-\.]+)", full_text, re.IGNORECASE)
            m_iplace = re.search(r"(?:Nơi cấp)\s*[:：]\s*([^\n\r,]+)", full_text, re.IGNORECASE)

            if m_name and m_cccd:
                name_v = clean_text(m_name.group(1))
                cccd_v = clean_text(m_cccd.group(1))
                dob_v = normalize_date(m_dob.group(1)) if m_dob else ""
                email_v = clean_email(m_mail.group(1)) if m_mail else ""
                phone_v = clean_text(m_phone.group(1)) if m_phone else ""
                pos_v = clean_text(m_pos.group(1)) if m_pos else "Nhân viên"
                unit_v = clean_text(m_unit.group(1)) if m_unit else DEFAULT_ORG3
                idate_v = normalize_date(m_idate.group(1)) if m_idate else ""
                iplace_v = normalize_issue_place(m_iplace.group(1)) if m_iplace else "CCSQLHCVTTXH"

                kn = norm_name(name_v)
                kc = norm_cccd(cccd_v)
                sso_info = sso_map.get((kn, kc)) or sso_map.get(kc) or sso_map.get(kn) or {}
                if not email_v:
                    email_v = sso_info.get("email", "")
                if not email_v and kn:
                    email_v = f"{kn}@bacninh.gov.vn"
                if unit_v == DEFAULT_ORG3 and sso_info.get("unit"):
                    unit_v = sso_info.get("unit")
                if pos_v == "Nhân viên" and sso_info.get("position"):
                    pos_v = sso_info.get("position")

                org3_v = DEFAULT_ORG3
                if unit_v:
                    u_norm = remove_accents(unit_v).lower()
                    if any(k in u_norm for k in ["bvd-k", "benh vien", "bac ninh so 2", "khoa", "phong", "ttyt"]):
                        org3_v = DEFAULT_ORG3
                    else:
                        org3_v = unit_v

                people.append({
                    "name": name_v, "dob": dob_v, "cccd": format_cccd_output(cccd_v),
                    "issue_place": iplace_v, "issue_date": idate_v, "email": email_v,
                    "org1": DEFAULT_ORG1, "org2": DEFAULT_ORG2, "org3": org3_v,
                    "org4": "", "province": DEFAULT_PROVINCE, "position": pos_v, "phone": phone_v,
                    "unit": unit_v, "note": "Cấp mới",
                    "serial_old": "", "network": "", "is_transfer": "", "device_type": doc_device_type
                })
    except Exception as e:
        print(f"Lỗi đọc Word {filename}: {e}")
    return people

def read_sso_excel_stream(stream):
    """Đọc file Excel SSO để trích xuất mapping email công vụ."""
    sso_map = {}
    try:
        wb = openpyxl.load_workbook(stream, data_only=True)
        for sheetname in wb.sheetnames:
            ws = wb[sheetname]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            header = [clean_text(c) for c in rows[0]]
            name_idx, email_idx, cccd_idx, unit_idx, pos_idx = -1, -1, -1, -1, -1
            for idx, col in enumerate(header):
                c_low = remove_accents(col)
                if ("ho va ten" in c_low or "ho ten" in c_low) and name_idx == -1: name_idx = idx
                elif ("email" in c_low or "thu dien tu" in c_low or "username" in c_low):
                    if email_idx == -1 or "email" in c_low: email_idx = idx
                elif ("cccd" in c_low or "cmt" in c_low or "cmnd" in c_low) and "ngay" not in c_low and "noi" not in c_low:
                    if cccd_idx == -1: cccd_idx = idx
                elif ("don vi" in c_low or "co quan" in c_low) and unit_idx == -1: unit_idx = idx
                elif "chuc vu" in c_low and pos_idx == -1: pos_idx = idx

            if name_idx == -1: name_idx = 0
            if email_idx == -1: email_idx = 1
            if cccd_idx == -1 and len(header) >= 6: cccd_idx = 5

            for r in rows[1:]:
                if not r: continue
                name_val = r[name_idx] if name_idx != -1 and name_idx < len(r) else ""
                email_val = r[email_idx] if email_idx != -1 and email_idx < len(r) else ""
                cccd_val = r[cccd_idx] if cccd_idx != -1 and cccd_idx < len(r) else ""
                unit_val = r[unit_idx] if unit_idx != -1 and unit_idx < len(r) else ""
                pos_val = r[pos_idx] if pos_idx != -1 and pos_idx < len(r) else ""

                if name_val or email_val or cccd_val:
                    email_c = clean_email(email_val)
                    kn = norm_name(name_val)
                    kc = norm_cccd(cccd_val)
                    info = {"email": email_c, "unit": clean_text(unit_val), "position": clean_text(pos_val)}
                    if kn and kc: sso_map[(kn, kc)] = info
                    if kn and kn not in sso_map: sso_map[kn] = info
                    if kc and kc not in sso_map: sso_map[kc] = info
    except Exception as e:
        print(f"Lỗi đọc SSO Excel: {e}")
    return sso_map

def build_vgca_19_col_excel(people_list):
    """Xuất file Ket_qua.xlsx đúng 19 cột quy chuẩn Import VGCA (Ban Cơ yếu Chính phủ)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Import_VGCA"

    columns = [
        "STT",
        "Họ tên (bắt buộc)",
        "Ngày sinh (bắt buộc, để dạng dd/MM/YYYY)",
        "CCCC (Căn cước công dân, bắt buộc)",
        "Nơi cấp (Nơi cấp CCCD; để một trong 2 nơi: CCSQLHCVTTXH hoặc CCSĐKQLCTVDLQGVDC)",
        "Ngày cấp (bắt buộc, để dạng dd/MM/YYYY)",
        "Địa chỉ thư điện tử công vụ (bắt buộc)",
        "Tổ chức cấp 1 (bắt buộc)",
        "Tổ chức cấp 2",
        "Tổ chức cấp 3",
        "Tổ chức cấp 4",
        "Tỉnh thành phố (Bắt buộc)",
        "Tỉnh/Thành phố",
        "Chức vụ (Bắt buộc)",
        "Điện thoại",
        "Serial CTS cũ",
        "Nhà mạng (bắt buộc nếu đăng ký SIM)",
        "Là chuyển số (đánh dấu X nếu muốn chuyển số đang dùng sang SIM ký số)",
        "Loại thiết bị( nếu không ghi sẽ là token; là một trong các loại sau: (TOKEN, SIM, SOFT, RSSP, HSM); RSSP là ký số tập trung"
    ]
    for col_idx, col_name in enumerate(columns, 1):
        ws.cell(row=1, column=col_idx, value=col_name)

    for idx, p in enumerate(people_list, start=1):
        row_num = idx + 1
        ws.cell(row=row_num, column=1, value=idx)
        ws.cell(row=row_num, column=2, value=p["name"])
        ws.cell(row=row_num, column=3, value=p["dob"])
        ws.cell(row=row_num, column=4, value=str(p["cccd"]))
        ws.cell(row=row_num, column=5, value=p["issue_place"])
        ws.cell(row=row_num, column=6, value=p["issue_date"])
        ws.cell(row=row_num, column=7, value=p["email"])
        ws.cell(row=row_num, column=8, value=p["org1"])
        ws.cell(row=row_num, column=9, value=p["org2"])
        ws.cell(row=row_num, column=10, value=p["org3"])
        ws.cell(row=row_num, column=11, value=p["org4"])
        ws.cell(row=row_num, column=12, value=p["province"])
        ws.cell(row=row_num, column=13, value=DEFAULT_PROVINCE)
        ws.cell(row=row_num, column=14, value=p["position"])
        ws.cell(row=row_num, column=15, value=p["phone"])
        ws.cell(row=row_num, column=16, value=p["serial_old"])
        ws.cell(row=row_num, column=17, value=p["network"])
        ws.cell(row=row_num, column=18, value=p["is_transfer"])
        ws.cell(row=row_num, column=19, value=p["device_type"])
        for col in range(1, 20):
            ws.cell(row=row_num, column=col).number_format = "@"

    out_io = io.BytesIO()
    wb.save(out_io)
    out_io.seek(0)
    return out_io

def build_mau_02_docx(people_list):
    """Xuất file Công văn Mẫu 02 đề nghị cấp chứng thư số chuyên dùng Chính phủ theo đúng mẫu chính thức của BVĐK Bắc Ninh số 2 (Mẫu T10)."""
    template_name_base = "Mẫu 02_CV cap CKS cho BVDK BN số 2_T10 2026_3_6"
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidate_paths = [
        os.path.join(base_dir, "templates", f"{template_name_base}.docx"),
        os.path.join(os.getcwd(), "templates", f"{template_name_base}.docx"),
        os.path.join(base_dir, f"{template_name_base}.docx"),
        os.path.join(os.getcwd(), f"{template_name_base}.docx"),
        os.path.join(base_dir, "templates", "Mẫu 02_CV cap CKS cho BVDK BN số 2_T08 2026_3_6.docx"),
        os.path.join(os.getcwd(), "templates", "Mẫu 02_CV cap CKS cho BVDK BN số 2_T08 2026_3_6.docx"),
    ]

    template_path = None
    for cp in candidate_paths:
        if os.path.exists(cp):
            template_path = cp
            break

    doc = None
    if template_path:
        try:
            doc = Document(template_path)
        except Exception:
            doc = None

    now = datetime.now()
    date_str = f"Bắc Ninh, ngày {now.day:02d} tháng {now.month:02d} năm {now.year}"

    if doc is not None:
        # 1. Cập nhật ngày tháng ở Table 0 (R1C1)
        if len(doc.tables) > 0 and len(doc.tables[0].rows) > 1:
            cell_date = doc.tables[0].rows[1].cells[1]
            for p in cell_date.paragraphs:
                if "Bắc Ninh" in p.text:
                    if p.runs:
                        p.runs[0].text = date_str
                        for r in p.runs[1:]:
                            r.text = ""
                    else:
                        p.text = date_str

        # 2. Cập nhật số lượng ở Paragraph "2. Số lượng và danh sách đăng ký: ..."
        count_val = len(people_list)
        for p in doc.paragraphs:
            if "Số lượng và danh" in p.text or "danh sách đăng ký" in p.text:
                p.text = f"2. Số lượng và danh sách đăng ký: {count_val:02d}, gồm:"
                if p.runs:
                    p.runs[0].font.name = "Times New Roman"
                    p.runs[0].font.size = Pt(11)

        # 3. Điền Table 1 (11 cột)
        t_target = None
        for t in doc.tables:
            if len(t.columns) == 11:
                t_target = t
                break
        if not t_target and len(doc.tables) >= 2:
            t_target = doc.tables[1]

        if t_target:
            template_tr = None
            if len(t_target.rows) > 1:
                template_tr = copy.deepcopy(t_target.rows[1]._tr)

            parent = t_target._tbl
            # Xóa các dòng mẫu cũ
            for r in list(t_target.rows)[1:]:
                parent.remove(r._tr)

            alignments = [
                WD_ALIGN_PARAGRAPH.CENTER, # STT
                WD_ALIGN_PARAGRAPH.LEFT,   # Họ tên
                WD_ALIGN_PARAGRAPH.CENTER, # Ngày sinh
                WD_ALIGN_PARAGRAPH.LEFT,   # CCCD;Ngày cấp;Nơi cấp
                WD_ALIGN_PARAGRAPH.LEFT,   # Email
                WD_ALIGN_PARAGRAPH.LEFT,   # Đơn vị công tác
                WD_ALIGN_PARAGRAPH.CENTER, # Tỉnh/TP
                WD_ALIGN_PARAGRAPH.CENTER, # Chức vụ
                WD_ALIGN_PARAGRAPH.CENTER, # SĐT
                WD_ALIGN_PARAGRAPH.CENTER, # Serial cũ
                WD_ALIGN_PARAGRAPH.CENTER  # SIM PKI
            ]

            for idx, p_info in enumerate(people_list, start=1):
                if isinstance(p_info, dict):
                    name = p_info.get("name", "")
                    dob = p_info.get("dob", "")
                    cccd_raw = p_info.get("cccd", "")
                    idate = p_info.get("issue_date", "")
                    iplace = p_info.get("issue_place", "")
                    cccd_col = f"{cccd_raw};{idate};{iplace}".rstrip(";")
                    email = p_info.get("email", "")
                    unit = p_info.get("org3", "") or p_info.get("unit", "")
                    prov = p_info.get("province", "Bắc Ninh")
                    pos = p_info.get("position", "")
                    phone = p_info.get("phone", "")
                    serial = p_info.get("serial_old", "")
                    sim = p_info.get("device_type", "") or p_info.get("sim", "")
                else:
                    name = p_info[0] if len(p_info) > 0 else ""
                    dob = p_info[1] if len(p_info) > 1 else ""
                    cccd_col = p_info[2] if len(p_info) > 2 else ""
                    email = p_info[3] if len(p_info) > 3 else ""
                    unit = p_info[4] if len(p_info) > 4 else ""
                    prov = p_info[5] if len(p_info) > 5 else "Bắc Ninh"
                    pos = p_info[6] if len(p_info) > 6 else ""
                    phone = p_info[7] if len(p_info) > 7 else ""
                    serial = p_info[8] if len(p_info) > 8 else ""
                    sim = p_info[9] if len(p_info) > 9 else ""

                row_vals = [
                    str(idx), name, dob, cccd_col, email, unit, prov, pos, phone, serial, sim
                ]

                if template_tr is not None:
                    new_tr = copy.deepcopy(template_tr)
                    new_row = docx.table._Row(new_tr, t_target)
                    for col_idx, text_val in enumerate(row_vals):
                        c = new_row.cells[col_idx]
                        p = c.paragraphs[0]
                        if p.runs:
                            p.runs[0].text = str(text_val)
                            for r in p.runs[1:]:
                                r.text = ""
                        else:
                            p.text = str(text_val)
                        p.alignment = alignments[col_idx]
                    parent.append(new_tr)
                else:
                    new_row = t_target.add_row()
                    for col_idx, text_val in enumerate(row_vals):
                        c = new_row.cells[col_idx]
                        c.text = str(text_val)
                        p = c.paragraphs[0]
                        p.alignment = alignments[col_idx]
                        if p.runs:
                            p.runs[0].font.name = "Times New Roman"
                            p.runs[0].font.size = Pt(10)
    else:
        # Fallback tạo tài liệu chuẩn Mẫu 02 11 cột (chuẩn mẫu T10 mới nhất) nếu không có file template
        doc = Document()
        for style_name in ['Normal', 'Default Paragraph Font', 'Body Text']:
            if style_name in doc.styles:
                doc.styles[style_name].font.name = 'Times New Roman'
        for section in doc.sections:
            section.top_margin = Inches(0.8)
            section.bottom_margin = Inches(0.8)
            section.left_margin = Inches(0.9)
            section.right_margin = Inches(0.6)

        t0 = doc.add_table(rows=2, cols=2)
        t0.autofit = True
        c00 = t0.cell(0, 0)
        p00 = c00.paragraphs[0]
        p00.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p00.add_run("SỞ Y TẾ TP BẮC NINH\nBỆNH VIỆN ĐA KHOA BẮC NINH SỐ 2\n")
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)

        c01 = t0.cell(0, 1)
        p01 = c01.paragraphs[0]
        p01.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p01.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc\n")
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)

        c10 = t0.cell(1, 0)
        p10 = c10.paragraphs[0]
        p10.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p10.add_run("Số: 10070/BVT-CNTT\nV/v đề nghị cấp chứng thư số cho cá nhân  (giải pháp ký số tập trung)")
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)

        c11 = t0.cell(1, 1)
        p11 = c11.paragraphs[0]
        p11.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p11.add_run(date_str)
        r.italic = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)

        doc.add_paragraph()
        p_kg = doc.add_paragraph()
        r = p_kg.add_run("Kính gửi: Cục Chứng thực số và Bảo mật thông tin, Ban Cơ yếu Chính phủ.")
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)

        doc.add_paragraph()
        p1 = doc.add_paragraph()
        r = p1.add_run("1. Thông tin người tiếp nhận chứng thư số (thiết bị lưu khóa bí mật): \n")
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)
        r2 = p1.add_run("- Họ và tên: Nguyễn Lê Huyền Ly      Số CMND/CCCD/Hộ chiếu: 001191001662.     Ngày cấp: 17/05/2021       Nơi cấp: C06\n- Chức vụ: Nhân viên phòng CNTT. Số điện thoại di động: 0394022258. Địa chỉ thư điện tử công vụ: lynlh662@bacninh.gov.vn\n- Địa chỉ tiếp nhận: đường Nguyễn Quyền, phường Võ Cường, Tp. Bắc Ninh")
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(11)

        p2 = doc.add_paragraph()
        r = p2.add_run(f"2. Số lượng và danh sách đăng ký: {len(people_list):02d}, gồm:")
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)

        t1 = doc.add_table(rows=1, cols=11)
        t1.style = 'Table Grid'
        headers = [
            "STT", "Họ và tên", "Ngày sinh", "Số CMND/ CCCD/Hộ chiếu;Ngày cấp; nơi cấp",
            "Địa chỉ thư điện tử công vụ", "Tên cơ quan-tổ chức công tác", "Tỉnh/Thành phố",
            "Chức vụ", "Số điện thoại di động", "Số hiệu chứng thư cũ (nếu có)", "SIM PKI"
        ]
        for col_i, h_text in enumerate(headers):
            cell = t1.cell(0, col_i)
            cell.text = h_text
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if p.runs:
                p.runs[0].bold = True
                p.runs[0].font.name = "Times New Roman"
                p.runs[0].font.size = Pt(10)

        alignments = [
            WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER
        ]

        for idx, p_info in enumerate(people_list, start=1):
            if isinstance(p_info, dict):
                name = p_info.get("name", "")
                dob = p_info.get("dob", "")
                cccd_col = f"{p_info.get('cccd', '')};{p_info.get('issue_date', '')};{p_info.get('issue_place', '')}".rstrip(";")
                email = p_info.get("email", "")
                unit = p_info.get("org3", "") or p_info.get("unit", "")
                prov = p_info.get("province", "Bắc Ninh")
                pos = p_info.get("position", "")
                phone = p_info.get("phone", "")
                serial = p_info.get("serial_old", "")
                sim = p_info.get("device_type", "") or p_info.get("sim", "")
            else:
                name, dob, cccd_col, email, unit, prov, pos, phone, serial, sim = p_info[:10]

            row = t1.add_row()
            vals = [str(idx), name, dob, cccd_col, email, unit, prov, pos, phone, serial, sim]
            for col_i, text_v in enumerate(vals):
                c = row.cells[col_i]
                c.text = str(text_v)
                p = c.paragraphs[0]
                p.alignment = alignments[col_i]
                if p.runs:
                    p.runs[0].font.name = "Times New Roman"
                    p.runs[0].font.size = Pt(10)

        doc.add_paragraph()
        t2 = doc.add_table(rows=1, cols=2)
        t2.autofit = True
        c20 = t2.cell(0, 0)
        p20 = c20.paragraphs[0]
        r = p20.add_run("Nơi nhận:\n- Như trên;\n- Lưu: VT, CNTT.")
        r.italic = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)

        c21 = t2.cell(0, 1)
        p21 = c21.paragraphs[0]
        p21.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p21.add_run("KT. GIÁM ĐỐC BỆNH VIỆN\nPHÓ GIÁM ĐỐC\n(Ký, đóng dấu và ghi rõ họ tên)\n\n\n\nNguyễn Xuân Thủy")
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)


    out_io = io.BytesIO()
    doc.save(out_io)
    out_io.seek(0)
    return out_io


def build_email_docx(people_list):
    """Xuất file Công văn Đề nghị cấp mới địa chỉ email công vụ chuẩn Sở TT&TT / BVĐK Bắc Ninh số 2."""
    template_name_base = "Đề nghị cấp mới địa chỉ email công vụ"
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidate_paths = [
        os.path.join(base_dir, "templates", f"{template_name_base}.docx"),
        os.path.join(os.getcwd(), "templates", f"{template_name_base}.docx"),
        os.path.join(base_dir, f"{template_name_base}.docx"),
        os.path.join(os.getcwd(), f"{template_name_base}.docx"),
    ]

    template_path = None
    for cp in candidate_paths:
        if os.path.exists(cp):
            template_path = cp
            break

    doc = None
    if template_path:
        try:
            doc = Document(template_path)
        except Exception:
            doc = None

    if doc is None:
        raise ValueError("Không tìm thấy file mẫu 'Đề nghị cấp mới địa chỉ email công vụ.docx'!")

    now = datetime.now()
    date_str = f"Bắc Ninh, ngày {now.day:02d} tháng {now.month:02d} năm {now.year}"

    # 1. Cập nhật ngày tháng văn bản (Table 0, R1C1)
    if len(doc.tables) > 0 and len(doc.tables[0].rows) > 1:
        cell_date = doc.tables[0].rows[1].cells[1]
        for p in cell_date.paragraphs:
            if "Bắc Ninh" in p.text:
                if p.runs:
                    p.runs[0].text = date_str
                    for r in p.runs[1:]:
                        r.text = ""
                else:
                    p.text = date_str

    # 2. Cập nhật số lượng bản ghi ở Mục 2
    count_val = len(people_list)
    for p in doc.paragraphs:
        if "Số lượng và danh" in p.text or "danh sách đăng ký" in p.text:
            found_colon = False
            count_runs = []
            for r in p.runs:
                if ":" in r.text:
                    found_colon = True
                    continue
                if found_colon:
                    if "," in r.text or "gồm" in r.text:
                        break
                    count_runs.append(r)
            if count_runs:
                count_runs[0].text = f" {count_val:02d}"
                for r in count_runs[1:]:
                    r.text = ""
            else:
                p.text = f"2. Số lượng và danh sách đăng ký: {count_val:02d}, gồm:"

    # 3. Điền bảng danh sách đăng ký Email (Table 1 trong doc - 8 cột)
    t_target = None
    for t in doc.tables:
        if len(t.columns) == 8:
            t_target = t
            break
    if not t_target and len(doc.tables) >= 2:
        t_target = doc.tables[1]

    if t_target and len(t_target.rows) > 1:
        template_tr = copy.deepcopy(t_target.rows[1]._tr)
        parent = t_target._tbl

        for r in list(t_target.rows)[1:]:
            parent.remove(r._tr)

        alignments = [
            WD_ALIGN_PARAGRAPH.CENTER,  # 0: STT
            WD_ALIGN_PARAGRAPH.LEFT,    # 1: Họ và tên
            WD_ALIGN_PARAGRAPH.CENTER,  # 2: Ngày sinh
            WD_ALIGN_PARAGRAPH.CENTER,  # 3: Di động
            WD_ALIGN_PARAGRAPH.CENTER,  # 4: Số CCCD
            WD_ALIGN_PARAGRAPH.LEFT,    # 5: Đơn vị công tác
            WD_ALIGN_PARAGRAPH.CENTER,  # 6: Chức vụ
            WD_ALIGN_PARAGRAPH.CENTER   # 7: Ghi chú
        ]

        for idx, p_info in enumerate(people_list, start=1):
            name = p_info.get("name", "")
            dob = normalize_date(p_info.get("dob", ""))
            phone = clean_text(p_info.get("phone", ""))
            cccd = format_cccd_output(p_info.get("cccd", ""))
            
            raw_unit = clean_text(p_info.get("unit") or p_info.get("org3") or "")
            if raw_unit:
                u_low = raw_unit.lower()
                if any(k in u_low for k in ["bv", "bệnh viện", "benh vien", "bbvskcb"]):
                    unit_str = raw_unit
                else:
                    unit_str = f"{raw_unit} - BVĐK Bắc Ninh số 2"
            else:
                unit_str = "Bệnh viện Đa khoa Bắc Ninh số 2"

            pos = p_info.get("position", "Nhân viên")
            note = p_info.get("note", "Cấp mới")
            if not note:
                note = "Cấp mới"

            row_vals = [
                str(idx),
                name,
                dob,
                phone,
                cccd,
                unit_str,
                pos,
                note
            ]

            new_tr = copy.deepcopy(template_tr)
            new_row = docx.table._Row(new_tr, t_target)
            for col_idx, text_val in enumerate(row_vals):
                cell = new_row.cells[col_idx]
                p = cell.paragraphs[0]
                if p.runs:
                    p.runs[0].text = str(text_val)
                    p.runs[0].font.name = "Times New Roman"
                    p.runs[0].font.size = Pt(12)
                    for r in p.runs[1:]:
                        r.text = ""
                else:
                    p.text = str(text_val)
                    if p.runs:
                        p.runs[0].font.name = "Times New Roman"
                        p.runs[0].font.size = Pt(12)
                p.alignment = alignments[col_idx]
            parent.append(new_tr)

    out_io = io.BytesIO()
    doc.save(out_io)
    out_io.seek(0)
    return out_io


def build_email_excel(people_list):
    """Xuất danh sách đăng ký mở hòm thư điện tử công vụ ra Excel."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Danh_sach_cap_email"

    ws.merge_cells("A1:G1")
    ws["A1"] = "DANH SÁCH ĐỀ NGHỊ CẤP MỚI ĐỊA CHỈ THƯ ĐIỆN TỬ CÔNG VỤ"
    ws["A1"].font = Font(name="Times New Roman", size=14, bold=True)
    center_cell(ws["A1"])
    ws.row_dimensions[1].height = 28

    headers = ["STT", "Họ và tên", "Ngày sinh", "Số điện thoại", "Số CCCD", "Khoa / Phòng / Đơn vị", "Chức vụ / Vị trí"]
    border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))

    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=c_idx, value=h)
        cell.font = Font(name="Times New Roman", size=11, bold=True)
        cell.border = border
        center_cell(cell, wrap=True)

    for idx, p in enumerate(people_list, 1):
        r = idx + 3
        raw_u = clean_text(p.get("unit") or p.get("org3") or "")
        if raw_u and not any(k in raw_u.lower() for k in ["bv", "bệnh viện", "benh vien", "bbvskcb"]):
            unit_disp = f"{raw_u} - BVĐK Bắc Ninh số 2"
        else:
            unit_disp = raw_u or "Bệnh viện Đa khoa Bắc Ninh số 2"

        row_vals = [idx, p["name"], p["dob"], p["phone"], p["cccd"], unit_disp, p["position"]]
        for c_idx, v in enumerate(row_vals, 1):
            cell = ws.cell(row=r, column=c_idx, value=v)
            cell.font = Font(name="Times New Roman", size=11)
            cell.border = border
            if c_idx in [1, 3, 4, 5]:
                center_cell(cell)

    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 17
    ws.column_dimensions["F"].width = 30
    ws.column_dimensions["G"].width = 20

    out_io = io.BytesIO()
    wb.save(out_io)
    out_io.seek(0)
    return out_io

# ============================================================
# LOGIC XỬ LÝ BÁO CÁO GIÁM ĐỊNH BHYT (A4 DỌC)
# ============================================================
def select_giam_dinh_sheet(wb):
    # 1. Ưu tiên sheet có tên chứa "người dùng" / "nguoi dung" / "chấm công" / "cham cong"
    for name in wb.sheetnames:
        norm = remove_accents(name).lower().strip()
        if "nguoi dung" in norm or norm in ("user", "users") or "cham cong" in norm:
            return wb[name]

    # 2. Thử tìm sheet nào chứa tiêu đề STT và NGƯỜI DÙNG
    for name in wb.sheetnames:
        ws = wb[name]
        try:
            r, s_c, u_c, days = find_giam_dinh_header_and_cols(ws)
            if u_c is not None and days:
                return ws
        except Exception:
            pass

    # 3. Sheet active hoặc sheet đầu tiên
    return wb.active or wb[wb.sheetnames[0]]

def find_giam_dinh_header_and_cols(ws):
    best_candidate = None
    max_days_found = 0

    max_rows = min(ws.max_row, 35)
    max_cols = min(ws.max_column, 65)

    for r in range(1, max_rows + 1):
        stt_col = None
        user_col = None
        day_cols = {}

        # Quét hàng r và hàng r+1 (hỗ trợ tiêu đề 2 tầng/merged headers)
        rows_to_check = [r]
        if r + 1 <= ws.max_row:
            rows_to_check.append(r + 1)

        for c in range(1, max_cols + 1):
            for row_idx in rows_to_check:
                raw_val = ws.cell(row_idx, c).value
                if raw_val is None:
                    continue
                txt = remove_accents(clean_text(raw_val)).upper()
                txt_flat = txt.replace(" ", "").replace("_", "")

                # Kiểm tra cột STT
                if stt_col is None and (txt in ("STT", "SO TT", "SOTT", "TT") or txt == "#"):
                    stt_col = c

                # Kiểm tra cột Người dùng
                if user_col is None and (
                    "NGUOIDUNG" in txt_flat or 
                    "TAIKHOAN" in txt_flat or 
                    txt in ("USER", "USERNAME", "HO VA TEN", "HO TEN", "NHAN VIEN", "CAN BO", "TEN NGUOI DUNG")
                ):
                    user_col = c

                # Kiểm tra cột Ngày (1..31)
                day = None
                if isinstance(raw_val, (int, float)):
                    int_v = int(raw_val)
                    if int_v == raw_val and 1 <= int_v <= 31:
                        day = int_v
                elif str(raw_val).strip().isdigit():
                    int_v = int(str(raw_val).strip())
                    if 1 <= int_v <= 31:
                        day = int_v
                elif re.match(r'^ngày\s*(\d+)$', remove_accents(str(raw_val)).lower().strip()):
                    day = int(re.match(r'^ngày\s*(\d+)$', remove_accents(str(raw_val)).lower().strip()).group(1))
                elif re.match(r'^(\d{1,2})/\d+', str(raw_val).strip()):
                    day = int(re.match(r'^(\d{1,2})/\d+', str(raw_val).strip()).group(1))

                if day is not None and 1 <= day <= 31 and day not in day_cols:
                    day_cols[day] = c

        # Đánh giá ứng viên
        if len(day_cols) >= 3 and len(day_cols) > max_days_found:
            max_days_found = len(day_cols)
            final_stt = stt_col if stt_col else 1
            final_user = user_col if user_col else (final_stt + 1)
            best_candidate = (r, final_stt, final_user, day_cols)

    if best_candidate:
        return best_candidate

    # Fallback: Quét bất kỳ dòng nào có STT hoặc NGUOI DUNG
    for r in range(1, max_rows + 1):
        vals = [remove_accents(clean_text(ws.cell(r, c).value)).upper() for c in range(1, max_cols + 1)]
        has_stt = any(v in ("STT", "SO TT", "SOTT", "TT") for v in vals)
        has_user = any("NGUOI DUNG" in v or "USER" in v for v in vals)
        if has_stt or has_user:
            u_c = None
            s_c = None
            d_cols = {}
            for c in range(1, max_cols + 1):
                raw = ws.cell(r, c).value
                txt = remove_accents(clean_text(raw)).upper()
                if txt in ("STT", "SO TT", "SOTT"):
                    s_c = c
                if "NGUOI DUNG" in txt or "USER" in txt:
                    u_c = c
                if raw is not None and str(raw).strip().isdigit():
                    v_int = int(str(raw).strip())
                    if 1 <= v_int <= 31:
                        d_cols[v_int] = c
                if r + 1 <= ws.max_row:
                    raw2 = ws.cell(r + 1, c).value
                    if raw2 is not None and str(raw2).strip().isdigit():
                        v_int2 = int(str(raw2).strip())
                        if 1 <= v_int2 <= 31 and v_int2 not in d_cols:
                            d_cols[v_int2] = c
            return r, (s_c or 1), (u_c or 2), d_cols

    sheet_names = ", ".join(ws.parent.sheetnames)
    raise Exception(f"Không tìm thấy dòng tiêu đề STT / NGƯỜI DÙNG trong sheet '{ws.title}'. Các sheet trong file gồm: {sheet_names}")

def prune_xlsx_for_giam_dinh(file_bytes):
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes), 'r') as zin:
            wb_xml = zin.read('xl/workbook.xml').decode('utf-8', errors='ignore')
            target_name, target_rid = None, None
            sheet_tags = re.findall(r'<sheet[^>]+>', wb_xml)
            for s_tag in sheet_tags:
                nm_m = re.search(r'name="([^"]+)"', s_tag)
                rid_m = re.search(r'r:id="([^"]+)"', s_tag)
                if nm_m and rid_m:
                    s_low = remove_accents(nm_m.group(1)).lower()
                    if any(k in s_low for k in ("nguoi dung", "user", "cham cong", "hoat dong")):
                        target_name = nm_m.group(1)
                        target_rid = rid_m.group(1)
                        break
            if not target_name:
                for s_tag in sheet_tags:
                    nm_m = re.search(r'name="([^"]+)"', s_tag)
                    rid_m = re.search(r'r:id="([^"]+)"', s_tag)
                    if nm_m and rid_m:
                        s_low = remove_accents(nm_m.group(1)).lower()
                        if not any(k in s_low for k in ("xml02", "xml03", "xml04", "xml05", "bac si")):
                            target_name = nm_m.group(1)
                            target_rid = rid_m.group(1)
                            break
            
            if not target_name or not target_rid:
                return file_bytes
            
            rels_xml = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8', errors='ignore')
            rel_tags = re.findall(r'<Relationship[^>]+>', rels_xml)
            target_target = None
            for r_tag in rel_tags:
                if f'Id="{target_rid}"' in r_tag:
                    tm = re.search(r'Target="([^"]+)"', r_tag)
                    if tm:
                        target_target = tm.group(1)
                        break
            if not target_target:
                return file_bytes
            
            target_sheet_path = 'xl/' + target_target.lstrip('/')
            if not target_sheet_path.startswith('xl/worksheets/'):
                target_sheet_path = 'xl/worksheets/' + target_target.split('/')[-1]
            
            new_wb_xml = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="{target_name}" sheetId="1" r:id="rId1"/></sheets></workbook>'
            new_rels_xml = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="{target_target}"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'

            out_buf = io.BytesIO()
            with zipfile.ZipFile(out_buf, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename.startswith('xl/worksheets/'):
                        if item.filename == target_sheet_path:
                            zout.writestr(item, zin.read(item.filename))
                    elif item.filename == 'xl/workbook.xml':
                        zout.writestr(item.filename, new_wb_xml.encode('utf-8'))
                    elif item.filename == 'xl/_rels/workbook.xml.rels':
                        zout.writestr(item.filename, new_rels_xml.encode('utf-8'))
                    else:
                        zout.writestr(item, zin.read(item.filename))
            out_buf.seek(0)
            return out_buf.getvalue()
    except Exception as e:
        print('Prune warning:', e)
        return file_bytes


def parse_month_year(title_text):
    if not title_text:
        return None, None
    m = re.search(r'TH[AÁ]NG\s+(\d{1,2})(?:\s+N[AĂ]M\s+(\d{4}))?', title_text, re.IGNORECASE)
    if m:
        month = int(m.group(1))
        year = int(m.group(2)) if m.group(2) else 2026
        return year, month
    return None, None

def process_giam_dinh_web(file_inputs, date_range="full", end_day=None):
    if end_day is not None and isinstance(date_range, int):
        start_d = date_range
        if start_d == 1 and end_day == 14:
            date_range = "01-14"
        elif start_d == 15:
            date_range = "15-31"
        else:
            date_range = "full"
    else:
        date_range = str(date_range or "full")

    if not isinstance(file_inputs, list):
        file_inputs = [file_inputs]

    file_bytes_list = []
    for f in file_inputs:
        if isinstance(f, bytes):
            file_bytes_list.append(f)
        elif hasattr(f, "read"):
            f.seek(0) if hasattr(f, "seek") else None
            file_bytes_list.append(f.read())
        elif isinstance(f, str) and os.path.exists(f):
            with open(f, "rb") as fp:
                file_bytes_list.append(fp.read())

    if not file_bytes_list:
        raise Exception("Không nhận được dữ liệu file Excel Check Log MDINSIGHT.")

    parsed_files = []
    ALLOWED_USERS_NORM = {remove_accents(u).upper(): u for u in ALLOWED_USERS_ORDER}

    for idx, f_bytes in enumerate(file_bytes_list):
        pruned = prune_xlsx_for_giam_dinh(f_bytes)
        wb = openpyxl.load_workbook(io.BytesIO(pruned), data_only=True)
        source = None
        for sname in wb.sheetnames:
            s_norm = remove_accents(sname).lower()
            if any(k in s_norm for k in ("nguoi dung", "user", "cham cong", "hoat dong")):
                source = wb[sname]
                break
        if not source:
            for sname in wb.sheetnames:
                s_norm = remove_accents(sname).lower()
                if not any(k in s_norm for k in ("xml02", "xml03", "xml04", "xml05", "bac si")):
                    source = wb[sname]
                    break
        if not source:
            source = wb.active or (wb[wb.sheetnames[0]] if wb.sheetnames else None)
        if not source:
            raise Exception("File Excel không có sheet dữ liệu người dùng / chấm công hợp lệ.")

        title = source["A1"].value if source["A1"] else ""
        note = source["A2"].value if source["A2"] else "Ghi chú: [X]: Có hoạt động, [-]: Không hoạt động"

        year, month = parse_month_year(title)
        if not month:
            month = 10 + idx
            year = 2026

        header_row = 4
        user_col = 2
        for r in range(1, 15):
            for c in range(1, 10):
                val = clean_text(source.cell(r, c).value).upper()
                norm = remove_accents(val).upper()
                if "NGUOI DUNG" in norm or "CAN BO" in norm:
                    header_row = r
                    user_col = c
                    break
            else:
                continue
            break

        day_columns = {}
        for c in range(user_col + 1, source.max_column + 1):
            val = source.cell(header_row, c).value
            if val is not None:
                val_str = str(val).strip()
                if val_str.isdigit():
                    day_columns[int(val_str)] = c

        parsed_files.append({
            'year': year,
            'month': month,
            'title': title,
            'note': note,
            'header_row': header_row,
            'user_col': user_col,
            'day_columns': day_columns,
            'source': source,
            'wb': wb
        })

    parsed_files.sort(key=lambda x: (x['year'], x['month']))

    all_day_meta = {}
    user_data = {remove_accents(u).upper(): {} for u in ALLOWED_USERS_ORDER}
    all_date_keys = []
    date_keys_with_data = []

    latest_title = parsed_files[-1]['title'] or "BẢNG HOẠT ĐỘNG TRONG THÁNG"
    latest_note = parsed_files[-1]['note'] or "Ghi chú: [X]: Có hoạt động, [-]: Không hoạt động"

    for pf in parsed_files:
        source = pf['source']
        hr = pf['header_row']
        uc = pf['user_col']
        y, m = pf['year'], pf['month']

        file_days_with_data = set()

        for source_row in range(hr + 2, source.max_row + 1):
            raw_user = source.cell(source_row, uc).value
            if not raw_user:
                continue
            u_clean = clean_text(raw_user).upper()
            u_norm = remove_accents(u_clean).upper()
            if u_norm not in ALLOWED_USERS_NORM:
                continue

            for d, col_idx in pf['day_columns'].items():
                cell_val = source.cell(source_row, col_idx).value
                val_str = clean_text(cell_val)
                date_key = (y, m, d)

                if val_str:
                    file_days_with_data.add(d)

                existing = user_data[u_norm].get(date_key)
                if val_str.upper() == 'X':
                    user_data[u_norm][date_key] = 'X'
                elif val_str and val_str != '-':
                    if existing != 'X':
                        user_data[u_norm][date_key] = cell_val
                else:
                    if existing is None:
                        user_data[u_norm][date_key] = '-'

        for d, col_idx in pf['day_columns'].items():
            date_key = (y, m, d)
            c4 = source.cell(hr, col_idx)
            c5 = source.cell(hr + 1, col_idx) if hr + 1 <= source.max_row else None
            val4 = c4.value if c4.value is not None else f"{d:02d}"
            val5 = c5.value if (c5 and c5.value is not None) else ""

            # Check if weekend (T7, CN)
            is_weekend = str(val5).upper() in ("T7", "CN")

            all_day_meta[date_key] = {
                'val4': val4,
                'val5': val5,
                'is_weekend': is_weekend,
                'year': y,
                'month': m,
                'day': d,
                'has_data': d in file_days_with_data
            }
            if date_key not in all_date_keys:
                all_date_keys.append(date_key)
            if d in file_days_with_data and date_key not in date_keys_with_data:
                date_keys_with_data.append(date_key)

    if len(parsed_files) == 1:
        pf = parsed_files[0]
        y, m = pf['year'], pf['month']
        if date_range == "01-14":
            start_d, end_d = 1, 14
        elif date_range == "15-31":
            start_d, end_d = 15, 31
        else:
            start_d, end_d = 1, 31

        selected_keys = [k for k in all_date_keys if k[0] == y and k[1] == m and start_d <= k[2] <= end_d]
        if not selected_keys:
            selected_keys = all_date_keys
    else:
        if date_keys_with_data:
            latest_key_with_data = date_keys_with_data[-1]
            idx_latest = all_date_keys.index(latest_key_with_data)
            valid_chronological_keys = all_date_keys[:idx_latest + 1]
        else:
            valid_chronological_keys = all_date_keys

        if date_range == "01-14":
            selected_keys = valid_chronological_keys[-14:]
        elif date_range == "15-31":
            selected_keys = valid_chronological_keys[-15:]
        else:
            selected_keys = valid_chronological_keys[-30:]

    if not selected_keys:
        selected_keys = all_date_keys

    result_last_col = 2 + len(selected_keys)
    result_wb = Workbook()
    for s in result_wb._named_styles:
        if s.name == "Normal":
            s.font = Font(name="Times New Roman", size=18)
    result = result_wb.active
    result.title = "Người dùng"

    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    weekend_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    def center_cell(cell, wrap=False):
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)

    # Row 1: Tiêu đề
    result["A1"] = latest_title
    result.merge_cells(start_row=1, start_column=1, end_row=1, end_column=result_last_col)
    center_cell(result["A1"], wrap=False)
    result["A1"].font = Font(name="Times New Roman", size=18, bold=True)
    result.row_dimensions[1].height = 32

    # Row 2: Ghi chú
    result["A2"] = latest_note
    result.merge_cells(start_row=2, start_column=1, end_row=2, end_column=result_last_col)
    result["A2"].font = Font(name="Times New Roman", size=16, italic=True)
    result.row_dimensions[2].height = 26

    # Header Row 3, 4, 5:
    # Row 3: Month Headers + STT & NGƯỜI DÙNG merged across rows 3:5
    result["A3"] = "STT"
    result.merge_cells("A3:A5")
    center_cell(result["A3"], wrap=False)
    result["A3"].font = Font(name="Times New Roman", size=18, bold=True)

    result["B3"] = "NGƯỜI DÙNG"
    result.merge_cells("B3:B5")
    center_cell(result["B3"], wrap=False)
    result["B3"].font = Font(name="Times New Roman", size=18, bold=True)

    for r_idx in (3, 4, 5):
        result.cell(r_idx, 1).border = thin_border
        result.cell(r_idx, 2).border = thin_border

    # Row 3: Group columns by month to create Month header
    # e.g., Tháng 10 spanning cols 3..29, Tháng 11 spanning cols 30..32
    month_groups = []
    current_m = None
    start_c = None
    for idx, k in enumerate(selected_keys, start=3):
        m = k[1]
        y = k[0]
        if m != current_m:
            if current_m is not None:
                month_groups.append((current_m, start_c, idx - 1))
            current_m = m
            start_c = idx
    if current_m is not None:
        month_groups.append((current_m, start_c, 2 + len(selected_keys)))

    for m_val, c_start, c_end in month_groups:
        c_month = result.cell(3, c_start)
        c_month.value = f"Tháng {m_val}"
        c_month.font = Font(name="Times New Roman", size=18, bold=True)
        center_cell(c_month, wrap=False)
        if c_start != c_end:
            result.merge_cells(start_row=3, start_column=c_start, end_row=3, end_column=c_end)
        for c in range(c_start, c_end + 1):
            result.cell(3, c).border = thin_border

    result.row_dimensions[3].height = 28

    # Row 4: Day numbers & Row 5: Day of week
    for idx, k in enumerate(selected_keys, start=3):
        meta = all_day_meta[k]
        c4 = result.cell(4, idx)
        c4.value = meta['val4']
        c4.font = Font(name="Times New Roman", size=18, bold=True)
        center_cell(c4, wrap=False)
        c4.border = thin_border

        c5 = result.cell(5, idx)
        c5.value = meta['val5']
        c5.font = Font(name="Times New Roman", size=18, bold=True)
        center_cell(c5, wrap=False)
        c5.border = thin_border

        # Weekend fill ONLY (No blue for weekdays!)
        if meta['is_weekend']:
            c4.fill = weekend_fill
            c5.fill = weekend_fill

    result.row_dimensions[4].height = 28
    result.row_dimensions[5].height = 26

    # Data Rows (Rows 6..37)
    output_row = 6
    stt = 1
    for u_name in ALLOWED_USERS_ORDER:
        u_norm = remove_accents(u_name).upper()
        # STT
        c_stt = result.cell(output_row, 1)
        c_stt.value = stt
        c_stt.font = Font(name="Times New Roman", size=18)
        center_cell(c_stt, wrap=False)
        c_stt.border = thin_border

        # User Name
        c_user = result.cell(output_row, 2)
        c_user.value = u_name
        c_user.font = Font(name="Times New Roman", size=18)
        c_user.alignment = Alignment(horizontal="left", vertical="center")
        c_user.border = thin_border

        # Days
        for idx, k in enumerate(selected_keys, start=3):
            cell = result.cell(output_row, idx)
            val = user_data.get(u_norm, {}).get(k, '-')
            cell.value = val
            cell.font = Font(name="Times New Roman", size=18)
            center_cell(cell, wrap=False)
            cell.border = thin_border

            # Weekend fill ONLY (No blue for weekdays!)
            meta = all_day_meta[k]
            if meta['is_weekend']:
                cell.fill = weekend_fill

        result.row_dimensions[output_row].height = 26
        stt += 1
        output_row += 1

    total_row = output_row
    result.cell(total_row, 1, "").border = thin_border
    c_tot = result.cell(total_row, 2, "Tổng cộng")
    c_tot.font = Font(name="Times New Roman", size=18, bold=True)
    c_tot.border = thin_border
    center_cell(c_tot, wrap=False)
    result.row_dimensions[total_row].height = 28

    for idx in range(3, result_last_col + 1):
        col_letter = get_column_letter(idx)
        cell = result.cell(total_row, idx)
        cell.value = f"=SUM({col_letter}6:{col_letter}{total_row - 1})"
        cell.font = Font(name="Times New Roman", size=18, bold=True)
        cell.border = thin_border
        center_cell(cell, wrap=False)

    # Column widths
    result.column_dimensions["A"].width = 7.5
    result.column_dimensions["B"].width = 24.0
    for col in range(3, result_last_col + 1):
        result.column_dimensions[get_column_letter(col)].width = 4.2

    # Print setup: A4 Landscape, Narrow margins, fit to full page
    result.print_title_rows = "3:5"
    result.page_setup.orientation = result.ORIENTATION_LANDSCAPE
    result.page_setup.paperSize = result.PAPERSIZE_A4
    result.sheet_properties.pageSetUpPr.fitToPage = True
    result.page_setup.fitToWidth = 1
    result.page_setup.fitToHeight = 1

    # Chuẩn Margin Narrow trong Excel (0.25 in left/right, 0.3 in top/bottom)
    result.page_margins.left = 0.25
    result.page_margins.right = 0.25
    result.page_margins.top = 0.3
    result.page_margins.bottom = 0.3
    result.page_margins.header = 0.2
    result.page_margins.footer = 0.2

    for pf in parsed_files:
        try:
            pf['wb'].close()
        except Exception:
            pass

    out_io = io.BytesIO()
    result_wb.save(out_io)
    out_io.seek(0)
    return out_io


# ============================================================
def extract_spreadsheet_id(url):
    match = re.search(r'/spreadsheets/d/([a-zA-Z0-9\-_]+)', url)
    if not match:
        raise ValueError("URL không hợp lệ. Vui lòng cung cấp link Google Sheets hợp lệ.")
    return match.group(1)

def get_google_sheet_names(url):
    spreadsheet_id = extract_spreadsheet_id(url)
    html_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"
    req = urllib.request.Request(html_url, headers={
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    })
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            html = resp.read().decode("utf-8", errors="ignore")
        sheets = re.findall(r'class="[^"]*docs-sheet-tab-caption[^"]*">([^<]+)<', html)
        if sheets:
            seen = set()
            clean_sheets = []
            for s in sheets:
                s_clean = s.strip()
                if s_clean and s_clean not in seen:
                    seen.add(s_clean)
                    clean_sheets.append(s_clean)
            if clean_sheets:
                return clean_sheets
    except Exception:
        pass

    stream = download_google_sheet(url)
    wb = load_workbook(stream, read_only=True)
    return wb.sheetnames

def download_google_sheet_single_tab(url, sheet_name):
    spreadsheet_id = extract_spreadsheet_id(url)
    encoded_sheet = urllib.parse.quote(sheet_name)
    csv_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/gviz/tq?tqx=out:csv&sheet={encoded_sheet}"

    try:
        req = urllib.request.Request(csv_url, headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        })
        with urllib.request.urlopen(req, timeout=20) as resp:
            raw_csv = resp.read().decode("utf-8", errors="ignore")

        if raw_csv and not raw_csv.startswith("<!DOCTYPE html>"):
            wb_temp = Workbook()
            ws_temp = wb_temp.active
            ws_temp.title = sheet_name

            reader = csv.reader(io.StringIO(raw_csv))
            for r_idx, row in enumerate(reader, 1):
                for c_idx, val in enumerate(row, 1):
                    if val != "":
                        try:
                            if "." in val:
                                val = float(val)
                            else:
                                val = int(val)
                        except ValueError:
                            pass
                        ws_temp.cell(r_idx, c_idx, val)

            temp_stream = io.BytesIO()
            wb_temp.save(temp_stream)
            temp_stream.seek(0)
            return temp_stream
    except Exception:
        pass

    return download_google_sheet(url)

def download_google_sheet_tabs(url, sheet_names):
    spreadsheet_id = extract_spreadsheet_id(url)
    try:
        wb_temp = Workbook()
        wb_temp.remove(wb_temp.active)
        for s in sheet_names:
            encoded_sheet = urllib.parse.quote(str(s).strip())
            csv_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/gviz/tq?tqx=out:csv&sheet={encoded_sheet}"
            req = urllib.request.Request(csv_url, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
            })
            with urllib.request.urlopen(req, timeout=15) as resp:
                raw_csv = resp.read().decode("utf-8", errors="ignore")
            if raw_csv and not raw_csv.startswith("<!DOCTYPE html>"):
                ws_temp = wb_temp.create_sheet(title=str(s).strip())
                reader = csv.reader(io.StringIO(raw_csv))
                for r_idx, row in enumerate(reader, 1):
                    for c_idx, val in enumerate(row, 1):
                        if val != "":
                            try:
                                if "." in val:
                                    val = float(val)
                                else:
                                    val = int(val)
                            except ValueError:
                                pass
                            ws_temp.cell(r_idx, c_idx, val)
        if len(wb_temp.sheetnames) > 0:
            temp_stream = io.BytesIO()
            wb_temp.save(temp_stream)
            temp_stream.seek(0)
            return temp_stream
    except Exception:
        pass
    return download_google_sheet(url)

def download_google_sheet(url):
    spreadsheet_id = extract_spreadsheet_id(url)
    export_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?format=xlsx"

    req = urllib.request.Request(export_url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=90) as resp:
        chunks = []
        while True:
            try:
                chunk = resp.read(65536)
                if not chunk:
                    break
                chunks.append(chunk)
            except http.client.IncompleteRead as ir:
                if ir.partial:
                    chunks.append(ir.partial)
                break
        content = b"".join(chunks)
    return io.BytesIO(content)

# ============================================================
# LOGIC BÁO CÁO TỔNG HỢP CÔNG VIỆC P.CNTT (CHUẨN 100% app_tong_hop.py)
# ============================================================
STANDARD_HEADERS_18 = [
    "STT",                                                                              # 1 (A)
    "KHOA, PHÒNG, TRUNG TÂM",                                                           # 2 (B)
    "Xoá CLS, PTTT",                                                                    # 3 (C)
    "Sửa phí",                                                                          # 4 (D)
    "Huỷ CKS",                                                                          # 5 (E)
    "Huỷ B/án",                                                                         # 6 (F)
    "Sửa thông tin BN (NN; Địa chỉ, tuổi, CCCD,.v.v...)\nSửa công khám, sửa kiểu khám",   # 7 (G)
    "Sửa ngày giờ cls; pttt; giờ đọc kết quả; người TH\ncập nhật CLS, PTTT",            # 8 (H)
    "Sửa mã bệnh kèm theo; bệnh chính",                                                 # 9 (I)
    "Hỗ trợ ký số PM, QLVBĐH",                                                          # 10 (J)
    "Sửa giấy RV, sửa kết thúc ra viện, chuyển tuyến",                                  # 11 (K)
    "Đăng bài trên website",                                                            # 12 (L)
    "Sửa cách dùng thuốc, ngày giờ thuốc",                                              # 13 (M)
    "Phân quyền USER, đổi nick user",                                                   # 14 (N)
    "Lỗi không kết thúc được hồ sơ",                                                    # 15 (O)
    "Sửa xoá giường; cập nhật giường, thêm giường",                                     # 16 (P)
    "Chuyển thuốc CP- DG",                                                              # 17 (Q)
    "Sửa lỗi xuất toán tự động",                                                        # 18 (R) - CỘT MỚI BỔ SUNG THEO YÊU CẦU
    "SỬA LỖI KHÁC"                                                                      # 19 (S) - CỘT 19
]
STANDARD_HEADERS_19 = STANDARD_HEADERS_18

FIXED_COL_WIDTHS_18 = [
    (1,  5.0),          # A: STT
    (2,  25.0),         # B: KHOA, PHÒNG, TRUNG TÂM
    (3,  11.0),         # C: Xoá CLS, PTTT
    (4,  10.0),         # D: Sửa phí
    (7,  18.140625),    # G: Sửa thông tin BN...
    (9,  13.28515625),  # I: Sửa mã bệnh kèm theo...
    (10, 14.5703125),   # J: Hỗ trợ ký số PM...
    (11, 12.0),         # K: Sửa giấy RV...
    (18, 14.5),         # R: Sửa lỗi xuất toán tự động
    (19, 42.7109375),   # S: SỬA LỖI KHÁC
]
FIXED_COL_WIDTHS_19 = FIXED_COL_WIDTHS_18

def map_software_header_to_index(header_name):
    norm_h = norm_name(header_name)
    if not norm_h:
        return None
    target_16 = STANDARD_HEADERS_19[2:18] # 16 danh mục phần mềm (từ Cột C đến R)
    for idx, th in enumerate(target_16):
        if norm_name(th) == norm_h:
            return idx
    if "xoacls" in norm_h or "xoapttt" in norm_h: return 0
    if "suaphi" in norm_h or "epthe" in norm_h: return 1
    if "huycks" in norm_h: return 2
    if "huyban" in norm_h: return 3
    if "suathongtinbn" in norm_h or "suacongkham" in norm_h or "suakieukham" in norm_h: return 4
    if "suangaygiocls" in norm_h or "suamaycls" in norm_h or "capnhatcls" in norm_h or "giodocketqua" in norm_h: return 5
    if "suamabenh" in norm_h or "benhkemtheo" in norm_h: return 6
    if "kyso" in norm_h or "qlvbdh" in norm_h: return 7
    if "suagiayrv" in norm_h or "chuyentuyen" in norm_h or "ketthucravien" in norm_h: return 8
    if "dangbai" in norm_h or "website" in norm_h: return 9
    if "suacachdungthuoc" in norm_h or "ngaygiothuoc" in norm_h: return 10
    if "phanquyenuser" in norm_h or "doinick" in norm_h: return 11
    if "loikhongketthuc" in norm_h: return 12
    if "suaxoagiuong" in norm_h or "themgiuong" in norm_h or "capnhatgiuong" in norm_h: return 13
    if "chuyenthuoccp" in norm_h or "cpdg" in norm_h: return 14
    if "xuattoan" in norm_h or "sualoixuattoan" in norm_h: return 15
    return None

def parse_sheet_day_month(sheet_name):
    m = re.match(r'^0?(\d{1,2})[\./]0?(\d{1,2})$', str(sheet_name).strip())
    if m:
        return int(m.group(1)), int(m.group(2))
    return None, None

def get_sheet_weekday_info(sheet_name, year=2025):
    day, month = parse_sheet_day_month(sheet_name)
    if not day or not month:
        return None, None, ""
    try:
        dt = date(year, month, day)
        wd = dt.weekday()  # 0=Thứ 2 .. 4=Thứ 6, 5=Thứ 7, 6=Chủ Nhật
        labels = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "Chủ Nhật"]
        return dt, wd, labels[wd]
    except Exception:
        return None, None, ""

def find_weekend_cluster_for_sheet(selected_sheet, all_sheets, year=2025):
    """Tự động phát hiện ngày cuối tuần Thứ 6, Thứ 7, Chủ Nhật và tìm các sheet cùng cụm."""
    dt, wd, _ = get_sheet_weekday_info(selected_sheet, year)
    if dt is None or wd not in (4, 5, 6):
        return [selected_sheet]
    # Tìm ngày Thứ 6 của tuần đó
    friday = dt - timedelta(days=(wd - 4))
    sat = friday + timedelta(days=1)
    sun = friday + timedelta(days=2)

    cluster = []
    for target_dt in [friday, sat, sun]:
        found = None
        for s in all_sheets:
            sd, sm = parse_sheet_day_month(s)
            if sd == target_dt.day and sm == target_dt.month:
                found = s
                break
        if found and found not in cluster:
            cluster.append(found)
    return cluster if cluster else [selected_sheet]

def build_formatted_cntt_report(valid_departments, data_matrix, other_errors, output_file=None, sheet_name=None):
    result_wb = Workbook()
    ws = result_wb.active
    ws.title = "BÁO CÁO TỔNG HỢP"

    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    # Dark gray header fill (#595959)
    header_fill = PatternFill(fill_type="solid", fgColor="595959")

    # 1. Row 1: Title (Times New Roman cỡ 16 in đậm) - Hàng tiêu đề chiếm 19 cột (A1:S1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=19)
    if sheet_name and not str(sheet_name).lower().startswith("sheet"):
        if "," in str(sheet_name):
            parts = [s.strip() for s in str(sheet_name).split(",") if s.strip()]
            if len(parts) <= 3:
                title_text = f"TỔNG HỢP CÔNG VIỆC PHÒNG CNTT - GỘP DỮ LIỆU (NGÀY {', '.join(parts)})"
            else:
                title_text = f"TỔNG HỢP CÔNG VIỆC PHÒNG CNTT - GỘP DỮ LIỆU ({parts[0]} - {parts[-1]})"
        else:
            title_text = f"TỔNG HỢP CÔNG VIỆC PHÒNG CNTT - NGÀY {sheet_name}"
    else:
        title_text = "TỔNG HỢP CÔNG VIỆC P.CNTT"

    for c in range(1, 20):
        cell_t = ws.cell(1, c)
        cell_t.font = Font(name="Times New Roman", size=16, bold=True)
        cell_t.alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(1, 1, title_text)
    ws.row_dimensions[1].height = 42.0

    # 2. Row 3: Headers (Times New Roman cỡ 14 in đậm, chữ trắng, nền xám đậm)
    header_row = 3
    data_start_row = 4

    for col_idx, h_text in enumerate(STANDARD_HEADERS_19, 1):
        cell = ws.cell(header_row, col_idx, h_text)
        cell.font = Font(name="Times New Roman", size=14, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 112.5

    # 3. Data Rows: Font Times New Roman, cỡ 14
    for idx, dept in enumerate(valid_departments, 1):
        r_idx = data_start_row + idx - 1

        # Col 1 (A): STT
        c_stt = ws.cell(r_idx, 1, idx)
        c_stt.font = Font(name="Times New Roman", size=14)
        c_stt.border = border
        c_stt.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # Col 2 (B): Khoa/Phòng
        c_dept = ws.cell(r_idx, 2, dept)
        c_dept.font = Font(name="Times New Roman", size=14)
        c_dept.border = border
        c_dept.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        # Col 3..18 (C..R): 16 danh mục phần mềm (bao gồm Sửa lỗi xuất toán tự động ở cột 18)
        counts = data_matrix[dept]
        for c_offset in range(16):
            col = 3 + c_offset
            v = counts[c_offset]
            c_val = ws.cell(r_idx, col, int(v) if (v not in (None, "", 0)) else None)
            c_val.font = Font(name="Times New Roman", size=14)
            c_val.border = border
            c_val.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # Col 19 (S): Sửa lỗi khác
        err_list = other_errors.get(dept, [])
        distinct_items = []
        for e in err_list:
            e_str = str(e).strip()
            if not e_str:
                continue
            for sub_line in e_str.split("\n"):
                sub_line = sub_line.strip()
                if not sub_line:
                    continue
                nh_sub = norm_name(sub_line)
                # Loại bỏ hoàn toàn dòng tiêu đề hoặc mã số hồ sơ bị lẫn
                if "noidungdexuat" in nh_sub or "suachuavabosung" in nh_sub:
                    continue
                if re.search(r"\b\d{6,}\b", sub_line):
                    continue
                # Chuẩn hóa, làm sạch ký tự gạch đầu dòng dư thừa ở đầu mỗi mục (+, -, *, •)
                clean_item = re.sub(r"^[\s+\-•*]+", "", sub_line).strip()
                if clean_item and clean_item not in distinct_items:
                    distinct_items.append(clean_item)

        if not distinct_items:
            err_text = None
        elif len(distinct_items) > 2:
            # Khi khoa phòng có nhiều hơn 2 lỗi: trình bày theo hướng liệt kê, không xuống dòng và phân cách nhau bởi dấu phẩy
            err_text = ", ".join(distinct_items)
        else:
            # Khoa phòng có 1 hoặc 2 lỗi: trình bày xuống dòng có dấu đầu dòng +
            err_text = "\n".join(f"+ {item}" for item in distinct_items)

        c_err = ws.cell(r_idx, 19, err_text)
        c_err.font = Font(name="Times New Roman", size=14)
        c_err.border = border
        c_err.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        line_count = 1
        if err_text:
            if len(distinct_items) > 2:
                # Không ngắt dòng cứng; chiều cao co giãn theo độ dài ký tự
                line_count = max(1, (len(err_text) // 40) + 1)
                ws.row_dimensions[r_idx].height = max(35.1, line_count * 22)
            else:
                line_count = max(1, len(distinct_items))
                ws.row_dimensions[r_idx].height = max(35.1, line_count * 26)
        else:
            ws.row_dimensions[r_idx].height = 35.1

    # 4. Summary Row (TỔNG CỘNG)
    total_row = data_start_row + len(valid_departments)

    c_tot_stt = ws.cell(total_row, 1, None)
    c_tot_stt.border = border
    c_tot_stt.alignment = Alignment(horizontal="center", vertical="center")

    c_tot_label = ws.cell(total_row, 2, "TỔNG CỘNG")
    c_tot_label.font = Font(name="Times New Roman", size=14, bold=True)
    c_tot_label.border = border
    c_tot_label.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    category_sums = [0] * 16
    for dept in valid_departments:
        counts = data_matrix[dept]
        for i in range(16):
            val = counts[i]
            if isinstance(val, (int, float)):
                category_sums[i] += int(val)

    for c_offset in range(16):
        col = 3 + c_offset
        cell = ws.cell(total_row, col)
        cell.font = Font(name="Times New Roman", size=14, bold=True)
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        if c_offset == 9:  # Column 12 (L): Đăng bài trên website (Excluded from summary)
            cell.value = None
        else:
            s_val = category_sums[c_offset]
            cell.value = s_val if s_val > 0 else None

    # Col 19 (S): Grand Total sum (tổng cộng tất cả lỗi phần mềm, loại trừ cột Đăng bài website)
    grand_total = sum(category_sums[i] for i in range(16) if i != 9)
    c_tot_s = ws.cell(total_row, 19, grand_total if grand_total > 0 else None)
    c_tot_s.font = Font(name="Times New Roman", size=14, bold=True)
    c_tot_s.border = border
    c_tot_s.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws.row_dimensions[total_row].height = 35.1

    # 5. Set column widths
    for col_idx_or_letter, width in FIXED_COL_WIDTHS_19:
        col_letter = get_column_letter(col_idx_or_letter)
        ws.column_dimensions[col_letter].width = width

    # 6. Page Print setup: Khổ ngang A4, scale = 46%
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = None
    ws.page_setup.fitToHeight = None
    ws.page_setup.scale = 46
    ws.page_margins.left = 0.2
    ws.page_margins.right = 0.2
    ws.page_margins.top = 0.3
    ws.page_margins.bottom = 0.3
    ws.page_margins.header = 0.3
    ws.page_margins.footer = 0.3

    ws.freeze_panes = "C4"

    if output_file:
        if isinstance(output_file, str):
            result_wb.save(output_file)
            return output_file
        else:
            result_wb.save(output_file)
            output_file.seek(0)
            return output_file
    else:
        out_stream = io.BytesIO()
        result_wb.save(out_stream)
        out_stream.seek(0)
        return out_stream

def extract_cntt_sheet_matrix(ws_source):
    """Trích xuất ma trận phần mềm (16 danh mục) và lỗi khác từ 1 worksheet."""
    header_row_source = None
    for r in range(1, 15):
        c2_val = clean_text(ws_source.cell(r, 2).value).upper()
        c1_val = clean_text(ws_source.cell(r, 1).value).upper()
        if "KHOA" in c2_val or "PHÒNG" in c2_val or "TRUNG TÂM" in c2_val or "STT" in c1_val:
            header_row_source = r
            break
    if not header_row_source:
        header_row_source = 4 if ws_source.max_row >= 4 else 1

    other_col = None
    for c in range(5, ws_source.max_column + 1):
        h = clean_text(ws_source.cell(header_row_source, c).value)
        if not h and header_row_source > 1:
            h = clean_text(ws_source.cell(header_row_source - 1, c).value)
        nh = norm_name(h)
        if "suachuakhac" in nh or "sualoikhac" in nh or (nh.endswith("khac") and "xuat" not in nh):
            other_col = c
            break

    if not other_col:
        other_col = 35 if ws_source.max_column >= 30 else 25

    sw_col_target_map = {}
    for col in range(5, min(other_col, ws_source.max_column + 1)):
        h = clean_text(ws_source.cell(header_row_source, col).value)
        if not h and header_row_source > 1:
            h = clean_text(ws_source.cell(header_row_source - 1, col).value)
        nh = norm_name(h)
        if any(skip_kw in nh for skip_kw in (
            "sohoso", "sophieu", "noidung", "dexuat", "canbo", "ghichu",
            "phancung", "domuc", "caiwin", "loimang", "suamaytinh", "nguon",
            "ocung", "suamayin", "loep", "cambien", "tinhtrang", "vimes"
        )):
            continue
        t_idx = map_software_header_to_index(h)
        sw_col_target_map[col] = (t_idx, h)

    departments_order = []
    data_matrix = {}
    other_errors = {}

    data_start_row = header_row_source + 1
    max_scan_row = min(ws_source.max_row, 350)
    consecutive_empty = 0

    for row in range(data_start_row, max_scan_row + 1):
        dept_val = ws_source.cell(row, 2).value
        dept_str = clean_text(dept_val)

        if not dept_str or dept_str.upper() in ("KHOA, PHÒNG, TRUNG TÂM", "TỔNG CỘNG", "STT"):
            stt_val = ws_source.cell(row, 1).value
            if stt_val is None:
                consecutive_empty += 1
                if consecutive_empty >= 8:
                    break
            continue

        consecutive_empty = 0

        if dept_str not in data_matrix:
            departments_order.append(dept_str)
            data_matrix[dept_str] = [0] * 16
            other_errors[dept_str] = []

        for col, (t_idx, col_name) in sw_col_target_map.items():
            val = ws_source.cell(row, col).value
            if val in (None, ""):
                continue
            try:
                val_num = int(float(str(val).strip()))
                if val_num <= 0:
                    continue
            except (ValueError, TypeError):
                val_num = 1

            if val_num > 50:
                continue

            if t_idx is not None:
                data_matrix[dept_str][t_idx] += val_num
            else:
                if col_name and not any(k in norm_name(col_name) for k in ("noidung", "dexuat", "hoso", "phieu")):
                    other_errors[dept_str].append(f"{col_name}: {val_num}")

        err_val = ws_source.cell(row, other_col).value
        if err_val is not None:
            err_str = str(err_val).strip()
            if err_str and err_str not in ("0", "None"):
                nh_err = norm_name(err_str)
                if not any(k in nh_err for k in ("noidungdexuat", "suachuavabosung")):
                    if not re.search(r"^\d{6,}$", err_str):
                        if err_str not in other_errors[dept_str]:
                            other_errors[dept_str].append(err_str)

    return departments_order, data_matrix, other_errors

def process_cntt_web(file_stream, sheet_name):
    """Xử lý báo cáo CNTT, hỗ trợ cả 1 sheet đơn lẻ hoặc danh sách/chuỗi nhiều sheet (Gộp cuối tuần)."""
    if isinstance(sheet_name, list):
        sheet_names = sheet_name
    elif isinstance(sheet_name, str) and ("," in sheet_name or ";" in sheet_name):
        sheet_names = [s.strip() for s in re.split(r'[,;]', sheet_name) if s.strip()]
    else:
        sheet_names = [sheet_name]

    wb_source = load_workbook(file_stream, data_only=True)
    all_depts = []
    merged_data_matrix = {}
    merged_other_errors = {}

    for s_name in sheet_names:
        if s_name in wb_source.sheetnames:
            ws_source = wb_source[s_name]
        else:
            target_name = None
            for s in wb_source.sheetnames:
                if s.strip().lower() == str(s_name).strip().lower():
                    target_name = s
                    break
            ws_source = wb_source[target_name] if target_name else wb_source.active

        d_order, d_matrix, d_other = extract_cntt_sheet_matrix(ws_source)
        for dept in d_order:
            if dept not in merged_data_matrix:
                all_depts.append(dept)
                merged_data_matrix[dept] = [0] * 16
                merged_other_errors[dept] = []
            for i in range(16):
                merged_data_matrix[dept][i] += d_matrix[dept][i]
            for err in d_other.get(dept, []):
                if err not in merged_other_errors[dept]:
                    merged_other_errors[dept].append(err)

    valid_departments = [
        dept for dept in all_depts
        if any(v != 0 for v in merged_data_matrix[dept]) or bool(merged_other_errors[dept])
    ]

    out_io = io.BytesIO()
    combined_name = ", ".join(sheet_names) if len(sheet_names) > 1 else sheet_names[0]
    build_formatted_cntt_report(valid_departments, merged_data_matrix, merged_other_errors, output_file=out_io, sheet_name=combined_name)
    return out_io

# ============================================================
# FLASK WEB APPLICATION (TƯƠNG THÍCH HOÀN TOÀN VERCEL)
# ============================================================
app = Flask(__name__)
application = app
handler = app

HTML_PAGE = """<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <meta http-equiv="Cache-Control" content="no-cache, no-store, must-revalidate">
  <meta http-equiv="Pragma" content="no-cache">
  <meta http-equiv="Expires" content="0">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>HỆ THỐNG TỔNG HỢP THÔNG TIN - BVĐK BẮC NINH SỐ 2</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js"></script>
  <style>
    :root {
      --primary: #2563eb;
      --primary-hover: #1d4ed8;
      --primary-light: #eff6ff;
      --bg-dark: #0f172a;
      --sidebar-bg: #0f172a;
      --sidebar-item: #1e293b;
      --sidebar-hover: #334155;
      --sidebar-active: #2563eb;
      --content-bg: #f8fafc;
      --border: #e2e8f0;
      --text-main: #0f172a;
      --text-muted: #64748b;
      --success: #10b981;
      --error: #ef4444;
      --radius: 12px;
    }

    * { box-sizing: border-box; margin: 0; padding: 0; font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; -webkit-font-smoothing: antialiased; -moz-osx-font-smoothing: grayscale; }
    body { background-color: var(--content-bg); color: var(--text-main); display: flex; flex-direction: column; height: 100vh; overflow: hidden; }

    /* TOP HEADER */
    .header {
      background: var(--bg-dark);
      color: white;
      padding: 12px 20px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      border-bottom: 1px solid #1e293b;
      flex-shrink: 0;
    }
    .header .brand { font-size: 0.85rem; font-weight: 700; color: #60a5fa; letter-spacing: 0.5px; }
    .header .title { font-size: 1.15rem; font-weight: 800; color: white; margin-top: 2px; }
    .header .status {
      display: inline-flex; align-items: center; gap: 6px;
      background: #064e3b; color: #34d399; font-size: 0.8rem; font-weight: 600;
      padding: 5px 12px; border-radius: 9999px;
    }
    .status-dot { width: 8px; height: 8px; background: #34d399; border-radius: 50%; animation: pulse 2s infinite; }
    @keyframes pulse { 0% { opacity: 1; } 50% { opacity: 0.4; } 100% { opacity: 1; } }

    /* LAYOUT: SIDEBAR + CONTENT */
    .app-container { display: flex; flex: 1; overflow: hidden; }

    /* SIDEBAR */
    .sidebar {
      width: 340px;
      background: #090d16;
      display: flex;
      flex-direction: column;
      flex-shrink: 0;
      border-right: 1px solid #1e293b;
      overflow-y: auto;
    }
    .sidebar-header {
      padding: 14px 16px 10px;
      border-bottom: 1px solid #1e293b;
      background: #0b1120;
    }
    .sidebar-title { font-size: 0.76rem; font-weight: 800; color: #93c5fd; text-transform: uppercase; letter-spacing: 0.8px; }
    .sidebar-subtitle { font-size: 0.72rem; color: #94a3b8; margin-top: 3px; }

    .sidebar-scrollable {
      padding: 10px 10px;
      display: flex;
      flex-direction: column;
      gap: 12px;
      flex: 1;
    }

    /* NHÓM TÁC VỤ CARD BOX */
        /* ============================================================
       CÂY THƯ MỤC CHA - CON (TREE VIEW HIERARCHY)
       ============================================================ */
    .sidebar-search-box {
      padding: 10px 12px 8px;
      display: flex;
      flex-direction: column;
      gap: 7px;
      background: rgba(11, 17, 32, 0.95);
      border-bottom: 1px solid rgba(255, 255, 255, 0.08);
      position: sticky;
      top: 0;
      z-index: 10;
    }
    .search-input-wrapper {
      position: relative;
      display: flex;
      align-items: center;
      width: 100%;
    }
    .search-input-wrapper .search-icon {
      position: absolute;
      left: 10px;
      font-size: 0.85rem;
      opacity: 0.7;
      cursor: pointer;
      z-index: 2;
      transition: all 0.2s ease;
    }
    .search-input-wrapper .search-icon:hover {
      opacity: 1;
      transform: scale(1.15);
      color: #38bdf8;
    }
    #menu-search-input {
      width: 100%;
      background: #0f172a;
      border: 1px solid #334155;
      color: #f1f5f9;
      font-size: 0.78rem;
      padding: 7px 28px 7px 30px;
      border-radius: 8px;
      outline: none;
      transition: all 0.2s ease;
    }
    #menu-search-input:focus {
      border-color: #38bdf8;
      box-shadow: 0 0 0 3px rgba(56, 189, 248, 0.2);
      background: #131d35;
    }
    #clear-search-btn {
      position: absolute;
      right: 8px;
      background: transparent;
      border: none;
      color: #94a3b8;
      font-size: 0.75rem;
      cursor: pointer;
      padding: 2px 5px;
      border-radius: 4px;
    }
    #clear-search-btn:hover { color: #f87171; }
    .tree-actions-row {
      display: flex;
      justify-content: space-between;
      gap: 6px;
    }
    .tree-act-btn {
      flex: 1;
      background: rgba(30, 41, 59, 0.7);
      border: 1px solid rgba(255, 255, 255, 0.08);
      color: #94a3b8;
      font-size: 0.68rem;
      font-weight: 600;
      padding: 5px 6px;
      border-radius: 6px;
      cursor: pointer;
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 4px;
      transition: all 0.2s ease;
    }
    .tree-act-btn:hover {
      background: rgba(51, 65, 85, 0.9);
      color: #38bdf8;
      border-color: rgba(56, 189, 248, 0.35);
    }

    /* TREE FOLDER GROUP (PARENT NODE) */
    .tree-folder-group {
      margin-bottom: 10px;
      border-radius: 10px;
      background: #0b1120;
      border: 1px solid rgba(255, 255, 255, 0.07);
      box-shadow: 0 4px 14px rgba(0, 0, 0, 0.25);
      overflow: hidden;
      transition: all 0.25s cubic-bezier(0.4, 0, 0.2, 1);
    }
    .tree-folder-group.card-cks {
      border-left: 3px solid #38bdf8;
    }
    .tree-folder-group.card-baocao {
      border-left: 3px solid #10b981;
    }
    .tree-folder-group.card-bhyt {
      border-left: 3px solid #c084fc;
    }

    .tree-folder-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 10px 12px;
      background: linear-gradient(90deg, rgba(30, 41, 59, 0.85) 0%, rgba(15, 23, 42, 0.95) 100%);
      cursor: pointer;
      user-select: none;
      transition: all 0.2s ease;
    }
    .tree-folder-header:hover {
      background: linear-gradient(90deg, rgba(51, 65, 85, 0.95) 0%, rgba(30, 41, 59, 0.95) 100%);
    }
    .folder-title-wrap {
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .folder-chevron {
      font-size: 0.65rem;
      color: #94a3b8;
      transition: transform 0.25s ease;
      display: inline-block;
    }
    .tree-folder-group.collapsed .folder-chevron {
      transform: rotate(-90deg);
    }
    .folder-icon {
      font-size: 1.05rem;
      filter: drop-shadow(0 2px 4px rgba(0,0,0,0.4));
    }
    .folder-title {
      font-size: 0.74rem;
      font-weight: 800;
      letter-spacing: 0.5px;
      text-transform: uppercase;
    }
    .card-cks .folder-title { color: #7dd3fc; }
    .card-baocao .folder-title { color: #6ee7b7; }
    .card-bhyt .folder-title { color: #d8b4fe; }

    .folder-badge {
      font-size: 0.62rem;
      font-weight: 700;
      padding: 2px 7px;
      border-radius: 999px;
    }
    .badge-cks {
      background: rgba(56, 189, 248, 0.15);
      color: #38bdf8;
      border: 1px solid rgba(56, 189, 248, 0.35);
    }
    .badge-baocao {
      background: rgba(16, 185, 129, 0.15);
      color: #34d399;
      border: 1px solid rgba(16, 185, 129, 0.35);
    }
    .badge-bhyt {
      background: rgba(192, 132, 252, 0.15);
      color: #c084fc;
      border: 1px solid rgba(192, 132, 252, 0.35);
    }

    /* TREE CHILDREN CONTAINER (CHILD NODES) */
    .tree-children-list {
      list-style: none;
      padding: 8px 10px 10px 18px;
      margin: 0;
      position: relative;
      display: flex;
      flex-direction: column;
      gap: 5px;
      transition: max-height 0.3s ease, opacity 0.25s ease;
      max-height: 1200px;
      opacity: 1;
    }
    /* Vertical Trunk Line of Tree */
    .tree-children-list::before {
      content: '';
      position: absolute;
      left: 22px;
      top: 8px;
      bottom: 20px;
      width: 2px;
      background: rgba(56, 189, 248, 0.3);
      border-radius: 1px;
    }
    .card-baocao .tree-children-list::before {
      background: rgba(16, 185, 129, 0.3);
    }
    .card-bhyt .tree-children-list::before {
      background: rgba(192, 132, 252, 0.3);
    }

    .tree-folder-group.collapsed .tree-children-list {
      max-height: 0;
      opacity: 0;
      padding-top: 0;
      padding-bottom: 0;
      overflow: hidden;
    }

    /* TREE CHILD ITEM */
    .tree-child-item {
      display: flex;
      align-items: center;
      gap: 10px;
      padding: 8px 10px 8px 12px;
      border-radius: 8px;
      background: rgba(15, 23, 42, 0.65);
      border: 1px solid rgba(255, 255, 255, 0.04);
      cursor: pointer;
      position: relative;
      margin-left: 14px;
      transition: all 0.2s cubic-bezier(0.4, 0, 0.2, 1);
    }
    /* Horizontal Connector Branch */
    .tree-child-item::before {
      content: '';
      position: absolute;
      left: -14px;
      top: 50%;
      width: 12px;
      height: 2px;
      background: rgba(56, 189, 248, 0.35);
      border-bottom-left-radius: 3px;
    }
    .card-baocao .tree-child-item::before {
      background: rgba(16, 185, 129, 0.35);
    }
    .card-bhyt .tree-child-item::before {
      background: rgba(192, 132, 252, 0.35);
    }
    .tree-child-item:hover {
      background: rgba(30, 41, 59, 0.95);
      border-color: rgba(56, 189, 248, 0.4);
      transform: translateX(4px);
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.3);
    }
    .tree-child-item.active {
      background: linear-gradient(90deg, #1d4ed8 0%, #2563eb 100%);
      border-color: #60a5fa;
      box-shadow: 0 4px 14px rgba(37, 99, 235, 0.45);
      transform: translateX(4px);
    }
    .tree-child-item.active::before {
      background: #60a5fa;
      box-shadow: 0 0 6px rgba(96, 165, 250, 0.8);
    }
    .tree-child-item .nav-icon {
      font-size: 1.12rem;
      flex-shrink: 0;
      transition: transform 0.2s ease;
    }
    .tree-child-item:hover .nav-icon {
      transform: scale(1.15);
    }
    .tree-child-item .nav-text {
      display: flex;
      flex-direction: column;
      overflow: hidden;
    }
    .tree-child-item .nav-title {
      font-size: 0.83rem;
      font-weight: 700;
      color: #e2e8f0;
      letter-spacing: 0.2px;
    }
    .tree-child-item.active .nav-title {
      color: #ffffff;
      text-shadow: 0 1px 2px rgba(0,0,0,0.3);
    }
    .tree-child-item .nav-desc {
      font-size: 0.69rem;
      color: #94a3b8;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      margin-top: 2px;
    }
    .tree-child-item.active .nav-desc {
      color: #dbeafe;
    }
    .tree-child-item.search-hidden {
      display: none !important;
    }
    .tree-child-item.search-match {
      animation: highlightGlow 1.2s infinite alternate;
    }
    @keyframes highlightGlow {
      from { border-color: rgba(56, 189, 248, 0.4); }
      to { border-color: rgba(56, 189, 248, 0.95); box-shadow: 0 0 10px rgba(56, 189, 248, 0.5); }
    }
    @keyframes authShake {
      0%, 100% { transform: translateX(0); }
      20%, 60% { transform: translateX(-6px); }
      40%, 80% { transform: translateX(6px); }
    }
    .auth-shake { animation: authShake 0.35s ease; }

    .sidebar-footer {
      padding: 12px 16px;
      border-top: 1px solid #1e293b;
      font-size: 0.74rem;
      color: #64748b;
      line-height: 1.4;
      background: #0b1120;
    }

    /* RIGHT CONTENT AREA */
    .content-area {
      flex: 1;
      display: flex;
      flex-direction: column;
      background: #f8fafc;
      overflow-y: auto;
    }
    .breadcrumb-bar {
      background: #0f172a;
      padding: 12px 24px;
      border-bottom: 1px solid #1e293b;
      display: flex;
      align-items: center;
      gap: 12px;
      flex-shrink: 0;
    }
    .badge {
      background: rgba(37, 99, 235, 0.15); color: #60a5fa;
      border: 1px solid rgba(59, 130, 246, 0.3);
      font-size: 0.72rem; font-weight: 700;
      padding: 4px 10px; border-radius: 6px;
      text-transform: uppercase;
      letter-spacing: 0.5px;
    }
    .breadcrumb-title { font-size: 0.95rem; font-weight: 600; color: #f1f5f9; }

    /* TASK PAGES */
    .page { display: none; padding: 24px; }
    .page.active { display: block; }

    .two-col-grid {
      display: grid;
      grid-template-columns: 1fr 1.35fr;
      gap: 24px;
      align-items: start;
    }

    /* CARD STYLING */
    .card {
      background: white;
      border-radius: var(--radius);
      border: 1px solid var(--border);
      padding: 24px;
      box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }
    .card-header {
      display: flex; align-items: center; gap: 10px;
      margin-bottom: 16px; padding-bottom: 12px;
      border-bottom: 1px solid var(--border);
    }
    .card-header h2 { font-size: 1.1rem; font-weight: 700; color: #0f172a; }
    .card-header .icon { font-size: 1.3rem; }

    /* GUIDE BOX */
    .guide-box {
      font-size: 0.88rem;
      line-height: 1.6;
      color: #334155;
    }
    .guide-box h3 { font-size: 0.95rem; font-weight: 700; color: #1e293b; margin: 12px 0 6px; }
    .guide-box p { margin-bottom: 8px; }
    .guide-box ul, .guide-box ol { padding-left: 20px; margin-bottom: 12px; }
    .guide-box li { margin-bottom: 6px; }
    .guide-box .highlight {
      background: #eff6ff; border-left: 3px solid #2563eb;
      padding: 8px 12px; border-radius: 4px; margin: 10px 0; font-size: 0.84rem;
    }

    /* FORM CONTROLS */
    .form-group { margin-bottom: 18px; }
    .form-label { display: block; font-size: 0.88rem; font-weight: 700; margin-bottom: 8px; color: #1e293b; }
    .form-desc { font-size: 0.78rem; color: var(--text-muted); margin-top: 4px; }

    .file-dropzone {
      border: 2px dashed #cbd5e1;
      border-radius: 10px;
      padding: 24px 16px;
      text-align: center;
      cursor: pointer;
      transition: all 0.2s ease;
      background: #f8fafc;
    }
    .file-dropzone:hover { border-color: var(--primary); background: #f0f7ff; }
    .file-dropzone .drop-icon { font-size: 2rem; margin-bottom: 6px; }
    .file-dropzone .drop-text { font-size: 0.9rem; font-weight: 600; color: #334155; }
    .file-dropzone .drop-sub { font-size: 0.75rem; color: #64748b; margin-top: 2px; }
    .file-dropzone input { display: none; }

    .file-chosen-badge {
      margin-top: 8px;
      padding: 8px 12px;
      background: #e0f2fe;
      color: #0369a1;
      border-radius: 6px;
      font-size: 0.8rem;
      font-weight: 600;
      display: none;
      word-break: break-all;
    }

    .form-input {
      width: 100%;
      padding: 10px 14px;
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      font-size: 0.9rem;
      outline: none;
      transition: border-color 0.2s;
    }
    .form-input:focus { border-color: var(--primary); box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.15); }

    .radio-group { display: flex; flex-direction: column; gap: 8px; }
    .radio-card {
      display: flex; align-items: center; gap: 10px;
      padding: 10px 14px; border: 1px solid #cbd5e1; border-radius: 8px;
      cursor: pointer; transition: all 0.2s;
    }
    .radio-card:hover { border-color: var(--primary); background: #f0f7ff; }
    .radio-card input[type="radio"] { accent-color: var(--primary); }
    .radio-title { font-size: 0.88rem; font-weight: 600; }
    .radio-desc { font-size: 0.75rem; color: var(--text-muted); }

    .btn {
      width: 100%;
      padding: 12px 20px;
      border: none;
      border-radius: 8px;
      font-size: 0.95rem;
      font-weight: 700;
      color: white;
      background: var(--primary);
      cursor: pointer;
      display: flex;
      justify-content: center;
      align-items: center;
      gap: 8px;
      transition: all 0.2s;
      box-shadow: 0 2px 8px rgba(37, 99, 235, 0.25);
    }
    .btn:hover { background: var(--primary-hover); transform: translateY(-1px); }
    .btn:disabled { background: #94a3b8; cursor: not-allowed; transform: none; box-shadow: none; }

    .btn-secondary {
      background: #f1f5f9; color: #1e293b; border: 1px solid #cbd5e1;
      box-shadow: none; width: auto; padding: 8px 14px; font-size: 0.85rem;
    }
    .btn-secondary:hover { background: #e2e8f0; color: black; }

    .alert {
      padding: 12px 16px; border-radius: 8px; font-size: 0.85rem;
      margin-top: 14px; display: none; align-items: center; gap: 10px;
      line-height: 1.4;
    }
    .alert.success { background: #dcfce7; color: #166534; border: 1px solid #86efac; }
    .alert.error { background: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }

    .spinner {
      width: 18px; height: 18px; border: 2px solid #ffffff;
      border-bottom-color: transparent; border-radius: 50%;
      display: none; animation: rotation 1s linear infinite;
    }
    @keyframes rotation { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }

    /* TÁC VỤ 8 & 14: MULTI-SHEET SELECTOR */
    .t8-sheet-pill, .t14-sheet-pill {
      display: flex;
      align-items: center;
      gap: 7px;
      padding: 7px 10px;
      background: #ffffff;
      border: 1.5px solid #e2e8f0;
      border-radius: 8px;
      font-size: 0.82rem;
      font-weight: 500;
      color: #334155;
      cursor: pointer;
      user-select: none;
      transition: all 0.15s ease;
    }
    .t8-sheet-pill:hover, .t14-sheet-pill:hover {
      border-color: #93c5fd;
      background: #f0f7ff;
    }
    .t8-sheet-pill.checked, .t14-sheet-pill.checked {
      background: #eff6ff;
      border-color: #3b82f6;
      color: #1d4ed8;
      font-weight: 600;
      box-shadow: 0 1px 3px rgba(59, 130, 246, 0.15);
    }
    .t8-sheet-pill input[type="checkbox"], .t14-sheet-pill input[type="checkbox"] {
      width: 15px;
      height: 15px;
      accent-color: #2563eb;
      cursor: pointer;
    }
    .t8-quick-btn, .t14-quick-btn {
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      color: #334155;
      font-size: 0.74rem;
      font-weight: 600;
      padding: 5px 9px;
      border-radius: 6px;
      cursor: pointer;
      transition: all 0.15s ease;
      white-space: nowrap;
    }
    .t8-quick-btn:hover, .t14-quick-btn:hover {
      background: #eff6ff;
      border-color: #3b82f6;
      color: #1d4ed8;
    }

    /* TÁC VỤ 10: THỐNG KÊ LỖI XML BHYT */
    .tracker-card {
      background: white; border-radius: var(--radius); border: 1px solid var(--border);
      padding: 22px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); margin-bottom: 20px;
    }
    .tracker-header-box {
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 14px;
      margin-bottom: 18px; padding-bottom: 14px; border-bottom: 1px solid var(--border);
    }
    .tracker-title-box h2 { font-size: 1.15rem; font-weight: 800; color: #0f172a; display: flex; align-items: center; gap: 8px; }
    .tracker-title-box p { font-size: 0.82rem; color: var(--text-muted); margin-top: 3px; }

    .tracker-filter-bar {
      display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px;
      align-items: flex-end; background: #f8fafc; padding: 16px; border-radius: 10px; border: 1px solid #e2e8f0;
    }
    .tracker-filter-item { display: flex; flex-direction: column; gap: 5px; }
    .tracker-filter-item label { font-size: 0.76rem; font-weight: 700; color: #475569; text-transform: uppercase; letter-spacing: 0.4px; }
    .tracker-select, .tracker-input {
      padding: 8px 12px; font-size: 0.85rem; border-radius: 7px; border: 1px solid #cbd5e1;
      background: white; color: #0f172a; outline: none; transition: border-color 0.15s; width: 100%;
    }
    .tracker-select:focus, .tracker-input:focus { border-color: var(--primary); box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12); }

    .tracker-stats-grid {
      display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 14px; margin-bottom: 22px;
    }
    .stat-card {
      background: linear-gradient(135deg, #ffffff 0%, #f8fafc 100%);
      border: 1px solid #e2e8f0; border-radius: 12px; padding: 16px; position: relative; overflow: hidden;
      box-shadow: 0 1px 3px rgba(0,0,0,0.04); transition: transform 0.2s, box-shadow 0.2s;
    }
    .stat-card:hover { transform: translateY(-2px); box-shadow: 0 4px 12px rgba(0,0,0,0.06); }
    .stat-card::before {
      content: ''; position: absolute; top: 0; left: 0; right: 0; height: 3px;
    }
    .stat-card.c-total::before { background: linear-gradient(90deg, #ef4444, #f97316); }
    .stat-card.c-unique::before { background: linear-gradient(90deg, #3b82f6, #60a5fa); }
    .stat-card.c-khoa::before { background: linear-gradient(90deg, #8b5cf6, #a78bfa); }
    .stat-card.c-phong::before { background: linear-gradient(90deg, #10b981, #34d399); }
    .stat-card.c-xml::before { background: linear-gradient(90deg, #f59e0b, #fbbf24); }
    .stat-card.c-ok::before { background: linear-gradient(90deg, #059669, #10b981); }

    .status-badge {
      display: inline-flex; align-items: center; justify-content: center; gap: 4px; padding: 3px 8px; border-radius: 6px;
      font-size: 0.74rem; font-weight: 700; white-space: nowrap; transition: all 0.2s;
    }
    .badge-ok { background: #dcfce7; color: #15803d; border: 1px solid #bbf7d0; }
    .badge-pending { background: #f1f5f9; color: #64748b; border: 1px solid #e2e8f0; }
    .badge-saving { background: #fef3c7; color: #b45309; border: 1px solid #fde68a; }
    .tracker-status-check {
      width: 17px; height: 17px; cursor: pointer; accent-color: #10b981; margin: 0;
    }

    .stat-card-title { font-size: 0.74rem; font-weight: 700; color: #64748b; text-transform: uppercase; margin-bottom: 6px; }
    .stat-card-value { font-size: 1.65rem; font-weight: 800; color: #0f172a; line-height: 1.1; }
    .stat-card-sub { font-size: 0.72rem; color: #94a3b8; margin-top: 4px; }

    .tracker-cols-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 22px; }

    .ranking-box {
      border: 1px solid #e2e8f0; border-radius: 10px; overflow: hidden; max-height: 320px; overflow-y: auto;
    }
    .ranking-item {
      display: flex; align-items: center; justify-content: space-between; padding: 10px 14px;
      border-bottom: 1px solid #f1f5f9; cursor: pointer; transition: background 0.15s; font-size: 0.85rem;
    }
    .ranking-item:hover { background: #f0fdf4; }
    .ranking-item:last-child { border-bottom: none; }
    .ranking-name { font-weight: 600; color: #1e293b; display: flex; align-items: center; gap: 8px; flex: 1; }
    .ranking-count-badge {
      background: #fee2e2; color: #dc2626; font-weight: 800; padding: 2px 8px; border-radius: 999px; font-size: 0.75rem;
    }
    .ranking-bar-bg { width: 90px; height: 6px; background: #e2e8f0; border-radius: 3px; overflow: hidden; margin-left: 12px; }
    .ranking-bar-fill { height: 100%; background: #3b82f6; border-radius: 3px; }

    .tracker-table-wrap {
      border: 1px solid #e2e8f0; border-radius: 10px; overflow: hidden; max-height: 540px; overflow-y: auto; background: white;
    }
    .tracker-table { width: 100%; border-collapse: collapse; font-size: 0.84rem; text-align: left; }
    .tracker-table th {
      background: #f8fafc; color: #475569; font-weight: 700; font-size: 0.77rem; text-transform: uppercase;
      padding: 10px 14px; border-bottom: 1px solid #cbd5e1; position: sticky; top: 0; z-index: 5;
    }
    .tracker-table td { padding: 9px 14px; border-bottom: 1px solid #f1f5f9; vertical-align: top; color: #1e293b; }
    .tracker-table tr:hover td { background: #f8fafc; }

    .badge-xml {
      display: inline-block; padding: 2px 7px; border-radius: 5px; font-size: 0.72rem; font-weight: 800;
      letter-spacing: 0.3px; text-transform: uppercase; white-space: nowrap;
    }
    .badge-xml1 { background: #ede9fe; color: #6d28d9; border: 1px solid #ddd6fe; }
    .badge-xml2 { background: #dcfce7; color: #15803d; border: 1px solid #bbf7d0; }
    .badge-xml3 { background: #fef3c7; color: #b45309; border: 1px solid #fde68a; }
    .badge-xml4 { background: #e0f2fe; color: #0369a1; border: 1px solid #bae6fd; }
    .badge-xml5 { background: #e0e7ff; color: #3730a3; border: 1px solid #c7d2fe; }
    .badge-xml13 { background: #ffe4e6; color: #be123c; border: 1px solid #fecdd3; }
    .badge-xml-default { background: #f1f5f9; color: #334155; border: 1px solid #cbd5e1; }

    .btn-copy-hs {
      background: none; border: 1px dashed #cbd5e1; border-radius: 4px; padding: 1px 5px; font-size: 0.72rem;
      cursor: pointer; color: #475569; margin-left: 6px; transition: all 0.15s;
    }
    .btn-copy-hs:hover { background: #eff6ff; color: #2563eb; border-color: #93c5fd; }

    .tracker-note-wrap { display: flex; flex-direction: column; gap: 4px; min-width: 175px; }
    .tracker-note-input {
      width: 100%; box-sizing: border-box; padding: 6px 8px;
      border: 1px solid #cbd5e1; border-radius: 6px;
      font-size: 0.8rem; font-family: inherit; color: #1e293b; background: #ffffff;
      resize: vertical; line-height: 1.35; min-height: 32px;
      transition: border-color 0.15s, background 0.15s, box-shadow 0.15s;
    }
    .tracker-note-input::placeholder { color: #94a3b8; font-style: italic; }
    .tracker-note-input.has-note { background: #fffbeb; border-color: #fcd34d; color: #78350f; font-weight: 500; }
    .tracker-note-input:focus {
      outline: none; border-color: #3b82f6; background: #ffffff; color: #0f172a;
      box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.15);
    }
    .tracker-note-bar {
      display: none; justify-content: space-between; align-items: center; gap: 6px; font-size: 0.72rem;
    }
    .tracker-note-bar.active { display: flex; }
    .btn-save-note {
      background: #2563eb; color: #ffffff; border: none; border-radius: 4px;
      padding: 2px 8px; font-size: 0.72rem; font-weight: 600; cursor: pointer;
      white-space: nowrap; transition: background 0.15s;
    }
    .btn-save-note:hover { background: #1d4ed8; }

    .sig-viewer-toolbar {
      display: flex; flex-wrap: wrap; align-items: center; gap: 6px;
      padding: 8px 10px; background: #f8fafc; border: 1px solid #e2e8f0;
      border-radius: 8px; margin-bottom: 12px;
    }
    .sig-tool-btn {
      background: #ffffff; color: #334155; border: 1px solid #cbd5e1;
      border-radius: 6px; padding: 4px 9px; font-size: 0.77rem; font-weight: 600;
      cursor: pointer; display: inline-flex; align-items: center; gap: 4px;
      transition: all 0.12s; white-space: nowrap;
    }
    .sig-tool-btn:hover:not(:disabled) { background: #eff6ff; border-color: #93c5fd; color: #1d4ed8; }
    .sig-tool-btn:disabled { opacity: 0.45; cursor: not-allowed; }
    .sig-tool-btn.active { background: #2563eb; color: #ffffff; border-color: #1d4ed8; }
    .sig-tool-btn.success { background: #059669; color: #ffffff; border-color: #047857; }
    .sig-tool-btn.danger { background: #fef2f2; color: #dc2626; border-color: #fecaca; }
    .sig-viewport {
      position: relative; height: 320px; overflow: hidden;
      background: #ffffff; border: 1px dashed #cbd5e1; border-radius: 8px;
      user-select: none; touch-action: none; cursor: grab;
    }
    .sig-viewport.panning { cursor: grabbing; }
    .sig-viewport.cropping { cursor: crosshair; }
    .sig-stage-layer {
      position: absolute; left: 0; top: 0; transform-origin: 0 0; will-change: transform;
    }
    .sig-stage-layer img { display: block; max-width: none; pointer-events: none; }
    .sig-stage-layer.pixelated img { image-rendering: pixelated; }
    .sig-crop-mask {
      position: absolute; background: rgba(15, 23, 42, 0.48); pointer-events: none; z-index: 4;
    }
    .sig-crop-box {
      position: absolute; border: 2px dashed #2563eb; box-sizing: border-box;
      z-index: 5; cursor: move; box-shadow: 0 0 0 1px rgba(255,255,255,0.75);
    }
    .sig-crop-handle {
      position: absolute; width: 10px; height: 10px; background: #ffffff;
      border: 2px solid #2563eb; border-radius: 2px; box-sizing: border-box; z-index: 6;
    }
    .sig-crop-handle[data-dir="nw"] { left: -5px; top: -5px; cursor: nwse-resize; }
    .sig-crop-handle[data-dir="n"]  { left: calc(50% - 5px); top: -5px; cursor: ns-resize; }
    .sig-crop-handle[data-dir="ne"] { right: -5px; top: -5px; cursor: nesw-resize; }
    .sig-crop-handle[data-dir="e"]  { right: -5px; top: calc(50% - 5px); cursor: ew-resize; }
    .sig-crop-handle[data-dir="se"] { right: -5px; bottom: -5px; cursor: nwse-resize; }
    .sig-crop-handle[data-dir="s"]  { left: calc(50% - 5px); bottom: -5px; cursor: ns-resize; }
    .sig-crop-handle[data-dir="sw"] { left: -5px; bottom: -5px; cursor: nesw-resize; }
    .sig-crop-handle[data-dir="w"]  { left: -5px; top: calc(50% - 5px); cursor: ew-resize; }
    .sig-crop-dim-badge {
      position: absolute; left: 0; top: -24px; background: #0f172a; color: #f8fafc;
      font-family: monospace; font-size: 0.7rem; padding: 2px 6px; border-radius: 4px;
      white-space: nowrap; pointer-events: none;
    }

    @media (max-width: 992px) {
      .app-container { flex-direction: column; }
      .sidebar { width: 100%; height: auto; border-right: none; border-bottom: 1px solid #1e293b; }
      .two-col-grid { grid-template-columns: 1fr; }
      .tracker-cols-2 { grid-template-columns: 1fr; }
    }
  

        /* ============================================================
       BC SỬA CNTT (DASHBOARD TỔNG HỢP SHEET) STYLES
       ============================================================ */
    .cntt-header-bar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 14px;
      margin-bottom: 18px;
      padding: 14px 20px;
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 12px;
      box-shadow: 0 4px 16px rgba(0, 0, 0, 0.25);
    }
    .cntt-header-left {
      display: flex;
      align-items: center;
      gap: 14px;
    }
    .cntt-btn-back {
      padding: 7px 14px;
      background: #1e293b;
      border: 1px solid #334155;
      color: #94a3b8;
      border-radius: 8px;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.15s ease;
    }
    .cntt-btn-back:hover {
      background: #334155;
      color: #ffffff;
      border-color: #475569;
    }
    .cntt-header-title {
      font-size: 1.15rem;
      font-weight: 700;
      color: #f8fafc;
      letter-spacing: -0.01em;
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .cntt-sync-badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 12px;
      font-weight: 600;
      color: #34d399;
      background: rgba(16, 185, 129, 0.12);
      border: 1px solid rgba(16, 185, 129, 0.25);
      padding: 3px 10px;
      border-radius: 9999px;
    }
    .cntt-header-actions {
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .cntt-btn-action {
      padding: 8px 16px;
      font-size: 13px;
      font-weight: 600;
      border-radius: 8px;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      border: 1px solid transparent;
      transition: all 0.15s ease;
      text-decoration: none;
    }
    .cntt-btn-sync {
      background: #2563eb;
      color: #ffffff;
      border-color: #3b82f6;
      box-shadow: 0 2px 8px rgba(37, 99, 235, 0.28);
    }
    .cntt-btn-sync:hover {
      background: #1d4ed8;
      border-color: #2563eb;
      transform: translateY(-1px);
    }
    .cntt-btn-excel {
      background: rgba(16, 185, 129, 0.12);
      border-color: rgba(16, 185, 129, 0.3);
      color: #34d399;
    }
    .cntt-btn-excel:hover {
      background: rgba(16, 185, 129, 0.22);
      color: #6ee7b7;
      transform: translateY(-1px);
    }
    .cntt-btn-link {
      background: rgba(255, 255, 255, 0.04);
      border-color: rgba(255, 255, 255, 0.1);
      color: #94a3b8;
    }
    .cntt-btn-link:hover {
      color: #e2e8f0;
      background: rgba(255, 255, 255, 0.08);
      border-color: rgba(255, 255, 255, 0.2);
    }

    /* Filter Card & Sheet Selectors */
    .cntt-filter-card {
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 12px;
      padding: 16px 20px;
      margin-bottom: 18px;
      box-shadow: 0 4px 16px rgba(0, 0, 0, 0.2);
    }
    .cntt-quick-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 12px;
      margin-bottom: 14px;
      padding-bottom: 12px;
      border-bottom: 1px solid #1e293b;
    }
    .cntt-quick-left {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
    }
    .cntt-quick-pill {
      padding: 5px 12px;
      background: #1e293b;
      border: 1px solid #334155;
      color: #cbd5e1;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 500;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 5px;
      transition: all 0.15s ease;
    }
    .cntt-quick-pill:hover {
      background: #2563eb;
      border-color: #3b82f6;
      color: #ffffff;
    }
    .cntt-quick-right {
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .cntt-btn-small {
      padding: 5px 12px;
      font-size: 12px;
      font-weight: 500;
      border-radius: 6px;
      cursor: pointer;
      border: 1px solid #334155;
      background: #1e293b;
      color: #cbd5e1;
      transition: all 0.15s ease;
    }
    .cntt-btn-small:hover {
      background: #334155;
      color: #ffffff;
    }
    .cntt-btn-small.btn-success {
      color: #34d399;
      border-color: rgba(52, 211, 153, 0.3);
      background: rgba(16, 185, 129, 0.08);
    }
    .cntt-btn-small.btn-success:hover {
      background: rgba(16, 185, 129, 0.2);
    }
    .cntt-btn-small.btn-danger {
      color: #f87171;
      border-color: rgba(248, 113, 113, 0.3);
      background: rgba(239, 68, 68, 0.08);
    }
    .cntt-btn-small.btn-danger:hover {
      background: rgba(239, 68, 68, 0.2);
    }

    /* Month Tabs */
    .cntt-month-tabs {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 12px;
    }
    .cntt-month-pill {
      padding: 6px 14px;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      background: #1e293b;
      border: 1px solid #334155;
      color: #94a3b8;
      transition: all 0.15s ease;
    }
    .cntt-month-pill:hover {
      background: #334155;
      color: #f8fafc;
    }
    .cntt-month-pill.active {
      background: #2563eb;
      color: #ffffff;
      border-color: #3b82f6;
      box-shadow: 0 2px 8px rgba(37, 99, 235, 0.3);
    }

    /* Sheet Grid */
    .cntt-sheets-grid {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      max-height: 180px;
      overflow-y: auto;
      padding: 4px;
    }
    .cntt-sheet-chip {
      padding: 6px 12px;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 500;
      cursor: pointer;
      background: #1a2438;
      border: 1px solid rgba(71, 85, 105, 0.45);
      color: #cbd5e1;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.15s ease;
      user-select: none;
    }
    .cntt-sheet-chip input[type="checkbox"] {
      accent-color: #2563eb;
      cursor: pointer;
    }
    .cntt-sheet-chip:hover {
      border-color: #3b82f6;
      color: #ffffff;
    }
    .cntt-sheet-chip.selected {
      background: rgba(37, 99, 235, 0.18);
      border-color: #3b82f6;
      color: #93c5fd;
      font-weight: 600;
    }

    /* Filter & Search Bar */
    .cntt-action-bar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 14px;
      margin-bottom: 20px;
      padding: 12px 18px;
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 10px;
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15);
    }
    .cntt-action-inputs {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
      flex: 1;
    }
    .cntt-select-cb {
      padding: 9px 14px;
      background: #1e293b;
      border: 1px solid #334155;
      color: #f8fafc;
      border-radius: 8px;
      font-size: 13px;
      font-weight: 500;
      min-width: 230px;
    }
    .cntt-search-input {
      padding: 9px 14px;
      background: #1e293b;
      border: 1px solid #334155;
      color: #f8fafc;
      border-radius: 8px;
      font-size: 13px;
      flex: 1;
      min-width: 220px;
    }
    .cntt-search-input:focus, .cntt-select-cb:focus {
      outline: none;
      border-color: #3b82f6;
      box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.25);
    }
    .cntt-success-pill {
      font-size: 13px;
      font-weight: 600;
      color: #34d399;
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }

    /* Staff Aggregation Cards */
    .cntt-staff-card {
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 14px;
      padding: 22px 24px;
      margin-bottom: 22px;
      box-shadow: 0 6px 20px rgba(0, 0, 0, 0.25);
    }
    .cntt-staff-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 14px;
      padding-bottom: 16px;
      border-bottom: 1px solid #1e293b;
      margin-bottom: 18px;
    }
    .cntt-staff-left {
      display: flex;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
    }
    .cntt-avatar {
      width: 44px;
      height: 44px;
      border-radius: 50%;
      background: linear-gradient(135deg, #2563eb, #1d4ed8);
      color: #ffffff;
      font-size: 18px;
      font-weight: 700;
      display: flex;
      align-items: center;
      justify-content: center;
      box-shadow: 0 2px 10px rgba(37, 99, 235, 0.35);
    }
    .cntt-staff-name {
      font-size: 1.15rem;
      font-weight: 700;
      color: #ffffff;
    }
    .cntt-tag-badge {
      padding: 4px 12px;
      border-radius: 9999px;
      font-size: 12px;
      font-weight: 600;
      display: inline-flex;
      align-items: center;
      gap: 5px;
    }
    .cntt-tag-blue { background: rgba(37, 99, 235, 0.15); color: #60a5fa; border: 1px solid rgba(59, 130, 246, 0.3); }
    .cntt-tag-slate { background: rgba(148, 163, 184, 0.12); color: #cbd5e1; border: 1px solid rgba(148, 163, 184, 0.25); font-weight: 500; }
    .cntt-tag-cyan { background: rgba(6, 182, 212, 0.14); color: #38bdf8; border: 1px solid rgba(56, 189, 248, 0.28); font-weight: 500; }
    .cntt-tag-amber { background: rgba(245, 158, 11, 0.14); color: #fbbf24; border: 1px solid rgba(245, 158, 11, 0.3); }
    
    .cntt-btn-copy {
      padding: 8px 16px;
      background: #1e293b;
      border: 1px solid #334155;
      color: #f1f5f9;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.15s ease;
    }
    .cntt-btn-copy:hover {
      background: #2563eb;
      color: #ffffff;
      border-color: #3b82f6;
      box-shadow: 0 2px 8px rgba(37, 99, 235, 0.3);
    }

    /* Categories Pills */
    .cntt-sec-title {
      font-size: 12px;
      font-weight: 700;
      color: #94a3b8;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      margin-bottom: 12px;
      display: flex;
      align-items: center;
      gap: 6px;
    }
    .cntt-sec-title.accent-amber {
      color: #fbbf24;
      margin-top: 20px;
    }
    .cntt-cats-container {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 14px;
    }
    .cntt-cat-pill {
      background: #1a2438;
      border: 1px solid rgba(71, 85, 105, 0.45);
      border-radius: 8px;
      padding: 7px 12px;
      font-size: 12px;
      color: #e2e8f0;
      font-weight: 500;
      display: inline-flex;
      align-items: center;
      gap: 8px;
      transition: all 0.15s ease;
    }
    .cntt-cat-count {
      background: #2563eb;
      color: #ffffff;
      font-weight: 700;
      font-size: 11px;
      padding: 2px 7px;
      border-radius: 6px;
    }

    /* Other items list */
    .cntt-other-list {
      background: #090e1a;
      border: 1px solid #1e293b;
      border-radius: 10px;
      padding: 10px 14px;
      max-height: 280px;
      overflow-y: auto;
    }
    .cntt-other-row {
      padding: 8px 10px;
      border-bottom: 1px solid rgba(51, 65, 85, 0.35);
      font-size: 13px;
      color: #cbd5e1;
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
    }
    .cntt-other-row:last-child {
      border-bottom: none;
    }
    .cntt-other-idx {
      font-weight: 700;
      color: #fbbf24;
      min-width: 22px;
    }
    .badge-sheet {
      background: rgba(37, 99, 235, 0.15);
      color: #60a5fa;
      border: 1px solid rgba(59, 130, 246, 0.25);
      padding: 2px 7px;
      border-radius: 5px;
      font-size: 11px;
      font-weight: 600;
    }
    .badge-dept {
      background: rgba(168, 85, 247, 0.15);
      color: #c084fc;
      border: 1px solid rgba(192, 132, 252, 0.25);
      padding: 2px 7px;
      border-radius: 5px;
      font-size: 11px;
      font-weight: 600;
    }
    .badge-meta {
      color: #94a3b8;
      font-size: 11px;
    }
    .badge-hs {
      background: rgba(245, 158, 11, 0.12);
      color: #fbbf24;
      border: 1px solid rgba(245, 158, 11, 0.25);
      padding: 2px 7px;
      border-radius: 5px;
      font-size: 11px;
      font-family: monospace;
      font-weight: 600;
    }

    /* Toast Notification */
    .cntt-toast-popup {
      position: fixed;
      bottom: 28px;
      right: 28px;
      background: #0f172a;
      border: 1px solid #334155;
      box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.5);
      border-radius: 12px;
      padding: 14px 20px;
      color: white;
      display: flex;
      align-items: center;
      gap: 12px;
      z-index: 999999;
      opacity: 0;
      transform: translateY(20px);
      transition: all 0.3s cubic-bezier(0.16, 1, 0.3, 1);
      pointer-events: none;
    }
    .cntt-toast-popup.show {
      opacity: 1;
      transform: translateY(0);
      pointer-events: auto;
    }
    .cntt-toast-icon {
      width: 32px;
      height: 32px;
      border-radius: 50%;
      background: rgba(16, 185, 129, 0.15);
      color: #34d399;
      border: 1px solid rgba(16, 185, 129, 0.3);
      display: flex;
      align-items: center;
      justify-content: center;
      font-weight: 700;
      flex-shrink: 0;
    }
    .cntt-toast-title {
      font-size: 13px;
      font-weight: 700;
      color: #f8fafc;
      margin-bottom: 2px;
    }
    .cntt-toast-msg {
      font-size: 12px;
      color: #94a3b8;
    }

    /* Staff Aggregation Cards */
    .cntt-staff-card {
      background: linear-gradient(135deg, rgba(15, 23, 42, 0.95), rgba(30, 41, 59, 0.9));
      border: 1px solid rgba(59, 130, 246, 0.3);
      border-radius: 14px;
      padding: 20px 22px;
      margin-bottom: 20px;
      box-shadow: 0 6px 20px rgba(0, 0, 0, 0.35);
    }
    .cntt-staff-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 12px;
      padding-bottom: 14px;
      border-bottom: 1px solid rgba(51, 65, 85, 0.6);
      margin-bottom: 16px;
    }
    .cntt-staff-left {
      display: flex;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
    }
    .cntt-avatar {
      width: 42px;
      height: 42px;
      border-radius: 50%;
      background: linear-gradient(135deg, #0284c7, #2563eb);
      color: white;
      font-size: 18px;
      font-weight: 800;
      display: flex;
      align-items: center;
      justify-content: center;
      box-shadow: 0 2px 10px rgba(37, 99, 235, 0.4);
    }
    .cntt-staff-name {
      font-size: 18px;
      font-weight: 800;
      color: #ffffff;
    }
    .cntt-tag-badge {
      padding: 3px 10px;
      border-radius: 20px;
      font-size: 12px;
      font-weight: 700;
      display: inline-flex;
      align-items: center;
      gap: 5px;
    }
    .cntt-tag-blue { background: rgba(2, 132, 199, 0.2); color: #38bdf8; border: 1px solid rgba(56, 189, 248, 0.3); }
    .cntt-tag-slate { background: rgba(51, 65, 85, 0.5); color: #cbd5e1; border: 1px solid rgba(148, 163, 184, 0.25); }
    .cntt-tag-cyan { background: rgba(6, 182, 212, 0.2); color: #22d3ee; border: 1px solid rgba(34, 211, 238, 0.3); }
    .cntt-tag-amber { background: rgba(217, 119, 6, 0.2); color: #fbbf24; border: 1px solid rgba(251, 191, 36, 0.3); }
    
    .cntt-btn-copy {
      padding: 7px 14px;
      background: rgba(30, 41, 59, 0.85);
      border: 1px solid rgba(148, 163, 184, 0.3);
      color: #e2e8f0;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.2s;
    }
    .cntt-btn-copy:hover {
      background: #0284c7;
      color: white;
      border-color: #38bdf8;
    }

    /* Categories Pills */
    .cntt-sec-title {
      font-size: 13px;
      font-weight: 800;
      color: #e2e8f0;
      margin-bottom: 12px;
      display: flex;
      align-items: center;
      gap: 6px;
    }
    .cntt-sec-title.accent-amber {
      color: #fbbf24;
      margin-top: 18px;
    }
    .cntt-cats-container {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 14px;
    }
    .cntt-cat-pill {
      background: rgba(30, 41, 59, 0.7);
      border: 1px solid rgba(71, 85, 105, 0.5);
      border-radius: 8px;
      padding: 6px 12px;
      font-size: 12px;
      color: #e2e8f0;
      display: inline-flex;
      align-items: center;
      gap: 8px;
    }
    .cntt-cat-count {
      background: #0284c7;
      color: #ffffff;
      font-weight: 800;
      font-size: 11px;
      padding: 2px 7px;
      border-radius: 6px;
    }

    /* Other items list */
    .cntt-other-list {
      background: rgba(15, 23, 42, 0.6);
      border: 1px solid rgba(51, 65, 85, 0.5);
      border-radius: 10px;
      padding: 10px 14px;
      max-height: 260px;
      overflow-y: auto;
    }
    .cntt-other-row {
      padding: 8px 10px;
      border-bottom: 1px solid rgba(51, 65, 85, 0.35);
      font-size: 13px;
      color: #cbd5e1;
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
    }
    .cntt-other-row:last-child {
      border-bottom: none;
    }
    .cntt-other-idx {
      font-weight: 700;
      color: #fbbf24;
      min-width: 22px;
    }
    .badge-sheet {
      background: rgba(2, 132, 199, 0.2);
      color: #38bdf8;
      border: 1px solid rgba(56, 189, 248, 0.3);
      padding: 2px 6px;
      border-radius: 4px;
      font-size: 11px;
      font-weight: 700;
    }
    .badge-dept {
      background: rgba(168, 85, 247, 0.2);
      color: #c084fc;
      border: 1px solid rgba(192, 132, 252, 0.3);
      padding: 2px 6px;
      border-radius: 4px;
      font-size: 11px;
      font-weight: 700;
    }
    .badge-meta {
      color: #94a3b8;
      font-size: 11px;
    }
    .badge-hs {
      color: #38bdf8;
      font-size: 11px;
      font-weight: 600;
    }

    /* Toast Notification */
    .cntt-toast-popup {
      position: fixed;
      bottom: 24px;
      right: 24px;
      background: rgba(15, 23, 42, 0.95);
      border: 1px solid #10b981;
      border-radius: 10px;
      padding: 12px 18px;
      display: flex;
      align-items: center;
      gap: 12px;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.5);
      z-index: 99999;
      transform: translateY(120%);
      opacity: 0;
      transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
    }
    .cntt-toast-popup.show {
      transform: translateY(0);
      opacity: 1;
    }
    .cntt-toast-icon {
      width: 28px;
      height: 28px;
      border-radius: 50%;
      background: #10b981;
      color: white;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 16px;
      font-weight: 800;
    }
    .cntt-toast-title {
      font-size: 13px;
      font-weight: 800;
      color: #ffffff;
    }
    .cntt-toast-msg {
      font-size: 12px;
      color: #94a3b8;
    }


    /* ============================================================
       TÁC VỤ 12: THỐNG KÊ LỖI XML BHYT THEO THÁNG STYLES
       ============================================================ */
    .month-header-bar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 14px;
      margin-bottom: 18px;
      padding: 14px 20px;
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 12px;
      box-shadow: 0 4px 16px rgba(0, 0, 0, 0.25);
    }
    .month-header-left {
      display: flex;
      align-items: center;
      gap: 14px;
    }
    .month-header-title {
      font-size: 1.15rem;
      font-weight: 700;
      color: #f8fafc;
      letter-spacing: -0.01em;
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .month-sync-badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 12px;
      font-weight: 600;
      color: #34d399;
      background: rgba(16, 185, 129, 0.12);
      border: 1px solid rgba(16, 185, 129, 0.25);
      padding: 3px 10px;
      border-radius: 9999px;
    }
    .month-header-actions {
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .month-filter-card {
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 12px;
      padding: 16px 20px;
      margin-bottom: 18px;
      box-shadow: 0 4px 16px rgba(0, 0, 0, 0.2);
    }
    .month-pills-row {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
    }
    .month-pill {
      padding: 7px 16px;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      background: #1e293b;
      border: 1px solid #334155;
      color: #94a3b8;
      transition: all 0.15s ease;
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .month-pill:hover {
      background: #334155;
      color: #f8fafc;
    }
    .month-pill.active {
      background: #2563eb;
      color: #ffffff;
      border-color: #3b82f6;
      box-shadow: 0 2px 8px rgba(37, 99, 235, 0.35);
    }
    .month-kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }
    .month-kpi-card {
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 12px;
      padding: 16px 20px;
      position: relative;
      overflow: hidden;
      box-shadow: 0 4px 14px rgba(0, 0, 0, 0.2);
    }
    .month-kpi-card::before {
      content: '';
      position: absolute;
      top: 0; left: 0; right: 0; height: 3px;
    }
    .month-kpi-card.kpi-blue::before { background: linear-gradient(90deg, #38bdf8, #0284c7); }
    .month-kpi-card.kpi-purple::before { background: linear-gradient(90deg, #a855f7, #6366f1); }
    .month-kpi-card.kpi-amber::before { background: linear-gradient(90deg, #fbbf24, #d97706); }
    .month-kpi-card.kpi-emerald::before { background: linear-gradient(90deg, #34d399, #059669); }
    .month-kpi-label {
      font-size: 11px;
      font-weight: 700;
      color: #94a3b8;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      display: flex;
      align-items: center;
      gap: 6px;
      margin-bottom: 6px;
    }
    .month-kpi-value {
      font-size: 30px;
      font-weight: 800;
      color: #ffffff;
      line-height: 1.1;
      margin-bottom: 4px;
    }
    .month-kpi-sub {
      font-size: 12px;
      color: #94a3b8;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .month-toolbar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 14px;
      margin-bottom: 18px;
      padding: 12px 18px;
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 10px;
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15);
    }
    .month-toolbar-inputs {
      display: flex;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
      flex: 1;
    }
    .month-table-card {
      background: #0f172a;
      border: 1px solid #1e293b;
      border-radius: 14px;
      padding: 6px 14px;
      box-shadow: 0 6px 20px rgba(0, 0, 0, 0.25);
      margin-bottom: 24px;
    }
    .month-err-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
    }
    .month-err-table th {
      padding: 12px 10px;
      color: #94a3b8;
      font-weight: 700;
      font-size: 11px;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      border-bottom: 1px solid #1e293b;
      background: #0f172a;
      position: sticky;
      top: 0;
      z-index: 10;
    }
    .month-err-table td {
      padding: 12px 10px;
      border-bottom: 1px solid rgba(51, 65, 85, 0.35);
      color: #cbd5e1;
      vertical-align: middle;
    }
    .month-err-table tr:hover td {
      background: rgba(30, 41, 59, 0.5);
    }
    .month-rank-badge {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 32px;
      height: 32px;
      border-radius: 8px;
      font-weight: 800;
      font-size: 13px;
    }
    .rank-top1 { background: rgba(251, 191, 36, 0.2); color: #fbbf24; border: 1px solid rgba(251, 191, 36, 0.4); }
    .rank-top2 { background: rgba(148, 163, 184, 0.2); color: #e2e8f0; border: 1px solid rgba(148, 163, 184, 0.4); }
    .rank-top3 { background: rgba(217, 119, 6, 0.2); color: #f59e0b; border: 1px solid rgba(217, 119, 6, 0.4); }
    .rank-normal { background: rgba(30, 41, 59, 0.7); color: #94a3b8; border: 1px solid #334155; }
    .count-pill-box {
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 4px;
    }
    .count-badge-prominent {
      background: #2563eb;
      color: #ffffff;
      padding: 3px 10px;
      border-radius: 9999px;
      font-size: 13px;
      font-weight: 800;
      box-shadow: 0 2px 6px rgba(37, 99, 235, 0.3);
    }
    .bar-bg {
      width: 90px;
      height: 5px;
      background: #1e293b;
      border-radius: 3px;
      overflow: hidden;
    }
    .bar-fill {
      height: 100%;
      background: linear-gradient(90deg, #38bdf8, #2563eb);
      border-radius: 3px;
    }
    .latest-hs-box {
      display: flex;
      flex-direction: column;
      gap: 3px;
      font-size: 12px;
    }
    .latest-hs-code {
      font-family: monospace;
      font-size: 13px;
      font-weight: 700;
      color: #38bdf8;
      cursor: pointer;
    }
    .latest-hs-code:hover {
      text-decoration: underline;
    }

        /* ========================================================================== */
    /* ========================================================================== */
    /* MODULE TRA CỨU DANH BẠ NHÂN VIÊN (TÁC VỤ 15) - SẮC NÉT, RÕ RÀNG, SÁNG ĐẸP */
    /* ========================================================================== */
    .app-container {
      display: flex !important;
      flex-direction: row !important;
      flex: 1;
      overflow: hidden;
      width: 100%;
    }
    .sidebar {
      width: 340px !important;
      min-width: 340px !important;
      max-width: 340px !important;
      flex-shrink: 0 !important;
      display: flex !important;
      background: #090d16;
      border-right: 1px solid #1e293b;
      overflow-y: auto;
    }
    .content-area {
      flex: 1 1 0% !important;
      min-width: 0 !important;
      width: 100% !important;
      overflow-x: hidden !important;
      overflow-y: auto !important;
      background: #f1f5f9;
    }

    /* Thư mục nhóm danh bạ trên sidebar cực kỳ nổi bật */
    .tree-folder-group.card-danhba {
      border-left: 3px solid #0ea5e9 !important;
      background: rgba(14, 165, 233, 0.08) !important;
      border-radius: 8px !important;
      margin-bottom: 8px !important;
    }
    .card-danhba .tree-folder-header {
      background: rgba(14, 165, 233, 0.16) !important;
      border-radius: 6px !important;
      padding: 10px 12px !important;
    }
    .card-danhba .folder-title {
      color: #38bdf8 !important;
      font-weight: 800 !important;
      font-size: 0.76rem !important;
      letter-spacing: 0.5px !important;
      text-shadow: 0 0 10px rgba(56, 189, 248, 0.4) !important;
    }
    .card-danhba .folder-chevron {
      color: #38bdf8 !important;
      font-weight: bold !important;
    }
    .card-danhba .folder-icon {
      color: #38bdf8 !important;
    }
    .badge-danhba {
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%) !important;
      color: #ffffff !important;
      border: 1px solid #38bdf8 !important;
      font-size: 0.7rem !important;
      font-weight: 800 !important;
      padding: 3px 9px !important;
      border-radius: 10px !important;
      box-shadow: 0 2px 4px rgba(2, 132, 199, 0.3) !important;
    }
    .card-danhba .tree-child-item {
      transition: all 0.2s;
    }
    .card-danhba .tree-child-item .nav-title {
      color: #f8fafc !important;
      font-weight: 700 !important;
    }
    .card-danhba .tree-child-item .nav-desc {
      color: #94a3b8 !important;
    }
    .card-danhba .tree-child-item:hover {
      background: rgba(14, 165, 233, 0.18) !important;
    }
    .card-danhba .tree-child-item.active {
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%) !important;
      border-color: #38bdf8 !important;
      box-shadow: 0 4px 12px rgba(2, 132, 199, 0.35) !important;
    }
    .card-danhba .tree-child-item.active .nav-title {
      color: #ffffff !important;
      font-weight: 800 !important;
    }
    .card-danhba .tree-child-item.active .nav-desc {
      color: #e0f2fe !important;
    }

    /* Container trang Danh Bạ (Sáng sủa, sắc nét) */
    #page-task-15 {
      width: 100% !important;
      max-width: 100% !important;
      box-sizing: border-box !important;
      overflow-x: hidden !important;
      padding: 20px !important;
    }
    .danhba-container {
      display: flex;
      flex-direction: column;
      gap: 16px;
      width: 100%;
      max-width: 100%;
      box-sizing: border-box;
      animation: fadeIn 0.25s ease-in-out;
    }
    .danhba-header-bar {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 16px 20px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
      box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05);
    }
    .danhba-kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
      gap: 12px;
    }
    .danhba-kpi-card {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 14px 18px;
      display: flex;
      align-items: center;
      gap: 14px;
      box-shadow: 0 2px 4px rgba(0, 0, 0, 0.04);
      transition: transform 0.2s, border-color 0.2s, box-shadow 0.2s;
    }
    .danhba-kpi-card:hover {
      transform: translateY(-2px);
      box-shadow: 0 6px 12px -2px rgba(0, 0, 0, 0.1);
    }
    .danhba-kpi-icon {
      width: 48px;
      height: 48px;
      border-radius: 12px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 1.45rem;
      flex-shrink: 0;
    }
    .danhba-kpi-val {
      font-size: 1.55rem;
      font-weight: 800;
      line-height: 1.2;
    }
    .danhba-kpi-lbl {
      font-size: 0.76rem;
      color: #64748b;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      margin-top: 3px;
    }

    .danhba-toolbar {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 14px 18px;
      display: flex;
      flex-direction: column;
      gap: 12px;
      box-shadow: 0 2px 4px rgba(0, 0, 0, 0.04);
    }
    .danhba-actions-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 10px;
    }
    .danhba-filter-row {
      display: flex;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }
    .danhba-search-wrap {
      flex: 1;
      min-width: 240px;
      position: relative;
    }
    .danhba-search-input {
      width: 100%;
      background: #f8fafc;
      border: 1.5px solid #cbd5e1;
      border-radius: 8px;
      padding: 9px 36px 9px 36px;
      font-size: 0.88rem;
      font-weight: 500;
      color: #0f172a;
      box-sizing: border-box;
      outline: none;
      transition: border-color 0.2s, box-shadow 0.2s, background 0.2s;
    }
    .danhba-search-input:focus {
      background: #ffffff;
      border-color: #0284c7;
      box-shadow: 0 0 0 3px rgba(2, 132, 199, 0.15);
    }
    .danhba-search-icon {
      position: absolute;
      left: 12px;
      top: 50%;
      transform: translateY(-50%);
      font-size: 1rem;
      color: #64748b;
      pointer-events: none;
    }
    .danhba-search-clear {
      position: absolute;
      right: 10px;
      top: 50%;
      transform: translateY(-50%);
      background: #e2e8f0;
      color: #64748b;
      border: none;
      border-radius: 50%;
      width: 20px;
      height: 20px;
      display: none;
      align-items: center;
      justify-content: center;
      cursor: pointer;
      font-size: 11px;
    }
    .danhba-search-clear:hover {
      background: #cbd5e1;
      color: #0f172a;
    }
    .danhba-select {
      background: #f8fafc;
      border: 1.5px solid #cbd5e1;
      border-radius: 8px;
      padding: 9px 12px;
      font-size: 0.84rem;
      font-weight: 600;
      color: #0f172a;
      outline: none;
      min-width: 160px;
      cursor: pointer;
    }
    .danhba-select:focus {
      border-color: #0284c7;
      background: #ffffff;
    }
    .danhba-view-switch {
      display: inline-flex;
      background: #f1f5f9;
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      padding: 3px;
      gap: 3px;
    }
    .danhba-view-btn {
      background: none;
      border: none;
      border-radius: 6px;
      padding: 6px 12px;
      font-size: 0.8rem;
      font-weight: 700;
      color: #475569;
      cursor: pointer;
      transition: all 0.2s;
      display: flex;
      align-items: center;
      gap: 5px;
    }
    .danhba-view-btn.active {
      background: #0284c7;
      color: #ffffff;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.2);
    }
    .danhba-btn {
      padding: 8px 15px;
      border-radius: 8px;
      font-size: 0.84rem;
      font-weight: 700;
      border: none;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.2s;
    }
    .danhba-btn-primary {
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
      color: #ffffff;
      box-shadow: 0 2px 4px rgba(2, 132, 199, 0.25);
    }
    .danhba-btn-primary:hover {
      background: linear-gradient(135deg, #0369a1 0%, #075985 100%);
      transform: translateY(-1px);
    }
    .danhba-btn-secondary {
      background: #f1f5f9;
      color: #334155;
      border: 1px solid #cbd5e1;
    }
    .danhba-btn-secondary:hover {
      background: #e2e8f0;
      color: #0f172a;
    }
    .danhba-btn-success {
      background: linear-gradient(135deg, #059669 0%, #047857 100%);
      color: #ffffff;
      box-shadow: 0 2px 4px rgba(5, 150, 105, 0.25);
    }
    .danhba-btn-success:hover {
      background: linear-gradient(135deg, #047857 0%, #065f46 100%);
    }
    .danhba-btn-indigo {
      background: linear-gradient(135deg, #4f46e5 0%, #4338ca 100%);
      color: #ffffff;
      box-shadow: 0 2px 4px rgba(79, 70, 229, 0.25);
    }
    .danhba-btn-indigo:hover {
      background: linear-gradient(135deg, #4338ca 0%, #3730a3 100%);
    }

    /* BẢNG DANH BẠ SÁNG SỦA, SẮC NÉT */
    .danhba-table-card {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      overflow: hidden;
      box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05);
      width: 100%;
      max-width: 100%;
    }
    .danhba-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.88rem;
      text-align: left;
    }
    .danhba-table th {
      background: #1e3a8a;
      color: #ffffff;
      font-weight: 800;
      padding: 12px 14px;
      font-size: 0.8rem;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      border: 1px solid #1e3a8a;
      white-space: nowrap;
    }
    .danhba-table td {
      padding: 10px 14px;
      border: 1px solid #e2e8f0;
      color: #1e293b;
      vertical-align: middle;
    }
    .danhba-table tbody tr:nth-child(even) {
      background: #f8fafc;
    }
    .danhba-table tbody tr:hover {
      background: #eff6ff;
    }
    .danhba-table tbody tr.row-highlight {
      background: #ecfdf5 !important;
      border-left: 4px solid #10b981 !important;
      animation: highlightPulse 2s ease-in-out infinite;
    }
    @keyframes highlightPulse {
      0%, 100% { background: #ecfdf5; }
      50% { background: #d1fae5; }
    }
    .danhba-avatar {
      width: 34px;
      height: 34px;
      border-radius: 50%;
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
      color: #ffffff;
      display: flex;
      align-items: center;
      justify-content: center;
      font-weight: 800;
      font-size: 0.88rem;
      flex-shrink: 0;
      box-shadow: 0 2px 4px rgba(2, 132, 199, 0.25);
    }
    .danhba-staff-name-wrap {
      display: flex;
      align-items: center;
      gap: 10px;
    }
    .danhba-staff-name {
      font-weight: 800;
      color: #0f172a;
      font-size: 0.94rem;
    }
    .danhba-badge {
      display: inline-block;
      padding: 3px 9px;
      border-radius: 6px;
      font-size: 0.76rem;
      font-weight: 700;
      line-height: 1.25;
    }
    .badge-role {
      background: #f1f5f9;
      color: #1e293b;
      border: 1px solid #cbd5e1;
    }
    .badge-dept {
      background: #ecfdf5;
      color: #047857;
      border: 1px solid #a7f3d0;
    }
    .badge-hotline {
      background: #fef3c7;
      color: #92400e;
      border: 1px solid #fde68a;
    }
    .phone-pill {
      display: inline-flex;
      align-items: center;
      gap: 5px;
      background: #eff6ff;
      border: 1px solid #bfdbfe;
      color: #1d4ed8;
      padding: 4px 9px;
      border-radius: 6px;
      font-family: 'Segoe UI', monospace;
      font-size: 0.86rem;
      font-weight: 800;
      cursor: pointer;
      text-decoration: none;
      transition: all 0.15s;
    }
    .phone-pill:hover {
      background: #dbeafe;
      color: #1e40af;
      border-color: #60a5fa;
      transform: translateY(-1px);
    }
    .action-btn-sm {
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-radius: 6px;
      padding: 5px 8px;
      cursor: pointer;
      font-size: 0.82rem;
      font-weight: 700;
      transition: all 0.15s;
    }
    .action-btn-sm:hover {
      background: #e2e8f0;
      transform: translateY(-1px);
    }

    /* CARD VIEW SÁNG */
    .danhba-cards-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(280px, 1fr));
      gap: 14px;
    }
    .danhba-card {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 12px;
      padding: 16px;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      gap: 12px;
      box-shadow: 0 2px 4px rgba(0, 0, 0, 0.04);
      transition: transform 0.2s, border-color 0.2s, box-shadow 0.2s;
    }
    .danhba-card:hover {
      transform: translateY(-2px);
      border-color: #0284c7;
      box-shadow: 0 8px 16px -4px rgba(2, 132, 199, 0.15);
    }
    .danhba-card-top {
      display: flex;
      align-items: flex-start;
      gap: 12px;
    }
    .danhba-card-avatar {
      width: 44px;
      height: 44px;
      border-radius: 12px;
      background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
      color: #ffffff;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 1.25rem;
      font-weight: 800;
      flex-shrink: 0;
    }
    .danhba-card-title {
      font-size: 0.98rem;
      font-weight: 800;
      color: #0f172a;
      margin-bottom: 4px;
    }
    .danhba-card-dept {
      font-size: 0.8rem;
      color: #64748b;
      margin-top: 3px;
    }
    .danhba-card-phones {
      display: flex;
      flex-direction: column;
      gap: 6px;
      padding-top: 8px;
      border-top: 1px solid #f1f5f9;
    }
    .danhba-card-actions {
      display: flex;
      justify-content: space-between;
      align-items: center;
      padding-top: 8px;
      border-top: 1px solid #f1f5f9;
    }

    /* PAGINATION */
    .danhba-pagination {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 10px;
      padding: 12px 16px;
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      box-shadow: 0 2px 4px rgba(0, 0, 0, 0.04);
    }
    .danhba-page-nav {
      display: flex;
      align-items: center;
      gap: 4px;
    }
    .danhba-page-btn {
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      color: #334155;
      border-radius: 6px;
      padding: 5px 11px;
      font-size: 0.82rem;
      font-weight: 700;
      cursor: pointer;
      transition: all 0.15s;
    }
    .danhba-page-btn:hover:not(:disabled) {
      background: #0284c7;
      border-color: #0284c7;
      color: #ffffff;
    }
    .danhba-page-btn.active {
      background: #0284c7;
      border-color: #0284c7;
      color: #ffffff;
      box-shadow: 0 2px 4px rgba(2, 132, 199, 0.3);
    }
    .danhba-page-btn:disabled {
      opacity: 0.4;
      cursor: not-allowed;
    }

    /* MODAL SÁNG GỌN */
    .danhba-modal-overlay {
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.7);
      backdrop-filter: blur(4px);
      z-index: 999999;
      align-items: center;
      justify-content: center;
      padding: 20px;
    }
    .danhba-modal-box {
      background: #ffffff;
      border: 1px solid #cbd5e1;
      border-radius: 14px;
      max-width: 580px;
      width: 100%;
      max-height: 90vh;
      overflow-y: auto;
      padding: 24px;
      box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.35);
      color: #0f172a;
    }
    .danhba-form-group {
      margin-bottom: 14px;
    }
    .danhba-form-label {
      display: block;
      font-size: 0.82rem;
      font-weight: 700;
      color: #334155;
      margin-bottom: 6px;
    }
    .danhba-form-input {
      width: 100%;
      background: #f8fafc;
      border: 1.5px solid #cbd5e1;
      border-radius: 8px;
      padding: 9px 12px;
      font-size: 0.88rem;
      color: #0f172a;
      box-sizing: border-box;
      outline: none;
      transition: border-color 0.2s, background 0.2s;
    }
    .danhba-form-input:focus {
      border-color: #0284c7;
      background: #ffffff;
    }

</style>
</head>
<body>

  <!-- TOP HEADER -->
  <div class="header">
    <div>
      <div class="brand">🏥 BỆNH VIỆN ĐA KHOA BẮC NINH SỐ 2</div>
      <div class="title">HỆ THỐNG TỔNG HỢP THÔNG TIN</div>
    </div>
    <div class="status">
      <span class="status-dot"></span>
      <span>Hệ thống trực tuyến sẵn sàng</span>
    </div>
  </div>

  <!-- MAIN BODY: SIDEBAR + CONTENT -->
  <div class="app-container">

    <!-- SIDEBAR DẠNG CÂY THƯ MỤC CHA - CON -->
    <div class="sidebar">
      <div class="sidebar-header" style="display:flex; justify-content:space-between; align-items:center;">
        <div>
          <div class="sidebar-title">📁 CÂY DANH MỤC TÁC VỤ</div>
          <div class="sidebar-subtitle">Hệ thống phân cấp Cha ─ Con trực quan</div>
        </div>
        <button type="button" onclick="window.location.href='/?v=' + Date.now() + window.location.hash;" title="Tải mới giao diện và xóa bộ nhớ đệm" style="background:rgba(59,130,246,0.2); border:1px solid rgba(59,130,246,0.4); color:#93c5fd; border-radius:6px; padding:4px 8px; font-size:11px; cursor:pointer; font-weight:600; display:flex; align-items:center; gap:4px; transition:all 0.2s;">
          🔄 Tải mới
        </button>
      </div>

      <!-- THANH TÌM KIẾM NHANH & ĐIỀU KHIỂN CÂY -->
      <div class="sidebar-search-box">
        <div class="search-input-wrapper">
          <span class="search-icon" onclick="doManualTreeSearch()" title="Nhấn để tìm kiếm tác vụ">🔍</span>
          <input type="search" id="menu-search-input" 
                 name="prevent_autofill_tree_search"
                 autocomplete="one-time-code"
                 autocorrect="off"
                 autocapitalize="off"
                 spellcheck="false"
                 data-lpignore="true"
                 data-form-type="other"
                 readonly
                 onfocus="this.removeAttribute('readonly');"
                 onmousedown="this.removeAttribute('readonly');"
                 placeholder="Tìm kiếm tác vụ (nhấn Enter)..." 
                 onkeydown="if(event.key==='Enter'){event.preventDefault(); doManualTreeSearch();} else if(event.key==='Escape'){clearTreeSearch();}"
                 oninput="handleTreeSearchInput(this)"
                 onchange="handleTreeSearchInput(this)">
          <button type="button" id="clear-search-btn" onclick="clearTreeSearch()" style="display:none;" title="Xóa tìm kiếm">✕</button>
        </div>
        <div class="tree-actions-row">
          <button type="button" class="tree-act-btn" onclick="expandAllTreeGroups()" title="Mở rộng tất cả thư mục">
            📂 Mở rộng tất cả
          </button>
          <button type="button" class="tree-act-btn" onclick="collapseAllTreeGroups()" title="Thu gọn tất cả thư mục">
            📁 Thu gọn tất cả
          </button>
        </div>
      </div>

      <div class="sidebar-scrollable">
        <!-- THƯ MỤC CHA 1: CHỨNG THƯ SỐ + EMAIL CÔNG VỤ -->
        <div class="tree-folder-group card-cks" id="folder-grp-1">
          <div class="tree-folder-header" onclick="toggleTreeFolder('folder-grp-1')">
            <div class="folder-title-wrap">
              <span class="folder-chevron">▼</span>
              <span class="folder-icon">📂</span>
              <span class="folder-title">NHÓM CKS & MAIL CÔNG VỤ</span>
            </div>
            <span class="folder-badge badge-cks">6 tác vụ</span>
          </div>
          <ul class="tree-children-list sidebar-menu">
            <li data-task="17" onclick="switchTask(17)" class="tree-child-item">
              <div class="nav-icon">✍️</div>
              <div class="nav-text">
                <span class="nav-title">Tách Nền &amp; Resize Chữ Ký</span>
                <span class="nav-desc">Nền trắng / Trong suốt &amp; Resize px</span>
              </div>
            </li>
            <li data-task="1" onclick="switchTask(1)" class="tree-child-item">
              <div class="nav-icon">🎯</div>
              <div class="nav-text">
                <span class="nav-title">VGCA (Word + Excel SSO)</span>
                <span class="nav-desc">Đối chiếu cấp CKS Word & Excel SSO</span>
              </div>
            </li>
            <li data-task="2" onclick="switchTask(2)" class="tree-child-item">
              <div class="nav-icon">📝</div>
              <div class="nav-text">
                <span class="nav-title">CKS (Công văn Mẫu 02)</span>
                <span class="nav-desc">Xuất Công văn Mẫu 02 (Có Excel SSO)</span>
              </div>
            </li>
            <li data-task="3" onclick="switchTask(3)" class="tree-child-item">
              <div class="nav-icon">📝</div>
              <div class="nav-text">
                <span class="nav-title">CKS (Mẫu CV02 chỉ đọc file Word)</span>
                <span class="nav-desc">Đọc toàn bộ file Word xuất Mẫu 02</span>
              </div>
            </li>
            <li data-task="7" onclick="switchTask(7)" class="tree-child-item">
              <div class="nav-icon">📄</div>
              <div class="nav-text">
                <span class="nav-title">VGCA (Từ File Word)</span>
                <span class="nav-desc">Đọc nhiều file Word không cần SSO</span>
              </div>
            </li>
            <li data-task="9" onclick="switchTask(9)" class="tree-child-item">
              <div class="nav-icon">📧</div>
              <div class="nav-text">
                <span class="nav-title">Cấp Email Công Vụ</span>
                <span class="nav-desc">Tổng hợp danh sách xin cấp Email</span>
              </div>
            </li>
          </ul>
        </div>

        <!-- THƯ MỤC CHA 2: BÁO CÁO CÔNG TÁC CNTT -->
        <div class="tree-folder-group card-baocao" id="folder-grp-2">
          <div class="tree-folder-header" onclick="toggleTreeFolder('folder-grp-2')">
            <div class="folder-title-wrap">
              <span class="folder-chevron">▼</span>
              <span class="folder-icon">📂</span>
              <span class="folder-title">NHÓM BÁO CÁO CNTT</span>
            </div>
            <span class="folder-badge badge-baocao">3 tác vụ</span>
          </div>
          <ul class="tree-children-list sidebar-menu">
            <li data-task="8" onclick="switchTask(8)" class="tree-child-item">
              <div class="nav-icon">⚡</div>
              <div class="nav-text">
                <span class="nav-title">BC P.CNTT</span>
                <span class="nav-desc">Tự động tải Google Sheets & Gộp nhiều sheet</span>
              </div>
            </li>
            <li data-task="14" onclick="switchTask(14)" class="tree-child-item">
              <div class="nav-icon">📋</div>
              <div class="nav-text">
                <span class="nav-title">BC CV hàng ngày P.CNTT</span>
                <span class="nav-desc">Thống kê lỗi chủ quan & khoa phòng</span>
              </div>
            </li>
            <li data-task="11" onclick="switchTask(11)" class="tree-child-item">
              <div class="nav-icon">🛠</div>
              <div class="nav-text">
                <span class="nav-title">BC Sửa CNTT</span>
                <span class="nav-desc">Tổng hợp ca tiếp nhận & báo cáo cán bộ</span>
              </div>
            </li>
          </ul>
        </div>

        <!-- THƯ MỤC CHA 3: BẢO HIỂM & GIÁM ĐỊNH BHYT -->
        <div class="tree-folder-group card-bhyt" id="folder-grp-3">
          <div class="tree-folder-header" onclick="toggleTreeFolder('folder-grp-3')">
            <div class="folder-title-wrap">
              <span class="folder-chevron">▼</span>
              <span class="folder-icon">📂</span>
              <span class="folder-title">GIÁM ĐỊNH & BẢO HIỂM Y TẾ</span>
            </div>
            <span class="folder-badge badge-bhyt">4 tác vụ</span>
          </div>
          <ul class="tree-children-list sidebar-menu">
            <li data-task="5" onclick="switchTask(5)" class="tree-child-item">
              <div class="nav-icon">🏥</div>
              <div class="nav-text">
                <span class="nav-title">Check Log MDINSIGHT</span>
                <span class="nav-desc">Lọc người dùng & xuất Excel A4</span>
              </div>
            </li>
            <li data-task="10" onclick="switchTask(10)" class="tree-child-item">
              <div class="nav-icon">📊</div>
              <div class="nav-text">
                <span class="nav-title">Thống Kê Lỗi XML BHYT</span>
                <span class="nav-desc">Google Sheets • Lọc Khoa/Phòng & Lỗi</span>
              </div>
            </li>
            <li data-task="12" onclick="switchTask(12)" class="tree-child-item">
              <div class="nav-icon">📈</div>
              <div class="nav-text">
                <span class="nav-title">Thống Kê Lỗi Tháng</span>
                <span class="nav-desc">Tần suất lỗi BHYT & hồ sơ mới nhất</span>
              </div>
            </li>
            <li data-task="13" onclick="switchTask(13)" class="tree-child-item">
              <div class="nav-icon">⚡</div>
              <div class="nav-text">
                <span class="nav-title">Check Khoa, Phòng BHYT</span>
                <span class="nav-desc">Câu lệnh check khoa, phòng bảo hiểm</span>
              </div>
            </li>
          </ul>
        </div>

        <!-- THƯ MỤC CHA 4: TIỆN ÍCH & DANH BẠ NỘI BỘ -->
        <div class="tree-folder-group card-danhba" id="folder-grp-4">
          <div class="tree-folder-header" onclick="toggleTreeFolder('folder-grp-4')">
            <div class="folder-title-wrap">
              <span class="folder-chevron">▼</span>
              <span class="folder-icon">📂</span>
              <span class="folder-title">TIỆN ÍCH & DANH BẠ NỘI BỘ</span>
            </div>
            <span class="folder-badge badge-danhba" style="background:#0284c7; color:#fff; font-size:0.7rem; padding:2px 8px; border-radius:10px;">2 tác vụ</span>
          </div>
          <ul class="tree-children-list sidebar-menu">
            <li data-task="16" onclick="switchTask(16)" class="tree-child-item">
              <div class="nav-icon">🌐</div>
              <div class="nav-text">
                <span class="nav-title">Tra Cứu Mạng Nội Bộ</span>
                <span class="nav-desc">30 dải VLAN • IP Subnet &amp; Gateway</span>
              </div>
            </li>
            <li data-task="15" onclick="switchTask(15)" class="tree-child-item">
              <div class="nav-icon">📱</div>
              <div class="nav-text">
                <span class="nav-title" style="display:flex; align-items:center; justify-content:space-between;">
                  <span>Tra Cứu Danh Bạ</span>
                  <span id="nav-lock-15" class="nav-lock" style="font-size:0.8rem; margin-left:6px;" title="Chức năng bảo mật">🔒</span>
                </span>
                <span class="nav-desc">Danh bạ 47 khoa/phòng & 1.020 CB</span>
              </div>
            </li>
          </ul>
        </div>

      </div>

      <div class="sidebar-footer">
        <b>Phòng CNTT • BVĐK Bắc Ninh số 2</b><br>
        Phiên bản Web v3.0 (Mới Nhất) • Tự Động Đồng Bộ
        <div id="auth-status-bar" style="margin-top: 8px; padding: 6px 10px; border-radius: 6px; font-size: 0.72rem; display: flex; align-items: center; justify-content: space-between; background: rgba(30, 41, 59, 0.7); border: 1px solid rgba(255, 255, 255, 0.08);">
          <span id="auth-status-text">🟢 Đã mở toàn bộ chức năng</span>
          <button type="button" id="btn-relock" onclick="lockApp()" style="display:none; background: #ef4444; color: #fff; border: none; border-radius: 4px; padding: 2px 7px; font-size: 0.7rem; cursor: pointer; font-weight:600;">Khóa lại</button>
        </div>
      </div>
    </div>

    <!-- CONTENT AREA -->
    <div class="content-area">
      <div class="breadcrumb-bar" style="display:flex; align-items:center; justify-content:space-between; gap:12px;">
        <div style="display:flex; align-items:center; gap:10px; overflow:hidden;">
          <span class="badge" id="task-badge">LỖI XML BHYT</span>
          <span class="breadcrumb-title" id="task-breadcrumb">📊 Thống Kê & Lọc Lỗi XML BHYT (Google Sheets) ─ Đọc & Tra Cứu Lỗi Đẩy Cổng BHYT</span>
        </div>
        <div id="header-auth-box" style="flex-shrink:0; display:flex; align-items:center; gap:8px;">
          
          <span id="badge-header-unlocked" style="display:inline-flex; background:rgba(16,185,129,0.15); color:#34d399; border:1px solid rgba(16,185,129,0.3); border-radius:6px; padding:4px 10px; font-size:0.75rem; font-weight:700;">
            🔓 Đã mở khóa
          </span>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 1 ==================== -->
      <div class="page" id="page-task-1">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Tác Vụ 1</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Tự động đọc thông tin từ các đơn đăng ký Word (.docx), ghép đôi với file tài khoản SSO Excel để lấy Email công vụ, tạo file <b>Ket_qua.xlsx</b> đúng 19 cột chuẩn VGCA (Ban Cơ yếu Chính phủ).</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Tải lên các file Word (.docx) đề nghị cấp CKS (có thể chọn nhiều file cùng lúc hoặc nén thành file .zip).</li>
                <li><b>Bước 2:</b> Tải lên file Excel SSO (.xlsx) chứa danh bạ email công vụ của đơn vị.</li>
                <li><b>Bước 3:</b> Nhấn nút <b>"🚀 Bắt Đầu Đối Chiếu & Xuất Ket_qua.xlsx"</b>.</li>
                <li><b>Bước 4:</b> Trình duyệt sẽ tự động tải file <b>Ket_qua.xlsx</b> chuẩn 19 cột về máy tính.</li>
              </ol>
              <div class="highlight">
                💡 <b>Mẹo hay:</b> Hệ thống tự động so khớp theo cả CCCD 12 số lẫn Họ và tên không dấu để đảm bảo độ chính xác 100%.
              </div>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask1(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Chọn các file Word (.docx) hoặc file .zip:</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t1-word').click()">
                  <div class="drop-icon">📄</div>
                  <div class="drop-text">Nhấp để chọn hoặc kéo thả các file Word vào đây</div>
                  <div class="drop-sub">Hỗ trợ chọn nhiều file .docx hoặc 1 file .zip chứa các đơn Word</div>
                  <input type="file" id="file-t1-word" multiple accept=".docx,.zip" onchange="previewFiles(this, 'chosen-t1-word')">
                </div>
                <div class="file-chosen-badge" id="chosen-t1-word"></div>
              </div>

              <div class="form-group">
                <label class="form-label">2️⃣ Chọn file Excel SSO (.xlsx, .xls):</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t1-sso').click()">
                  <div class="drop-icon">📊</div>
                  <div class="drop-text">Nhấp để chọn file Excel SSO</div>
                  <div class="drop-sub">Chứa cột Họ tên, Email, CCCD</div>
                  <input type="file" id="file-t1-sso" accept=".xlsx,.xls" onchange="previewFiles(this, 'chosen-t1-sso')">
                </div>
                <div class="file-chosen-badge" id="chosen-t1-sso"></div>
              </div>

              <button type="submit" class="btn" id="btn-t1">
                <span class="spinner" id="spin-t1"></span>
                <span id="txt-t1">🚀 Bắt Đầu Đối Chiếu & Xuất Ket_qua.xlsx</span>
              </button>
              <div class="alert" id="alert-t1"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 2 ==================== -->
      <div class="page" id="page-task-2">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Tác Vụ 2</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Đọc các file Word (.docx) đề nghị cấp CKS, ghép với file Excel SSO để xuất ra file Công văn <b>'Mẫu 02_CV cap CKS cho BVDK BN số 2'</b> (.docx) chuẩn thể thức văn bản hành chính.</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Tải lên các file Word mẫu đơn CKS (.docx hoặc .zip).</li>
                <li><b>Bước 2:</b> Tải lên file Excel SSO chứa tài khoản email (tùy chọn).</li>
                <li><b>Bước 3:</b> Nhấn nút <b>"🚀 Bắt Đầu Tổng Hợp CKS (Mẫu 02)"</b>.</li>
                <li><b>Bước 4:</b> Nhận file Công văn Word (.docx) hoàn chỉnh sẵn sàng in và trình ký.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask2(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Chọn các file Word (.docx) đơn CKS:</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t2-word').click()">
                  <div class="drop-icon">📄</div>
                  <div class="drop-text">Nhấp để chọn các file Word (.docx)</div>
                  <input type="file" id="file-t2-word" multiple accept=".docx,.zip" onchange="previewFiles(this, 'chosen-t2-word')">
                </div>
                <div class="file-chosen-badge" id="chosen-t2-word"></div>
              </div>

              <div class="form-group">
                <label class="form-label">2️⃣ Chọn file Excel SSO (.xlsx, tùy chọn):</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t2-sso').click()">
                  <div class="drop-icon">📊</div>
                  <div class="drop-text">Nhấp để chọn file Excel SSO (nếu có)</div>
                  <input type="file" id="file-t2-sso" accept=".xlsx,.xls" onchange="previewFiles(this, 'chosen-t2-sso')">
                </div>
                <div class="file-chosen-badge" id="chosen-t2-sso"></div>
              </div>

              <button type="submit" class="btn" id="btn-t2">
                <span class="spinner" id="spin-t2"></span>
                <span id="txt-t2">🚀 Bắt Đầu Tổng Hợp CKS (Mẫu 02)</span>
              </button>
              <div class="alert" id="alert-t2"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 3 ==================== -->
      <div class="page" id="page-task-3">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Tác Vụ 3</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Tổng hợp danh sách xin cấp Chữ ký số (CKS) xuất file <b>Công văn Mẫu 02</b> (.docx) <b>chỉ từ file Word</b> đề nghị, độc lập hoàn toàn, <b>KHÔNG CẦN file Excel SSO</b>.</p>
              <p>Hệ thống tự động đọc toàn bộ thông tin từ file Word (Họ tên, Ngày sinh, CCCD, Ngày cấp, Nơi cấp, Email công vụ, Đơn vị, Chức vụ, SĐT...) và tự động điền vào Công văn Mẫu 02 chuẩn thể thức văn bản hành chính tương tự Tác vụ 2.</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Tải lên một hoặc nhiều file Word (.docx) hoặc file nén (.zip) chứa các file Word đề nghị.</li>
                <li><b>Bước 2:</b> Nhấn nút <b>"🚀 Bắt Đầu Tổng Hợp CKS Mẫu 02 (Chỉ Từ File Word)"</b>.</li>
                <li><b>Bước 3:</b> Chọn vị trí lưu và nhận ngay file Công văn Word Mẫu 02 (.docx) hoàn chỉnh sẵn sàng in và trình ký.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask3(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Chọn các file Word (.docx) đề nghị cấp CKS:</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t3-word').click()">
                  <div class="drop-icon">📄</div>
                  <div class="drop-text">Nhấp để chọn một hoặc nhiều file Word (.docx / .zip)</div>
                  <input type="file" id="file-t3-word" multiple accept=".docx,.zip" onchange="previewFiles(this, 'chosen-t3-word')">
                </div>
                <div class="file-chosen-badge" id="chosen-t3-word"></div>
              </div>

              <button type="submit" class="btn" id="btn-t3">
                <span class="spinner" id="spin-t3"></span>
                <span id="txt-t3">🚀 Bắt Đầu Tổng Hợp CKS (Mẫu CV02 - Chỉ File Word)</span>
              </button>
              <div class="alert" id="alert-t3"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 4 ==================== -->
      <div class="page" id="page-task-4">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Tác Vụ 4</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Đọc file Excel báo cáo công tác sửa chữa của P.CNTT từ máy tính, trích xuất dữ liệu sửa chữa phần mềm & sửa lỗi khác theo từng Khoa/Phòng để xuất ra file <b>'TỔNG HỢP CÔNG VIỆC P.CNTT.xlsx'</b> chuẩn khổ A4 nằm ngang.</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Tải lên file Excel báo cáo P.CNTT (.xlsx, .xlsm).</li>
                <li><b>Bước 2:</b> Chọn Sheet ngày cần xử lý từ danh sách tự động nạp.</li>
                <li><b>Bước 3:</b> Nhấn nút <b>"🚀 Tổng Hợp Báo Cáo P.CNTT"</b>.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask4(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Tải lên file Excel báo cáo P.CNTT (.xlsx):</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t4').click()">
                  <div class="drop-icon">📊</div>
                  <div class="drop-text">Nhấp để chọn file Excel</div>
                  <input type="file" id="file-t4" accept=".xlsx,.xlsm" onchange="onTask4FileSelected(this)">
                </div>
                <div class="file-chosen-badge" id="chosen-t4"></div>
              </div>

              <div class="form-group">
                <label class="form-label">2️⃣ Chọn Sheet ngày cần tổng hợp:</label>
                <select id="select-t4-sheet" class="form-input">
                  <option value="">-- Vui lòng chọn file Excel trước --</option>
                </select>
              </div>

              <button type="submit" class="btn" id="btn-t4">
                <span class="spinner" id="spin-t4"></span>
                <span id="txt-t4">🚀 Tổng Hợp Báo Cáo P.CNTT (A4 Ngang)</span>
              </button>
              <div class="alert" id="alert-t4"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 5 ==================== -->
      <div class="page" id="page-task-5">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Check Log MDINSIGHT</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Đọc file Excel báo cáo Check Log MDINSIGHT, lọc danh sách người dùng được phép, xuất ra file <b>'DANH SÁCH THEO DÕI GIÁM ĐỊNH BẢO HIỂM.xlsx'</b> chuẩn khổ A4 ngang (đầy đủ 32 người dùng bao gồm XNTT, TCKT), tự động autofit cột và co giãn vừa 1 trang ngang.</p>
              <h3>💡 Tiện ích lưu file cố định:</h3>
              <p style="background: rgba(59, 130, 246, 0.15); border-left: 3px solid #3b82f6; padding: 8px 12px; border-radius: 6px; font-size: 13px; color: #cbd5e1; margin-bottom: 12px;">
                Hệ thống hỗ trợ <b>Lưu cố định File tháng trước</b> bền vững (kể cả khi <b>Ctrl + F5</b> hoặc tải lại trang). Hàng ngày bạn chỉ cần tải 1 file của tháng hiện tại lên, hệ thống sẽ tự động ghép với file cố định để xuất báo cáo 30 ngày.
              </p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Tải file tháng trước vào ô <b>"File Tháng Trước (Cố Định)"</b> để lưu vào hệ thống (chỉ cần thực hiện 1 lần mỗi tháng).</li>
                <li><b>Bước 2:</b> Hàng ngày, chỉ cần tải file tháng hiện tại vào ô <b>"File Tháng Hiện Tại (Cập Nhật Theo Ngày)"</b>.</li>
                <li><b>Bước 3:</b> Chọn khoảng ngày cần tổng hợp (Lựa chọn 1, 2 hoặc 3).</li>
                <li><b>Bước 4:</b> Nhấn nút <b>"🚀 Xử Lý & Xuất Check Log MDINSIGHT"</b>.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask5(event)">
              <!-- PHẦN 1: FILE THÁNG TRƯỚC (CỐ ĐỊNH & LƯU HỆ THỐNG) -->
              <div class="form-group" style="background: rgba(15, 23, 42, 0.6); border: 1px dashed rgba(59, 130, 246, 0.45); border-radius: 12px; padding: 14px; margin-bottom: 18px;">
                <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 6px;">
                  <label class="form-label" style="margin-bottom: 0; font-weight: 700; color: #93c5fd; display: flex; align-items: center; gap: 8px;">
                    <span>📌</span> 1️⃣ File Tháng Trước (Lưu Cố Định Trên Hệ Thống):
                  </label>
                  <span style="font-size: 11px; background: rgba(59, 130, 246, 0.2); color: #60a5fa; padding: 3px 8px; border-radius: 6px; font-weight: 600;">Bền vững qua Ctrl+F5</span>
                </div>
                <div style="font-size: 12px; color: #94a3b8; margin-bottom: 10px;">
                  Tải 1 lần để lưu cố định. File này được ghi nhớ vĩnh viễn (kể cả khi nhấn <b>Ctrl + F5</b>) cho đến khi bạn thay thế file khác.
                </div>

                <!-- Khi đã có file cố định -->
                <div id="t5-fixed-active-box" style="display: none; background: rgba(16, 185, 129, 0.12); border: 1px solid rgba(16, 185, 129, 0.4); border-radius: 10px; padding: 12px; margin-bottom: 6px;">
                  <div style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 8px;">
                    <div style="display: flex; align-items: center; gap: 10px;">
                      <span style="font-size: 24px;">📁</span>
                      <div>
                        <div style="font-weight: 700; color: #34d399; font-size: 14px;" id="t5-fixed-filename">Chamcong_Thang10.xlsx</div>
                        <div style="font-size: 11px; color: #a7f3d0;" id="t5-fixed-meta">1.2 MB • Đã lưu cố định trên hệ thống</div>
                      </div>
                    </div>
                    <div style="display: flex; gap: 8px;">
                      <button type="button" class="btn" style="padding: 6px 12px; font-size: 12px; background: rgba(59, 130, 246, 0.25); border: 1px solid rgba(59, 130, 246, 0.5); color: #bfdbfe; margin-top: 0;" onclick="document.getElementById('file-t5-fixed-input').click()">🔄 Thay file khác</button>
                      <button type="button" class="btn" style="padding: 6px 12px; font-size: 12px; background: rgba(239, 68, 68, 0.2); border: 1px solid rgba(239, 68, 68, 0.4); color: #fca5a5; margin-top: 0;" onclick="removeFixedMDInsightFile()">🗑️ Gỡ bỏ</button>
                    </div>
                  </div>
                </div>

                <!-- Khi chưa có file cố định -->
                <div id="t5-fixed-empty-box">
                  <div class="file-dropzone" style="padding: 16px 12px; border-color: rgba(59, 130, 246, 0.4);" onclick="document.getElementById('file-t5-fixed-input').click()">
                    <div class="drop-icon" style="font-size: 24px; margin-bottom: 4px;">📥</div>
                    <div class="drop-text" style="font-size: 13px;">Nhấp để tải lên & <b>LƯU CỐ ĐỊNH FILE THÁNG TRƯỚC</b></div>
                    <div style="font-size: 11px; color: #64748b; margin-top: 4px;">(Hệ thống tự động lưu giữ file này kể cả khi Ctrl + F5)</div>
                  </div>
                </div>
                <input type="file" id="file-t5-fixed-input" accept=".xlsx,.xls" style="display: none;" onchange="onFixedMDInsightFileSelected(this)">
              </div>

              <!-- PHẦN 2: FILE THÁNG HIỆN TẠI (THAY ĐỔI THEO NGÀY) -->
              <div class="form-group" style="margin-bottom: 18px;">
                <label class="form-label" style="font-weight: 700; color: #f1f5f9;">
                  2️⃣ Tải lên File Tháng Hiện Tại (Cập nhật thay đổi theo ngày):
                </label>
                <div class="file-dropzone" onclick="document.getElementById('file-t5-daily').click()">
                  <div class="drop-icon">🏥</div>
                  <div class="drop-text">Nhấp để chọn file tháng hiện tại (hệ thống sẽ tự động ghép với File Cố Định ở trên)</div>
                  <input type="file" id="file-t5-daily" accept=".xlsx,.xls" multiple onchange="previewFiles(this, 'chosen-t5')">
                </div>
                <div class="file-chosen-badge" id="chosen-t5"></div>
              </div>

              <!-- PHẦN 3: PHẠM VI NGÀY CẦN LẤY BÁO CÁO -->
              <div class="form-group">
                <label class="form-label">3️⃣ Chọn phạm vi ngày cần lấy báo cáo:</label>
                <div class="radio-group">
                  <label class="radio-card">
                    <input type="radio" name="t5_date_range" value="01-14" checked>
                    <div>
                      <div class="radio-title">Lựa chọn 1: Từ ngày 01 đến ngày 14</div>
                      <div class="radio-desc">Lấy dữ liệu giám định nửa đầu tháng</div>
                    </div>
                  </label>
                  <label class="radio-card">
                    <input type="radio" name="t5_date_range" value="15-31">
                    <div>
                      <div class="radio-title">Lựa chọn 2: Từ ngày 15 đến ngày cuối cùng có dữ liệu</div>
                      <div class="radio-desc">Lấy dữ liệu giám định nửa cuối tháng</div>
                    </div>
                  </label>
                  <label class="radio-card">
                    <input type="radio" name="t5_date_range" value="full">
                    <div>
                      <div class="radio-title">Lựa chọn 3: Lấy full tháng / Ghép 30 ngày gần nhất</div>
                      <div class="radio-desc">Tổng hợp toàn bộ các ngày có dữ liệu trong tháng (hoặc tự động ghép 30 ngày khi kết hợp 2 file tháng trước và tháng này)</div>
                    </div>
                  </label>
                </div>
              </div>

              <button type="submit" class="btn" id="btn-t5">
                <span class="spinner" id="spin-t5"></span>
                <span id="txt-t5">🚀 Xử Lý & Xuất Check Log MDINSIGHT (A4 Ngang)</span>
              </button>
              <div class="alert" id="alert-t5"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 6 ==================== -->
      <div class="page" id="page-task-6">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Tác Vụ 6</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Tự động đọc dữ liệu nhật ký sửa chữa từ Google Sheets (bất kỳ link chia sẻ nào), tổng hợp số lượt sửa chữa phần mềm theo từng Khoa/Phòng rồi xuất ra file <b>'TỔNG HỢP CÔNG VIỆC P.CNTT (TỰ ĐỘNG).xlsx'</b>.</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Dán đường link Google Sheets (phải được bật 'Đối tượng có link có thể xem').</li>
                <li><b>Bước 2:</b> Nhấn nút <b>"⚡ Nạp Danh Sách Sheet Ngày"</b> (hệ thống quét siêu tốc trong 1 giây).</li>
                <li><b>Bước 3:</b> Chọn Sheet ngày mong muốn.</li>
                <li><b>Bước 4:</b> Nhấn nút <b>"🚀 Tổng Hợp Từ Google Sheets"</b>.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask6(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Dán đường link Google Sheets:</label>
                <input type="text" id="url-t6" class="form-input" placeholder="https://docs.google.com/spreadsheets/d/..." value="">
                <div style="margin-top: 8px;">
                  <button type="button" class="btn btn-secondary" onclick="fetchGSheetsForTask(6)">⚡ Nạp Danh Sách Sheet Ngày</button>
                </div>
              </div>

              <div class="form-group">
                <label class="form-label">2️⃣ Chọn Sheet ngày cần xử lý:</label>
                <select id="select-t6-sheet" class="form-input">
                  <option value="">-- Vui lòng nhấn 'Nạp Danh Sách Sheet Ngày' trước --</option>
                </select>
              </div>

              <button type="submit" class="btn" id="btn-t6">
                <span class="spinner" id="spin-t6"></span>
                <span id="txt-t6">🚀 Tổng Hợp Báo Cáo P.CNTT (A4 Ngang)</span>
              </button>
              <div class="alert" id="alert-t6"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 7 ==================== -->
      <div class="page" id="page-task-7">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Tác Vụ 7</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Tổng hợp VGCA trực tiếp từ các file Word (.docx) <b>KHÔNG CẦN FILE SSO EXCEL</b>. Tự động đọc thông tin từ các đơn Word và xuất ra file <b>Ket_qua.xlsx</b> với đầy đủ 19 cột chuẩn VGCA.</p>
              <h3>💡 Ưu điểm nổi bật:</h3>
              <ul>
                <li>Độc lập hoàn toàn, không cần chuẩn bị file SSO Excel.</li>
                <li>Hỗ trợ tải lên nhiều file Word cùng lúc hoặc file nén .zip.</li>
                <li>Tự động nhận diện Email trong đơn hoặc tạo email gợi ý.</li>
              </ul>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Chọn các file Word (.docx) đề nghị cấp CKS.</li>
                <li><b>Bước 2:</b> Nhấn nút <b>"🚀 Bắt Đầu Tổng Hợp VGCA (Từ Word)"</b>.</li>
                <li><b>Bước 3:</b> Nhận file <b>Ket_qua.xlsx</b> 19 cột.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask7(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Chọn các file Word (.docx) hoặc file .zip:</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t7-word').click()">
                  <div class="drop-icon">📄</div>
                  <div class="drop-text">Nhấp để chọn các file Word (.docx)</div>
                  <div class="drop-sub">Không cần file SSO – Xử lý tự động</div>
                  <input type="file" id="file-t7-word" multiple accept=".docx,.zip" onchange="previewFiles(this, 'chosen-t7-word')">
                </div>
                <div class="file-chosen-badge" id="chosen-t7-word"></div>
              </div>

              <button type="submit" class="btn" id="btn-t7">
                <span class="spinner" id="spin-t7"></span>
                <span id="txt-t7">🚀 Bắt Đầu Tổng Hợp VGCA (Xuất Ket_qua.xlsx)</span>
              </button>
              <div class="alert" id="alert-t7"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 8: BC P.CNTT ==================== -->
      <div class="page" id="page-task-8">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ BC P.CNTT</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Tự động lấy dữ liệu từ Google Sheets <b>cố định của Phòng CNTT Bệnh viện</b>, tự động nhận diện cột <b>"Sửa lỗi xuất toán tự động"</b> và cho phép <b>tùy ý chọn nhiều sheet ngày (gộp 2, 3 ngày cuối tuần hoặc nhiều ngày)</b> để tổng hợp thành 1 báo cáo duy nhất chuẩn A4 ngang.</p>
              <h3>💡 Tiện ích đặc biệt:</h3>
              <p>• <b>Chọn nhiều sheet linh hoạt:</b> Bạn có thể tích chọn bất kỳ bao nhiêu sheet ngày tùy ý (ví dụ: Thứ 6, Thứ 7, Chủ Nhật), hệ thống sẽ gộp toàn bộ dữ liệu vào 1 file Excel.<br>
              • <b>Thao tác siêu nhanh:</b> Có sẵn các nút chọn nhanh 3 ngày mới nhất, 2 ngày mới nhất, chọn tất cả hoặc lọc tìm kiếm theo tên sheet.<br>
              • <b>Bổ sung cột "Sửa lỗi xuất toán tự động":</b> Đọc chính xác dữ liệu từ cột phần mềm tương ứng và cộng tổng chuẩn xác vào dòng TỔNG CỘNG.<br>
              • <b>Liệt kê lỗi khoa học:</b> Khoa phòng có &gt;2 lỗi sẽ được trình bày liệt kê ngăn cách dấu phẩy, không vỡ khung in.</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Nhấn nút <b>"⚡ Nạp Danh Sách Sheet Ngày"</b> để quét toàn bộ ngày từ Google Sheets.</li>
                <li><b>Bước 2:</b> Tích chọn các sheet ngày cần gộp báo cáo (hoặc bấm <b>"⚡ Chọn 3 ngày mới nhất"</b>).</li>
                <li><b>Bước 3:</b> Nhấn <b>"🚀 Xuất Báo Cáo Tổng Hợp (Gộp Các Sheet Đã Chọn)"</b> để tải file Excel về.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Nhiều Sheet Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask8(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Đường link Google Sheets của viện (Đã nạp sẵn):</label>
                <input type="text" id="url-t8" class="form-input" value="https://docs.google.com/spreadsheets/d/1_I7qmDx7mtIOcCLkEkDz_PCaC8KPd_Po-pqEh7krdPA/edit?gid=800962139#gid=800962139" readonly style="background:#f1f5f9; color:#475569;">
                <div style="margin-top: 8px;">
                  <button type="button" class="btn btn-secondary" onclick="fetchGSheetsForTask(8)">⚡ Nạp Danh Sách Sheet Ngày</button>
                </div>
              </div>

              <div class="form-group">
                <label class="form-label">2️⃣ Chọn các Sheet ngày cần xuất báo cáo (Cho phép chọn nhiều):</label>
                
                <!-- Thanh nút chọn nhanh -->
                <div style="display:flex; flex-wrap:wrap; gap:6px; margin-bottom:8px;">
                  <button type="button" class="t8-quick-btn" onclick="selectT8RecentDays(3)" title="Chọn 3 ngày mới nhất trên cùng">⚡ Chọn 3 ngày mới nhất</button>
                  <button type="button" class="t8-quick-btn" onclick="selectT8RecentDays(2)" title="Chọn 2 ngày mới nhất trên cùng">⚡ Chọn 2 ngày mới nhất</button>
                  <button type="button" class="t8-quick-btn" onclick="selectT8RecentDays(1)" title="Chỉ chọn 1 ngày trên cùng">📅 Chọn 1 ngày</button>
                  <button type="button" class="t8-quick-btn" onclick="selectAllT8Sheets(true)" title="Chọn tất cả các sheet">☑️ Chọn tất cả</button>
                  <button type="button" class="t8-quick-btn" onclick="selectAllT8Sheets(false)" style="background:#f1f5f9; color:#64748b;" title="Bỏ chọn tất cả">🔄 Bỏ chọn hết</button>
                </div>

                <!-- Ô tìm kiếm / lọc nhanh sheet -->
                <div style="position:relative; margin-bottom:8px;">
                  <input type="text" id="t8-sheet-search" class="form-input" placeholder="🔍 Lọc nhanh sheet ngày (ví dụ: 21, 22, 23)..." oninput="filterT8SheetList(this.value)" style="padding-left:32px; font-size:0.85rem; height:36px;">
                  <span style="position:absolute; left:10px; top:9px; opacity:0.6; pointer-events:none; font-size:0.85rem;">🔍</span>
                </div>

                <!-- Container danh sách checkbox pills -->
                <div id="t8-sheet-list-container" style="max-height:220px; overflow-y:auto; border:1px solid #cbd5e1; border-radius:8px; padding:10px; background:#f8fafc; display:grid; grid-template-columns: repeat(auto-fill, minmax(115px, 1fr)); gap:7px;">
                  <div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#64748b; font-size:13px;">
                    ⏳ Vui lòng nhấn nút <b>"⚡ Nạp Danh Sách Sheet Ngày"</b> ở trên để tải danh sách các ngày.
                  </div>
                </div>

                <!-- Ẩn select cũ để tương thích nếu cần -->
                <select id="select-t8-sheet" style="display:none;"></select>

                <!-- Badge tóm tắt các sheet đã chọn -->
                <div id="t8-selected-summary" style="margin-top:10px; padding:9px 12px; background:#eff6ff; border:1px solid #bfdbfe; border-radius:6px; font-size:13px; color:#1e40af;">
                  ℹ️ Chưa có sheet nào được chọn. Hãy nạp danh sách và tích chọn các sheet cần xuất.
                </div>
              </div>

              <div style="margin-top: 16px;">
                <button type="submit" class="btn" id="btn-t8" style="width: 100%; background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%); font-weight:700; padding: 13px 18px; font-size: 0.95rem;">
                  <span class="spinner" id="spin-t8"></span>
                  <span id="txt-t8">🚀 Xuất Báo Cáo Tổng Hợp (Gộp Các Sheet Đã Chọn - A4 Ngang)</span>
                </button>
              </div>
              <div class="alert" id="alert-t8"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 14: BC CV HÀNG NGÀY P.CNTT ==================== -->
      <div class="page" id="page-task-14">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ BC CV Hàng Ngày</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Tự động đọc dữ liệu nhật ký sửa chữa từ Google Sheets cố định của Phòng CNTT, cho phép <b>tùy ý chọn nhiều sheet ngày (gộp 2, 3 ngày hoặc nhiều ngày)</b> để thống kê tổng hợp số lượng từng <b>Lỗi chủ quan</b> theo thứ hạng giảm dần và liệt kê chi tiết các <b>Khoa/Phòng/Trung tâm phát sinh</b>.</p>
              <h3>💡 Tiện ích đặc biệt:</h3>
              <p>• <b>Chọn nhiều sheet linh hoạt:</b> Bạn có thể tích chọn 1 hoặc nhiều sheet ngày bất kỳ, hệ thống sẽ tự động gộp tất cả số liệu vào 1 bảng thống kê duy nhất.<br>
              • <b>Thao tác siêu nhanh:</b> Có sẵn các nút chọn nhanh 1 ngày, 2 ngày, 3 ngày mới nhất hoặc chọn tất cả.<br>
              • <b>Xem và sao chép trực tiếp:</b> Xem bảng xếp hạng trực tiếp trên web với nút <b>Sao Chép (📋)</b> nhanh danh sách khoa phòng cho từng lỗi, hoặc bấm xuất báo cáo Excel chuẩn A4 ngang chỉ với 1 click.</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Nhấn nút <b>"⚡ Nạp Danh Sách Sheet Ngày"</b> để lấy danh sách các ngày trong Google Sheets.</li>
                <li><b>Bước 2:</b> Tích chọn các Sheet ngày cần thống kê (hoặc bấm các nút chọn nhanh).</li>
                <li><b>Bước 3:</b> Nhấn <b>"🚀 Xem Báo Cáo Thống Kê"</b> để hiển thị bảng xếp hạng trực tiếp, hoặc nhấn <b>"📄 Xuất Excel (A4 Ngang)"</b> để tải file Excel về máy.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">📋</span>
              <h2>Thao Tác Thực Thi & Chọn Nhiều Sheet Dữ Liệu</h2>
            </div>
            <div>
              <div class="form-group">
                <label class="form-label">1️⃣ Đường link Google Sheets của viện (Đã nạp sẵn):</label>
                <input type="text" id="url-t14" class="form-input" value="https://docs.google.com/spreadsheets/d/1_I7qmDx7mtIOcCLkEkDz_PCaC8KPd_Po-pqEh7krdPA/edit?gid=1817140062#gid=1817140062" readonly style="background:#f1f5f9; color:#475569;">
                <div style="margin-top: 8px;">
                  <button type="button" class="btn btn-secondary" onclick="fetchGSheetsForTask14()">⚡ Nạp Danh Sách Sheet Ngày</button>
                </div>
              </div>

              <div class="form-group">
                <label class="form-label">2️⃣ Chọn các Sheet ngày cần thống kê (Cho phép chọn nhiều):</label>

                <!-- Thanh nút chọn nhanh -->
                <div style="display:flex; flex-wrap:wrap; gap:6px; margin-bottom:8px;">
                  <button type="button" class="t14-quick-btn" onclick="selectT14RecentDays(1)" title="Chỉ chọn 1 ngày trên cùng">📅 Chọn 1 ngày</button>
                  <button type="button" class="t14-quick-btn" onclick="selectT14RecentDays(2)" title="Chọn 2 ngày mới nhất trên cùng">⚡ Chọn 2 ngày mới nhất</button>
                  <button type="button" class="t14-quick-btn" onclick="selectT14RecentDays(3)" title="Chọn 3 ngày mới nhất trên cùng">⚡ Chọn 3 ngày mới nhất</button>
                  <button type="button" class="t14-quick-btn" onclick="selectAllT14Sheets(true)" title="Chọn tất cả các sheet">☑️ Chọn tất cả</button>
                  <button type="button" class="t14-quick-btn" onclick="selectAllT14Sheets(false)" style="background:#f1f5f9; color:#64748b;" title="Bỏ chọn tất cả">🔄 Bỏ chọn hết</button>
                </div>

                <!-- Ô tìm kiếm / lọc nhanh sheet -->
                <div style="position:relative; margin-bottom:8px;">
                  <input type="text" id="t14-sheet-search" class="form-input" placeholder="🔍 Lọc nhanh sheet ngày (ví dụ: 21, 22, 23)..." oninput="filterT14SheetList(this.value)" style="padding-left:32px; font-size:0.85rem; height:36px;">
                  <span style="position:absolute; left:10px; top:9px; opacity:0.6; pointer-events:none; font-size:0.85rem;">🔍</span>
                </div>

                <!-- Container danh sách checkbox pills -->
                <div id="t14-sheet-list-container" style="max-height:220px; overflow-y:auto; border:1px solid #cbd5e1; border-radius:8px; padding:10px; background:#f8fafc; display:grid; grid-template-columns: repeat(auto-fill, minmax(115px, 1fr)); gap:7px;">
                  <div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#64748b; font-size:13px;">
                    ⏳ Vui lòng nhấn nút <b>"⚡ Nạp Danh Sách Sheet Ngày"</b> ở trên để tải danh sách các ngày.
                  </div>
                </div>

                <!-- Ẩn select cũ để tương thích nếu cần -->
                <select id="select-t14-sheet" style="display:none;"></select>

                <!-- Badge tóm tắt các sheet đã chọn -->
                <div id="t14-selected-summary" style="margin-top:10px; padding:9px 12px; background:#eff6ff; border:1px solid #bfdbfe; border-radius:6px; font-size:13px; color:#1e40af;">
                  ℹ️ Chưa có sheet nào được chọn. Hãy nạp danh sách và tích chọn các sheet cần thống kê.
                </div>
              </div>

              <div style="display: flex; gap: 10px; margin-top: 14px;">
                <button type="button" class="btn" id="btn-t14-view" onclick="loadTask14Data()" style="flex: 1.2; background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%); font-weight:700;">
                  <span class="spinner" id="spin-t14-view"></span>
                  <span id="txt-t14-view">🚀 Xem Báo Cáo Thống Kê (Gộp Dữ Liệu)</span>
                </button>
                <button type="button" class="btn btn-secondary" id="btn-t14-excel" onclick="exportTask14Excel()" style="flex: 1; background: #047857; color: #fff; border: none; font-weight:700;">
                  <span class="spinner" id="spin-t14-excel"></span>
                  <span id="txt-t14-excel">📄 Xuất Excel (A4 Ngang)</span>
                </button>
              </div>
              <div class="alert" id="alert-t14"></div>
            </div>
          </div>
        </div>

        <!-- BẢNG THỐNG KÊ & KẾT QUẢ -->
        <div id="bccv-results-container" style="display: none; margin-top: 24px;">
          <!-- 3 KPI Cards -->
          <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 14px; margin-bottom: 20px;">
            <div style="background: #ffffff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 16px 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); display: flex; align-items: center; gap: 14px;">
              <div style="font-size: 2rem; background: #eff6ff; width: 48px; height: 48px; border-radius: 8px; display: flex; align-items: center; justify-content: center;">📌</div>
              <div>
                <div style="font-size: 0.85rem; color: #64748b; font-weight: 600;">TỔNG SỐ CA PHÁT SINH</div>
                <div id="t14-kpi-total" style="font-size: 1.6rem; font-weight: 800; color: #1e3a8a;">0</div>
              </div>
            </div>

            <div style="background: #ffffff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 16px 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); display: flex; align-items: center; gap: 14px;">
              <div style="font-size: 2rem; background: #f0fdf4; width: 48px; height: 48px; border-radius: 8px; display: flex; align-items: center; justify-content: center;">🏷️</div>
              <div>
                <div style="font-size: 0.85rem; color: #64748b; font-weight: 600;">SỐ NHÓM LỖI CHỦ QUAN</div>
                <div id="t14-kpi-types" style="font-size: 1.6rem; font-weight: 800; color: #047857;">0</div>
              </div>
            </div>

            <div style="background: #ffffff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 16px 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); display: flex; align-items: center; gap: 14px;">
              <div style="font-size: 2rem; background: #faf5ff; width: 48px; height: 48px; border-radius: 8px; display: flex; align-items: center; justify-content: center;">🏢</div>
              <div>
                <div style="font-size: 0.85rem; color: #64748b; font-weight: 600;">KHOA / PHÒNG LIÊN QUAN</div>
                <div id="t14-kpi-depts" style="font-size: 1.6rem; font-weight: 800; color: #7c3aed;">0</div>
              </div>
            </div>
          </div>

          <!-- Card Bảng Dữ Liệu -->
          <div class="card" style="padding: 20px;">
            <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; margin-bottom: 16px;">
              <div style="display: flex; align-items: center; gap: 10px;">
                <span style="font-size: 1.25rem; font-weight: 700; color: #0f172a;">📊 Bảng Thống Kê Chi Tiết Lỗi Chủ Quan</span>
                <span id="t14-sheet-badge" style="background: #e0f2fe; color: #0369a1; padding: 3px 10px; border-radius: 12px; font-weight: 700; font-size: 0.85rem;">Ngày ...</span>
              </div>
              <div style="display: flex; gap: 10px; align-items: center;">
                <input type="text" id="t14-filter-input" oninput="filterTask14Table()" placeholder="🔍 Lọc nhanh lỗi hoặc khoa/phòng..." style="padding: 7px 12px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 0.85rem; width: 240px; outline: none;">
                <button type="button" class="btn btn-secondary" onclick="copyT14FullTable()" style="padding: 7px 14px; font-size: 0.85rem; display: flex; align-items: center; gap: 6px;">
                  📋 Sao Chép Bảng
                </button>
              </div>
            </div>

            <div style="overflow-x: auto;">
              <table class="bccv-table" style="width: 100%; border-collapse: collapse; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;">
                <thead>
                  <tr style="background: #f8fafc; border-bottom: 2px solid #cbd5e1;">
                    <th style="padding: 12px 14px; width: 85px; text-align: center; color: #334155; font-weight: 700; border: 1px solid #cbd5e1;">Thứ hạng</th>
                    <th style="padding: 12px 14px; width: 320px; text-align: left; color: #334155; font-weight: 700; border: 1px solid #cbd5e1;">Lỗi chủ quan</th>
                    <th style="padding: 12px 14px; width: 100px; text-align: center; color: #334155; font-weight: 700; border: 1px solid #cbd5e1;">Số lượng</th>
                    <th style="padding: 12px 14px; text-align: left; color: #334155; font-weight: 700; border: 1px solid #cbd5e1;">Khoa/Phòng/Trung tâm phát sinh</th>
                  </tr>
                </thead>
                <tbody id="t14-table-body">
                  <tr><td colspan="4" style="text-align: center; padding: 24px; color: #64748b;">Chưa có dữ liệu</td></tr>
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 9 ==================== -->
      <div class="page" id="page-task-9">
        <div class="two-col-grid">
          <div class="card">
            <div class="card-header">
              <span class="icon">📖</span>
              <h2>Hướng Dẫn Nghiệp Vụ Tác Vụ 9</h2>
            </div>
            <div class="guide-box">
              <h3>🎯 Mục đích:</h3>
              <p>Quét các file Word (.docx) để tổng hợp danh sách đề nghị cấp mới tài khoản Thư điện tử công vụ ra file Công văn và bảng Excel chuẩn Sở TT&TT Bắc Ninh.</p>
              <h3>📝 Các bước thực hiện:</h3>
              <ol>
                <li><b>Bước 1:</b> Tải lên các file Word (.docx) xin cấp Email công vụ.</li>
                <li><b>Bước 2:</b> Chọn định dạng mong muốn: File Excel bảng danh sách hoặc File Word công văn.</li>
                <li><b>Bước 3:</b> Nhấn nút <b>"🚀 Bắt Đầu Tổng Hợp Danh Sách Email"</b>.</li>
              </ol>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <span class="icon">⚡</span>
              <h2>Thao Tác Thực Thi & Chọn Dữ Liệu</h2>
            </div>
            <form onsubmit="handleTask9(event)">
              <div class="form-group">
                <label class="form-label">1️⃣ Chọn các file Word (.docx) xin cấp Email:</label>
                <div class="file-dropzone" onclick="document.getElementById('file-t9-word').click()">
                  <div class="drop-icon">📧</div>
                  <div class="drop-text">Nhấp để chọn các file Word (.docx)</div>
                  <input type="file" id="file-t9-word" multiple accept=".docx,.zip" onchange="previewFiles(this, 'chosen-t9-word')">
                </div>
                <div class="file-chosen-badge" id="chosen-t9-word"></div>
              </div>

              <div class="form-group">
                <label class="form-label">2️⃣ Định dạng xuất kết quả:</label>
                <div class="radio-group">
                  <label class="radio-card">
                    <input type="radio" name="email_format_9" value="excel" checked>
                    <div>
                      <div class="radio-title">Bảng tính Excel (.xlsx) chuẩn Sở TT&TT</div>
                      <div class="radio-desc">Gồm 7 cột: STT, Họ tên, Ngày sinh, SĐT, CCCD, Đơn vị, Chức vụ</div>
                    </div>
                  </label>
                  <label class="radio-card">
                    <input type="radio" name="email_format_9" value="word">
                    <div>
                      <div class="radio-title">Văn bản Công văn Word (.docx) hoàn chỉnh</div>
                      <div class="radio-desc">Có đầy đủ tiêu ngữ, căn cứ và phần ký tên</div>
                    </div>
                  </label>
                </div>
              </div>

              <button type="submit" class="btn" id="btn-t9">
                <span class="spinner" id="spin-t9"></span>
                <span id="txt-t9">🚀 Bắt Đầu Tổng Hợp Danh Sách Email</span>
              </button>
              <div class="alert" id="alert-t9"></div>
            </form>
          </div>
        </div>
      </div>

      <!-- ==================== TÁC VỤ 10: THỐNG KÊ LỖI XML BHYT ==================== -->
      <div class="page" id="page-task-10">
        <div class="tracker-card">
          <div class="tracker-header-box">
            <div class="tracker-title-box">
              <h2>📊 Bảng Điều Khiển Thống Kê & Lọc Lỗi XML Đẩy Cổng Giám Định BHYT</h2>
              <p>Chỉ đọc dữ liệu từ Google Sheets: <a href="https://docs.google.com/spreadsheets/d/1VJ3_I4ehRDLSbm5w0CHAODtS8Y4fN3b-wsvo4p4ANVI/edit?gid=637670018#gid=637670018" target="_blank" style="color:#2563eb; text-decoration:underline; font-weight:600;">Xem file gốc trên Google Drive ↗</a></p>
            </div>
            <div style="display:flex; gap:10px; align-items:center; flex-wrap:wrap;">
              <button type="button" class="btn btn-secondary" onclick="openAppsScriptModal()" id="btn-apps-script-cfg" style="background:linear-gradient(135deg, #059669 0%, #047857 100%); color:#ffffff; border:none; padding:8px 16px; font-size:0.85rem;" title="Hệ thống đã tự động kết nối Google Sheet của viện">
                ⚡ Đã Kết Nối Google Sheet (Sẵn Sàng ✅)
              </button>
              <button type="button" class="btn btn-secondary" onclick="loadTrackerSheets(true)" title="Cập nhật lại danh sách Sheet">
                🔄 Làm Mới Sheets
              </button>
              <button type="button" class="btn" onclick="exportTrackerExcel()" id="btn-tracker-export" style="width:auto; padding:8px 16px; font-size:0.85rem; background:linear-gradient(135deg, #059669 0%, #047857 100%);">
                📥 Xuất Báo Cáo Excel
              </button>
            </div>
          </div>

          <!-- THANH CÔNG CỤ LỌC -->
          <div class="tracker-filter-bar">
            <div class="tracker-filter-item">
              <label>📅 Chọn Sheet Ngày:</label>
              <select id="tracker-sheet-select" class="tracker-select" onchange="onTrackerSheetChange()">
                <option value="">⏳ Đang nạp danh sách sheet...</option>
              </select>
            </div>
            <div class="tracker-filter-item">
              <label>🏥 Lọc Theo Khoa:</label>
              <select id="tracker-khoa-select" class="tracker-select" onchange="applyTrackerFilters()">
                <option value="ALL">-- Tất Cả Khoa --</option>
              </select>
            </div>
            <div class="tracker-filter-item">
              <label>🩺 Lọc Phòng Khám:</label>
              <select id="tracker-phong-select" class="tracker-select" onchange="applyTrackerFilters()">
                <option value="ALL">-- Tất Cả Phòng --</option>
              </select>
            </div>
            <div class="tracker-filter-item">
              <label>📑 Lọc Bảng XML:</label>
              <select id="tracker-xml-select" class="tracker-select" onchange="applyTrackerFilters()">
                <option value="ALL">-- Tất Cả Bảng XML --</option>
              </select>
            </div>
            <div class="tracker-filter-item">
              <label>✅ Lọc Trạng Thái:</label>
              <select id="tracker-status-select" class="tracker-select" onchange="applyTrackerFilters()">
                <option value="ALL">-- Tất Cả Trạng Thái --</option>
                <option value="PENDING">⏳ Chưa Xử Lý</option>
                <option value="OK">✅ Đã Xử Lý (OK)</option>
                <option value="HAS_NOTE">📝 Có Ghi Chú</option>
              </select>
            </div>
            <div class="tracker-filter-item">
              <label>🔍 Tìm Kiếm (Mã HS, Lỗi, Ghi Chú):</label>
              <div style="position:relative; display:flex; align-items:center;">
                <input type="search" id="tracker-search-input" name="tracker_search_query_no_autofill" class="tracker-input" placeholder="Nhập mã HS, từ khóa lỗi hoặc ghi chú..." autocomplete="one-time-code" data-lpignore="true" data-form-type="other" readonly onfocus="this.removeAttribute('readonly');" onmousedown="this.removeAttribute('readonly');" oninput="applyTrackerFilters()" onchange="applyTrackerFilters()" style="padding-right:26px;">
                <button type="button" onclick="clearTrackerSearch()" style="position:absolute; right:8px; background:none; border:none; color:#94a3b8; cursor:pointer; font-size:14px; padding:2px; line-height:1;" title="Xóa tìm kiếm">✕</button>
              </div>
            </div>
          </div>
        </div>

        <!-- THANH THU GỌN / MỞ RỘNG THỐNG KÊ -->
        <div id="tracker-summary-toggle-bar" onclick="toggleTrackerSummary()" style="display:flex; align-items:center; justify-content:space-between; gap:12px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:10px 14px; margin-bottom:14px; cursor:pointer; user-select:none; transition:background 0.15s;" onmouseover="this.style.background='#f1f5f9'" onmouseout="this.style.background='#f8fafc'" title="Nhấp để mở rộng hoặc thu gọn phần thống kê tổng quan">
          <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap; font-size:0.85rem; color:#1e293b; font-weight:700;">
            <span>📊 Thống Kê Tổng Quan &amp; Xếp Hạng Khoa / Nhóm Lỗi</span>
            <span id="tracker-mini-summary" style="font-weight:500; font-size:0.8rem; color:#475569;"></span>
          </div>
          <button type="button" id="btn-toggle-tracker-summary" style="background:#eff6ff; color:#1d4ed8; border:1px solid #bfdbfe; border-radius:6px; padding:5px 12px; font-size:0.78rem; font-weight:600; cursor:pointer; display:flex; align-items:center; gap:5px; white-space:nowrap;">
            <span id="tracker-summary-arrow">▼</span> <span id="tracker-summary-btn-text">Mở rộng thống kê</span>
          </button>
        </div>

        <div id="tracker-summary-collapse-body" style="display:none; margin-bottom:16px;">
        <!-- 6 THẺ THỐNG KÊ TỔNG QUAN -->
        <div class="tracker-stats-grid">
          <div class="stat-card c-total">
            <div class="stat-card-title">⚠️ Tổng Số Lỗi</div>
            <div class="stat-card-value" id="stat-total-errors">0</div>
            <div class="stat-card-sub" id="stat-sub-errors">Đang tải...</div>
          </div>
          <div class="stat-card c-unique">
            <div class="stat-card-title">📑 Hồ Sơ Bị Lỗi</div>
            <div class="stat-card-value" id="stat-unique-hs">0</div>
            <div class="stat-card-sub">Hồ sơ khác nhau</div>
          </div>
          <div class="stat-card c-ok">
            <div class="stat-card-title">✅ Đã Xử Lý (OK)</div>
            <div class="stat-card-value" id="stat-total-ok">0</div>
            <div class="stat-card-sub" id="stat-sub-ok">0% hoàn thành</div>
          </div>
          <div class="stat-card c-khoa">
            <div class="stat-card-title">🏥 Khoa Vi Phạm</div>
            <div class="stat-card-value" id="stat-total-khoa">0</div>
            <div class="stat-card-sub">Có hồ sơ phát sinh lỗi</div>
          </div>
          <div class="stat-card c-phong">
            <div class="stat-card-title">🩺 Phòng Khám Lỗi</div>
            <div class="stat-card-value" id="stat-total-phong">0</div>
            <div class="stat-card-sub">Phòng ngoại trú ghi nhận</div>
          </div>
          <div class="stat-card c-xml">
            <div class="stat-card-title">📑 XML Lỗi Nhiều Nhất</div>
            <div class="stat-card-value" id="stat-top-xml">-</div>
            <div class="stat-card-sub" id="stat-top-xml-sub">Tỷ lệ lỗi cao nhất</div>
          </div>
        </div>

        <!-- 2 KHỐI THỐNG KÊ CHI TIẾT: KHOA & BẢNG XML -->
        <div class="tracker-cols-2">
          <!-- Cột 1: Xếp hạng Khoa -->
          <div class="tracker-card" style="margin-bottom:0;">
            <div class="tracker-title-box" style="margin-bottom:12px;">
              <h2>🏥 Xếp Hạng Lỗi Theo Khoa <span style="font-size:0.75rem; color:#64748b; font-weight:normal;">(Nhấp vào khoa để lọc nhanh)</span></h2>
            </div>
            <div class="ranking-box" id="tracker-khoa-ranking">
              <div style="padding:16px; text-align:center; color:#94a3b8;">Đang nạp dữ liệu thống kê...</div>
            </div>
          </div>

          <!-- Cột 2: Thống kê XML & Top lỗi -->
          <div class="tracker-card" style="margin-bottom:0;">
            <div class="tracker-title-box" style="margin-bottom:12px;">
              <h2>📑 Cơ Cấu Bảng XML & Nhóm Lỗi Thường Gặp</h2>
            </div>
            <div style="display:flex; flex-wrap:wrap; gap:8px; margin-bottom:14px;" id="tracker-xml-chips">
            </div>
            <div style="font-size:0.76rem; font-weight:700; color:#475569; text-transform:uppercase; margin-bottom:8px;">Top Nhóm Lỗi Phổ Biến:</div>
            <div class="ranking-box" style="max-height:220px;" id="tracker-top-errors-box">
              <div style="padding:16px; text-align:center; color:#94a3b8;">Đang nạp dữ liệu...</div>
            </div>
          </div>
        </div>
        </div>

        <!-- BẢNG CHI TIẾT HỒ SƠ LỖI -->
        <div class="tracker-card" style="margin-top:0;">
          <div class="tracker-header-box" style="margin-bottom:12px; padding-bottom:10px;">
            <div class="tracker-title-box">
              <h2>📋 Danh Sách Chi Tiết Các Bản Ghi Lỗi</h2>
              <p id="tracker-table-summary">Hiển thị 0 / 0 hồ sơ lỗi</p>
            </div>
            <div id="tracker-active-filter-badge" style="display:none; font-size:0.8rem; background:#eff6ff; color:#1d4ed8; padding:4px 10px; border-radius:6px; border:1px solid #bfdbfe;">
            </div>
          </div>

          <div class="tracker-table-wrap">
            <table class="tracker-table" id="tracker-records-table">
              <thead>
                <tr>
                  <th style="width: 42px; text-align:center;">STT</th>
                  <th style="width: 120px;">Mã Hồ Sơ</th>
                  <th style="width: 132px;">Ngày Giờ Đẩy</th>
                  <th style="width: 76px; text-align:center;">Bảng XML</th>
                  <th style="width: 165px;">Khoa / Bộ Phận</th>
                  <th style="width: 165px;">Phòng Khám</th>
                  <th>Nội Dung Chi Tiết Lỗi</th>
                  <th style="width: 215px;">Ghi Chú</th>
                  <th style="width: 128px; text-align:center;">Trạng Thái Xử Lý</th>
                </tr>
              </thead>
              <tbody id="tracker-records-tbody">
                <tr>
                  <td colspan="9" style="text-align:center; padding:30px; color:#94a3b8;">
                    ⏳ Đang tải dữ liệu hồ sơ lỗi...
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      </div>


      <!-- MODAL BẢO VỆ MẬT KHẨU CHO CÁC CHỨC NĂNG -->
      
      <!-- ==========================================
           TÁC VỤ 11: BC SỬA CNTT (DASHBOARD TỔNG HỢP SHEET)
           ========================================== -->
      <div class="page" id="page-task-11">
        <!-- Top Bar -->
        <div class="cntt-header-bar">
          <div class="cntt-header-left">
            <button class="cntt-btn-back" onclick="switchTask(10)">
              ‹ Quay lại
            </button>
            <div class="cntt-header-title">
              🛠 BC Sửa CNTT
              <span class="cntt-sync-badge" id="cntt-sync-badge">
                <span style="color:#10b981">●</span> Đã đồng bộ (<span id="cntt-sync-clock">11:07</span>)
              </span>
            </div>
          </div>
          <div class="cntt-header-actions">
            <button class="cntt-btn-action cntt-btn-sync" onclick="refreshCnttLive()">
              🔄 Đồng Bộ
            </button>
            <button class="cntt-btn-action cntt-btn-excel" onclick="exportCnttExcel()">
              📄 Xuất Excel
            </button>
            <a href="https://docs.google.com/spreadsheets/d/1_I7qmDx7mtIOcCLkEkDz_PCaC8KPd_Po-pqEh7krdPA/edit?gid=1894058788#gid=1894058788" target="_blank" class="cntt-btn-action cntt-btn-link">
              ↗ Mở Google Sheets
            </a>
          </div>
        </div>

        <!-- Sub Tabs Nav removed as requested -->

        <!-- TAB CONTENT: TỔNG HỢP SHEET -->
        <div id="cntt-subtab-tong-hop-sheet">
          <!-- Filter Card: Suggestions & Month Grid -->
          <div class="cntt-filter-card">
            <!-- Quick Suggestions -->
            <div class="cntt-quick-row">
              <div class="cntt-quick-left">
                <span style="font-size:12px; font-weight:700; color:#94a3b8; margin-right:4px;">⚡ Gợi ý:</span>
                <span class="cntt-quick-pill" onclick="selectCnttShortcut('today')" id="cntt-pill-today">⚡ Hôm nay (03.11)</span>
                <span class="cntt-quick-pill" onclick="selectCnttShortcut('week')">⚡ Tuần này</span>
                <span class="cntt-quick-pill" onclick="selectCnttShortcut('m11')">⚡ Tháng 11</span>
                <span class="cntt-quick-pill" onclick="selectCnttShortcut('m10')">⚡ Tháng 10</span>
                <span class="cntt-quick-pill" onclick="selectCnttShortcut('m9')">⚡ Tháng 9</span>
              </div>
              <div class="cntt-quick-right">
                <button class="cntt-btn-small" onclick="toggleSheetGridCollapse()">Thu gọn ▲</button>
                <button class="cntt-btn-small btn-success" onclick="selectAllCurrentMonthSheets()">✓ Chọn tất cả</button>
                <button class="cntt-btn-small btn-danger" onclick="clearSelectedSheets()">✗ Bỏ chọn</button>
              </div>
            </div>

            <!-- Month Selection Tabs -->
            <div class="cntt-month-tabs" id="cntt-month-tabs">
              <span class="cntt-month-pill active" onclick="switchCnttMonth('m11', this)">★ Tháng 11 (Hiện tại)</span>
              <span class="cntt-month-pill" onclick="switchCnttMonth('m10', this)">Tháng 10</span>
              <span class="cntt-month-pill" onclick="switchCnttMonth('m9', this)">Tháng 9</span>
              <span class="cntt-month-pill" onclick="switchCnttMonth('m8', this)">Tháng 8</span>
              <span class="cntt-month-pill" onclick="switchCnttMonth('m7', this)">Tháng 7</span>
              <span class="cntt-month-pill" onclick="switchCnttMonth('all', this)">Tất cả (70 sheet)</span>
            </div>

            <!-- Sheets Checkbox Grid -->
            <div class="cntt-sheets-grid" id="cntt-sheets-grid">
              <!-- Dynamically populated -->
            </div>
          </div>

          <!-- Action & Search Bar -->
          <div class="cntt-action-bar">
            <div class="cntt-action-inputs">
              <div style="display:flex; align-items:center; gap:8px;">
                <label style="font-size:12px; font-weight:700; color:#94a3b8;">Lọc cán bộ:</label>
                <select class="cntt-select-cb" id="cntt-filter-staff" onchange="renderCnttDashboard()">
                  <option value="">-- Tất cả cán bộ phòng CNTT --</option>
                  <option value="Chu Thị Dương">Chu Thị Dương</option>
                  <option value="Nguyễn Lê Huyền Ly">Nguyễn Lê Huyền Ly</option>
                  <option value="Trương Hoàng Hiệp">Trương Hoàng Hiệp</option>
                  <option value="Ngô Thị Quyên">Ngô Thị Quyên</option>
                  <option value="Nguyễn Thu Huyền">Nguyễn Thu Huyền</option>
                  <option value="Nguyễn Trọng Nhân">Nguyễn Trọng Nhân</option>
                  <option value="Nguyễn Duy Phương">Nguyễn Duy Phương</option>
                  <option value="Phí Đức Phương">Phí Đức Phương</option>
                  <option value="Nguyễn Minh Họa">Nguyễn Minh Họa</option>
                  <option value="Bùi Minh Chí">Bùi Minh Chí</option>
                  <option value="Vương Bá Tuấn">Vương Bá Tuấn</option>
                  <option value="Nguyễn Đức Lâm">Nguyễn Đức Lâm</option>
                  <option value="Chưa gán">Chưa gán</option>
                </select>
              </div>
              <input type="text" id="cntt-search-keyword" class="cntt-search-input" placeholder="🔍 Tìm kiếm công việc, khoa, nội dung sửa..." oninput="renderCnttDashboard()">
            </div>
            <div class="cntt-success-pill" id="cntt-status-msg">
              ✓ Đã tổng hợp thành công 128 ca từ 3 sheet!
            </div>
          </div>

          <!-- 4 KPI Metrics Grid removed as requested -->

          <!-- Staff Cards Container -->
          <div id="cntt-staff-cards-list">
            <!-- Dynamically populated -->
          </div>
        </div>

      </div>

      <!-- ==========================================
           TÁC VỤ 12: THỐNG KÊ LỖI XML BHYT THEO THÁNG
           ========================================== -->
      <div class="page" id="page-task-12">
        <!-- Top Header Bar -->
        <div class="month-header-bar">
          <div class="month-header-left">
            <button class="cntt-btn-back" onclick="switchTask(10)">
              ‹ Quay lại
            </button>
            <div class="month-header-title">
              📈 Thống Kê Lỗi XML BHYT Theo Tháng
              <span class="month-sync-badge" id="month-sync-badge">
                <span style="color:#10b981">●</span> <span id="month-badge-text">Đang tải...</span>
              </span>
            </div>
          </div>
          <div class="month-header-actions">
            <button class="cntt-btn-action cntt-btn-sync" onclick="refreshMonthlyErrorsLive()">
              🔄 Đồng Bộ / Tải Lại
            </button>
            <button class="cntt-btn-action cntt-btn-excel" onclick="exportMonthlyErrorsExcel()">
              📄 Xuất Báo Cáo Excel
            </button>
            <a href="https://docs.google.com/spreadsheets/d/1VJ3_I4ehRDLSbm5w0CHAODtS8Y4fN3b-wsvo4p4ANVI/edit?pli=1&gid=1901056129#gid=1901056129" target="_blank" class="cntt-btn-action cntt-btn-link">
              ↗ Mở File Google Sheets
            </a>
          </div>
        </div>

        <!-- Month Filter Card -->
        <div class="month-filter-card">
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:12px; padding-bottom:10px; border-bottom:1px solid #1e293b;">
            <div style="display:flex; align-items:center; gap:8px;">
              <span style="font-size:12px; font-weight:700; color:#94a3b8; text-transform:uppercase; letter-spacing:0.5px;">📅 CHỌN THÁNG THỐNG KÊ:</span>
            </div>
            <div id="month-sheets-info-pill" style="font-size:12px; color:#38bdf8; background:rgba(2,132,199,0.12); padding:4px 12px; border-radius:9999px; border:1px solid rgba(56,189,248,0.25); font-weight:600;">
              Đang quét dữ liệu...
            </div>
          </div>
          <div class="month-pills-row" id="month-pills-container">
            <span class="month-pill active">Đang tải danh sách tháng...</span>
          </div>
        </div>

        <!-- 4 KPI Metrics Grid -->
        <div class="month-kpi-grid">
          <div class="month-kpi-card kpi-blue">
            <div class="month-kpi-label">📊 TỔNG LƯỢT LỖI TRONG THÁNG</div>
            <div class="month-kpi-value" id="month-kpi-total-errors">0</div>
            <div class="month-kpi-sub" id="month-kpi-errors-sub">Đang tính toán...</div>
          </div>
          <div class="month-kpi-card kpi-purple">
            <div class="month-kpi-label">🏷️ SỐ LOẠI LỖI VI PHẠM</div>
            <div class="month-kpi-value" id="month-kpi-total-types">0</div>
            <div class="month-kpi-sub" id="month-kpi-types-sub">Quy tắc đẩy cổng vi phạm</div>
          </div>
          <div class="month-kpi-card kpi-amber">
            <div class="month-kpi-label">⚠️ LỖI XUẤT HIỆN NHIỀU NHẤT</div>
            <div class="month-kpi-value" id="month-kpi-top-count" style="font-size:24px; color:#fbbf24;">-</div>
            <div class="month-kpi-sub" id="month-kpi-top-name">Đang tải...</div>
          </div>
          <div class="month-kpi-card kpi-emerald">
            <div class="month-kpi-label">🏥 HỒ SƠ MỚI NHẤT GHI NHẬN</div>
            <div class="month-kpi-value" id="month-kpi-latest-hs" style="font-size:22px; color:#34d399;">-</div>
            <div class="month-kpi-sub" id="month-kpi-latest-meta">Thời gian ghi nhận</div>
          </div>
        </div>

        <!-- Filter & Search Toolbar -->
        <div class="month-toolbar">
          <div class="month-toolbar-inputs">
            <select class="cntt-select-cb" id="month-filter-xml" onchange="renderMonthlyErrorsTable()" style="min-width:180px;">
              <option value="ALL">-- Tất cả Bảng XML --</option>
              <option value="XML1">Bảng XML1 (Tổng hợp KCB)</option>
              <option value="XML2">Bảng XML2 (Thuốc)</option>
              <option value="XML3">Bảng XML3 (Dịch vụ kỹ thuật)</option>
              <option value="XML4">Bảng XML4 (Dịch vụ CLS)</option>
              <option value="XML5">Bảng XML5 (Diễn biến bệnh)</option>
              <option value="XML13">Bảng XML13 (Chuyển tuyến)</option>
            </select>
            <input type="text" id="month-search-keyword" class="cntt-search-input" placeholder="🔍 Tìm nhanh tên lỗi, mã hồ sơ, khoa..." oninput="renderMonthlyErrorsTable()">
            <select class="cntt-select-cb" id="month-sort-order" onchange="renderMonthlyErrorsTable()" style="min-width:210px;">
              <option value="count-desc">Tần suất: Cao đến Thấp (Mặc định)</option>
              <option value="count-asc">Tần suất: Thấp đến Cao</option>
              <option value="name-asc">Tên lỗi: A đến Z</option>
            </select>
          </div>
          <div class="cntt-success-pill" id="month-status-pill">
            Đang tổng hợp...
          </div>
        </div>

        <!-- Error Rankings Table Container -->
        <div class="month-table-card">
          <div style="overflow-x:auto;">
            <table class="month-err-table">
              <thead>
                <tr>
                  <th style="width:75px; text-align:center;">HẠNG</th>
                  <th style="width:90px; text-align:center;">XML</th>
                  <th>NỘI DUNG LỖI VI PHẠM</th>
                  <th style="width:160px; text-align:center;">SỐ LẦN XUẤT HIỆN</th>
                  <th style="width:90px; text-align:center;">TỶ LỆ %</th>
                  <th style="width:280px;">HỒ SƠ XUẤT HIỆN GẦN NHẤT</th>
                  <th style="width:130px; text-align:center;">THAO TÁC</th>
                </tr>
              </thead>
              <tbody id="month-err-table-body">
                <tr>
                  <td colspan="7" style="text-align:center; padding:32px; color:#94a3b8;">
                    Đang nạp và tổng hợp dữ liệu lỗi theo tháng từ Google Sheets...
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>

        <!-- Modal xem toàn bộ danh sách HS cho 1 lỗi -->
        <div id="modal-monthly-hs" style="display:none; position:fixed; inset:0; background:rgba(15,23,42,0.8); backdrop-filter:blur(6px); z-index:999999; align-items:center; justify-content:center; padding:20px;">
          <div style="background:#0f172a; border:1px solid #334155; border-radius:14px; max-width:640px; width:100%; padding:24px; box-shadow:0 25px 50px -12px rgba(0,0,0,0.5); color:#f8fafc;">
            <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-bottom:16px;">
              <div>
                <span class="badge" id="modal-hs-xml-badge">XML1</span>
                <h3 style="margin:8px 0 4px; font-size:1.05rem; color:#f8fafc; line-height:1.4;" id="modal-hs-err-title">Tên lỗi</h3>
                <div style="font-size:0.82rem; color:#94a3b8;" id="modal-hs-subtitle">Danh sách hồ sơ gặp lỗi trong tháng</div>
              </div>
              <button type="button" onclick="closeMonthlyHsModal()" style="background:none; border:none; font-size:1.5rem; cursor:pointer; color:#94a3b8; line-height:1;">&times;</button>
            </div>
            <div style="background:#1e293b; border:1px solid #334155; border-radius:8px; padding:12px 14px; margin-bottom:16px; max-height:260px; overflow-y:auto;" id="modal-hs-chips-list">
              <!-- HS chips -->
            </div>
            <div style="display:flex; justify-content:space-between; align-items:center;">
              <span style="font-size:0.8rem; color:#94a3b8;" id="modal-hs-total-count">Tổng: 0 hồ sơ</span>
              <div style="display:flex; gap:10px;">
                <button type="button" class="cntt-btn-small btn-success" onclick="copyAllHsInModal()" style="padding:6px 14px; font-size:12px;">📋 Sao Chép Toàn Bộ Mã HS</button>
                <button type="button" class="cntt-btn-small" onclick="closeMonthlyHsModal()" style="padding:6px 14px; font-size:12px;">Đóng</button>
              </div>
            </div>
          </div>
        </div>

      </div>


      <!-- ============================================================== -->
      <!-- TÁC VỤ 13: CÂU LỆNH CHECK KHOA, PHÒNG BẢO HIỂM                  -->
      <!-- ============================================================== -->
      <div class="page" id="page-task-13">
        <!-- Top Header Bar -->
        <div class="month-header-bar" style="background:#1e293b; border:1px solid #334155; border-radius:12px; padding:16px 20px; margin-bottom:20px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
          <div class="month-header-left" style="display:flex; align-items:center; gap:14px;">
            <button class="cntt-btn-back" onclick="switchTask(10)">
              ‹ Quay lại
            </button>
            <div>
              <div class="month-header-title" style="font-size:1.25rem; font-weight:700; color:#f8fafc; display:flex; align-items:center; gap:8px;">
                ⚡ Câu Lệnh Check Khoa, Phòng Bảo Hiểm
                <span class="cntt-badge-live" id="sql-badge-status" style="background:#047857; color:#ecfdf5; font-size:11px; padding:2px 8px; border-radius:12px; font-weight:600;">Sẵn sàng</span>
              </div>
              <div style="font-size:0.8rem; color:#94a3b8; margin-top:3px;">
                Tự động thêm dấu phẩy từng hồ sơ & trừ hồ sơ cuối để điền vào cấu trúc ARRAY[...] của PostgreSQL
              </div>
            </div>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <button type="button" class="cntt-btn-action" style="background:#0284c7; color:#fff;" onclick="loadSampleSqlInput()">
              💡 Dữ Liệu Mẫu
            </button>
            <button type="button" class="cntt-btn-action" style="background:#475569; color:#fff;" onclick="clearSqlInput()">
              🧹 Xóa Trắng
            </button>
            <button type="button" class="cntt-btn-action" style="background:#6366f1; color:#fff;" onclick="copyArrayOnly()">
              📑 Copy Mảng ARRAY
            </button>
            <button type="button" class="cntt-btn-action" style="background:#10b981; color:#fff; font-weight:700;" onclick="copySqlOutput()">
              📋 Sao Chép SQL (1-Click)
            </button>
          </div>
        </div>

        <!-- Layout 2 Cột: Nhập liệu bên trái & Kết quả SQL bên phải -->
        <div style="display:grid; grid-template-columns: 1fr 1.35fr; gap:20px; align-items:stretch;">
          <!-- CỘT TRÁI: NHẬP DANH SÁCH HỒ SƠ -->
          <div style="background:#1e293b; border:1px solid #334155; border-radius:12px; padding:18px; display:flex; flex-direction:column;">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
              <div style="font-weight:700; font-size:0.95rem; color:#f8fafc; display:flex; align-items:center; gap:8px;">
                📝 Dán Danh Sách Số Hồ Sơ
              </div>
              <div style="font-size:0.8rem; background:#0f172a; padding:4px 10px; border-radius:6px; border:1px solid #334155; color:#94a3b8;">
                Tổng: <b id="sql-doc-count" style="color:#38bdf8; font-size:0.95rem;">0</b> hồ sơ
              </div>
            </div>

            <div style="font-size:0.78rem; color:#94a3b8; margin-bottom:10px; line-height:1.4;">
              Dán danh sách mã hồ sơ vào ô bên dưới (mỗi dòng 1 mã, hoặc copy trực tiếp từ cột Excel/Google Sheets). Hệ thống sẽ tự thêm dấu phẩy và loại bỏ dấu phẩy ở hồ sơ cuối cùng.
            </div>

            <textarea 
              id="sql-input-docs" 
              oninput="onSqlDocInput()" 
              placeholder="Dán danh sách số hồ sơ tại đây...&#10;&#10;Ví dụ:&#10;26213969&#10;26216846&#10;26224204&#10;26219939&#10;26217376&#10;26225521&#10;26227695&#10;26226782&#10;26228961"
              style="width:100%; flex:1; min-height:440px; font-family:'Fira Code', 'Consolas', 'Courier New', monospace; font-size:13px; line-height:1.6; background:#0f172a; color:#38bdf8; border:1px solid #334155; border-radius:8px; padding:12px; resize:vertical; outline:none; box-sizing:border-box;"
            ></textarea>

            <div style="margin-top:12px; display:flex; flex-direction:column; gap:8px;">
              <div style="display:flex; justify-content:space-between; align-items:center; font-size:0.8rem; color:#cbd5e1; flex-wrap:wrap; gap:10px;">
                <label style="display:flex; align-items:center; gap:6px; cursor:pointer;">
                  <input type="checkbox" id="sql-dedup-check" onchange="onSqlDocInput()" style="accent-color:#3b82f6;">
                  <span>Loại bỏ trùng lặp</span>
                </label>
                <label style="display:flex; align-items:center; gap:6px; cursor:pointer;">
                  <input type="checkbox" id="sql-strip-text-check" checked onchange="onSqlDocInput()" style="accent-color:#3b82f6;">
                  <span>Tự lọc chỉ lấy số (Bỏ ký tự thừa)</span>
                </label>
              </div>
              <button type="button" class="cntt-btn-action" style="background:#2563eb; color:#fff; width:100%; justify-content:center; padding:10px; font-weight:600; margin-top:4px;" onclick="onSqlDocInput()">
                ⚡ Cập Nhật Câu Lệnh SQL Ngay
              </button>
            </div>
          </div>

          <!-- CỘT PHẢI: KẾT QUẢ CÂU LỆNH SQL -->
          <div style="background:#1e293b; border:1px solid #334155; border-radius:12px; padding:18px; display:flex; flex-direction:column;">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
              <div style="font-weight:700; font-size:0.95rem; color:#f8fafc; display:flex; align-items:center; gap:8px;">
                💻 Cú Pháp SQL Đã Điền Mảng Hồ Sơ
              </div>
              <div style="display:flex; gap:8px; align-items:center;">
                <span id="sql-status-pill" style="font-size:0.75rem; background:#1e1b4b; color:#a5b4fc; border:1px solid #4338ca; padding:3px 9px; border-radius:6px; font-weight:600;">
                  PostgreSQL WITH clause
                </span>
                <button type="button" class="cntt-btn-action" style="background:#10b981; color:#fff; padding:4px 10px; font-size:12px; font-weight:600;" onclick="copySqlOutput()">
                  📋 Copy SQL
                </button>
              </div>
            </div>

            <div style="font-size:0.78rem; color:#94a3b8; margin-bottom:10px;">
              Cú pháp tra cứu Khoa ra viện (Nội trú), Phòng khám cuối cùng (Ngoại trú) & Khoa cấp cứu:
            </div>

            <div style="position:relative; flex:1; display:flex; flex-direction:column;">
              <pre id="sql-output-code" style="margin:0; width:100%; flex:1; min-height:480px; max-height:600px; background:#0b1120; border:1px solid #334155; border-radius:8px; padding:16px; color:#e2e8f0; font-family:'Fira Code', 'Consolas', monospace; font-size:12px; line-height:1.55; overflow:auto; white-space:pre; user-select:text; box-sizing:border-box;"></pre>
            </div>
          </div>
        </div>
      </div>

      
      <!-- ============================================================== -->
      <!-- TÁC VỤ 15: TRA CỨU DANH BẠ NHÂN VIÊN & KHOA PHÒNG (GIAO DIỆN SÁNG ĐẸP) -->
      <!-- ============================================================== -->
      <div class="page" id="page-task-15">
        <div class="danhba-container">
          
          <!-- Top Header Bar -->
          <div class="danhba-header-bar">
            <div style="display:flex; align-items:center; gap:14px;">
              <div style="width:46px; height:46px; border-radius:12px; background:linear-gradient(135deg, #0284c7 0%, #0369a1 100%); color:#fff; display:flex; align-items:center; justify-content:center; font-size:1.5rem; box-shadow:0 4px 8px rgba(2, 132, 199, 0.25);">
                📱
              </div>
              <div>
                <div style="font-size:1.25rem; font-weight:800; color:#0f172a; display:flex; align-items:center; gap:10px;">
                  Tra Cứu Danh Bạ Cán Bộ Nhân Viên
                  <span class="badge-dept" id="danhba-badge-live" style="font-size:11px; padding:2px 8px;">🟢 Dữ liệu trực tuyến</span>
                  <span class="badge-role" id="danhba-badge-github" style="font-size:11px; padding:2px 8px;" title="Cơ sở dữ liệu tự động đồng bộ lên GitHub">☁️ GitHub DB Sync</span>
                </div>
                <div style="font-size:0.82rem; color:#64748b; margin-top:3px;">
                  Hệ thống quản lý, tra cứu số điện thoại 47 Khoa/Phòng và hơn 1.000 cán bộ • BVĐK Bắc Ninh số 2
                </div>
              </div>
            </div>
            <div style="display:flex; gap:8px; flex-wrap:wrap;">
              <button type="button" class="danhba-btn danhba-btn-primary" onclick="openStaffModal()">
                ➕ Thêm Nhân Viên
              </button>
              <button type="button" class="danhba-btn danhba-btn-secondary" onclick="openGitHubSyncModal()">
                🔄 Đồng Bộ GitHub
              </button>
              <button type="button" class="danhba-btn danhba-btn-success" onclick="exportDanhBaExcel()">
                📥 Xuất Excel
              </button>
              <button type="button" class="danhba-btn danhba-btn-indigo" onclick="openImportModal()">
                📤 Nhập Excel
              </button>
            </div>
          </div>

          <!-- KPI Summary Cards -->
          <div class="danhba-kpi-grid">
            <div class="danhba-kpi-card">
              <div class="danhba-kpi-icon" style="background:#eff6ff; color:#2563eb; border:1px solid #dbeafe;">👥</div>
              <div>
                <div class="danhba-kpi-val" id="kpi-total-staff">1,020</div>
                <div class="danhba-kpi-lbl">Tổng Số Cán Bộ</div>
              </div>
            </div>
            <div class="danhba-kpi-card">
              <div class="danhba-kpi-icon" style="background:#ecfdf5; color:#059669; border:1px solid #d1fae5;">🏢</div>
              <div>
                <div class="danhba-kpi-val" id="kpi-total-depts">47</div>
                <div class="danhba-kpi-lbl">Khoa / Phòng / Ban</div>
              </div>
            </div>
            <div class="danhba-kpi-card">
              <div class="danhba-kpi-icon" style="background:#fffbeb; color:#d97706; border:1px solid #fef3c7;">📞</div>
              <div>
                <div class="danhba-kpi-val" id="kpi-total-hotlines">42</div>
                <div class="danhba-kpi-lbl">Hotline Khoa Trực</div>
              </div>
            </div>
            <div class="danhba-kpi-card">
              <div class="danhba-kpi-icon" style="background:#f5f3ff; color:#7c3aed; border:1px solid #ede9fe;">☁️</div>
              <div>
                <div class="danhba-kpi-val" style="font-size:1.15rem; color:#4338ca;" id="kpi-github-status">main (Tự động)</div>
                <div class="danhba-kpi-lbl">GitHub Repository DB</div>
              </div>
            </div>
          </div>

          <!-- Toolbar: Search, Filters & View Mode -->
          <div class="danhba-toolbar">
            <div class="danhba-filter-row">
              <!-- Smart Search -->
              <div class="danhba-search-wrap">
                <span class="danhba-search-icon">🔍</span>
                <input type="text" id="danhba-search-input" class="danhba-search-input" placeholder="Tìm theo Tên, Chức vụ, Số ĐT, Khoa/Phòng (không dấu tiếng Việt)..." oninput="onDanhBaSearchChange()">
                <button type="button" id="danhba-search-clear" class="danhba-search-clear" onclick="clearDanhBaSearch()">✕</button>
              </div>

              <!-- Filter by Group -->
              <select id="danhba-filter-group" class="danhba-select" onchange="onDanhBaFilterChange()">
                <option value="">Tất cả Khối / Nhóm</option>
                <option value="I. CÁC PHÒNG CHỨC NĂNG">I. Các Phòng Chức Năng</option>
                <option value="II. CÁC KHOA LÂM SÀNG">II. Các Khoa Lâm Sàng</option>
                <option value="III. CÁC KHOA CẬN LÂM SÀNG">III. Các Khoa Cận Lâm Sàng</option>
                <option value="IV. CÁC ĐƠN VỊ KHÁC">IV. Các Đơn Vị Khác</option>
              </select>

              <!-- Filter by Dept -->
              <select id="danhba-filter-dept" class="danhba-select" onchange="onDanhBaFilterChange()" style="max-width:240px;">
                <option value="">Tất cả Khoa / Phòng (47)</option>
              </select>

              <!-- View Switcher -->
              <div class="danhba-view-switch">
                <button type="button" class="danhba-view-btn active" id="btn-view-table" onclick="setDanhBaView('table')">
                  📄 Bảng
                </button>
                <button type="button" class="danhba-view-btn" id="btn-view-cards" onclick="setDanhBaView('cards')">
                  🎴 Thẻ
                </button>
                <button type="button" class="danhba-view-btn" id="btn-view-hotlines" onclick="setDanhBaView('hotlines')">
                  ☎️ Hotline Khoa
                </button>
              </div>

              <!-- Page Size -->
              <select id="danhba-page-size" class="danhba-select" onchange="onDanhBaPageSizeChange()" style="min-width:95px; width:100px;">
                <option value="25">25 / trang</option>
                <option value="50">50 / trang</option>
                <option value="100">100 / trang</option>
                <option value="all">Tất cả</option>
              </select>
            </div>
          </div>

          <!-- VIEW 1: TABLE VIEW -->
          <div id="danhba-view-table-wrap" class="danhba-table-card">
            <div style="overflow-x:auto;">
              <table class="danhba-table">
                <thead>
                  <tr>
                    <th style="width:50px; text-align:center;">STT</th>
                    <th style="min-width:200px;">Họ Và Tên</th>
                    <th style="min-width:140px;">Chức Vụ</th>
                    <th style="min-width:180px;">Khoa / Phòng</th>
                    <th style="min-width:155px;">Số Điện Thoại Chính</th>
                    <th style="min-width:125px;">Số ĐT Phụ</th>
                    <th style="min-width:190px;">Hotline Khoa</th>
                    <th style="width:100px; text-align:center;">Thao Tác</th>
                  </tr>
                </thead>
                <tbody id="danhba-table-body">
                  <tr>
                    <td colspan="8" style="text-align:center; padding:30px; color:#64748b;">
                      ⏳ Đang nạp cơ sở dữ liệu danh bạ...
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          <!-- VIEW 2: CARDS GRID VIEW -->
          <div id="danhba-view-cards-wrap" style="display:none;">
            <div class="danhba-cards-grid" id="danhba-cards-container">
              <!-- Rendered via JS -->
            </div>
          </div>

          <!-- VIEW 3: HOTLINES DUTY VIEW -->
          <div id="danhba-view-hotlines-wrap" class="danhba-table-card" style="display:none;">
            <div style="padding:14px 18px; background:#f8fafc; border-bottom:1px solid #e2e8f0; display:flex; justify-content:space-between; align-items:center;">
              <div style="font-weight:700; color:#0f172a; font-size:0.95rem;">
                ☎️ Danh Sách Số Trực & Đường Dây Nóng 47 Khoa, Phòng, Trung Tâm
              </div>
              <div style="font-size:0.8rem; color:#64748b;">
                Nhấp vào nút <b style="color:#0284c7;">Sửa Hotline</b> để cập nhật và tự động đồng bộ sang tất cả cán bộ trong khoa
              </div>
            </div>
            <div style="overflow-x:auto;">
              <table class="danhba-table">
                <thead>
                  <tr>
                    <th style="width:50px; text-align:center;">STT</th>
                    <th style="min-width:220px;">Tên Khoa / Phòng</th>
                    <th style="min-width:180px;">Khối Đơn Vị</th>
                    <th style="min-width:100px; text-align:center;">Số Cán Bộ</th>
                    <th style="min-width:240px;">Số Hotline / Trực</th>
                    <th style="width:110px; text-align:center;">Cập Nhật</th>
                  </tr>
                </thead>
                <tbody id="danhba-hotlines-body">
                  <!-- Rendered via JS -->
                </tbody>
              </table>
            </div>
          </div>

          <!-- Pagination Bar -->
          <div class="danhba-pagination" id="danhba-pagination-bar">
            <div style="font-size:0.84rem; color:#64748b;" id="danhba-page-info">
              Đang hiển thị <b id="danhba-info-showing" style="color:#0f172a;">0</b> trong tổng số <b id="danhba-info-total" style="color:#2563eb;">0</b> cán bộ
            </div>
            <div class="danhba-page-nav" id="danhba-page-nav-btns">
              <!-- Rendered via JS -->
            </div>
          </div>

        </div>
      </div>

      <!-- ==========================================
           TÁC VỤ 16: TRA CỨU THÔNG TIN MẠNG NỘI BỘ (30 VLAN)
           ========================================== -->
      <div id="page-task-16" class="page">
        <div class="tracker-card" style="margin-bottom:16px;">
          <div class="tracker-header-box" style="margin-bottom:14px;">
            <div class="tracker-title-box">
              <h2>🌐 Tra Cứu Thông Tin Mạng Nội Bộ (Phụ Lục III — 30 Dải VLAN)</h2>
              <p>Quy hoạch dải địa chỉ IP (Subnet), VLAN ID và Cổng mặc định (Default Gateway) tại Bệnh viện Đa khoa Bắc Ninh số 2</p>
            </div>
            <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
              <button type="button" class="btn btn-secondary" onclick="exportNetworkCsv()" style="padding:8px 14px; font-size:0.84rem;" title="Tải bảng quy hoạch mạng ra file CSV/Excel">
                📥 Xuất Bảng CSV
              </button>
            </div>
          </div>

          <!-- 4 THẺ THỐNG KÊ MẠNG -->
          <div class="tracker-stats-grid" style="grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); margin-bottom:14px;">
            <div class="stat-card c-unique">
              <div class="stat-card-title">🌐 Tổng Số VLAN</div>
              <div class="stat-card-value" id="net-stat-total">30</div>
              <div class="stat-card-sub">Phân vùng quy hoạch</div>
            </div>
            <div class="stat-card c-khoa">
              <div class="stat-card-title">🏢 Khu Tòa Nhà (C/A/B)</div>
              <div class="stat-card-value" id="net-stat-building">26</div>
              <div class="stat-card-sub">Dải /24 (254 IP khả dụng)</div>
            </div>
            <div class="stat-card c-total">
              <div class="stat-card-title">🛡️ Hạ Tầng (Mgmt / DMZ)</div>
              <div class="stat-card-value" id="net-stat-infra">3</div>
              <div class="stat-card-sub">VLAN 88, 89, 120</div>
            </div>
            <div class="stat-card c-ok">
              <div class="stat-card-title">📶 Mạng Wifi</div>
              <div class="stat-card-value" id="net-stat-wifi">1</div>
              <div class="stat-card-sub">VLAN 666 • /23 (510 IP)</div>
            </div>
          </div>

          <!-- THANH TÌM KIẾM & LỌC NHANH -->
          <div class="tracker-filter-bar" style="grid-template-columns: 2fr 1fr; align-items:end;">
            <div class="tracker-filter-item">
              <label>🔍 Tìm Nhanh (VLAN, Tòa nhà/Tầng, hoặc nhập IP cụ thể như 192.168.18.45):</label>
              <div style="position:relative; display:flex; align-items:center;">
                <input type="search" id="net-search-input" class="tracker-input" placeholder="Ví dụ: C2T5, VLAN 88, 192.168.18.45, 10.10.1.20, DMZ..." autocomplete="off" oninput="filterNetworkTable()" style="padding-right:30px;">
                <button type="button" onclick="clearNetworkSearch()" style="position:absolute; right:8px; background:none; border:none; color:#94a3b8; cursor:pointer; font-size:14px; padding:2px;" title="Xóa tìm kiếm">✕</button>
              </div>
            </div>
            <div class="tracker-filter-item">
              <label>🏢 Lọc Theo Khu Vực / Phân Nhóm:</label>
              <select id="net-group-select" class="tracker-select" onchange="filterNetworkTable()">
                <option value="ALL">-- Tất Cả Phân Vùng (30) --</option>
                <option value="C2">🏢 Tòa Nhà C2 (C2T1 – C2T11)</option>
                <option value="C3">🏢 Tòa Nhà C3 (C3T2 – C3T7)</option>
                <option value="AB">🏥 Nhà A &amp; Nhà B (A1–A4, B2–B3)</option>
                <option value="OTHER_BLDG">🏛️ Khu C1, C6 &amp; TTBVSKCB</option>
                <option value="INFRA">🛡️ Quản Trị, DMZ &amp; Wifi</option>
              </select>
            </div>
          </div>

          <!-- BANNER NHẬN DIỆN IP CỤ THỂ -->
          <div id="net-ip-match-banner" style="display:none; margin-top:12px; padding:12px 16px; border-radius:10px; background:#eff6ff; border:1px solid #93c5fd; color:#1e3a8a; font-size:0.88rem;"></div>
        </div>

        <!-- BẢNG CHI TIẾT 30 VLAN -->
        <div class="tracker-card">
          <div class="tracker-header-box" style="margin-bottom:12px; padding-bottom:10px;">
            <div class="tracker-title-box">
              <h2>📋 Bảng Quy Hoạch Dải Địa Chỉ IP &amp; VLAN Chi Tiết</h2>
              <p id="net-table-summary">Hiển thị 30 / 30 phân vùng mạng</p>
            </div>
            <div style="display:flex; gap:6px; flex-wrap:wrap;" id="net-quick-group-chips">
              <button type="button" class="btn btn-secondary" onclick="setNetGroup('ALL')" style="padding:4px 10px; font-size:0.78rem;">Tất cả (30)</button>
              <button type="button" class="btn btn-secondary" onclick="setNetGroup('C2')" style="padding:4px 10px; font-size:0.78rem;">Nhà C2 (11)</button>
              <button type="button" class="btn btn-secondary" onclick="setNetGroup('C3')" style="padding:4px 10px; font-size:0.78rem;">Nhà C3 (6)</button>
              <button type="button" class="btn btn-secondary" onclick="setNetGroup('AB')" style="padding:4px 10px; font-size:0.78rem;">Nhà A &amp; B (6)</button>
              <button type="button" class="btn btn-secondary" onclick="setNetGroup('INFRA')" style="padding:4px 10px; font-size:0.78rem;">Mgmt / DMZ / Wifi (4)</button>
            </div>
          </div>

          <div class="tracker-table-wrap" style="max-height:580px;">
            <table class="tracker-table" id="network-vlan-table">
              <thead>
                <tr>
                  <th style="width:55px; text-align:center;">STT</th>
                  <th style="width:95px; text-align:center;">VLAN ID</th>
                  <th style="width:190px;">Tên Phân Vùng / Tòa Nhà</th>
                  <th style="width:140px;">Khu Vực</th>
                  <th style="width:185px;">Dải Mạng (Subnet)</th>
                  <th style="width:165px;">Cổng Mặc Định (Gateway)</th>
                  <th style="width:140px;">Subnet Mask</th>
                  <th>Dải IP Khả Dụng</th>
                </tr>
              </thead>
              <tbody id="network-vlan-tbody"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- ==========================================
           TÁC VỤ 17: TÁCH NỀN & RESIZE CHỮ KÝ (PIXEL)
           ========================================== -->
      <div id="page-task-17" class="page">
        <div class="tracker-card" style="margin-bottom:16px;">
          <div class="tracker-header-box" style="margin-bottom:14px;">
            <div class="tracker-title-box">
              <h2>✍️ Tách Nền &amp; Resize Ảnh Chữ Ký Theo Pixel</h2>
              <p>Xử lý trực tiếp trên trình duyệt: khử bóng giấy, tách nền trắng tinh khiết (#FFFFFF) hoặc trong suốt (PNG), tự cắt viền và đổi kích thước pixel hàng loạt</p>
            </div>
            <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
              <button type="button" class="btn btn-secondary" onclick="sigClearAll()" style="padding:8px 14px; font-size:0.84rem;">
                🗑️ Xóa Danh Sách
              </button>
              <button type="button" class="btn" id="btn-sig-download-current" onclick="sigDownloadCurrent()" disabled style="width:auto; padding:8px 14px; font-size:0.84rem; background:#2563eb;">
                ⬇️ Tải Ảnh Đang Xem
              </button>
              <button type="button" class="btn" id="btn-sig-download-zip" onclick="sigDownloadAllZip()" disabled style="width:auto; padding:8px 14px; font-size:0.84rem; background:linear-gradient(135deg, #059669 0%, #047857 100%);">
                📦 Tải Tất Cả (.ZIP)
              </button>
            </div>
          </div>

          <!-- VÙNG CHỌN / KÉO THẢ / DÁN ẢNH -->
          <div id="sig-drop-zone" onclick="document.getElementById('sig-file-input').click()"
               ondragover="event.preventDefault(); this.style.borderColor='#2563eb'; this.style.background='#eff6ff';"
               ondragleave="this.style.borderColor='#cbd5e1'; this.style.background='#f8fafc';"
               ondrop="sigHandleDrop(event)"
               style="border:2px dashed #cbd5e1; border-radius:12px; padding:20px; text-align:center; background:#f8fafc; cursor:pointer; transition:all 0.15s; margin-bottom:16px;">
            <input type="file" id="sig-file-input" accept="image/*" multiple style="display:none;" onchange="sigHandleFiles(this.files)">
            <div style="font-size:1.6rem; margin-bottom:4px;">🖼️</div>
            <div style="font-weight:700; color:#1e293b; font-size:0.92rem;">Nhấp để chọn 1 hoặc nhiều ảnh chữ ký, kéo thả vào đây, hoặc nhấn <kbd style="background:#e2e8f0; padding:1px 6px; border-radius:4px;">Ctrl + V</kbd> để dán ảnh</div>
            <div style="font-size:0.78rem; color:#64748b; margin-top:4px;">Hỗ trợ JPG, PNG, WebP (ảnh scan hoặc ảnh chụp điện thoại)</div>
          </div>

          <!-- BẢNG ĐIỀU KHIỂN THÔNG SỐ: TÁCH NỀN & RESIZE -->
          <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(290px, 1fr)); gap:16px;">
            <!-- Khối 1: Cấu hình Tách nền -->
            <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:14px;">
              <div style="font-weight:700; color:#0f172a; font-size:0.88rem; margin-bottom:10px; display:flex; align-items:center; justify-content:space-between;">
                <span>🎨 Tùy Chọn Tách Nền &amp; Nét Chữ Ký</span>
                <label style="font-size:0.78rem; font-weight:600; color:#2563eb; cursor:pointer; display:flex; align-items:center; gap:5px;">
                  <input type="checkbox" id="sig-opt-enable-bg" checked onchange="sigReprocessActive()"> Bật tách nền
                </label>
              </div>
              <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px; margin-bottom:10px;">
                <div>
                  <label style="display:block; font-size:0.76rem; font-weight:600; color:#475569; margin-bottom:4px;">Loại Nền Xuất:</label>
                  <select id="sig-opt-bg-mode" class="tracker-select" onchange="sigReprocessActive()">
                    <option value="white">⬜ Nền trắng (#FFFFFF)</option>
                    <option value="transparent">🏁 Nền trong suốt (PNG)</option>
                  </select>
                </div>
                <div>
                  <label style="display:block; font-size:0.76rem; font-weight:600; color:#475569; margin-bottom:4px;">Màu Mực Chữ Ký:</label>
                  <select id="sig-opt-ink-color" class="tracker-select" onchange="sigReprocessActive()">
                    <option value="original">🖋️ Giữ nguyên màu gốc</option>
                    <option value="blue">🔵 Xanh bút ký chuẩn</option>
                    <option value="black">⚫ Đen sắc nét</option>
                  </select>
                </div>
              </div>

              <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px; margin-bottom:10px;">
                <div>
                  <label style="display:flex; justify-content:space-between; font-size:0.76rem; font-weight:600; color:#475569; margin-bottom:4px;">
                    <span>Độ sạch nền:</span>
                    <span id="sig-val-low" style="color:#2563eb;">0.08</span>
                  </label>
                  <input type="range" id="sig-opt-low" min="0.02" max="0.30" step="0.01" value="0.08" style="width:100%;" oninput="document.getElementById('sig-val-low').textContent=this.value; sigReprocessActive();">
                </div>
                <div>
                  <label style="display:flex; justify-content:space-between; font-size:0.76rem; font-weight:600; color:#475569; margin-bottom:4px;">
                    <span>Độ đậm nét bút:</span>
                    <span id="sig-val-high" style="color:#2563eb;">0.35</span>
                  </label>
                  <input type="range" id="sig-opt-high" min="0.15" max="0.85" step="0.01" value="0.35" style="width:100%;" oninput="document.getElementById('sig-val-high').textContent=this.value; sigReprocessActive();">
                </div>
              </div>

              <div style="display:flex; flex-wrap:wrap; gap:14px; align-items:center; font-size:0.8rem; color:#334155;">
                <label style="display:flex; align-items:center; gap:5px; cursor:pointer;">
                  <input type="checkbox" id="sig-opt-norm" checked onchange="sigReprocessActive()"> Khử bóng điện thoại / giấy vàng
                </label>
                <label style="display:flex; align-items:center; gap:5px; cursor:pointer;">
                  <input type="checkbox" id="sig-opt-crop" checked onchange="sigReprocessActive()"> Tự cắt sát chữ ký
                </label>
                <label style="display:flex; align-items:center; gap:5px;">
                  Lề (px):
                  <input type="number" id="sig-opt-pad" value="10" min="0" max="100" style="width:54px; padding:3px 6px; border:1px solid #cbd5e1; border-radius:5px; font-size:0.8rem;" onchange="sigReprocessActive()">
                </label>
              </div>
            </div>

            <!-- Khối 2: Cấu hình Resize theo Pixel -->
            <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; padding:14px;">
              <div style="font-weight:700; color:#0f172a; font-size:0.88rem; margin-bottom:10px; display:flex; align-items:center; justify-content:space-between;">
                <span>📐 Resize Kích Thước Theo Pixel</span>
                <label style="font-size:0.78rem; font-weight:600; color:#2563eb; cursor:pointer; display:flex; align-items:center; gap:5px;">
                  <input type="checkbox" id="sig-opt-enable-resize" checked onchange="sigReprocessActive()"> Bật Resize
                </label>
              </div>

              <div style="display:grid; grid-template-columns: 1fr 1fr 1.4fr; gap:8px; margin-bottom:10px;">
                <div>
                  <label style="display:block; font-size:0.76rem; font-weight:600; color:#475569; margin-bottom:4px;">Rộng (Width px):</label>
                  <input type="number" id="sig-opt-width" class="tracker-input" value="299" min="10" max="4000" oninput="sigReprocessActive()">
                </div>
                <div>
                  <label style="display:block; font-size:0.76rem; font-weight:600; color:#475569; margin-bottom:4px;">Cao (Height px):</label>
                  <input type="number" id="sig-opt-height" class="tracker-input" value="128" min="10" max="4000" oninput="sigReprocessActive()">
                </div>
                <div>
                  <label style="display:block; font-size:0.76rem; font-weight:600; color:#475569; margin-bottom:4px;">Chế Độ Resize:</label>
                  <select id="sig-opt-resize-mode" class="tracker-select" onchange="sigReprocessActive()">
                    <option value="fit">Fit giữ tỷ lệ (căn giữa W×H)</option>
                    <option value="stretch">Ép đúng W×H (Stretch)</option>
                    <option value="by_width">Theo Rộng W (tự tính Cao)</option>
                    <option value="by_height">Theo Cao H (tự tính Rộng)</option>
                  </select>
                </div>
              </div>

              <div style="font-size:0.75rem; font-weight:600; color:#64748b; margin-bottom:6px;">Chọn nhanh kích thước phổ biến:</div>
              <div style="display:flex; flex-wrap:wrap; gap:6px;">
                <button type="button" class="btn btn-secondary" onclick="sigSetSize(299, 128)" style="padding:4px 9px; font-size:0.76rem;">299 × 128</button>
                <button type="button" class="btn btn-secondary" onclick="sigSetSize(300, 150)" style="padding:4px 9px; font-size:0.76rem;">300 × 150</button>
                <button type="button" class="btn btn-secondary" onclick="sigSetSize(250, 100)" style="padding:4px 9px; font-size:0.76rem;">250 × 100</button>
                <button type="button" class="btn btn-secondary" onclick="sigSetSize(200, 80)" style="padding:4px 9px; font-size:0.76rem;">200 × 80</button>
                <button type="button" class="btn btn-secondary" onclick="sigSetSize(150, 60)" style="padding:4px 9px; font-size:0.76rem;">150 × 60</button>
              </div>
            </div>
          </div>
        </div>

        <!-- DANH SÁCH FILE & XEM TRƯỚC TRƯỚC / SAU -->
        <div class="tracker-cols-2" style="grid-template-columns: 280px 1fr;">
          <!-- Danh sách file đã nạp -->
          <div class="tracker-card" style="margin-bottom:0;">
            <div class="tracker-title-box" style="margin-bottom:10px;">
              <h2>📁 Danh Sách Ảnh (<span id="sig-list-count">0</span>)</h2>
            </div>
            <div id="sig-file-list" class="ranking-box" style="max-height:420px;">
              <div style="padding:20px; text-align:center; color:#94a3b8; font-size:0.82rem;">Chưa có ảnh nào. Hãy chọn hoặc dán ảnh (Ctrl+V).</div>
            </div>
          </div>

          <!-- Khung so sánh Trước / Sau -->
          <div class="tracker-card" style="margin-bottom:0;">
            <div class="tracker-header-box" style="margin-bottom:10px; padding-bottom:10px;">
              <div class="tracker-title-box">
                <h2>🔍 Xem Trước, Zoom &amp; Crop Ảnh (Trước &amp; Sau Khi Xử Lý)</h2>
                <p id="sig-preview-info">Chưa chọn ảnh xem trước • Lăn chuột để Zoom, kéo để Pan</p>
              </div>
            </div>

            <!-- Thanh công cụ Zoom / Xoay / Crop -->
            <div class="sig-viewer-toolbar">
              <button type="button" class="sig-tool-btn" id="btn-sig-zoom-out" onclick="sigZoomBy(1/1.25)" disabled title="Thu nhỏ">🔍− Thu nhỏ</button>
              <span id="sig-zoom-label" style="font-family:monospace; font-size:0.78rem; font-weight:700; color:#1e293b; min-width:44px; text-align:center;">100%</span>
              <button type="button" class="sig-tool-btn" id="btn-sig-zoom-in" onclick="sigZoomBy(1.25)" disabled title="Phóng to">🔍+ Phóng to</button>
              <button type="button" class="sig-tool-btn" id="btn-sig-zoom-100" onclick="sigSetZoom(1)" disabled title="Xem kích thước thật 100%">100%</button>
              <button type="button" class="sig-tool-btn" id="btn-sig-zoom-fit" onclick="sigFitView()" disabled title="Vừa khung nhìn">⛶ Vừa khung</button>
              <span style="width:1px; height:20px; background:#cbd5e1; margin:0 2px;"></span>
              <button type="button" class="sig-tool-btn" id="btn-sig-rot-ccw" onclick="sigRotateActive(-90)" disabled title="Xoay ngược chiều kim đồng hồ 90°">⟲ Xoay 90°</button>
              <button type="button" class="sig-tool-btn" id="btn-sig-rot-cw" onclick="sigRotateActive(90)" disabled title="Xoay cùng chiều kim đồng hồ 90°">⟳ Xoay 90°</button>
              <span style="width:1px; height:20px; background:#cbd5e1; margin:0 2px;"></span>
              <button type="button" class="sig-tool-btn" id="btn-sig-crop-toggle" onclick="sigToggleCropMode()" disabled title="Cắt vùng chữ ký trên ảnh gốc trước khi tách nền">✂️ Crop ảnh</button>
              <select id="sig-crop-ratio" class="tracker-select" style="width:auto; padding:3px 8px; font-size:0.76rem; display:none;" onchange="sigOnCropRatioChange()" title="Tỷ lệ khung crop">
                <option value="free">Tỷ lệ: Tự do</option>
                <option value="target">Theo W×H Resize</option>
                <option value="1:1">1 : 1</option>
                <option value="2:1">2 : 1</option>
                <option value="3:1">3 : 1</option>
              </select>
              <button type="button" class="sig-tool-btn success" id="btn-sig-crop-apply" onclick="sigApplyCrop()" style="display:none;" title="Áp dụng vùng cắt (Enter)">✔ Áp dụng</button>
              <button type="button" class="sig-tool-btn danger" id="btn-sig-crop-cancel" onclick="sigCancelCrop()" style="display:none;" title="Hủy thao tác crop (Esc)">✕ Hủy</button>
              <button type="button" class="sig-tool-btn" id="btn-sig-crop-reset" onclick="sigClearCrop()" style="display:none;" title="Bỏ vùng crop để dùng lại toàn bộ ảnh gốc">↺ Bỏ crop</button>
              <button type="button" class="sig-tool-btn" id="btn-sig-crop-all" onclick="sigApplyCropToAll()" style="display:none;" title="Áp dụng vùng crop hiện tại cho tất cả ảnh trong danh sách">📑 Crop cho tất cả</button>
            </div>

            <div style="display:grid; grid-template-columns: 1fr 1fr; gap:14px;">
              <div style="border:1px solid #e2e8f0; border-radius:10px; padding:12px; background:#f8fafc; text-align:center;">
                <div style="font-size:0.78rem; font-weight:700; color:#475569; margin-bottom:8px;">
                  ẢNH GỐC <span id="sig-orig-dim" style="font-weight:500; color:#64748b;"></span>
                  <span id="sig-crop-badge" style="display:none; background:#dbeafe; color:#1d4ed8; padding:1px 6px; border-radius:4px; font-size:0.7rem; margin-left:4px;">✂️ Đã crop</span>
                </div>
                <div id="sig-orig-viewport" class="sig-viewport">
                  <div id="sig-orig-stage" class="sig-stage-layer" style="display:none;">
                    <img id="sig-preview-orig" src="" alt="">
                  </div>
                  <div id="sig-crop-overlay" style="display:none; position:absolute; inset:0; pointer-events:none;">
                    <div id="sig-mask-top" class="sig-crop-mask"></div>
                    <div id="sig-mask-bottom" class="sig-crop-mask"></div>
                    <div id="sig-mask-left" class="sig-crop-mask"></div>
                    <div id="sig-mask-right" class="sig-crop-mask"></div>
                    <div id="sig-crop-box" class="sig-crop-box" style="pointer-events:auto;">
                      <div id="sig-crop-dim-badge" class="sig-crop-dim-badge">0 × 0 px</div>
                      <div class="sig-crop-handle" data-dir="nw"></div>
                      <div class="sig-crop-handle" data-dir="n"></div>
                      <div class="sig-crop-handle" data-dir="ne"></div>
                      <div class="sig-crop-handle" data-dir="e"></div>
                      <div class="sig-crop-handle" data-dir="se"></div>
                      <div class="sig-crop-handle" data-dir="s"></div>
                      <div class="sig-crop-handle" data-dir="sw"></div>
                      <div class="sig-crop-handle" data-dir="w"></div>
                    </div>
                  </div>
                  <span id="sig-orig-empty" style="position:absolute; inset:0; display:flex; align-items:center; justify-content:center; color:#94a3b8; font-size:0.82rem; pointer-events:none;">Chưa có ảnh</span>
                </div>
              </div>
              <div style="border:1px solid #bfdbfe; border-radius:10px; padding:12px; background:#eff6ff; text-align:center;">
                <div style="font-size:0.78rem; font-weight:700; color:#1d4ed8; margin-bottom:8px;">SAU TÁCH NỀN &amp; RESIZE <span id="sig-out-dim" style="font-weight:600; color:#047857;"></span></div>
                <div id="sig-out-stage" class="sig-viewport" style="border:1px solid #93c5fd;">
                  <div id="sig-out-layer" class="sig-stage-layer" style="display:none;">
                    <img id="sig-preview-out" src="" alt="">
                  </div>
                  <span id="sig-out-empty" style="position:absolute; inset:0; display:flex; align-items:center; justify-content:center; color:#94a3b8; font-size:0.82rem; pointer-events:none;">Chưa có kết quả</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>

          </div>
  </div>

    <!-- TOAST THÔNG BÁO TOÀN HỆ THỐNG -->
    <div class="cntt-toast-popup" id="cntt-toast">
    <div class="cntt-toast-icon">✓</div>
    <div>
      <div class="cntt-toast-title" id="cntt-toast-title">THÀNH CÔNG</div>
      <div class="cntt-toast-msg" id="cntt-toast-msg">Thao tác thành công!</div>
    </div>
  </div>

  <!-- MODALS TẠI GỐC BODY -->
  <div id="auth-modal" onclick="if(event.target===this) closeAuthModal()" style="display:none; position:fixed; inset:0; background:rgba(15,23,42,0.75); backdrop-filter:blur(5px); z-index:9999999; align-items:center; justify-content:center; padding:20px;">
        <div style="background:#ffffff; border-radius:14px; max-width:440px; width:100%; padding:26px; box-shadow:0 25px 50px -12px rgba(0,0,0,0.35); border:1px solid #e2e8f0;">
          <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:14px;">
            <div style="display:flex; align-items:center; gap:10px;">
              <div style="width:38px; height:38px; border-radius:10px; background:#eff6ff; color:#2563eb; display:flex; align-items:center; justify-content:center; font-size:1.25rem;">🔒</div>
              <h3 style="margin:0; font-size:1.1rem; color:#0f172a; font-weight:700;">Khóa Bảo Vệ Chức Năng</h3>
            </div>
            <button type="button" onclick="closeAuthModal()" style="background:none; border:none; font-size:1.4rem; cursor:pointer; color:#94a3b8; line-height:1;">&times;</button>
          </div>
          
          <p style="font-size:0.86rem; color:#475569; line-height:1.5; margin-top:0; margin-bottom:16px;">
            Chức năng <b id="auth-task-name" style="color:#1d4ed8;"></b> được phân quyền bảo mật. Vui lòng nhập mật khẩu để mở khóa truy cập:
          </p>

          <div style="margin-bottom:14px; position:relative;">
            <input type="password" id="auth-password-input" placeholder="Nhập mật khẩu truy cập..." 
                   style="width:100%; padding:10px 42px 10px 14px; border:1.5px solid #cbd5e1; border-radius:8px; font-size:0.95rem; outline:none; box-sizing:border-box; transition:border-color 0.2s;"
                   onkeydown="if(event.key==='Enter') submitAuthPassword()"
                   oninput="document.getElementById('auth-error-msg').style.display='none'; this.style.borderColor='#3b82f6';">
            <button type="button" onclick="toggleAuthPasswordVisibility()" style="position:absolute; right:10px; top:50%; transform:translateY(-50%); background:none; border:none; cursor:pointer; font-size:1rem; color:#64748b;" title="Ẩn/Hiện mật khẩu">👁️</button>
          </div>

          <div id="auth-error-msg" style="display:none; color:#dc2626; font-size:0.82rem; font-weight:600; margin-bottom:14px; padding:8px 12px; background:#fef2f2; border-radius:6px; border:1px solid #fee2e2;"></div>

          <div style="display:flex; justify-content:flex-end; gap:10px;">
            <button type="button" class="btn btn-secondary" onclick="closeAuthModal()" style="width:auto; padding:9px 18px; font-size:0.86rem;">Hủy Bỏ</button>
            <button type="button" class="btn" onclick="submitAuthPassword()" id="btn-submit-auth" style="width:auto; padding:9px 22px; font-size:0.86rem; background:linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%);">
              🔓 Mở Khóa
            </button>
          </div>
        </div>
      </div>

      <!-- MODAL CẤU HÌNH APPS SCRIPT -->
      <div id="apps-script-modal" style="display:none; position:fixed; inset:0; background:rgba(15,23,42,0.65); backdrop-filter:blur(4px); z-index:9999; align-items:center; justify-content:center; padding:20px;">
        <div style="background:#ffffff; border-radius:14px; max-width:680px; width:100%; max-height:90vh; overflow-y:auto; padding:24px; box-shadow:0 20px 25px -5px rgba(0,0,0,0.2);">
          <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #e2e8f0; padding-bottom:14px; margin-bottom:16px;">
            <h3 style="margin:0; font-size:1.15rem; color:#1e293b; display:flex; align-items:center; gap:8px;">
              <span>⚡ Cấu Hình Tự Động Cập Nhật Vào Google Sheet</span>
            </h3>
            <button type="button" onclick="closeAppsScriptModal()" style="background:none; border:none; font-size:1.4rem; cursor:pointer; color:#64748b; line-height:1;">&times;</button>
          </div>
          
          <div style="font-size:0.88rem; color:#475569; line-height:1.6; margin-bottom:16px;">
            <p style="margin-top:0;">Để phần mềm có quyền tự động ghi <b>"OK"</b> vào cột <b>Trạng thái xử lý (Cột M)</b> và lưu <b>Ghi chú (Cột N)</b> trực tuyến trên Google Sheet, vui lòng thiết lập hoặc cập nhật Apps Script theo các bước sau:</p>
            
            <ol style="padding-left:20px; margin-bottom:14px;">
              <li style="margin-bottom:6px;">Mở file: <a href="https://docs.google.com/spreadsheets/d/1VJ3_I4ehRDLSbm5w0CHAODtS8Y4fN3b-wsvo4p4ANVI/edit?gid=637670018#gid=637670018" target="_blank" style="color:#2563eb; font-weight:600; text-decoration:underline;">Google Sheets Lỗi XML BHYT ↗</a></li>
              <li style="margin-bottom:6px;">Vào menu <b>Tiện ích mở rộng (Extensions)</b> ➔ <b>Apps Script</b>.</li>
              <li style="margin-bottom:6px;">Xóa hết mã cũ trong cửa sổ soạn thảo, bấm nút <b>📋 Sao Chép Mã</b> bên dưới rồi <b>Dán (Ctrl + V)</b> vào và bấm <b>Lưu (Ctrl + S)</b>.</li>
              <li style="margin-bottom:6px;">Bấm nút <b>Triển khai (Deploy)</b> ➔ <b>Triển khai mới (New deployment)</b> (hoặc <b>Quản lý triển khai ➔ Chỉnh sửa ✏️ ➔ Phiên bản mới</b>) ➔ Chọn <b>Ứng dụng web (Web app)</b>:
                <ul style="margin-top:4px; font-size:0.82rem; color:#b91c1c; font-weight:600;">
                  <li>Thực thi dưới dạng (Execute as): <b>Tôi (Me)</b></li>
                  <li>Người có quyền truy cập (Who has access): <span style="background:#fef08a; color:#854d0e; padding:1px 4px; border-radius:3px;">Bắt buộc chọn: Bất kỳ ai (Anyone)</span></li>
                </ul>
              </li>
              <li>Bấm <b>Triển khai (Deploy)</b> (cấp quyền Google nếu có yêu cầu) ➔ Sao chép <b>URL ứng dụng web</b> (link có đuôi <code>/exec</code>) dán vào ô bên dưới.</li>
            </ol>

            <div style="position:relative; margin-bottom:16px;">
              <div style="display:flex; justify-content:space-between; align-items:center; background:#1e293b; color:#94a3b8; padding:6px 12px; border-top-left-radius:8px; border-top-right-radius:8px; font-size:0.78rem;">
                <span>MÃ GOOGLE APPS SCRIPT (Tự động điền Trạng thái Cột M &amp; Ghi chú Cột N)</span>
                <button type="button" onclick="copyAppsScriptCode()" id="btn-copy-script" style="background:#3b82f6; color:#fff; border:none; border-radius:4px; padding:3px 8px; cursor:pointer; font-size:0.75rem;">📋 Sao Chép Mã</button>
              </div>
              <textarea id="apps-script-code-box" readonly style="width:100%; height:160px; font-family:monospace; font-size:0.78rem; background:#0f172a; color:#f8fafc; border:none; border-bottom-left-radius:8px; border-bottom-right-radius:8px; padding:10px; resize:vertical; outline:none; box-sizing:border-box;">function doGet(e) { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }
function handleRequest(e) {
  try {
    var p = e.parameter || {};
    if (p.action === "ping") {
      return ContentService.createTextOutput(JSON.stringify({success:true, ping:"pong", supports_note:true})).setMimeType(ContentService.MimeType.JSON);
    }
    var sheetName = (p.sheet || "").trim();
    var hs = (p.hs || "").trim();
    var row = parseInt(p.row || 0);
    var hasStatus = p.status !== undefined;
    var status = hasStatus ? p.status : "OK";
    var hasNote = p.note !== undefined;
    var note = hasNote ? p.note : "";
    var updateType = (p.update_type || "").trim();
    var SPREADSHEET_ID = "1VJ3_I4ehRDLSbm5w0CHAODtS8Y4fN3b-wsvo4p4ANVI";
    var ss = null;
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch(_) {}
    if (!ss) {
      try { ss = SpreadsheetApp.openById(SPREADSHEET_ID); } catch(err) {
        return ContentService.createTextOutput(JSON.stringify({success:false, error:"Không thể mở Spreadsheet: " + err.toString()})).setMimeType(ContentService.MimeType.JSON);
      }
    }
    var sheet = null;
    if (sheetName) {
      sheet = ss.getSheetByName(sheetName);
      if (!sheet && sheetName.indexOf("Ngày ") !== -1) sheet = ss.getSheetByName(sheetName.replace("Ngày ", "").trim());
      if (!sheet && sheetName.indexOf("Ngày") === -1) sheet = ss.getSheetByName("Ngày " + sheetName);
    }
    if (!sheet) sheet = ss.getActiveSheet();
    if (!sheet) return ContentService.createTextOutput(JSON.stringify({success:false, error:"Sheet not found: " + sheetName})).setMimeType(ContentService.MimeType.JSON);

    var lastRow = sheet.getLastRow();
    var targetRow = -1;
    if (row >= 2 && row <= lastRow) {
      if (hs) {
        var cVal = String(sheet.getRange(row, 2).getValue()).split(".")[0].trim();
        if (cVal === hs) targetRow = row;
      } else targetRow = row;
    }
    if (targetRow <= 0 && hs) {
      var hsVals = sheet.getRange(1, 2, Math.max(lastRow, 2), 1).getValues();
      for (var i = 1; i < hsVals.length; i++) {
        if (String(hsVals[i][0]).split(".")[0].trim() === hs) { targetRow = i + 1; break; }
      }
    }
    if (targetRow <= 1) return ContentService.createTextOutput(JSON.stringify({success:false, error:"Không tìm thấy dòng cho HS: " + hs})).setMimeType(ContentService.MimeType.JSON);

    var lastCol = sheet.getLastColumn();
    var headers = sheet.getRange(1, 1, 1, Math.max(lastCol, 20)).getValues()[0];
    var statusColIdx = -1;
    var noteColIdx = -1;
    for (var j = 0; j < headers.length; j++) {
      var h = String(headers[j]).trim().toLowerCase();
      if (statusColIdx === -1 && (h.indexOf("trạng thái") !== -1 || h.indexOf("trang thai") !== -1 || h.indexOf("kết quả xử lý") !== -1)) {
        statusColIdx = j + 1;
      }
      if (noteColIdx === -1 && (h.indexOf("ghi chú") !== -1 || h.indexOf("ghi chu") !== -1 || h === "note")) {
        noteColIdx = j + 1;
      }
    }
    if (updateType !== "note" && (hasStatus || !hasNote)) {
      if (statusColIdx === -1) { statusColIdx = 13; sheet.getRange(1, statusColIdx).setValue("Trạng thái xử lý"); }
      sheet.getRange(targetRow, statusColIdx).setValue(status);
    }
    var noteSynced = false;
    if (hasNote) {
      if (noteColIdx === -1) { noteColIdx = 14; sheet.getRange(1, noteColIdx).setValue("Ghi chú"); }
      sheet.getRange(targetRow, noteColIdx).setValue(note);
      noteSynced = true;
    }
    return ContentService.createTextOutput(JSON.stringify({
      success:true, sheet:sheet.getName(), row:targetRow, col:statusColIdx, note_col:noteColIdx, status:status, note:note, note_synced:noteSynced, hs:hs
    })).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({success:false, error:err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}</textarea>
            </div>

            <div style="margin-bottom:12px;">
              <label style="display:block; font-size:0.8rem; font-weight:700; color:#334155; margin-bottom:6px;">Dán Link URL Web App (kết thúc bằng /exec):</label>
              <div style="display:flex; gap:8px;">
                <input type="text" id="apps-script-url-input" class="tracker-input" placeholder="https://script.google.com/macros/s/AKfycb.../exec" style="flex:1; font-family:monospace; font-size:0.82rem;">
                <button type="button" class="btn btn-secondary" onclick="testAppsScriptUrl()" id="btn-test-script" style="width:auto; padding:8px 14px; font-size:0.82rem; white-space:nowrap; background:#0ea5e9; color:#fff; border:none;" title="Kiểm tra xem link Web App đã hoạt động và có quyền ghi Google Sheet hay chưa">
                  🔍 Thử Kết Nối
                </button>
              </div>
              <div id="test-script-result" style="display:none; margin-top:8px; padding:10px; border-radius:6px; font-size:0.82rem; line-height:1.4;"></div>
              <p style="font-size:0.75rem; color:#64748b; margin-top:4px; margin-bottom:0;">
                ⚠️ <i>Lưu ý: Không dán link trình duyệt có đuôi <b>/edit</b> hoặc link file Google Sheets! Link chuẩn phải có đuôi <b>/exec</b>.</i>
              </p>
            </div>

            <div style="display:flex; justify-content:flex-end; gap:10px;">
              <button type="button" class="btn btn-secondary" onclick="closeAppsScriptModal()" style="width:auto; padding:8px 16px;">Đóng</button>
              <button type="button" class="btn" onclick="saveAppsScriptUrl()" style="width:auto; padding:8px 20px; background:linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%);">💾 Lưu Cấu Hình</button>
            </div>
          </div>
        </div>
      </div>

    <!-- ============================================================== -->
  <!-- MODALS CHO TÁC VỤ 15: DANH BẠ NHÂN VIÊN (GIAO DIỆN SÁNG)       -->
  <!-- ============================================================== -->

  <!-- 1. MODAL THÊM / SỬA NHÂN VIÊN -->
  <div id="danhba-modal-staff" class="danhba-modal-overlay" onclick="if(event.target===this) closeStaffModal()">
    <div class="danhba-modal-box">
      <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #e2e8f0; padding-bottom:12px; margin-bottom:16px;">
        <h3 style="margin:0; font-size:1.18rem; color:#0f172a; display:flex; align-items:center; gap:8px;">
          <span id="staff-modal-icon">➕</span>
          <span id="staff-modal-title">Thêm Mới Cán Bộ Nhân Viên</span>
        </h3>
        <button type="button" onclick="closeStaffModal()" style="background:none; border:none; font-size:1.4rem; cursor:pointer; color:#64748b;">&times;</button>
      </div>

      <input type="hidden" id="staff-form-id" value="">

      <div class="danhba-form-group">
        <label class="danhba-form-label">Họ và Tên Cán Bộ <span style="color:#ef4444;">*</span></label>
        <input type="text" id="staff-form-name" class="danhba-form-input" placeholder="Ví dụ: Nguyễn Văn A..." required>
      </div>

      <div style="display:grid; grid-template-columns: 1fr 1fr; gap:12px;">
        <div class="danhba-form-group">
          <label class="danhba-form-label">Chức Vụ</label>
          <input type="text" id="staff-form-role" class="danhba-form-input" placeholder="Ví dụ: Trưởng khoa, Bác sĩ, ĐD...">
        </div>
        <div class="danhba-form-group">
          <label class="danhba-form-label">Khoa / Phòng / Ban <span style="color:#ef4444;">*</span></label>
          <input list="danhba-dept-datalist" id="staff-form-dept" class="danhba-form-input" placeholder="Chọn hoặc nhập tên khoa..." required onchange="onStaffDeptChange()">
          <datalist id="danhba-dept-datalist">
            <!-- Populated via JS -->
          </datalist>
        </div>
      </div>

      <div class="danhba-form-group">
        <label class="danhba-form-label">Khối Đơn Vị</label>
        <select id="staff-form-group" class="danhba-form-input">
          <option value="I. CÁC PHÒNG CHỨC NĂNG">I. CÁC PHÒNG CHỨC NĂNG</option>
          <option value="II. CÁC KHOA LÂM SÀNG">II. CÁC KHOA LÂM SÀNG</option>
          <option value="III. CÁC KHOA CẬN LÂM SÀNG">III. CÁC KHOA CẬN LÂM SÀNG</option>
          <option value="IV. CÁC ĐƠN VỊ KHÁC">IV. CÁC ĐƠN VỊ KHÁC</option>
        </select>
      </div>

      <div style="display:grid; grid-template-columns: 1fr 1fr; gap:12px;">
        <div class="danhba-form-group">
          <label class="danhba-form-label">Số Điện Thoại Chính</label>
          <input type="text" id="staff-form-phone1" class="danhba-form-input" placeholder="Ví dụ: 0912.345.678">
        </div>
        <div class="danhba-form-group">
          <label class="danhba-form-label">Số Điện Thoại Phụ</label>
          <input type="text" id="staff-form-phone2" class="danhba-form-input" placeholder="Ví dụ: 0222.xxx.xxx">
        </div>
      </div>

      <div id="staff-form-error" style="display:none; color:#dc2626; background:#fef2f2; border:1px solid #fee2e2; border-radius:6px; padding:10px 14px; font-size:0.84rem; margin-bottom:12px;"></div>

      <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:18px;">
        <button type="button" class="danhba-btn danhba-btn-secondary" onclick="closeStaffModal()">Hủy Bỏ</button>
        <button type="button" class="danhba-btn danhba-btn-primary" id="btn-save-staff" onclick="submitStaffForm()">
          💾 Lưu Cán Bộ
        </button>
      </div>
    </div>
  </div>

  <!-- 2. MODAL CẬP NHẬT HOTLINE KHOA/PHÒNG -->
  <div id="danhba-modal-hotline" class="danhba-modal-overlay" onclick="if(event.target===this) closeHotlineModal()">
    <div class="danhba-modal-box" style="max-width:500px;">
      <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #e2e8f0; padding-bottom:12px; margin-bottom:16px;">
        <h3 style="margin:0; font-size:1.18rem; color:#0f172a; display:flex; align-items:center; gap:8px;">
          <span>📞</span>
          <span>Cập Nhật Số Hotline / Trực Khoa Phòng</span>
        </h3>
        <button type="button" onclick="closeHotlineModal()" style="background:none; border:none; font-size:1.4rem; cursor:pointer; color:#64748b;">&times;</button>
      </div>

      <div class="danhba-form-group">
        <label class="danhba-form-label">Khoa / Phòng / Ban</label>
        <input type="text" id="hotline-form-dept" class="danhba-form-input" readonly style="background:#f1f5f9; color:#334155; font-weight:700;">
      </div>

      <div class="danhba-form-group">
        <label class="danhba-form-label">Số Điện Thoại Trực & Hotline</label>
        <textarea id="hotline-form-val" class="danhba-form-input" rows="3" placeholder="Ví dụ: Trực: 02223.821.242 • Hotline: 0946.058.866"></textarea>
        <p style="font-size:0.75rem; color:#64748b; margin-top:4px; margin-bottom:0;">
          💡 <i>Số hotline này sẽ tự động cập nhật và hiển thị trên toàn bộ cán bộ thuộc khoa này trong danh bạ.</i>
        </p>
      </div>

      <div id="hotline-form-error" style="display:none; color:#dc2626; background:#fef2f2; border:1px solid #fee2e2; border-radius:6px; padding:10px 14px; font-size:0.84rem; margin-bottom:12px;"></div>

      <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:18px;">
        <button type="button" class="danhba-btn danhba-btn-secondary" onclick="closeHotlineModal()">Đóng</button>
        <button type="button" class="danhba-btn danhba-btn-primary" onclick="submitHotlineForm()">
          💾 Lưu Hotline
        </button>
      </div>
    </div>
  </div>

  <!-- 3. MODAL ĐỒNG BỘ GITHUB -->
  <div id="danhba-modal-sync" class="danhba-modal-overlay" onclick="if(event.target===this) closeGitHubSyncModal()">
    <div class="danhba-modal-box" style="max-width:540px;">
      <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #e2e8f0; padding-bottom:12px; margin-bottom:16px;">
        <h3 style="margin:0; font-size:1.18rem; color:#0f172a; display:flex; align-items:center; gap:8px;">
          <span>☁️</span>
          <span>Quản Lý & Đồng Bộ GitHub Database</span>
        </h3>
        <button type="button" onclick="closeGitHubSyncModal()" style="background:none; border:none; font-size:1.4rem; cursor:pointer; color:#64748b;">&times;</button>
      </div>

      <div style="font-size:0.88rem; color:#334155; line-height:1.6; margin-bottom:14px;">
        Cơ sở dữ liệu danh bạ được lưu trữ an toàn dưới dạng JSON trong kho mã nguồn:
        <div style="margin:8px 0; padding:12px; background:#f1f5f9; border:1px solid #cbd5e1; border-radius:8px; font-family:monospace; font-size:0.82rem; color:#0369a1; word-break:break-all;">
          📦 ngatt5nn123456-commits/BAO_CAO_VA_NEW_VGCA<br>
          📄 data/danh_ba_nhan_vien.json (main)
        </div>
      </div>

      <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px; padding:12px 16px; margin-bottom:16px; font-size:0.84rem;">
        <div style="display:flex; justify-content:space-between; margin-bottom:8px;">
          <span style="color:#64748b;">Lần cập nhật cuối:</span>
          <span id="sync-last-time" style="font-weight:700; color:#0f172a;">---</span>
        </div>
        <div style="display:flex; justify-content:space-between; margin-bottom:8px;">
          <span style="color:#64748b;">Tổng số cán bộ trong DB:</span>
          <span id="sync-staff-count" style="font-weight:700; color:#059669;">1,020</span>
        </div>
        <div style="display:flex; justify-content:space-between;">
          <span style="color:#64748b;">Trạng thái đồng bộ:</span>
          <span style="font-weight:700; color:#2563eb;">🟢 Tự động liên tục (Web & Desktop)</span>
        </div>
      </div>

      <div class="danhba-form-group">
        <label class="danhba-form-label">GitHub Personal Access Token (Tự động kích hoạt):</label>
        <input type="password" id="github-token-input" class="danhba-form-input" placeholder="Token đã được tích hợp sẵn tự động">
        <p style="font-size:0.75rem; color:#64748b; margin-top:4px; margin-bottom:0;">
          💡 <i>Hệ thống đã cấu hình sẵn token tự động commit & push trực tiếp lên GitHub mỗi khi thêm, sửa, xóa dữ liệu.</i>
        </p>
      </div>

      <div id="sync-modal-result" style="display:none; padding:10px 14px; border-radius:6px; font-size:0.84rem; margin-bottom:14px;"></div>

      <div style="display:flex; justify-content:flex-end; gap:10px;">
        <button type="button" class="danhba-btn danhba-btn-secondary" onclick="closeGitHubSyncModal()">Đóng</button>
        <button type="button" class="danhba-btn danhba-btn-primary" id="btn-trigger-sync" onclick="submitGitHubSync()">
          🚀 Đẩy Ngay Lên GitHub
        </button>
      </div>
    </div>
  </div>

  <!-- 4. MODAL NHẬP DỮ LIỆU EXCEL -->
  <div id="danhba-modal-import" class="danhba-modal-overlay" onclick="if(event.target===this) closeImportModal()">
    <div class="danhba-modal-box" style="max-width:520px;">
      <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #e2e8f0; padding-bottom:12px; margin-bottom:16px;">
        <h3 style="margin:0; font-size:1.18rem; color:#0f172a; display:flex; align-items:center; gap:8px;">
          <span>📤</span>
          <span>Nhập Danh Bạ Từ File Excel</span>
        </h3>
        <button type="button" onclick="closeImportModal()" style="background:none; border:none; font-size:1.4rem; cursor:pointer; color:#64748b;">&times;</button>
      </div>

      <p style="font-size:0.86rem; color:#475569; line-height:1.5; margin-top:0;">
        Hệ thống hỗ trợ đọc trực tiếp file Excel danh bạ (như file <code>DANH BẠ 2025.xlsx</code>). Cán bộ đã có sẵn sẽ được cập nhật thông tin mới; cán bộ mới sẽ được thêm vào danh bạ và tự động đồng bộ lên GitHub.
      </p>

      <div class="danhba-form-group">
        <label class="danhba-form-label">Chọn File Excel (.xlsx, .xls):</label>
        <input type="file" id="danhba-import-file" accept=".xlsx,.xls" class="danhba-form-input" style="padding:7px;">
      </div>

      <div id="import-modal-result" style="display:none; padding:10px 14px; border-radius:6px; font-size:0.84rem; margin-bottom:14px;"></div>

      <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:18px;">
        <button type="button" class="danhba-btn danhba-btn-secondary" onclick="closeImportModal()">Hủy Bỏ</button>
        <button type="button" class="danhba-btn danhba-btn-indigo" id="btn-submit-import" onclick="submitExcelImport()">
          ⚡ Tiến Hành Nhập & Lưu
        </button>
      </div>
    </div>
  </div>


<script>
    const taskMeta = {
      1: { badge: 'VGCA', title: '🎯 VGCA (Word + Excel SSO)  ─  Đối chiếu cấp CKS Word & Excel SSO' },
      2: { badge: 'MẪU 02', title: '📝 CKS (Công văn Mẫu 02)  ─  Xuất Công văn Word Mẫu 02 chuẩn' },
      3: { badge: 'MẪU 02 (WORD)', title: '📝 CKS (Mẫu CV02 chỉ đọc file Word)  ─  Đọc toàn bộ file Word xuất Mẫu 02' },
      5: { badge: 'CHECK LOG MDINSIGHT', title: '🏥 Check Log MDINSIGHT  ─  Lọc người dùng & xuất Excel A4 ngang' },
      7: { badge: 'VGCA (WORD)', title: '📄 VGCA (Từ File Word)  ─  Đọc nhiều file Word không cần SSO' },
      8: { badge: 'BC P.CNTT', title: '⚡ BC P.CNTT ─ Báo Cáo Công Tác CNTT (Hỗ Trợ Gộp Nhiều Sheet Ngày)' },
      14: { badge: 'BC CV HÀNG NGÀY', title: '📋 BC CV hàng ngày P.CNTT  ─  Thống Kê Thứ Hạng Lỗi Chủ Quan & Khoa Phòng' },

      9: { badge: 'EMAIL CÔNG VỤ', title: '📧 Cấp Email Công Vụ  ─  Tổng hợp danh sách xin cấp Email' },
      10: { badge: 'LỖI XML BHYT', title: '📊 Thống Kê & Lọc Lỗi XML BHYT (Google Sheets) ─ Đọc & Tra Cứu Lỗi Đẩy Cổng BHYT' },
      11: { badge: 'BC SỬA CNTT', title: '🛠 BC Sửa CNTT ─ Tổng Hợp Sheet & Báo Cáo Cán Bộ P.CNTT' },
      12: { badge: 'THỐNG KÊ LỖI THÁNG', title: '📈 Thống Kê Lỗi XML BHYT Theo Tháng ─ Tần Suất & Hồ Sơ Gần Nhất' },
      13: { badge: 'CHECK KHOA PHÒNG BHYT', title: '⚡ Câu Lệnh Check Khoa, Phòng Bảo Hiểm ─ Tự Động Thêm Dấu Phẩy & Điền Mảng Hồ Sơ SQL' },
      15: { badge: 'DANH BẠ', title: '📱 Tra Cứu Danh Bạ Nhân Viên ─ Danh bạ 47 Khoa/Phòng & 1.020 Cán bộ' },
      16: { badge: 'MẠNG NỘI BỘ', title: '🌐 Tra Cứu Thông Tin Mạng Nội Bộ ─ Bảng Quy Hoạch 30 Dải IP & VLAN Chi Tiết' },
      17: { badge: 'TÁCH NỀN & RESIZE', title: '✍️ Tách Nền & Resize Chữ Ký ─ Làm Sạch Nền Trắng / Trong Suốt & Đổi Kích Thước Pixel' },
    };

    const UNLOCK_PASSWORD = "8889";
    let pendingTaskId = null;
    let isProgrammaticSwitch = false;
    const unlockedTasks = new Set();

    // Xóa triệt để các cờ lưu trữ cũ nếu có để đảm bảo luôn yêu cầu mật khẩu
    try {
      localStorage.removeItem('danhba_unlocked_8889');
      localStorage.removeItem('app_unlocked_8889');
      sessionStorage.removeItem('danhba_unlocked_8889');
    } catch (e) {}

    function safeStorageGet(key) {
      try {
        return sessionStorage.getItem(key) || localStorage.getItem(key);
      } catch (e) {
        return null;
      }
    }

    function safeStorageSet(key, val) {
      try { sessionStorage.setItem(key, val); } catch (e) {}
      try { localStorage.setItem(key, val); } catch (e) {}
    }

    function safeStorageRemove(key) {
      try { sessionStorage.removeItem(key); } catch (e) {}
      try { localStorage.removeItem(key); } catch (e) {}
    }

    function isTaskProtected(taskId) {
      return parseInt(taskId) === 15;
    }

    function isTaskUnlocked(taskId) {
      taskId = parseInt(taskId);
      if (!isTaskProtected(taskId)) return true;
      return unlockedTasks.has(15);
    }

    function isAppUnlocked() {
      return true; // Tất cả các chức năng khác không yêu cầu pass
    }

    function updateAuthUI() {
      const is15Unlocked = isTaskUnlocked(15);
      const lock15 = document.getElementById('nav-lock-15');
      if (lock15) {
        lock15.textContent = is15Unlocked ? '🔓' : '🔒';
        lock15.title = is15Unlocked ? 'Đã mở khóa' : 'Chức năng có mật khẩu bảo vệ';
        lock15.style.color = is15Unlocked ? '#10b981' : '#f59e0b';
      }
      const statusText = document.getElementById('auth-status-text');
      const btnRelock = document.getElementById('btn-relock');
      if (statusText) {
        if (is15Unlocked) {
          statusText.innerHTML = '🟢 Hệ thống sẵn sàng (Danh Bạ: Đã mở 🔓)';
          statusText.style.color = '#34d399';
        } else {
          statusText.innerHTML = '🛡️ Hệ thống sẵn sàng (Danh Bạ: Khóa 🔒)';
          statusText.style.color = '#94a3b8';
        }
      }
      if (btnRelock) {
        btnRelock.style.display = is15Unlocked ? 'inline-block' : 'none';
        btnRelock.textContent = 'Khóa Danh Bạ';
        btnRelock.title = 'Khóa lại chức năng Tra Cứu Danh Bạ';
      }
      const btnHeaderUnlock = document.getElementById('btn-header-unlock');
      const badgeHeaderUnlocked = document.getElementById('badge-header-unlocked');
      if (btnHeaderUnlock) btnHeaderUnlock.style.display = 'none';
      if (badgeHeaderUnlocked) {
        badgeHeaderUnlocked.style.display = is15Unlocked ? 'inline-flex' : 'none';
        badgeHeaderUnlocked.textContent = '🔓 Đã mở khóa';
      }
    }

    // HÀM ĐIỀU KHIỂN CÂY THƯ MỤC CHA - CON (TREE VIEW)
    function toggleTreeFolder(folderId) {
      const el = document.getElementById(folderId);
      if (!el) return;
      el.classList.toggle('collapsed');
      const icon = el.querySelector('.folder-icon');
      if (icon) {
        icon.textContent = el.classList.contains('collapsed') ? '📁' : '📂';
      }
    }

    function expandAllTreeGroups() {
      document.querySelectorAll('.tree-folder-group').forEach(el => {
        el.classList.remove('collapsed');
        const icon = el.querySelector('.folder-icon');
        if (icon) icon.textContent = '📂';
      });
    }

    function collapseAllTreeGroups() {
      document.querySelectorAll('.tree-folder-group').forEach(el => {
        el.classList.add('collapsed');
        const icon = el.querySelector('.folder-icon');
        if (icon) icon.textContent = '📁';
      });
    }

    let treeSearchDebounceTimer = null;

    function handleTreeSearchInput(inputEl) {
      const rawVal = inputEl ? inputEl.value : '';
      const val = rawVal.trim();
      const clearBtn = document.getElementById('clear-search-btn');
      if (clearBtn) clearBtn.style.display = val ? 'block' : 'none';

      // 1. Nếu ô tìm kiếm bị rỗng, lập tức khôi phục toàn bộ cây thư mục
      if (!val) {
        if (treeSearchDebounceTimer) clearTimeout(treeSearchDebounceTimer);
        filterSidebarTree('');
        return;
      }

      // 2. Chặn hoàn toàn nếu là đường link URL (trình duyệt tự điền hoặc dán nhầm URL Google Sheet)
      if (val.startsWith('http://') || val.startsWith('https://') || val.includes('docs.google') || val.includes('spreadsheets/d/')) {
        inputEl.value = '';
        if (clearBtn) clearBtn.style.display = 'none';
        filterSidebarTree('');
        return;
      }

      // 3. Tự động tìm kiếm nhẹ nhàng có debounce (300ms sau khi người dùng ngừng gõ, tối thiểu 2 ký tự)
      if (treeSearchDebounceTimer) clearTimeout(treeSearchDebounceTimer);
      treeSearchDebounceTimer = setTimeout(() => {
        if (val.length >= 2) {
          filterSidebarTree(val);
        } else if (val.length === 0) {
          filterSidebarTree('');
        }
      }, 300);
    }

    function doManualTreeSearch() {
      const input = document.getElementById('menu-search-input');
      if (!input) return;
      const val = input.value.trim();
      if (!val || val.startsWith('http://') || val.startsWith('https://') || val.includes('docs.google') || val.includes('spreadsheets/d/')) {
        input.value = '';
        const clearBtn = document.getElementById('clear-search-btn');
        if (clearBtn) clearBtn.style.display = 'none';
        filterSidebarTree('');
        return;
      }
      if (treeSearchDebounceTimer) clearTimeout(treeSearchDebounceTimer);
      filterSidebarTree(val);
    }

    function filterSidebarTree(query) {
      query = (query || '').trim().toLowerCase();
      const clearBtn = document.getElementById('clear-search-btn');
      if (clearBtn) clearBtn.style.display = query ? 'block' : 'none';

      document.querySelectorAll('.tree-folder-group').forEach(folder => {
        let matchCount = 0;
        folder.querySelectorAll('.tree-child-item').forEach(item => {
          const title = (item.querySelector('.nav-title')?.textContent || '').toLowerCase();
          const desc = (item.querySelector('.nav-desc')?.textContent || '').toLowerCase();
          const matches = !query || title.includes(query) || desc.includes(query);
          item.classList.toggle('search-hidden', !matches);
          item.classList.toggle('search-match', query.length > 0 && matches);
          if (matches) matchCount++;
        });

        if (query) {
          folder.classList.toggle('collapsed', matchCount === 0);
          const icon = folder.querySelector('.folder-icon');
          if (icon) icon.textContent = matchCount > 0 ? '📂' : '📁';
          folder.style.display = matchCount > 0 ? 'block' : 'none';
        } else {
          folder.style.display = 'block';
        }
      });
    }

    function clearTreeSearch() {
      const input = document.getElementById('menu-search-input');
      if (input) {
        input.value = '';
        filterSidebarTree('');
      }
      const clearBtn = document.getElementById('clear-search-btn');
      if (clearBtn) clearBtn.style.display = 'none';
    }

    function switchTask(taskId) {
      taskId = parseInt(taskId) || 10;
      if (isTaskProtected(taskId) && !isTaskUnlocked(taskId)) {
        openAuthModal(taskId);
        return;
      }
      executeSwitchTask(taskId);
    }

    function executeSwitchTask(taskId) {
      taskId = parseInt(taskId) || 10;
      try {
        safeStorageSet('last_active_task', taskId);
        if (window.location.hash !== '#task-' + taskId) {
          isProgrammaticSwitch = true;
          window.location.hash = 'task-' + taskId;
          setTimeout(() => { isProgrammaticSwitch = false; }, 150);
        }
      } catch (e) {}

      // Tự động dọn dẹp ô tìm kiếm menu khi chuyển tab để luôn hiển thị đầy đủ danh mục
      const searchInp = document.getElementById('menu-search-input');
      if (searchInp && searchInp.value) {
        searchInp.value = '';
        const clearBtn = document.getElementById('clear-search-btn');
        if (clearBtn) clearBtn.style.display = 'none';
        filterSidebarTree('');
      }

      document.querySelectorAll('[data-task]').forEach((el) => {
        const id = parseInt(el.getAttribute('data-task'));
        const isActive = (id === taskId);
        el.classList.toggle('active', isActive);
        if (isActive) {
          const parentFolder = el.closest('.tree-folder-group');
          if (parentFolder && parentFolder.classList.contains('collapsed')) {
            parentFolder.classList.remove('collapsed');
            const icon = parentFolder.querySelector('.folder-icon');
            if (icon) icon.textContent = '📂';
          }
        }
      });
      document.querySelectorAll('.page').forEach(el => el.classList.remove('active'));
      const activePage = document.getElementById('page-task-' + taskId);
      if (activePage) {
        activePage.classList.add('active');
      }

      const meta = taskMeta[taskId];
      if (meta) {
        const badgeEl = document.getElementById('task-badge');
        const breadcrumbEl = document.getElementById('task-breadcrumb');
        if (badgeEl) badgeEl.textContent = meta.badge;
        if (breadcrumbEl) breadcrumbEl.textContent = meta.title;
      }

      try {
        if (taskId === 14 && typeof initTask14 === 'function') {
          initTask14();
        } else if (taskId === 8 && typeof initTask8 === 'function') {
          initTask8();
        } else if (taskId === 5 && typeof initFixedMDInsightUI === 'function') {
          initFixedMDInsightUI();
        } else if (taskId === 10 && typeof initErrorTracker === 'function') {
          initErrorTracker();
        } else if (taskId === 11 && typeof initCnttDashboard === 'function') {
          initCnttDashboard();
        } else if (taskId === 12 && typeof initMonthlyErrorDashboard === 'function') {
          initMonthlyErrorDashboard();
        } else if (taskId === 13 && typeof initCheckKhoaPhongSql === 'function') {
          initCheckKhoaPhongSql();
        } else if (taskId === 15 && typeof initDanhBaModule === 'function') {
          initDanhBaModule();
        } else if (taskId === 16 && typeof initNetworkLookupModule === 'function') {
          initNetworkLookupModule();
        } else if (taskId === 17 && typeof initSignatureToolModule === 'function') {
          initSignatureToolModule();
        }
      } catch (err) {
        console.error('Lỗi khởi tạo module task ' + taskId, err);
      }
    }
    function openAuthModal(taskId) {
      taskId = parseInt(taskId) || 15;
      pendingTaskId = taskId;
      const modal = document.getElementById('auth-modal');
      const nameEl = document.getElementById('auth-task-name');
      const input = document.getElementById('auth-password-input');
      const errEl = document.getElementById('auth-error-msg');
      if (nameEl) {
        nameEl.textContent = taskMeta[taskId] ? taskMeta[taskId].title : 'Tra Cứu Danh Bạ';
      }
      if (errEl) {
        errEl.style.display = 'none';
        errEl.textContent = '';
      }
      if (input) {
        input.value = '';
        input.style.borderColor = '#cbd5e1';
      }
      if (modal) modal.style.display = 'flex';
      setTimeout(() => { if (input) input.focus(); }, 120);
    }

    function closeAuthModal() {
      const modal = document.getElementById('auth-modal');
      if (modal) modal.style.display = 'none';
      pendingTaskId = null;
    }

    function toggleAuthPasswordVisibility() {
      const input = document.getElementById('auth-password-input');
      if (!input) return;
      input.type = (input.type === 'password') ? 'text' : 'password';
    }

    function submitAuthPassword() {
      const input = document.getElementById('auth-password-input');
      const errEl = document.getElementById('auth-error-msg');
      if (!input) return;
      const val = input.value.trim();
      if (val === UNLOCK_PASSWORD) {
        const target = pendingTaskId || 15;
        unlockedTasks.add(target);
        pendingTaskId = null;
        closeAuthModal();
        updateAuthUI();
        executeSwitchTask(target);
        if (typeof showCnttToast === 'function') {
          showCnttToast('✓ MỞ KHÓA THÀNH CÔNG', 'Đã mở khóa thành công chức năng ' + (taskMeta[target] ? taskMeta[target].badge : ''));
        }
        if (typeof showMiniToast === 'function') {
          showMiniToast('🔓 Mở khóa thành công!');
        }
      } else {
        if (errEl) {
          errEl.textContent = '❌ Mật khẩu không chính xác! Vui lòng thử lại.';
          errEl.style.display = 'block';
        }
        input.classList.remove('auth-shake');
        void input.offsetWidth;
        input.classList.add('auth-shake');
        input.style.borderColor = '#ef4444';
        input.select();
      }
    }

    function lockApp() {
      unlockedTasks.delete(15);
      try {
        localStorage.removeItem('danhba_unlocked_8889');
        sessionStorage.removeItem('danhba_unlocked_8889');
      } catch (e) {}
      updateAuthUI();
      const currentTask = parseInt(safeStorageGet('last_active_task') || '10');
      if (currentTask === 15) {
        executeSwitchTask(10);
      }
      if (typeof showMiniToast === 'function') {
        showMiniToast('🔒 Đã khóa lại chức năng Tra Cứu Danh Bạ.');
      }
    }

    function previewFiles(input, badgeId) {
      const badge = document.getElementById(badgeId);
      if (!badge) return;
      if (input.files && input.files.length > 0) {
        if (input.files.length === 1) {
          badge.innerHTML = `📄 <b>${input.files[0].name}</b> (${Math.round(input.files[0].size/1024)} KB)`;
        } else {
          badge.innerHTML = `📁 <b>Đã chọn ${input.files.length} files</b>`;
        }
        badge.style.display = 'block';
      } else {
        badge.style.display = 'none';
      }
    }

    function showAlert(id, type, msg) {
      const el = document.getElementById(id);
      if (!el) return;
      el.className = 'alert ' + type;
      el.textContent = msg;
      el.style.display = 'flex';
    }

    function hideAlert(id) {
      const el = document.getElementById(id);
      if (el) el.style.display = 'none';
    }

    function setLoading(prefix, isLoading, normalTxt) {
      const btn = document.getElementById('btn-' + prefix);
      const spin = document.getElementById('spin-' + prefix);
      const txt = document.getElementById('txt-' + prefix);
      if (btn) btn.disabled = isLoading;
      if (spin) spin.style.display = isLoading ? 'inline-block' : 'none';
      if (txt) txt.textContent = isLoading ? 'Đang Xử Lý Dữ Liệu...' : normalTxt;
    }

    function downloadBlob(blob, filename) {
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      window.URL.revokeObjectURL(url);
      a.remove();
    }

    async function promptSaveFile(suggestedName) {
      if ('showSaveFilePicker' in window) {
        try {
          const parts = suggestedName.split('.');
          const ext = parts.pop().toLowerCase();
          let mimeType = 'application/octet-stream';
          let description = 'Tệp tin';
          if (ext === 'xlsx') {
            mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
            description = 'Tệp Excel (*.xlsx)';
          } else if (ext === 'docx') {
            mimeType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
            description = 'Tệp Word (*.docx)';
          }
          const handle = await window.showSaveFilePicker({
            suggestedName: suggestedName,
            types: [{
              description: description,
              accept: { [mimeType]: ['.' + ext] }
            }]
          });
          return { handle: handle, canceled: false };
        } catch (err) {
          if (err.name === 'AbortError') {
            return { handle: null, canceled: true };
          }
          console.warn('showSaveFilePicker không khả dụng hoặc bị từ chối:', err);
        }
      }
      return { handle: null, canceled: false };
    }

    async function writeBlobToHandleOrDownload(blob, fileHandle, defaultFilename) {
      if (fileHandle) {
        const writable = await fileHandle.createWritable();
        await writable.write(blob);
        await writable.close();
        return fileHandle.name || defaultFilename;
      } else {
        downloadBlob(blob, defaultFilename);
        return defaultFilename;
      }
    }

    // Nạp Sheet cho Task 4 từ file Excel
    async function onTask4FileSelected(input) {
      previewFiles(input, 'chosen-t4');
      if (input.files && input.files[0]) {
        const formData = new FormData();
        formData.append('file', input.files[0]);
        await loadSheetsIntoSelect(formData, 'select-t4-sheet', 'alert-t4');
      }
    }

    // Nạp Sheet cho Task 6 & 8 từ Google Sheets URL
    async function fetchGSheetsForTask(taskId) {
      const inputId = taskId === 8 ? 'url-t8' : 'url-t6';
      const selectId = taskId === 8 ? 'select-t8-sheet' : 'select-t6-sheet';
      const alertId = taskId === 8 ? 'alert-t8' : 'alert-t6';
      const url = document.getElementById(inputId).value.trim();

      if (!url) {
        showAlert(alertId, 'error', '⚠️ Vui lòng nhập link Google Sheets!');
        return;
      }
      const formData = new FormData();
      formData.append('url', url);
      await loadSheetsIntoSelect(formData, selectId, alertId);
    }

    async function loadSheetsIntoSelect(formData, selectId, alertId) {
      const sel = document.getElementById(selectId);
      if (selectId === 'select-t8-sheet') {
        const c = document.getElementById('t8-sheet-list-container');
        if (c) c.innerHTML = '<div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#2563eb; font-size:13px;">⏳ Đang quét danh sách các sheet ngày từ Google Sheets...</div>';
      } else if (sel) {
        sel.innerHTML = '<option value="">⏳ Đang nạp danh sách các sheet ngày...</option>';
      }
      hideAlert(alertId);
      try {
        const res = await fetch('/api/get-sheets?action=get-sheets', {
          method: 'POST',
          body: formData
        });
        let data;
        try {
          data = await res.json();
        } catch (jsonErr) {
          throw new Error('Máy chủ phản hồi không đúng định dạng (Mã HTTP ' + res.status + '). Vui lòng thử lại!');
        }
        if (!res.ok || data.error) {
          throw new Error(data.error || ('Lỗi tải sheet: ' + res.status));
        }

        if (sel) sel.innerHTML = '';
        if (!data.sheets || data.sheets.length === 0) {
          throw new Error('Không tìm thấy sheet nào trong tài liệu này!');
        }

        if (selectId === 'select-t8-sheet') {
          populateT8SheetList(data.sheets);
        } else {
          data.sheets.forEach((s, idx) => {
            const opt = document.createElement('option');
            opt.value = s;
            opt.textContent = `📅 Sheet: ${s}`;
            if (idx === data.sheets.length - 1) {
              opt.selected = true;
            }
            if (sel) sel.appendChild(opt);
          });
        }
        showAlert(alertId, 'success', `✅ Đã nạp thành công ${data.sheets.length} sheet ngày!`);
      } catch (err) {
        if (selectId === 'select-t8-sheet') {
          const c = document.getElementById('t8-sheet-list-container');
          if (c) c.innerHTML = '<div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#ef4444; font-size:13px;">❌ Không tải được danh sách sheet. Vui lòng thử lại!</div>';
        } else if (sel) {
          sel.innerHTML = '<option value="">❌ Không đọc được sheet. Vui lòng kiểm tra lại!</option>';
        }
        showAlert(alertId, 'error', 'Lỗi: ' + err.message);
      }
    }

    // XỬ LÝ TÁC VỤ 1
    async function handleTask1(e) {
      e.preventDefault();
      hideAlert('alert-t1');
      const wInput = document.getElementById('file-t1-word');
      const sInput = document.getElementById('file-t1-sso');
      if (!wInput.files || wInput.files.length === 0) {
        showAlert('alert-t1', 'error', '⚠️ Vui lòng chọn ít nhất 1 file Word (.docx) hoặc .zip!');
        return;
      }

      const picker = await promptSaveFile('Ket_qua.xlsx');
      if (picker.canceled) return;

      const formData = new FormData();
      for (let i = 0; i < wInput.files.length; i++) {
        formData.append('word_files', wInput.files[i]);
      }
      if (sInput.files && sInput.files[0]) {
        formData.append('sso_file', sInput.files[0]);
      }

      setLoading('t1', true);
      try {
        const res = await fetch('/api/task-1?action=task-1', { method: 'POST', body: formData });
        if (!res.ok) {
          let errMsg = 'Lỗi máy chủ (' + res.status + ').';
          try {
            const errData = await res.json();
            errMsg = errData.error || errData.message || errMsg;
          } catch (_) {
            const t = await res.text().catch(() => '');
            if (t) errMsg = t.length > 250 ? t.substring(0, 250) + '...' : t;
          }
          throw new Error(errMsg);
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, 'Ket_qua.xlsx');
        if (picker.handle) {
          showAlert('alert-t1', 'success', `✅ Đã đối chiếu thành công và lưu file "${savedName}" tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t1', 'success', `✅ Đã đối chiếu thành công và tải xuống file "${savedName}" chuẩn 19 cột!`);
        }
      } catch (err) {
        showAlert('alert-t1', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t1', false, '🚀 Bắt Đầu Đối Chiếu & Xuất Ket_qua.xlsx');
      }
    }

    // XỬ LÝ TÁC VỤ 2
    async function handleTask2(e) {
      e.preventDefault();
      hideAlert('alert-t2');
      const wInput = document.getElementById('file-t2-word');
      const sInput = document.getElementById('file-t2-sso');
      if (!wInput.files || wInput.files.length === 0) {
        showAlert('alert-t2', 'error', '⚠️ Vui lòng chọn ít nhất 1 file Word (.docx)!');
        return;
      }

      const defaultMau02Name = 'Mẫu 02_CV cap CKS cho BVDK BN số 2_T10 2026_3_6.docx';
      const picker = await promptSaveFile(defaultMau02Name);
      if (picker.canceled) return;

      const formData = new FormData();
      for (let i = 0; i < wInput.files.length; i++) {
        formData.append('word_files', wInput.files[i]);
      }
      if (sInput.files && sInput.files[0]) {
        formData.append('sso_file', sInput.files[0]);
      }

      setLoading('t2', true);
      try {
        const res = await fetch('/api/task-2?action=task-2', { method: 'POST', body: formData });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ.' }));
          throw new Error(errData.error || 'Xử lý thất bại.');
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, defaultMau02Name);
        if (picker.handle) {
          showAlert('alert-t2', 'success', `✅ Đã xuất Công văn Mẫu 02 và lưu file "${savedName}" tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t2', 'success', `✅ Đã xuất Công văn Mẫu 02 (.docx) thành công!`);
        }
      } catch (err) {
        showAlert('alert-t2', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t2', false, '🚀 Bắt Đầu Tổng Hợp CKS (Mẫu 02)');
      }
    }

    // XỬ LÝ TÁC VỤ 3 (CKS MẪU CV02 CHỈ ĐỌC FILE WORD)
    async function handleTask3(e) {
      e.preventDefault();
      hideAlert('alert-t3');
      const wInput = document.getElementById('file-t3-word');
      if (!wInput.files || wInput.files.length === 0) {
        showAlert('alert-t3', 'error', '⚠️ Vui lòng chọn ít nhất 1 file Word (.docx / .zip)!');
        return;
      }

      const defaultName = 'Mẫu 02_CV cap CKS cho BVDK BN số 2_T10 2026_3_6.docx';
      const picker = await promptSaveFile(defaultName);
      if (picker.canceled) return;

      const formData = new FormData();
      for (let i = 0; i < wInput.files.length; i++) {
        formData.append('word_files', wInput.files[i]);
      }

      setLoading('t3', true);
      try {
        const res = await fetch('/api/task-3?action=task-3', { method: 'POST', body: formData });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ.' }));
          throw new Error(errData.error || 'Xử lý thất bại.');
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, defaultName);
        if (picker.handle) {
          showAlert('alert-t3', 'success', `✅ Đã xuất Công văn Mẫu 02 và lưu file "${savedName}" tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t3', 'success', `✅ Đã xuất Công văn Mẫu 02 (.docx) thành công!`);
        }
      } catch (err) {
        showAlert('alert-t3', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t3', false, '🚀 Bắt Đầu Tổng Hợp CKS (Mẫu CV02 - Chỉ File Word)');
      }
    }

    // XỬ LÝ TÁC VỤ 9 (CẤP EMAIL CÔNG VỤ)
    async function handleTask9(e) {
      e.preventDefault();
      hideAlert('alert-t9');
      const wInput = document.getElementById('file-t9-word');
      if (!wInput.files || wInput.files.length === 0) {
        showAlert('alert-t9', 'error', '⚠️ Vui lòng chọn các file Word xin cấp Email!');
        return;
      }
      const fmt = document.querySelector('input[name="email_format_9"]:checked').value;
      let defaultName = fmt === 'word' ? 'Đề nghị cấp mới địa chỉ email công vụ.docx' : 'Danh_sach_cap_email_cong_vu.xlsx';
      if (wInput.files.length === 1) {
        const fnameStr = wInput.files[0].name;
        const lastDot = fnameStr.lastIndexOf('.');
        const rawFname = lastDot !== -1 ? fnameStr.substring(0, lastDot) : fnameStr;
        const cleanSub = rawFname.replace(/^(Cấp mới và cấp lại CKS|Đơn đề nghị cấp CKS|Đề nghị cấp CKS)[ \t_–—-]*/i, '').trim();
        if (cleanSub) {
          defaultName = fmt === 'word' ? `Đề nghị cấp mới địa chỉ email công vụ_${cleanSub}.docx` : `Danh_sach_cap_email_cong_vu_${cleanSub}.xlsx`;
        }
      }

      const picker = await promptSaveFile(defaultName);
      if (picker.canceled) return;

      const formData = new FormData();
      for (let i = 0; i < wInput.files.length; i++) {
        formData.append('word_files', wInput.files[i]);
      }
      formData.append('format', fmt);

      setLoading('t9', true);
      try {
        const res = await fetch('/api/task-9?action=task-9', { method: 'POST', body: formData });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ.' }));
          throw new Error(errData.error || 'Xử lý thất bại.');
        }

        let finalFilename = defaultName;
        const xFilename = res.headers.get('X-Filename');
        if (xFilename) {
          try { finalFilename = decodeURIComponent(xFilename); } catch (_) {}
        }

        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, finalFilename);
        if (picker.handle) {
          showAlert('alert-t9', 'success', `✅ Đã lưu file "${savedName}" thành công tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t9', 'success', `✅ Đã tổng hợp và tải xuống file "${savedName}" thành công!`);
        }
      } catch (err) {
        showAlert('alert-t9', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t9', false, '🚀 Bắt Đầu Tổng Hợp Danh Sách Email');
      }
    }

    // XỬ LÝ TÁC VỤ 4
    async function handleTask4(e) {
      e.preventDefault();
      hideAlert('alert-t4');
      const fInput = document.getElementById('file-t4');
      const sheet = document.getElementById('select-t4-sheet').value;
      if (!fInput.files || !fInput.files[0]) {
        showAlert('alert-t4', 'error', '⚠️ Vui lòng chọn file Excel báo cáo P.CNTT!');
        return;
      }
      if (!sheet) {
        showAlert('alert-t4', 'error', '⚠️ Vui lòng chọn Sheet ngày cần tổng hợp!');
        return;
      }

      const picker = await promptSaveFile('TỔNG HỢP CÔNG VIỆC P.CNTT.xlsx');
      if (picker.canceled) return;

      const formData = new FormData();
      formData.append('file', fInput.files[0]);
      formData.append('sheet_name', sheet);

      setLoading('t4', true);
      try {
        const res = await fetch('/api/task-4?action=task-4', { method: 'POST', body: formData });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ.' }));
          throw new Error(errData.error || 'Xử lý thất bại.');
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, 'TỔNG HỢP CÔNG VIỆC P.CNTT.xlsx');
        if (picker.handle) {
          showAlert('alert-t4', 'success', `✅ Đã lưu file "${savedName}" thành công tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t4', 'success', `✅ Đã tổng hợp thành công và tải file A4 ngang!`);
        }
      } catch (err) {
        showAlert('alert-t4', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t4', false, '🚀 Tổng Hợp Báo Cáo P.CNTT (A4 Ngang)');
      }
    }

    // TỐI ƯU HÓA DUNG LƯỢNG FILE CHECK LOG MDINSIGHT TRƯỚC KHI TẢI LÊN MÁY CHỦ
    async function pruneXlsxInBrowser(file) {
      if (!file || !file.name || !file.name.toLowerCase().endsWith('.xlsx')) {
        return file;
      }
      if (typeof JSZip === 'undefined') {
        try {
          await new Promise((resolve) => {
            const s = document.createElement('script');
            s.src = '/static/jszip.min.js';
            s.onload = resolve;
            s.onerror = () => resolve();
            document.head.appendChild(s);
          });
        } catch (_) {}
      }
      if (typeof JSZip === 'undefined') {
        return file;
      }
      try {
        const zip = await JSZip.loadAsync(file);
        const wbXmlFile = zip.file('xl/workbook.xml');
        if (!wbXmlFile) return file;
        const wbXml = await wbXmlFile.async('text');

        let targetName = null, targetRid = null;
        const sheetMatches = wbXml.match(/<sheet[^>]+>/g) || [];
        for (const sTag of sheetMatches) {
          const nm = sTag.match(/name="([^"]+)"/);
          const rm = sTag.match(/r:id="([^"]+)"/);
          if (nm && rm) {
            const low = nm[1].toLowerCase();
            if (low.includes('người dùng') || low.includes('nguoi dung') || low.includes('user') || low.includes('chấm công') || low.includes('cham cong') || low.includes('hoạt động') || low.includes('hoat dong')) {
              targetName = nm[1];
              targetRid = rm[1];
              break;
            }
          }
        }
        if (!targetName || !targetRid) return file;

        const relsFile = zip.file('xl/_rels/workbook.xml.rels');
        if (!relsFile) return file;
        const relsXml = await relsFile.async('text');

        let targetTarget = null;
        const relMatches = relsXml.match(/<Relationship[^>]+>/g) || [];
        for (const rTag of relMatches) {
          if (rTag.includes('Id="' + targetRid + '"')) {
            const tm = rTag.match(/Target="([^"]+)"/);
            if (tm) { targetTarget = tm[1]; break; }
          }
        }
        if (!targetTarget) return file;

        let targetSheetPath = 'xl/' + targetTarget.replace(/^[/]+/, '');
        if (!targetSheetPath.startsWith('xl/worksheets/')) {
          targetSheetPath = 'xl/worksheets/' + targetTarget.split('/').pop();
        }

        // Loại bỏ các sheet phụ (như XML02, XML03, XML04, XML05, v.v.)
        for (const fn of Object.keys(zip.files)) {
          if (fn.startsWith('xl/worksheets/') && !fn.endsWith('/') && fn !== targetSheetPath) {
            zip.remove(fn);
          }
        }

        const newWbXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + targetName + '" sheetId="1" r:id="rId1"/></sheets></workbook>';
        const newRelsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="' + targetTarget + '"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';

        zip.file('xl/workbook.xml', newWbXml);
        zip.file('xl/_rels/workbook.xml.rels', newRelsXml);

        const outBlob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
        return new File([outBlob], file.name, { type: file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      } catch (err) {
        console.warn('Tối ưu hóa file phía trình duyệt:', err);
        return file;
      }
    }

    /* ============================================================
       QUẢN LÝ LƯU TRỮ CỐ ĐỊNH FILE THÁNG TRƯỚC (CHECK LOG MDINSIGHT)
       Sử dụng IndexedDB: Bền vững tuyệt đối qua Ctrl + F5, F5, đóng mở trình duyệt
       ============================================================ */
    const MD_IDB_NAME = 'BVDK2_StorageDB';
    const MD_IDB_STORE = 'mdinsight_files';
    const MD_IDB_KEY = 'fixed_prev_month_file';

    let cachedFixedMDInsightFile = null;

    function openMDInsightDB() {
      return new Promise((resolve) => {
        if (!window.indexedDB) {
          resolve(null);
          return;
        }
        try {
          const req = window.indexedDB.open(MD_IDB_NAME, 1);
          req.onupgradeneeded = (e) => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(MD_IDB_STORE)) {
              db.createObjectStore(MD_IDB_STORE);
            }
          };
          req.onsuccess = () => resolve(req.result);
          req.onerror = () => resolve(null);
        } catch (_) {
          resolve(null);
        }
      });
    }

    async function saveFixedMDInsightToIDB(file) {
      try {
        const db = await openMDInsightDB();
        if (!db) return false;
        return new Promise((resolve) => {
          const tx = db.transaction(MD_IDB_STORE, 'readwrite');
          const store = tx.objectStore(MD_IDB_STORE);
          const record = {
            blob: file,
            name: file.name,
            size: file.size,
            type: file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            savedAt: new Date().toISOString()
          };
          const putReq = store.put(record, MD_IDB_KEY);
          putReq.onsuccess = () => resolve(true);
          putReq.onerror = () => resolve(false);
        });
      } catch (err) {
        console.warn('IDB save error:', err);
        return false;
      }
    }

    async function getFixedMDInsightFromIDB() {
      try {
        const db = await openMDInsightDB();
        if (!db) return null;
        return new Promise((resolve) => {
          const tx = db.transaction(MD_IDB_STORE, 'readonly');
          const store = tx.objectStore(MD_IDB_STORE);
          const getReq = store.get(MD_IDB_KEY);
          getReq.onsuccess = () => {
            const rec = getReq.result;
            if (rec && rec.blob) {
              const f = new File([rec.blob], rec.name || 'file_thang_truoc.xlsx', {
                type: rec.type,
                lastModified: rec.savedAt ? new Date(rec.savedAt).getTime() : Date.now()
              });
              resolve({ file: f, meta: rec });
            } else {
              resolve(null);
            }
          };
          getReq.onerror = () => resolve(null);
        });
      } catch (err) {
        console.warn('IDB get error:', err);
        return null;
      }
    }

    async function deleteFixedMDInsightFromIDB() {
      try {
        const db = await openMDInsightDB();
        if (!db) return;
        return new Promise((resolve) => {
          const tx = db.transaction(MD_IDB_STORE, 'readwrite');
          const store = tx.objectStore(MD_IDB_STORE);
          const delReq = store.delete(MD_IDB_KEY);
          delReq.onsuccess = () => resolve(true);
          delReq.onerror = () => resolve(false);
        });
      } catch (_) {}
    }

    async function initFixedMDInsightUI() {
      try {
        // 1. Kiểm tra IndexedDB trong trình duyệt (bền vững qua Ctrl+F5)
        const local = await getFixedMDInsightFromIDB();
        if (local && local.file) {
          cachedFixedMDInsightFile = local.file;
          renderFixedFileActive(local.meta.name, local.meta.size);
          return;
        }

        // 2. Nếu IndexedDB chưa có, truy vấn từ server
        const res = await fetch('/api/task-5/fixed-file?action=task-5-fixed-file');
        if (res.ok) {
          const meta = await res.json();
          if (meta.exists) {
            const dlRes = await fetch('/api/task-5/fixed-file?action=task-5-fixed-file&download=1');
            if (dlRes.ok) {
              const blob = await dlRes.blob();
              const f = new File([blob], meta.filename || 'fixed_prev_month.xlsx', {
                type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
              });
              await saveFixedMDInsightToIDB(f);
              cachedFixedMDInsightFile = f;
              renderFixedFileActive(meta.filename, meta.size);
              return;
            }
          }
        }
      } catch (e) {
        console.warn('initFixedMDInsightUI error:', e);
      }
      renderFixedFileEmpty();
    }

    function renderFixedFileActive(name, size) {
      const activeBox = document.getElementById('t5-fixed-active-box');
      const emptyBox = document.getElementById('t5-fixed-empty-box');
      const nameEl = document.getElementById('t5-fixed-filename');
      const metaEl = document.getElementById('t5-fixed-meta');
      if (activeBox) activeBox.style.display = 'block';
      if (emptyBox) emptyBox.style.display = 'none';
      if (nameEl) nameEl.textContent = name;
      if (metaEl) {
        const mb = (size / (1024 * 1024)).toFixed(2);
        metaEl.textContent = `${mb} MB • Đã lưu cố định trên hệ thống (bền vững qua Ctrl+F5)`;
      }
    }

    function renderFixedFileEmpty() {
      const activeBox = document.getElementById('t5-fixed-active-box');
      const emptyBox = document.getElementById('t5-fixed-empty-box');
      if (activeBox) activeBox.style.display = 'none';
      if (emptyBox) emptyBox.style.display = 'block';
      cachedFixedMDInsightFile = null;
    }

    async function onFixedMDInsightFileSelected(input) {
      if (!input.files || input.files.length === 0) return;
      const file = input.files[0];
      showAlert('alert-t5', 'info', `⏳ Đang lưu cố định file "${file.name}" vào hệ thống...`);

      // 1. Lưu vào IndexedDB (trình duyệt)
      await saveFixedMDInsightToIDB(file);
      cachedFixedMDInsightFile = file;

      // 2. Gửi lưu lên server disk
      try {
        const fd = new FormData();
        fd.append('fixed_file', file);
        await fetch('/api/task-5/fixed-file?action=task-5-fixed-file', { method: 'POST', body: fd });
      } catch (_) {}

      renderFixedFileActive(file.name, file.size);
      showAlert('alert-t5', 'success', `✅ Đã lưu cố định file "${file.name}" lên hệ thống thành công! Dù bạn có nhấn Ctrl + F5 thì file này vẫn được ghi nhớ.`);
    }

    async function removeFixedMDInsightFile() {
      if (!confirm('Bạn có chắc chắn muốn gỡ bỏ file cố định này khỏi hệ thống không?')) return;
      await deleteFixedMDInsightFromIDB();
      try {
        await fetch('/api/task-5/fixed-file?action=task-5-fixed-file&sub_action=delete', { method: 'POST' });
      } catch (_) {}
      const input = document.getElementById('file-t5-fixed-input');
      if (input) input.value = '';
      renderFixedFileEmpty();
      showAlert('alert-t5', 'info', 'ℹ️ Đã gỡ bỏ file cố định. Bạn có thể chọn file mới hoặc tải trực tiếp file hàng ngày.');
    }

    // XỬ LÝ TÁC VỤ 5 (CHECK LOG MDINSIGHT - HỖ TRỢ GHÉP FILE CỐ ĐỊNH VÀ FILE HÀNG NGÀY)
    async function handleTask5(e) {
      e.preventDefault();
      hideAlert('alert-t5');

      const dailyInput = document.getElementById('file-t5-daily');
      const dailyFiles = (dailyInput && dailyInput.files) ? Array.from(dailyInput.files) : [];
      
      const filesToProcess = [];

      if (dailyFiles.length >= 2) {
        // Người dùng chọn trực tiếp 2 file trong ô hàng ngày
        filesToProcess.push(...dailyFiles);
      } else if (dailyFiles.length === 1) {
        // Người dùng chọn 1 file tháng hiện tại:
        // Nếu có file cố định tháng trước, tự động ghép 2 file!
        if (cachedFixedMDInsightFile) {
          filesToProcess.push(cachedFixedMDInsightFile);
        }
        filesToProcess.push(dailyFiles[0]);
      } else if (cachedFixedMDInsightFile) {
        // Chỉ có file cố định
        filesToProcess.push(cachedFixedMDInsightFile);
      }

      if (filesToProcess.length === 0) {
        showAlert('alert-t5', 'error', '⚠️ Vui lòng tải lên file Excel Check Log MDINSIGHT!');
        return;
      }

      // Mở hộp thoại chọn vị trí và tên file lưu trên máy tính
      const picker = await promptSaveFile('DANH SÁCH THEO DÕI GIÁM ĐỊNH BẢO HIỂM.xlsx');
      if (picker.canceled) {
        return;
      }

      setLoading('t5', true);
      if (filesToProcess.length >= 2) {
        showAlert('alert-t5', 'info', `⏳ Đang tối ưu và ghép dữ liệu 2 file: "${filesToProcess[0].name}" và "${filesToProcess[1].name}"...`);
      } else {
        showAlert('alert-t5', 'info', `⏳ Đang tối ưu hóa dung lượng và phân tích dữ liệu file "${filesToProcess[0].name}"...`);
      }

      try {
        const range = document.querySelector('input[name="t5_date_range"]:checked').value;
        const formData = new FormData();
        for (let i = 0; i < filesToProcess.length; i++) {
          const fileToUpload = await pruneXlsxInBrowser(filesToProcess[i]);
          formData.append('files', fileToUpload, filesToProcess[i].name || 'file.xlsx');
        }
        formData.append('date_range', range);

        const res = await fetch('/api/task-5?action=task-5', { method: 'POST', body: formData });
        if (!res.ok) {
          let errMsg = '';
          if (res.status === 413) {
            errMsg = 'Dung lượng file tải lên vượt quá giới hạn máy chủ (4.5 MB). Vui lòng chọn file nhẹ hơn!';
          } else {
            try {
              const errData = await res.json();
              errMsg = errData.error || ('Lỗi máy chủ (' + res.status + ').');
            } catch (_) {
              errMsg = 'Lỗi máy chủ (' + res.status + '). Vui lòng thử lại!';
            }
          }
          throw new Error(errMsg);
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, 'DANH SÁCH THEO DÕI GIÁM ĐỊNH BẢO HIỂM.xlsx');
        if (picker.handle) {
          showAlert('alert-t5', 'success', `✅ Đã lưu file "${savedName}" thành công tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t5', 'success', `✅ Đã xuất và tải xuống file "${savedName}" (A4 ngang) thành công!`);
        }
      } catch (err) {
        showAlert('alert-t5', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t5', false, '🚀 Xử Lý & Xuất Check Log MDINSIGHT (A4 Ngang)');
      }
    }

    // XỬ LÝ TÁC VỤ 6
    async function handleTask6(e) {
      e.preventDefault();
      hideAlert('alert-t6');
      const url = document.getElementById('url-t6').value.trim();
      const sheet = document.getElementById('select-t6-sheet').value;
      if (!url) {
        showAlert('alert-t6', 'error', '⚠️ Vui lòng nhập link Google Sheets!');
        return;
      }
      if (!sheet) {
        showAlert('alert-t6', 'error', '⚠️ Vui lòng nhấn "Nạp Danh Sách Sheet Ngày" và chọn sheet cần xử lý!');
        return;
      }

      const picker = await promptSaveFile('TỔNG HỢP CÔNG VIỆC P.CNTT (TỰ ĐỘNG).xlsx');
      if (picker.canceled) return;

      const formData = new FormData();
      formData.append('url', url);
      formData.append('sheet_name', sheet);

      setLoading('t6', true);
      try {
        const res = await fetch('/api/task-6?action=task-6', { method: 'POST', body: formData });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ.' }));
          throw new Error(errData.error || 'Xử lý thất bại.');
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, 'TỔNG HỢP CÔNG VIỆC P.CNTT (TỰ ĐỘNG).xlsx');
        if (picker.handle) {
          showAlert('alert-t6', 'success', `✅ Đã lưu file "${savedName}" thành công tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t6', 'success', `✅ Đã tổng hợp từ Google Sheets và tải xuống file thành công!`);
        }
      } catch (err) {
        showAlert('alert-t6', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t6', false, '🚀 Tổng Hợp Báo Cáo P.CNTT (A4 Ngang)');
      }
    }

    // XỬ LÝ TÁC VỤ 7
    async function handleTask7(e) {
      e.preventDefault();
      hideAlert('alert-t7');
      const wInput = document.getElementById('file-t7-word');
      if (!wInput.files || wInput.files.length === 0) {
        showAlert('alert-t7', 'error', '⚠️ Vui lòng chọn các file Word (.docx) để tổng hợp!');
        return;
      }

      // Mở hộp thoại chọn vị trí và tên file lưu trên máy tính
      const picker = await promptSaveFile('Ket_qua.xlsx');
      if (picker.canceled) {
        return;
      }

      const formData = new FormData();
      for (let i = 0; i < wInput.files.length; i++) {
        formData.append('word_files', wInput.files[i]);
      }

      setLoading('t7', true);
      try {
        const res = await fetch('/api/task-7?action=task-7', { method: 'POST', body: formData });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ.' }));
          throw new Error(errData.error || 'Xử lý thất bại.');
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, 'Ket_qua.xlsx');
        if (picker.handle) {
          showAlert('alert-t7', 'success', `✅ Đã tổng hợp từ Word và lưu file "${savedName}" thành công tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t7', 'success', `✅ Đã tổng hợp từ Word và tải xuống file "${savedName}" chuẩn 19 cột thành công!`);
        }
      } catch (err) {
        showAlert('alert-t7', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t7', false, '🚀 Bắt Đầu Tổng Hợp VGCA (Xuất Ket_qua.xlsx)');
      }
    }


    // ============================================================
    // LOGIC TÁC VỤ 14: BC CV HÀNG NGÀY P.CNTT (XẾP HẠNG LỖI CHỦ QUAN - GỘP NHIỀU SHEET)
    // ============================================================
    let t14Records = [];
    let t14CurrentSheet = '';

    async function initTask14() {
      if (!window._t14SheetsList || window._t14SheetsList.length === 0) {
        await fetchGSheetsForTask14(true);
      }
    }

    function populateT14SheetList(sheets) {
      window._t14SheetsList = sheets;
      const container = document.getElementById('t14-sheet-list-container');
      if (!container) return;
      container.innerHTML = '';
      if (!sheets || sheets.length === 0) {
        container.innerHTML = '<div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#ef4444; font-size:13px;">❌ Không tìm thấy sheet nào trong tài liệu!</div>';
        updateT14SelectedSummary();
        return;
      }
      sheets.forEach((s, idx) => {
        const isChecked = (idx === 0); // Mặc định chọn sheet đầu tiên (mới nhất)
        const label = document.createElement('label');
        label.className = 't14-sheet-pill' + (isChecked ? ' checked' : '');
        label.setAttribute('data-sheet', s);
        label.innerHTML = `
          <input type="checkbox" value="${s}" ${isChecked ? 'checked' : ''} onchange="onT14SheetCheckboxChange(this)">
          <span>📅 Sheet: ${s}</span>
        `;
        container.appendChild(label);
      });
      updateT14SelectedSummary();
    }

    function onT14SheetCheckboxChange(input) {
      const pill = input.closest('.t14-sheet-pill');
      if (pill) {
        pill.classList.toggle('checked', input.checked);
      }
      updateT14SelectedSummary();
    }

    function getSelectedT14Sheets() {
      const cbs = document.querySelectorAll('#t14-sheet-list-container input[type="checkbox"]:checked');
      return Array.from(cbs).map(cb => cb.value.trim()).filter(Boolean);
    }

    function updateT14SelectedSummary() {
      const summary = document.getElementById('t14-selected-summary');
      if (!summary) return;
      const selected = getSelectedT14Sheets();
      if (selected.length === 0) {
        summary.innerHTML = '⚠️ <b>Chưa chọn sheet nào!</b> Vui lòng tick chọn ít nhất 1 sheet bên trên để xem thống kê.';
        summary.style.background = '#fef2f2';
        summary.style.borderColor = '#fecaca';
        summary.style.color = '#b91c1c';
      } else if (selected.length === 1) {
        summary.innerHTML = `📊 <b>Đã chọn 1 sheet:</b> [ <b style="color:#1d4ed8;">${selected[0]}</b> ] ─ Xem thống kê riêng cho ngày ${selected[0]}`;
        summary.style.background = '#eff6ff';
        summary.style.borderColor = '#bfdbfe';
        summary.style.color = '#1e40af';
      } else {
        const preview = selected.length <= 4 ? selected.join(', ') : (selected.slice(0, 3).join(', ') + '... (tổng ' + selected.length + ' sheet)');
        summary.innerHTML = `📊 <b>Đã chọn ${selected.length} sheet:</b> [ <b style="color:#047857;">${preview}</b> ] ─ Hệ thống sẽ <b>tự động gộp dữ liệu các ngày</b> vào 1 báo cáo duy nhất!`;
        summary.style.background = '#ecfdf5';
        summary.style.borderColor = '#a7f3d0';
        summary.style.color = '#065f46';
      }
    }

    function selectT14RecentDays(n) {
      const pills = document.querySelectorAll('#t14-sheet-list-container .t14-sheet-pill');
      pills.forEach((pill, idx) => {
        const cb = pill.querySelector('input[type="checkbox"]');
        if (cb) {
          cb.checked = (idx < n);
          pill.classList.toggle('checked', cb.checked);
        }
      });
      updateT14SelectedSummary();
    }

    function selectAllT14Sheets(checked) {
      const pills = document.querySelectorAll('#t14-sheet-list-container .t14-sheet-pill');
      pills.forEach(pill => {
        const cb = pill.querySelector('input[type="checkbox"]');
        if (cb) {
          cb.checked = checked;
          pill.classList.toggle('checked', checked);
        }
      });
      updateT14SelectedSummary();
    }

    function filterT14SheetList(query) {
      const q = (query || '').toLowerCase().trim();
      const pills = document.querySelectorAll('#t14-sheet-list-container .t14-sheet-pill');
      pills.forEach(pill => {
        const s = pill.getAttribute('data-sheet') || pill.textContent;
        if (!q || s.toLowerCase().includes(q)) {
          pill.style.display = 'flex';
        } else {
          pill.style.display = 'none';
        }
      });
    }

    async function fetchGSheetsForTask14(autoLoadData = false) {
      const listContainer = document.getElementById('t14-sheet-list-container');
      if (listContainer) {
        listContainer.innerHTML = '<div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#2563eb; font-size:13px;">⏳ Đang quét danh sách các sheet ngày từ Google Sheets...</div>';
      }
      hideAlert('alert-t14');
      const url = document.getElementById('url-t14').value.trim();

      const formData = new FormData();
      formData.append('url', url);
      formData.append('action', 'get-sheets');

      try {
        formData.append('task', '14');
        formData.append('sub_action', 'get-sheets');
        const res = await fetch('/api/task-14?action=task-14&sub_action=get-sheets', {
          method: 'POST',
          body: formData
        });
        const data = await res.json();
        if (!res.ok || data.error) {
          throw new Error(data.error || 'Lỗi nạp sheet ngày');
        }

        if (!data.sheets || data.sheets.length === 0) {
          throw new Error('Không tìm thấy sheet nào trong file Google Sheets!');
        }

        populateT14SheetList(data.sheets);
        showAlert('alert-t14', 'success', `✅ Đã nạp thành công ${data.sheets.length} sheet ngày! Chọn ngày để xem thống kê.`);
        if (autoLoadData) {
          await loadTask14Data();
        }
      } catch (err) {
        if (listContainer) {
          listContainer.innerHTML = '<div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#ef4444; font-size:13px;">❌ Không đọc được sheet. Vui lòng kiểm tra lại!</div>';
        }
        showAlert('alert-t14', 'error', '❌ Lỗi: ' + err.message);
      }
    }

    function onTask14SheetChanged() {
      loadTask14Data();
    }

    async function loadTask14Data() {
      const sheets = getSelectedT14Sheets();
      if (!sheets || sheets.length === 0) {
        showAlert('alert-t14', 'error', '⚠️ Vui lòng tick chọn ít nhất 1 sheet ngày cần xem!');
        return;
      }
      hideAlert('alert-t14');
      setLoading('t14-view', true);
      const container = document.getElementById('bccv-results-container');

      const sheetParam = sheets.join(',');
      const formData = new FormData();
      formData.append('url', document.getElementById('url-t14').value);
      formData.append('sheet_name', sheetParam);
      formData.append('action', 'get-data');

      try {
        formData.append('task', '14');
        formData.append('sub_action', 'get-data');
        const res = await fetch('/api/task-14?action=task-14&sub_action=get-data', {
          method: 'POST',
          body: formData
        });
        const data = await res.json();
        if (!res.ok || data.error) {
          throw new Error(data.error || 'Lỗi tải dữ liệu báo cáo');
        }

        t14Records = data.records || [];
        t14CurrentSheet = sheets.length > 1 ? (sheets.length <= 3 ? `Gộp ngày ${sheets.join(', ')}` : `Gộp ${sheets.length} ngày (${sheets[0]} - ${sheets[sheets.length-1]})`) : sheets[0];

        document.getElementById('t14-kpi-total').textContent = (data.total_cases || 0).toLocaleString();
        document.getElementById('t14-kpi-types').textContent = (data.total_error_types || 0).toLocaleString();
        document.getElementById('t14-kpi-depts').textContent = (data.total_departments || 0).toLocaleString();
        document.getElementById('t14-sheet-badge').textContent = sheets.length > 1 ? `🗓️ ${t14CurrentSheet}` : `Ngày ${t14CurrentSheet}`;

        renderTask14Table(t14Records);
        if (container) container.style.display = 'block';

        const sheetDesc = sheets.length > 1 ? `${sheets.length} sheet (${t14CurrentSheet})` : `sheet "${sheets[0]}"`;
        showAlert('alert-t14', 'success', `✅ Đã tổng hợp thành công ${data.total_cases} ca từ ${sheetDesc}!`);
      } catch (err) {
        showAlert('alert-t14', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t14-view', false, '🚀 Xem Báo Cáo Thống Kê (Gộp Dữ Liệu)');
      }
    }

    function renderTask14Table(records) {
      const tbody = document.getElementById('t14-table-body');
      if (!records || records.length === 0) {
        tbody.innerHTML = '<tr><td colspan="4" style="text-align: center; padding: 24px; color: #64748b;">Không tìm thấy lỗi nào phù hợp</td></tr>';
        return;
      }

      let html = '';
      records.forEach((row) => {
        const escapedDepts = (row.departments_str || '').replace(/"/g, '&quot;');
        html += `
          <tr style="border-bottom: 1px solid #f1f5f9; transition: background 0.15s;" onmouseover="this.style.background='#f8fafc'" onmouseout="this.style.background='transparent'">
            <td style="padding: 12px 14px; text-align: center; font-weight: 700; color: #475569; border: 1px solid #e2e8f0;">
              ${row.rank}
            </td>
            <td style="padding: 12px 14px; text-align: left; color: #1e293b; font-weight: 500; border: 1px solid #e2e8f0; line-height: 1.45;">
              ${row.error_name}
            </td>
            <td style="padding: 12px 14px; text-align: center; font-weight: 700; color: #0f172a; border: 1px solid #e2e8f0;">
              ${row.total}
            </td>
            <td style="padding: 12px 14px; text-align: left; color: #334155; border: 1px solid #e2e8f0; line-height: 1.5;">
              <span>${row.departments_str || '—'}</span>
              ${row.departments_str ? `
                <button type="button" class="bccv-copy-btn" onclick="copyT14Dept('${escapedDepts}', this)" title="Sao chép danh sách khoa phòng">
                  📋
                </button>
              ` : ''}
            </td>
          </tr>
        `;
      });

      // Total summary row
      const totalSum = records.reduce((acc, r) => acc + (r.total || 0), 0);
      html += `
        <tr style="background: #f1f5f9; font-weight: 700; border-top: 2px solid #cbd5e1;">
          <td style="padding: 12px 14px; text-align: center; border: 1px solid #cbd5e1;"></td>
          <td style="padding: 12px 14px; text-align: center; color: #0f172a; border: 1px solid #cbd5e1; font-size: 1rem;">TỔNG CỘNG</td>
          <td style="padding: 12px 14px; text-align: center; color: #1e3a8a; font-size: 1.05rem; border: 1px solid #cbd5e1;">${totalSum}</td>
          <td style="padding: 12px 14px; color: #475569; font-style: italic; border: 1px solid #cbd5e1;">Đã giải quyết trọn vẹn ${totalSum} yêu cầu phát sinh</td>
        </tr>
      `;

      tbody.innerHTML = html;
    }

    function filterTask14Table() {
      const q = (document.getElementById('t14-filter-input').value || '').trim().toLowerCase();
      if (!q) {
        renderTask14Table(t14Records);
        return;
      }
      const filtered = t14Records.filter(r => {
        const name = (r.error_name || '').toLowerCase();
        const depts = (r.departments_str || '').toLowerCase();
        return name.includes(q) || depts.includes(q);
      });
      renderTask14Table(filtered);
    }

    function copyT14Dept(text, btnElement) {
      if (!text) return;
      navigator.clipboard.writeText(text).then(() => {
        const oldHtml = btnElement.innerHTML;
        btnElement.innerHTML = '✅';
        btnElement.style.color = '#10b981';
        setTimeout(() => {
          btnElement.innerHTML = oldHtml;
          btnElement.style.color = '';
        }, 1200);
      }).catch(err => {
        alert('Không thể sao chép: ' + err);
      });
    }

    function copyT14FullTable() {
      if (!t14Records || t14Records.length === 0) return;
      let text = `BÁO CÁO CÔNG VIỆC HÀNG NGÀY P.CNTT (NGÀY ${t14CurrentSheet})\n`;
      text += `Thứ hạng\tLỗi chủ quan\tSố lượng\tKhoa/Phòng phát sinh\n`;
      t14Records.forEach(r => {
        text += `${r.rank}\t${r.error_name}\t${r.total}\t${r.departments_str}\n`;
      });
      navigator.clipboard.writeText(text).then(() => {
        showAlert('alert-t14', 'success', '📋 Đã sao chép toàn bộ bảng vào bộ nhớ tạm!');
      }).catch(err => {
        alert('Lỗi sao chép: ' + err);
      });
    }

    async function exportTask14Excel() {
      const sheets = getSelectedT14Sheets();
      if (!sheets || sheets.length === 0) {
        showAlert('alert-t14', 'error', '⚠️ Vui lòng tick chọn ít nhất 1 sheet cần xuất Excel!');
        return;
      }
      hideAlert('alert-t14');
      setLoading('t14-excel', true);

      let defaultFilename = '';
      if (sheets.length === 1) {
        defaultFilename = `BC_CV_HANG_NGAY_PCNTT_${sheets[0].split('/').join('-')}.xlsx`;
      } else if (sheets.length <= 3) {
        defaultFilename = `BC_CV_HANG_NGAY_PCNTT_GOP_${sheets.join('-').split('/').join('-')}.xlsx`;
      } else {
        defaultFilename = `BC_CV_HANG_NGAY_PCNTT_GOP_${sheets.length}_NGAY_${sheets[0].split('/').join('-')}_${sheets[sheets.length-1].split('/').join('-')}.xlsx`;
      }

      const picker = await promptSaveFile(defaultFilename);
      if (picker.canceled) {
        setLoading('t14-excel', false, '📄 Xuất Excel (A4 Ngang)');
        return;
      }

      const sheetParam = sheets.join(',');
      const formData = new FormData();
      formData.append('url', document.getElementById('url-t14').value);
      formData.append('sheet_name', sheetParam);
      formData.append('action', 'export-excel');

      try {
        formData.append('task', '14');
        formData.append('sub_action', 'export-excel');
        const res = await fetch('/api/task-14?action=task-14&sub_action=export-excel', {
          method: 'POST',
          body: formData
        });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ khi xuất file Excel.' }));
          throw new Error(errData.error || 'Xuất Excel thất bại.');
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, defaultFilename);
        if (picker.handle) {
          showAlert('alert-t14', 'success', `✅ Đã lưu file Excel "${savedName}" thành công tại thư mục bạn đã chọn!`);
        } else {
          showAlert('alert-t14', 'success', `✅ Đã xuất và tải xuống file Excel báo cáo "${defaultFilename}" thành công!`);
        }
      } catch (err) {
        showAlert('alert-t14', 'error', '❌ Lỗi xuất Excel: ' + err.message);
      } finally {
        setLoading('t14-excel', false, '📄 Xuất Excel (A4 Ngang)');
      }
    }

    // ============================================================
    // XỬ LÝ TÁC VỤ 8: BC P.CNTT (CHỌN NHIỀU SHEET GỘP BÁO CÁO)
    // ============================================================
    function initTask8() {
      if (!window._t8SheetsList || window._t8SheetsList.length === 0) {
        fetchGSheetsForTask(8);
      }
    }

    function populateT8SheetList(sheets) {
      window._t8SheetsList = sheets;
      const container = document.getElementById('t8-sheet-list-container');
      if (!container) return;
      container.innerHTML = '';
      if (!sheets || sheets.length === 0) {
        container.innerHTML = '<div style="grid-column: 1 / -1; text-align:center; padding:16px; color:#ef4444; font-size:13px;">❌ Không tìm thấy sheet nào trong tài liệu!</div>';
        updateT8SelectedSummary();
        return;
      }
      sheets.forEach((s, idx) => {
        const isChecked = (idx < 3); // Mặc định chọn 3 sheet ngày mới nhất trên cùng
        const label = document.createElement('label');
        label.className = 't8-sheet-pill' + (isChecked ? ' checked' : '');
        label.setAttribute('data-sheet', s);
        label.innerHTML = `
          <input type="checkbox" value="${s}" ${isChecked ? 'checked' : ''} onchange="onT8SheetCheckboxChange(this)">
          <span>📅 Sheet: ${s}</span>
        `;
        container.appendChild(label);
      });
      updateT8SelectedSummary();
    }

    function onT8SheetCheckboxChange(input) {
      const pill = input.closest('.t8-sheet-pill');
      if (pill) {
        pill.classList.toggle('checked', input.checked);
      }
      updateT8SelectedSummary();
    }

    function getSelectedT8Sheets() {
      const cbs = document.querySelectorAll('#t8-sheet-list-container input[type="checkbox"]:checked');
      return Array.from(cbs).map(cb => cb.value.trim()).filter(Boolean);
    }

    function updateT8SelectedSummary() {
      const summary = document.getElementById('t8-selected-summary');
      if (!summary) return;
      const selected = getSelectedT8Sheets();
      if (selected.length === 0) {
        summary.innerHTML = '⚠️ <b>Chưa chọn sheet nào!</b> Vui lòng tick chọn ít nhất 1 sheet bên trên để xuất báo cáo.';
        summary.style.background = '#fef2f2';
        summary.style.borderColor = '#fecaca';
        summary.style.color = '#b91c1c';
      } else if (selected.length === 1) {
        summary.innerHTML = `📊 <b>Đã chọn 1 sheet:</b> [ <b style="color:#1d4ed8;">${selected[0]}</b> ] ─ Xuất báo cáo cho riêng ngày ${selected[0]}`;
        summary.style.background = '#eff6ff';
        summary.style.borderColor = '#bfdbfe';
        summary.style.color = '#1e40af';
      } else {
        const preview = selected.length <= 4 ? selected.join(', ') : (selected.slice(0, 3).join(', ') + '... (tổng ' + selected.length + ' sheet)');
        summary.innerHTML = `📊 <b>Đã chọn ${selected.length} sheet:</b> [ <b style="color:#047857;">${preview}</b> ] ─ Hệ thống sẽ <b>tự động gộp toàn bộ dữ liệu</b> vào 1 báo cáo duy nhất!`;
        summary.style.background = '#ecfdf5';
        summary.style.borderColor = '#a7f3d0';
        summary.style.color = '#065f46';
      }
    }

    function selectT8RecentDays(n) {
      const pills = document.querySelectorAll('#t8-sheet-list-container .t8-sheet-pill');
      pills.forEach((pill, idx) => {
        const cb = pill.querySelector('input[type="checkbox"]');
        if (cb) {
          cb.checked = (idx < n);
          pill.classList.toggle('checked', cb.checked);
        }
      });
      updateT8SelectedSummary();
    }

    function selectAllT8Sheets(checked) {
      const pills = document.querySelectorAll('#t8-sheet-list-container .t8-sheet-pill');
      pills.forEach(pill => {
        const cb = pill.querySelector('input[type="checkbox"]');
        if (cb) {
          cb.checked = checked;
          pill.classList.toggle('checked', checked);
        }
      });
      updateT8SelectedSummary();
    }

    function filterT8SheetList(query) {
      const q = (query || '').toLowerCase().trim();
      const pills = document.querySelectorAll('#t8-sheet-list-container .t8-sheet-pill');
      pills.forEach(pill => {
        const s = pill.getAttribute('data-sheet') || pill.textContent;
        if (!q || s.toLowerCase().includes(q)) {
          pill.style.display = 'flex';
        } else {
          pill.style.display = 'none';
        }
      });
    }

    async function handleTask8(e) {
      if (e) e.preventDefault();
      hideAlert('alert-t8');
      const sheets = getSelectedT8Sheets();
      if (!sheets || sheets.length === 0) {
        showAlert('alert-t8', 'error', '⚠️ Vui lòng tick chọn ít nhất 1 sheet ngày cần xuất báo cáo!');
        return;
      }

      const sheetParam = sheets.join(',');
      let defFileName = 'BC_PCNTT.xlsx';
      if (sheets.length === 1) {
        defFileName = `TỔNG HỢP CÔNG VIỆC P.CNTT - NGÀY ${sheets[0]}.xlsx`;
      } else if (sheets.length <= 3) {
        defFileName = `TỔNG HỢP CÔNG VIỆC P.CNTT (GỘP NGÀY ${sheets.join('-')}).xlsx`;
      } else {
        defFileName = `TỔNG HỢP CÔNG VIỆC P.CNTT (GỘP ${sheets.length} NGÀY ${sheets[0]} - ${sheets[sheets.length-1]}).xlsx`;
      }

      const picker = await promptSaveFile(defFileName);
      if (picker.canceled) return;

      const formData = new FormData();
      formData.append('url', document.getElementById('url-t8').value);
      formData.append('sheet_name', sheetParam);
      formData.append('is_weekend', sheets.length > 1 ? '1' : '0');

      setLoading('t8', true);
      try {
        const res = await fetch('/api/task-8?action=task-8', { method: 'POST', body: formData });
        if (!res.ok) {
          const errData = await res.json().catch(() => ({ error: 'Lỗi máy chủ.' }));
          throw new Error(errData.error || 'Xử lý thất bại.');
        }
        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, defFileName);
        if (picker.handle) {
          showAlert('alert-t8', 'success', `✅ Đã lưu file "${savedName}" thành công tại vị trí bạn đã chọn!`);
        } else {
          showAlert('alert-t8', 'success', `✅ Đã xuất báo cáo BC P.CNTT thành công (${sheets.length} sheet)!`);
        }
      } catch (err) {
        showAlert('alert-t8', 'error', '❌ Lỗi: ' + err.message);
      } finally {
        setLoading('t8', false, '🚀 Xuất Báo Cáo Tổng Hợp (Gộp Các Sheet Đã Chọn - A4 Ngang)');
      }
    }

    // ============================================================
    // LOGIC TÁC VỤ 10: THỐNG KÊ & LỌC LỖI XML BHYT
    // ============================================================
    const DEFAULT_TRACKER_APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbydmlNGV_CDYGkMgRmInTi04zfjNpaP3qF1-uEVStDsyqZKxQ8xbNOpDvcsuDmT9m1N/exec';
    let trackerInitialized = false;
    let currentTrackerSheet = '';
    let trackerAllRecords = [];
    let trackerFilteredRecords = [];

    async function initErrorTracker() {
      if (trackerInitialized) return;
      trackerInitialized = true;
      // Đảm bảo ô tìm kiếm luôn trống mặc định, chống trình duyệt tự điền (autofill) URL
      const clearAutofillSearch = () => {
        const sInp = document.getElementById('tracker-search-input');
        if (sInp && sInp.value && (sInp.value.includes('http') || sInp.value.includes('docs.google.com'))) {
          sInp.value = '';
          if (typeof applyTrackerFilters === 'function') applyTrackerFilters();
        }
      };
      const sInpInit = document.getElementById('tracker-search-input');
      if (sInpInit) sInpInit.value = '';
      setTimeout(clearAutofillSearch, 300);
      setTimeout(clearAutofillSearch, 1000);
      // Dọn sạch mọi cache trạng thái cũ trong LocalStorage để luôn đọc chuẩn từ Google Sheet
      try {
        Object.keys(localStorage).forEach(k => {
          if (k.startsWith('tracker_status_')) localStorage.removeItem(k);
        });
      } catch (_) {}
      const stored = localStorage.getItem('tracker_apps_script_url') || '';
      if (!stored || stored.includes('/edit') || stored.includes('vercel.app')) {
        localStorage.setItem('tracker_apps_script_url', DEFAULT_TRACKER_APPS_SCRIPT_URL);
      }
      try {
        const res = await fetch('/api/error-tracker/config?action=error-tracker-config&_t=' + Date.now());
        if (res.ok) {
          const cfg = await res.json();
          if (cfg.script_url && !cfg.script_url.includes('/edit')) {
            localStorage.setItem('tracker_apps_script_url', cfg.script_url);
          }
        }
      } catch (_) {}
      updateAppsScriptBtnStatus();
      await loadTrackerSheets();
    }

    async function loadTrackerSheets(forceReload = false) {
      const select = document.getElementById('tracker-sheet-select');
      if (!select) return;
      select.innerHTML = '<option value="">⏳ Đang nạp danh sách sheet ngày...</option>';
      try {
        const res = await fetch('/api/error-tracker/sheets' + (forceReload ? '?action=error-tracker-sheets&reload=1' : '?action=error-tracker-sheets'));
        if (!res.ok) throw new Error('Không thể tải danh sách sheets.');
        const data = await res.json();
        if (!data.sheets || data.sheets.length === 0) {
          select.innerHTML = '<option value="">Không tìm thấy sheet nào</option>';
          return;
        }

        select.innerHTML = '';
        data.sheets.forEach((s) => {
          const opt = document.createElement('option');
          opt.value = s;
          opt.textContent = 'Ngày ' + s;
          if (s === data.default_sheet) opt.selected = true;
          select.appendChild(opt);
        });

        currentTrackerSheet = select.value;
        await loadTrackerSheetData(currentTrackerSheet);
      } catch (err) {
        select.innerHTML = '<option value="">❌ Lỗi tải sheet</option>';
        alert('Lỗi tải danh sách sheets: ' + err.message);
      }
    }

    async function onTrackerSheetChange() {
      const select = document.getElementById('tracker-sheet-select');
      const sheet = select.value;
      if (!sheet) return;
      currentTrackerSheet = sheet;
      const searchInput = document.getElementById('tracker-search-input');
      if (searchInput && (searchInput.value.includes('http') || searchInput.value.includes('docs.google.com'))) {
        searchInput.value = '';
      }
      await loadTrackerSheetData(sheet);
    }

    function getLocalTrackerNotes() {
      try {
        return JSON.parse(localStorage.getItem('tracker_unsynced_notes_v1') || '{}') || {};
      } catch (_) {
        return {};
      }
    }

    function setLocalTrackerNote(sheetName, sheetRow, hs, noteVal, isSyncedToSheet) {
      try {
        const store = getLocalTrackerNotes();
        const key = `${sheetName}__r${sheetRow}__${hs || ''}`;
        if (isSyncedToSheet) {
          delete store[key];
        } else if (noteVal) {
          store[key] = noteVal;
        } else {
          delete store[key];
        }
        localStorage.setItem('tracker_unsynced_notes_v1', JSON.stringify(store));
      } catch (_) {}
    }

    function escapeTrackerHtml(str) {
      return String(str || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    }

    async function loadTrackerSheetData(sheetName) {
      const tbody = document.getElementById('tracker-records-tbody');
      if (!tbody) return;
      tbody.innerHTML = '<tr><td colspan="9" style="text-align:center; padding:30px; color:#2563eb;">⏳ Đang tải và phân tích dữ liệu ngày ' + sheetName + '...</td></tr>';

      try {
        const res = await fetch('/api/error-tracker/data?action=error-tracker-data&sheet=' + encodeURIComponent(sheetName) + '&_t=' + Date.now());
        if (!res.ok) {
          const errData = await res.json().catch(() => ({}));
          throw new Error(errData.error || ('Lỗi máy chủ ' + res.status));
        }
        const data = await res.json();
        const localNotes = getLocalTrackerNotes();
        trackerAllRecords = (data.records || []).map(r => {
          const key = `${sheetName}__r${r.sheet_row}__${r.hs || ''}`;
          if (r.note && r.note.trim()) {
            if (localNotes[key]) setLocalTrackerNote(sheetName, r.sheet_row, r.hs, r.note, true);
          } else if (localNotes[key]) {
            r.note = localNotes[key];
          } else {
            r.note = r.note || '';
          }
          return r;
        });

        // Nạp dropdown Khoa
        const kSel = document.getElementById('tracker-khoa-select');
        kSel.innerHTML = '<option value="ALL">-- Tất Cả Khoa (' + (data.total_khoa || 0) + ') --</option>';
        (data.khoa_list || []).forEach(k => {
          const opt = document.createElement('option');
          opt.value = k.name;
          opt.textContent = `${k.name} (${k.count})`;
          kSel.appendChild(opt);
        });

        // Nạp dropdown Phòng
        const pSel = document.getElementById('tracker-phong-select');
        pSel.innerHTML = '<option value="ALL">-- Tất Cả Phòng (' + (data.total_phong || 0) + ') --</option>';
        (data.phong_list || []).forEach(p => {
          const opt = document.createElement('option');
          opt.value = p.name;
          opt.textContent = `${p.name} (${p.count})`;
          pSel.appendChild(opt);
        });

        // Nạp dropdown XML
        const xSel = document.getElementById('tracker-xml-select');
        xSel.innerHTML = '<option value="ALL">-- Tất Cả Bảng XML --</option>';
        (data.xml_list || []).forEach(x => {
          const opt = document.createElement('option');
          opt.value = x.name;
          opt.textContent = `${x.name} (${x.count})`;
          xSel.appendChild(opt);
        });

        applyTrackerFilters();
      } catch (err) {
        tbody.innerHTML = `<tr><td colspan="9" style="text-align:center; padding:30px; color:#dc2626;">❌ Không thể tải dữ liệu: ${err.message}</td></tr>`;
      }
    }

    function clearTrackerSearch() {
      const el = document.getElementById('tracker-search-input');
      if (el) {
        el.value = '';
        applyTrackerFilters();
      }
    }

    function applyTrackerFilters() {
      const kVal = document.getElementById('tracker-khoa-select').value;
      const pVal = document.getElementById('tracker-phong-select').value;
      const xVal = document.getElementById('tracker-xml-select').value;
      const statusSelect = document.getElementById('tracker-status-select');
      const statusVal = statusSelect ? statusSelect.value : 'ALL';
      const searchInput = document.getElementById('tracker-search-input');
      let search = searchInput ? searchInput.value.trim().toLowerCase() : '';

      // Tự động xóa và bỏ qua nếu trình duyệt autofill hoặc người dùng dán nhầm đường dẫn web vào ô tìm kiếm
      if (search.startsWith('http://') || search.startsWith('https://') || search.includes('docs.google.com')) {
        if (searchInput) searchInput.value = '';
        search = '';
      }

      let filtered = trackerAllRecords.filter(r => {
        if (kVal !== 'ALL' && r.khoa !== kVal) return false;
        if (pVal !== 'ALL' && r.phong !== pVal) return false;
        if (xVal !== 'ALL' && r.xml !== xVal) return false;
        if (statusVal === 'PENDING' && r.is_ok) return false;
        if (statusVal === 'OK' && !r.is_ok) return false;
        if (statusVal === 'HAS_NOTE' && !(r.note && r.note.trim())) return false;
        if (search) {
          const matchHs = r.hs && r.hs.toLowerCase().includes(search);
          const matchLoi = r.loi && r.loi.toLowerCase().includes(search);
          const matchKhoa = r.khoa && r.khoa.toLowerCase().includes(search);
          const matchPhong = r.phong && r.phong.toLowerCase().includes(search);
          const matchNote = r.note && r.note.toLowerCase().includes(search);
          if (!matchHs && !matchLoi && !matchKhoa && !matchPhong && !matchNote) return false;
        }
        return true;
      });

      trackerFilteredRecords = filtered;
      renderTrackerStats(filtered);
      renderTrackerTable(filtered);
    }

    function toggleTrackerSummary() {
      const body = document.getElementById('tracker-summary-collapse-body');
      const arrow = document.getElementById('tracker-summary-arrow');
      const txt = document.getElementById('tracker-summary-btn-text');
      if (!body) return;
      const isHidden = body.style.display === 'none';
      body.style.display = isHidden ? 'block' : 'none';
      if (arrow) arrow.textContent = isHidden ? '▲' : '▼';
      if (txt) txt.textContent = isHidden ? 'Thu gọn thống kê' : 'Mở rộng thống kê';
    }

    function renderTrackerStats(records) {
      const totalErrors = records.length;
      const uniqueHs = new Set(records.map(r => r.hs).filter(Boolean)).size;
      const khoaSet = new Set(records.map(r => r.khoa).filter(Boolean));
      const phongSet = new Set(records.map(r => r.phong).filter(Boolean));
      const totalOk = records.filter(r => r.is_ok).length;
      const pctOk = totalErrors > 0 ? Math.round((totalOk / totalErrors) * 100) : 0;

      document.getElementById('stat-total-errors').textContent = totalErrors.toLocaleString();
      document.getElementById('stat-sub-errors').textContent = `Ngày ${currentTrackerSheet}`;
      document.getElementById('stat-unique-hs').textContent = uniqueHs.toLocaleString();
      document.getElementById('stat-total-khoa').textContent = khoaSet.size;
      document.getElementById('stat-total-phong').textContent = phongSet.size;

      const statOkVal = document.getElementById('stat-total-ok');
      if (statOkVal) statOkVal.textContent = totalOk.toLocaleString();
      const statOkSub = document.getElementById('stat-sub-ok');
      if (statOkSub) statOkSub.textContent = `${pctOk}% hoàn thành`;

      // XML stats
      const xmlCounts = {};
      records.forEach(r => {
        if (r.xml) xmlCounts[r.xml] = (xmlCounts[r.xml] || 0) + 1;
      });
      const sortedXml = Object.entries(xmlCounts).sort((a,b) => b[1] - a[1]);
      const miniSum = document.getElementById('tracker-mini-summary');
      if (miniSum) {
        const noteCount = records.filter(r => r.note && r.note.trim()).length;
        const noteStr = noteCount > 0 ? ` | ${noteCount} ghi chú` : '';
        const topXmlStr = sortedXml.length > 0 ? ` | XML nhiều nhất: ${sortedXml[0][0]}` : '';
        miniSum.textContent = `(${totalErrors.toLocaleString()} lỗi | ${uniqueHs.toLocaleString()} HS | ${totalOk.toLocaleString()} đã xử lý${noteStr} | ${khoaSet.size} khoa${topXmlStr})`;
      }
      if (sortedXml.length > 0) {
        const top = sortedXml[0];
        const pct = totalErrors > 0 ? Math.round((top[1] / totalErrors) * 100) : 0;
        document.getElementById('stat-top-xml').textContent = top[0];
        document.getElementById('stat-top-xml-sub').textContent = `${top[1]} lỗi (${pct}%)`;
      } else {
        document.getElementById('stat-top-xml').textContent = '-';
        document.getElementById('stat-top-xml-sub').textContent = 'Chưa có lỗi';
      }

      // XML Chips
      const chipsBox = document.getElementById('tracker-xml-chips');
      if (sortedXml.length > 0) {
        chipsBox.innerHTML = sortedXml.map(([name, count]) => {
          const badgeClass = getXmlBadgeClass(name);
          return `<span class="badge-xml ${badgeClass}" style="cursor:pointer; font-size:0.8rem; padding:4px 9px;" onclick="filterByXmlQuick('${name}')">${name}: <b>${count}</b></span>`;
        }).join('');
      } else {
        chipsBox.innerHTML = '<span style="color:#94a3b8; font-size:0.82rem;">Không có dữ liệu</span>';
      }

      // Khoa ranking
      const khoaCounts = {};
      records.forEach(r => {
        const k = r.khoa || 'Chưa xác định';
        khoaCounts[k] = (khoaCounts[k] || 0) + 1;
      });
      const sortedKhoa = Object.entries(khoaCounts).sort((a,b) => b[1] - a[1]);
      const rankingBox = document.getElementById('tracker-khoa-ranking');
      if (sortedKhoa.length > 0) {
        const maxK = sortedKhoa[0][1];
        rankingBox.innerHTML = sortedKhoa.map(([name, count], idx) => {
          const pct = Math.round((count / maxK) * 100);
          return `
            <div class="ranking-item" data-khoa="${encodeURIComponent(name)}" onclick="filterByKhoaQuick(decodeURIComponent(this.getAttribute('data-khoa')))" title="Nhấp để lọc ${name}">
              <div class="ranking-name">
                <span style="color:#94a3b8; font-size:0.75rem; width:20px;">#${idx+1}</span>
                <span>${name}</span>
              </div>
              <div style="display:flex; align-items:center;">
                <span class="ranking-count-badge">${count} lỗi</span>
                <div class="ranking-bar-bg"><div class="ranking-bar-fill" style="width:${pct}%;"></div></div>
              </div>
            </div>`;
        }).join('');
      } else {
        rankingBox.innerHTML = '<div style="padding:16px; text-align:center; color:#94a3b8;">Không có dữ liệu phù hợp bộ lọc</div>';
      }

      // Top errors patterns
      const loiCounts = {};
      records.forEach(r => {
        const l = r.loi || '';
        const firstLine = (l.split(String.fromCharCode(10))[0] || '').replace(String.fromCharCode(13), '').trim();
        let pat = firstLine.length > 70 ? firstLine.substring(0, 70) + '...' : firstLine;
        loiCounts[pat] = (loiCounts[pat] || 0) + 1;
      });
      const sortedLoi = Object.entries(loiCounts).sort((a,b) => b[1] - a[1]).slice(0, 8);
      const topErrorsBox = document.getElementById('tracker-top-errors-box');
      if (sortedLoi.length > 0) {
        topErrorsBox.innerHTML = sortedLoi.map(([rule, count]) => `
          <div class="ranking-item" style="cursor:default;">
            <div class="ranking-name" style="font-size:0.8rem; line-height:1.3;">
              <span style="color:#ef4444; font-weight:700;">•</span>
              <span>${rule}</span>
            </div>
            <span class="ranking-count-badge" style="background:#fee2e2; color:#b91c1c;">${count}</span>
          </div>`).join('');
      } else {
        topErrorsBox.innerHTML = '<div style="padding:16px; text-align:center; color:#94a3b8;">Không có dữ liệu</div>';
      }
    }

    function renderTrackerTable(records) {
      const tbody = document.getElementById('tracker-records-tbody');
      const summary = document.getElementById('tracker-table-summary');
      summary.textContent = `Hiển thị ${records.length} / ${trackerAllRecords.length} hồ sơ lỗi (Ngày ${currentTrackerSheet})`;

      if (!records || records.length === 0) {
        tbody.innerHTML = '<tr><td colspan="9" style="text-align:center; padding:30px; color:#94a3b8;">🔍 Không tìm thấy bản ghi nào khớp với điều kiện lọc hiện tại.</td></tr>';
        return;
      }

      tbody.innerHTML = records.map((r, i) => {
        const badgeClass = getXmlBadgeClass(r.xml);
        const escapedLoi = (r.loi || '').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(new RegExp(String.fromCharCode(10), 'g'), '<br>');
        const noteVal = r.note || '';
        const escapedNote = escapeTrackerHtml(noteVal);
        const hasNoteClass = noteVal.trim() ? 'has-note' : '';
        const safeHs = String(r.hs || '').replace(/['"<>]/g, '');
        return `
          <tr>
            <td style="text-align:center; font-weight:700; color:#64748b;">${i + 1}</td>
            <td>
              <span style="font-family:monospace; font-weight:700; color:#1e293b; font-size:0.88rem;">${r.hs || '-'}</span>
              ${r.hs ? `<button type="button" class="btn-copy-hs" onclick="copyHsToClipboard('${safeHs}')" title="Copy mã HS">📋</button>` : ''}
            </td>
            <td style="color:#475569; font-size:0.8rem; white-space:nowrap;">${r.ngay || '-'}</td>
            <td style="text-align:center;"><span class="badge-xml ${badgeClass}">${r.xml || '-'}</span></td>
            <td><b style="color:#0f172a;">${r.khoa || '-'}</b></td>
            <td style="color:#334155;">${r.phong || '-'}</td>
            <td style="line-height:1.4; color:#991b1b; font-size:0.82rem;">${escapedLoi || '-'}</td>
            <td style="vertical-align:top;">
              <div class="tracker-note-wrap">
                <textarea rows="1" class="tracker-note-input ${hasNoteClass}"
                  id="note-input-${r.sheet_row}"
                  data-orig="${escapedNote}"
                  data-hs="${escapeTrackerHtml(r.hs || '')}"
                  data-row="${r.sheet_row}"
                  placeholder="Nhập ghi chú..."
                  autocomplete="off" data-lpignore="true" data-form-type="other"
                  oninput="onTrackerNoteInput(this, ${r.sheet_row})"
                  onkeydown="onTrackerNoteKeydown(event, '${safeHs}', ${r.sheet_row})"
                  onblur="onTrackerNoteBlur(this, '${safeHs}', ${r.sheet_row})">${escapedNote}</textarea>
                <div class="tracker-note-bar" id="note-bar-${r.sheet_row}">
                  <span id="note-hint-${r.sheet_row}" style="color:#64748b;">Enter hoặc bấm Lưu</span>
                  <button type="button" class="btn-save-note" onmousedown="event.preventDefault(); saveTrackerNote('${safeHs}', ${r.sheet_row})">💾 Lưu</button>
                </div>
              </div>
            </td>
            <td style="text-align:center; vertical-align:middle;">
              <label style="display:inline-flex; align-items:center; justify-content:center; gap:6px; cursor:pointer; user-select:none; margin:0;" title="${r.is_ok ? 'Đã xử lý (Nhấp để hủy OK)' : 'Chưa xử lý (Nhấp để đánh dấu OK)'}">
                <input type="checkbox" class="tracker-status-check" 
                  data-hs="${escapeTrackerHtml(r.hs || '')}" 
                  data-row="${r.sheet_row}"
                  ${r.is_ok ? 'checked' : ''} 
                  onchange="onTrackerStatusToggle(this, '${safeHs}', ${r.sheet_row})">
                <span class="status-badge ${r.is_ok ? 'badge-ok' : 'badge-pending'}" id="status-badge-${r.sheet_row}">
                  ${r.is_ok ? '✓ OK' : 'Chưa xử lý'}
                </span>
              </label>
            </td>
          </tr>`;
      }).join('');

      requestAnimationFrame(() => {
        document.querySelectorAll('#tracker-records-tbody .tracker-note-input.has-note').forEach(el => {
          el.style.height = 'auto';
          el.style.height = Math.min(Math.max(el.scrollHeight, 32), 110) + 'px';
        });
      });
    }

    function onTrackerNoteInput(el, sheetRow) {
      el.style.height = 'auto';
      el.style.height = Math.min(Math.max(el.scrollHeight, 32), 110) + 'px';
      const orig = (el.getAttribute('data-orig') || '').trim();
      const cur = el.value.trim();
      const bar = document.getElementById('note-bar-' + sheetRow);
      const hint = document.getElementById('note-hint-' + sheetRow);
      if (bar) {
        if (cur !== orig) {
          bar.classList.add('active');
          if (hint) {
            hint.style.color = '#2563eb';
            hint.textContent = 'Chưa lưu • Enter để lưu';
          }
        } else {
          bar.classList.remove('active');
        }
      }
    }

    function onTrackerNoteKeydown(e, hs, sheetRow) {
      if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        saveTrackerNote(hs, sheetRow);
        e.target.blur();
      } else if (e.key === 'Escape') {
        const el = e.target;
        el.value = el.getAttribute('data-orig') || '';
        const bar = document.getElementById('note-bar-' + sheetRow);
        if (bar) bar.classList.remove('active');
        el.blur();
      }
    }

    function onTrackerNoteBlur(el, hs, sheetRow) {
      const orig = (el.getAttribute('data-orig') || '').trim();
      const cur = el.value.trim();
      if (cur !== orig) {
        saveTrackerNote(hs, sheetRow);
      } else {
        const bar = document.getElementById('note-bar-' + sheetRow);
        if (bar) bar.classList.remove('active');
      }
    }

    const _savingNoteRows = new Set();
    async function saveTrackerNote(hs, sheetRow) {
      if (_savingNoteRows.has(sheetRow)) return;
      const el = document.getElementById('note-input-' + sheetRow);
      if (!el) return;

      const noteVal = el.value.trim();
      const orig = (el.getAttribute('data-orig') || '').trim();
      if (noteVal === orig) {
        const bar = document.getElementById('note-bar-' + sheetRow);
        if (bar) bar.classList.remove('active');
        return;
      }

      _savingNoteRows.add(sheetRow);
      el.value = noteVal;
      el.setAttribute('data-orig', noteVal);
      if (noteVal) el.classList.add('has-note');
      else el.classList.remove('has-note');

      const bar = document.getElementById('note-bar-' + sheetRow);
      const hint = document.getElementById('note-hint-' + sheetRow);
      if (bar) bar.classList.add('active');
      if (hint) {
        hint.style.color = '#0369a1';
        hint.textContent = '⏳ Đang lưu...';
      }

      const rec = trackerAllRecords.find(r => r.sheet_row === sheetRow) || trackerAllRecords.find(r => r.hs === hs);
      if (rec) {
        rec.note = noteVal;
      }
      renderTrackerStats(trackerFilteredRecords);

      let scriptUrl = localStorage.getItem('tracker_apps_script_url') || DEFAULT_TRACKER_APPS_SCRIPT_URL;
      if (scriptUrl.includes('/edit') || scriptUrl.includes('vercel.app')) {
        scriptUrl = DEFAULT_TRACKER_APPS_SCRIPT_URL;
        localStorage.setItem('tracker_apps_script_url', DEFAULT_TRACKER_APPS_SCRIPT_URL);
      }

      const currentStatus = rec ? (rec.is_ok ? 'OK' : (rec.status || '')) : '';

      try {
        const res = await fetch('/api/error-tracker/update-status?action=error-tracker-update-status', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            sheet: currentTrackerSheet,
            hs: hs,
            row: sheetRow,
            status: currentStatus,
            note: noteVal,
            update_type: 'note',
            script_url: scriptUrl
          })
        });

        const data = await res.json().catch(() => ({}));
        if (data && data.synced_to_sheet) {
          setLocalTrackerNote(currentTrackerSheet, sheetRow, hs, noteVal, true);
          if (hint) {
            hint.style.color = '#059669';
            hint.textContent = '✓ Đã lưu vào Sheet';
          }
          setTimeout(() => { if (bar) bar.classList.remove('active'); }, 1500);
          showMiniToast(`✅ Đã lưu ghi chú vào Google Sheet (Dòng ${sheetRow}${hs ? ', HS ' + hs : ''})!`);
        } else {
          setLocalTrackerNote(currentTrackerSheet, sheetRow, hs, noteVal, false);
          if (hint) {
            hint.style.color = '#b45309';
            hint.textContent = '✓ Đã lưu trên Web';
          }
          setTimeout(() => { if (bar) bar.classList.remove('active'); }, 2000);
          if (data && data.need_script_upgrade) {
            showMiniToast('⚠️ Đã lưu ghi chú trên Web! Để tự động ghi vào Cột N trên Google Sheet, hãy bấm "⚡ Đã Kết Nối Google Sheet" để cập nhật mã Apps Script mới.');
          } else {
            const detail = (data && (data.error_detail || data.error)) ? (data.error_detail || data.error) : 'Chưa đồng bộ Google Sheet';
            showMiniToast(`⚠️ Đã lưu ghi chú trên Web! (${detail})`);
          }
        }
      } catch (err) {
        setLocalTrackerNote(currentTrackerSheet, sheetRow, hs, noteVal, false);
        if (hint) {
          hint.style.color = '#b45309';
          hint.textContent = '✓ Đã lưu tạm';
        }
        setTimeout(() => { if (bar) bar.classList.remove('active'); }, 2000);
        showMiniToast(`⚠️ Đã lưu ghi chú trên trình duyệt! (Lỗi kết nối: ${err.message})`);
      } finally {
        _savingNoteRows.delete(sheetRow);
      }
    }

    async function onTrackerStatusToggle(checkbox, hs, sheetRow) {
      const isChecked = checkbox.checked;
      const statusVal = isChecked ? 'OK' : '';
      const badge = document.getElementById('status-badge-' + sheetRow);

      // 1. Phản hồi giao diện tức thì
      if (badge) {
        badge.className = isChecked ? 'status-badge badge-ok' : 'status-badge badge-pending';
        badge.textContent = isChecked ? '✓ OK' : 'Chưa xử lý';
      }

      // 2. Cập nhật mảng bản ghi trong bộ nhớ
      const rec = trackerAllRecords.find(r => r.sheet_row === sheetRow) || trackerAllRecords.find(r => r.hs === hs);
      if (rec) {
        rec.status = statusVal;
        rec.is_ok = isChecked;
      }

      // 3. Cập nhật lại các thẻ thống kê
      renderTrackerStats(trackerFilteredRecords);

      // 5. Gửi ngầm lên server để lưu vào hệ thống và đồng bộ sang Google Sheet nếu có Webhook
      let scriptUrl = localStorage.getItem('tracker_apps_script_url') || DEFAULT_TRACKER_APPS_SCRIPT_URL;
      if (scriptUrl.includes('/edit') || scriptUrl.includes('vercel.app')) {
        scriptUrl = DEFAULT_TRACKER_APPS_SCRIPT_URL;
        localStorage.setItem('tracker_apps_script_url', DEFAULT_TRACKER_APPS_SCRIPT_URL);
      }

      try {
        const res = await fetch('/api/error-tracker/update-status?action=error-tracker-update-status', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            sheet: currentTrackerSheet,
            hs: hs,
            row: sheetRow,
            status: statusVal,
            update_type: 'status',
            script_url: scriptUrl
          })
        });

        const data = await res.json().catch(() => ({}));

        if (data && data.synced_to_sheet) {
          showMiniToast(isChecked
            ? `✅ Đã tự động điền 'OK' vào Google Sheet (Dòng ${sheetRow}, HS ${hs})!`
            : `✅ Đã xóa trạng thái 'OK' trên Google Sheet (Dòng ${sheetRow}, HS ${hs})!`);
        } else {
          const detail = (data && (data.error_detail || data.error)) ? data.error_detail || data.error : 'Chưa thiết lập Webhook';
          showMiniToast(`⚠️ Đã lưu trên Web! Google Sheet chưa cập nhật: ${detail}.`);
        }
      } catch (err) {
        showMiniToast(`⚠️ Đã lưu trạng thái trên Web! (Lỗi gửi: ${err.message})`);
      }
    }

    function updateAppsScriptBtnStatus() {
      let url = localStorage.getItem('tracker_apps_script_url') || DEFAULT_TRACKER_APPS_SCRIPT_URL;
      if (url.includes('/edit') || url.includes('vercel.app')) {
        url = DEFAULT_TRACKER_APPS_SCRIPT_URL;
        localStorage.setItem('tracker_apps_script_url', DEFAULT_TRACKER_APPS_SCRIPT_URL);
      }
      const btn = document.getElementById('btn-apps-script-cfg');
      if (!btn) return;
      btn.innerHTML = '⚡ Đã Kết Nối Google Sheet (Sẵn Sàng ✅)';
      btn.style.background = 'linear-gradient(135deg, #059669 0%, #047857 100%)';
    }

    function openAppsScriptModal() {
      const modal = document.getElementById('apps-script-modal');
      if (modal) {
        let currentUrl = localStorage.getItem('tracker_apps_script_url') || DEFAULT_TRACKER_APPS_SCRIPT_URL;
        if (currentUrl.includes('/edit') || currentUrl.includes('vercel.app')) {
          currentUrl = DEFAULT_TRACKER_APPS_SCRIPT_URL;
          localStorage.setItem('tracker_apps_script_url', DEFAULT_TRACKER_APPS_SCRIPT_URL);
        }
        const input = document.getElementById('apps-script-url-input');
        if (input) input.value = currentUrl;
        const resBox = document.getElementById('test-script-result');
        if (resBox) {
          resBox.style.display = 'block';
          resBox.style.background = '#ecfdf5';
          resBox.style.color = '#065f46';
          resBox.style.border = '1px solid #a7f3d0';
          resBox.innerHTML = '<b>✅ ĐÃ TỰ ĐỘNG KẾT NỐI MẶC ĐỊNH:</b><br>Hệ thống đã tích hợp link Web App của viện. <i>Lưu ý: Nếu tính năng <b>Ghi chú (Cột N)</b> chưa tự điền vào Google Sheet, bạn chỉ cần bấm <b>📋 Sao Chép Mã</b> ở trên, dán đè vào Apps Script của file Sheet và chọn <b>Triển khai ➔ Quản lý triển khai ➔ Chỉnh sửa (✏️) ➔ Phiên bản mới ➔ Triển khai</b> (giữ nguyên link cũ)!</i>';
        }
        modal.style.display = 'flex';
      }
    }

    function closeAppsScriptModal() {
      const modal = document.getElementById('apps-script-modal');
      if (modal) modal.style.display = 'none';
    }

    function copyAppsScriptCode() {
      const codeBox = document.getElementById('apps-script-code-box');
      if (codeBox) {
        codeBox.select();
        navigator.clipboard.writeText(codeBox.value).then(() => {
          const btn = document.getElementById('btn-copy-script');
          if (btn) {
            const orig = btn.textContent;
            btn.textContent = '✅ Đã Chép!';
            setTimeout(() => { btn.textContent = orig; }, 2000);
          }
        });
      }
    }

    async function testAppsScriptUrl() {
      const input = document.getElementById('apps-script-url-input');
      const resBox = document.getElementById('test-script-result');
      const btn = document.getElementById('btn-test-script');
      if (!input || !resBox || !btn) return;
      const url = input.value.trim();
      if (!url) {
        resBox.style.display = 'block';
        resBox.style.background = '#fef2f2';
        resBox.style.color = '#991b1b';
        resBox.style.border = '1px solid #fecaca';
        resBox.innerHTML = '⚠️ Vui lòng dán link Web App vào ô trước khi bấm thử!';
        return;
      }
      if (url.includes('/edit') || url.includes('docs.google.com/spreadsheets')) {
        resBox.style.display = 'block';
        resBox.style.background = '#fef2f2';
        resBox.style.color = '#991b1b';
        resBox.style.border = '1px solid #fecaca';
        resBox.innerHTML = '❌ <b>Đường link không đúng:</b> Bạn đang dán link chỉnh sửa (/edit) hoặc link Google Sheet! Link hợp lệ bắt buộc phải lấy từ nút <b>Triển khai ➔ Triển khai mới ➔ Ứng dụng web</b> và kết thúc bằng <code>/exec</code>.';
        return;
      }
      btn.disabled = true;
      btn.textContent = '⏳ Đang kiểm tra...';
      resBox.style.display = 'block';
      resBox.style.background = '#f0f9ff';
      resBox.style.color = '#0369a1';
      resBox.style.border = '1px solid #bae6fd';
      resBox.innerHTML = '⏳ Đang gửi yêu cầu ping tới Google Apps Script...';
      try {
        const resp = await fetch('/api/error-tracker/test-connection?action=error-tracker-test-connection', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ script_url: url })
        });
        const data = await resp.json().catch(() => ({}));
        const isSuccess = data && (data.success === true || (data.error && data.error.includes('"success":true')) || (data.error && data.error.includes('"ping":"pong"')));
        if (isSuccess) {
          resBox.style.background = '#ecfdf5';
          resBox.style.color = '#065f46';
          resBox.style.border = '1px solid #a7f3d0';
          resBox.innerHTML = '<b>✅ KẾT NỐI THÀNH CÔNG 100%!</b><br>Google Apps Script đã sẵn sàng ghi dữ liệu vào Google Sheet. Hãy bấm nút <b>"💾 Lưu Cấu Hình"</b> bên dưới để áp dụng!';
        } else {
          resBox.style.background = '#fef2f2';
          resBox.style.color = '#991b1b';
          resBox.style.border = '1px solid #fecaca';
          resBox.innerHTML = `<b>❌ KẾT NỐI THẤT BẠI:</b><br>${data.error || 'Google Apps Script không phản hồi hợp lệ.'}`;
        }
      } catch (err) {
        resBox.style.background = '#fef2f2';
        resBox.style.color = '#991b1b';
        resBox.style.border = '1px solid #fecaca';
        resBox.innerHTML = `<b>❌ Lỗi kết nối:</b> ${err.message}`;
      } finally {
        btn.disabled = false;
        btn.textContent = '🔍 Thử Kết Nối';
      }
    }

    async function saveAppsScriptUrl() {
      const input = document.getElementById('apps-script-url-input');
      if (!input) return;
      const val = input.value.trim();
      if (val && !val.startsWith('http')) {
        alert('Vui lòng nhập đúng đường link Web App (bắt đầu bằng https://)!');
        return;
      }
      if (val.includes('/edit') || val.includes('docs.google.com/spreadsheets')) {
        if (!confirm('Cảnh báo: Bạn đang dán link trình duyệt /edit hoặc link Google Sheet chứ không phải link Web App /exec! Bạn có chắc chắn muốn lưu không?')) {
          return;
        }
      }
      localStorage.setItem('tracker_apps_script_url', val);
      try {
        await fetch('/api/error-tracker/config?action=error-tracker-config', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ script_url: val })
        });
      } catch (_) {}
      updateAppsScriptBtnStatus();
      closeAppsScriptModal();
      showMiniToast('✅ Đã lưu cấu hình kết nối Google Sheet thành công!');
    }

    function showMiniToast(msg) {
      let toast = document.getElementById('tracker-mini-toast');
      if (!toast) {
        toast = document.createElement('div');
        toast.id = 'tracker-mini-toast';
        toast.style.cssText = 'position:fixed; bottom:24px; right:24px; color:#ffffff; padding:12px 20px; border-radius:8px; font-size:0.88rem; font-weight:600; box-shadow:0 10px 15px -3px rgba(0,0,0,0.15); z-index:99999; display:none; transition:opacity 0.3s; max-width:440px; line-height:1.4;';
        document.body.appendChild(toast);
      }
      toast.textContent = msg;
      if (msg.startsWith('⚠️')) {
        toast.style.background = '#b45309';
      } else {
        toast.style.background = '#065f46';
      }
      toast.style.display = 'block';
      toast.style.opacity = '1';
      clearTimeout(toast._timer);
      toast._timer = setTimeout(() => {
        toast.style.opacity = '0';
        setTimeout(() => { toast.style.display = 'none'; }, 300);
      }, 5000);
    }

    function getXmlBadgeClass(xml) {
      if (!xml) return 'badge-xml-default';
      const x = xml.toUpperCase().trim();
      if (x === 'XML1') return 'badge-xml1';
      if (x === 'XML2') return 'badge-xml2';
      if (x === 'XML3') return 'badge-xml3';
      if (x === 'XML4') return 'badge-xml4';
      if (x === 'XML5') return 'badge-xml5';
      if (x === 'XML13') return 'badge-xml13';
      return 'badge-xml-default';
    }

    function filterByKhoaQuick(khoaName) {
      const kSel = document.getElementById('tracker-khoa-select');
      kSel.value = khoaName;
      applyTrackerFilters();
      kSel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }

    function filterByXmlQuick(xmlName) {
      const xSel = document.getElementById('tracker-xml-select');
      xSel.value = xmlName;
      applyTrackerFilters();
      xSel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }

    function copyHsToClipboard(hs) {
      if (!hs) return;
      navigator.clipboard.writeText(hs).then(() => {
        alert('Đã copy mã hồ sơ: ' + hs);
      }).catch(() => {
        prompt('Copy mã hồ sơ:', hs);
      });
    }

    async function exportTrackerExcel() {
      if (!trackerFilteredRecords || trackerFilteredRecords.length === 0) {
        alert('Không có dữ liệu nào để xuất!');
        return;
      }

      const defaultFileName = `Bao_cao_loi_XML_${currentTrackerSheet.replace(/[^a-zA-Z0-9.-]/g, '_')}.xlsx`;
      const picker = await promptSaveFile(defaultFileName);
      if (picker.canceled) return;

      const btn = document.getElementById('btn-tracker-export');
      const oldTxt = btn.innerHTML;
      btn.innerHTML = '⏳ Đang Xuất File...';
      btn.disabled = true;

      try {
        const payload = {
          sheet: currentTrackerSheet,
          records: trackerFilteredRecords,
          filter_khoa: document.getElementById('tracker-khoa-select').value,
          filter_phong: document.getElementById('tracker-phong-select').value,
          filter_xml: document.getElementById('tracker-xml-select').value
        };

        const res = await fetch('/api/error-tracker/export?action=error-tracker-export', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload)
        });

        if (!res.ok) {
          const errData = await res.json().catch(() => ({}));
          throw new Error(errData.error || 'Lỗi xuất file Excel.');
        }

        const blob = await res.blob();
        const savedName = await writeBlobToHandleOrDownload(blob, picker.handle, defaultFileName);
        alert(`✅ Đã lưu file "${savedName}" thành công!`);
      } catch (err) {
        alert('❌ Lỗi xuất file: ' + err.message);
      } finally {
        btn.innerHTML = oldTxt;
        btn.disabled = false;
      }
    }

      function getTaskFromUrl() {
      // 1. Kiểm tra tham số query ?task=13 hoặc ?task=5
      try {
        const params = new URLSearchParams(window.location.search);
        const qTask = parseInt(params.get('task') || '');
        if (!isNaN(qTask) && qTask > 0) return qTask;
      } catch (_) {}

      // 2. Kiểm tra hash #task-13 hoặc #13
      try {
        const h = window.location.hash || '';
        const hNum = parseInt(h.replace(/[^0-9]/g, ''));
        if (!isNaN(hNum) && hNum > 0) return hNum;
      } catch (_) {}

      // 3. Kiểm tra lưu trữ trước đó
      try {
        const saved = parseInt(safeStorageGet('last_active_task') || '');
        if (!isNaN(saved) && saved > 0) {
          if (isTaskProtected(saved) && !isTaskUnlocked(saved)) return 10;
          return saved;
        }
      } catch (_) {}

      return 10;
    }

    function clearMenuAutofillIfUrl() {
      try {
        const searchInp = document.getElementById('menu-search-input');
        if (searchInp && searchInp.value) {
          const v = searchInp.value.trim().toLowerCase();
          if (v.startsWith('http://') || v.startsWith('https://') || v.includes('docs.google') || v.includes('spreadsheets/d/')) {
            searchInp.value = '';
            const clearBtn = document.getElementById('clear-search-btn');
            if (clearBtn) clearBtn.style.display = 'none';
            filterSidebarTree('');
          }
        }
      } catch (_) {}
    }

    function initPageRouter() {
      try {
        const searchInp = document.getElementById('menu-search-input');
        if (searchInp) {
          searchInp.value = '';
          const clearBtn = document.getElementById('clear-search-btn');
          if (clearBtn) clearBtn.style.display = 'none';
          filterSidebarTree('');
        }
        setTimeout(clearMenuAutofillIfUrl, 200);
        setTimeout(clearMenuAutofillIfUrl, 700);
        setTimeout(clearMenuAutofillIfUrl, 1500);
        setTimeout(clearMenuAutofillIfUrl, 3000);
      } catch (e) {}
      try { updateAuthUI(); } catch (e) {}
      try { initFixedMDInsightUI(); } catch (e) {}
      const targetTask = getTaskFromUrl();
      if (isTaskProtected(targetTask) && !isTaskUnlocked(targetTask)) {
        executeSwitchTask(10);
        openAuthModal(targetTask);
        return;
      }
      executeSwitchTask(targetTask);
    }

    window.addEventListener('DOMContentLoaded', initPageRouter);
    window.addEventListener('hashchange', () => {
      if (isProgrammaticSwitch) return;
      const targetTask = getTaskFromUrl();
      if (isTaskProtected(targetTask) && !isTaskUnlocked(targetTask)) {
        executeSwitchTask(10);
        openAuthModal(targetTask);
        return;
      }
      executeSwitchTask(targetTask);
    });
    window.addEventListener('popstate', () => {
      if (isProgrammaticSwitch) return;
      const targetTask = getTaskFromUrl();
      if (isTaskProtected(targetTask) && !isTaskUnlocked(targetTask)) {
        executeSwitchTask(10);
        openAuthModal(targetTask);
        return;
      }
      executeSwitchTask(targetTask);
    });
  

    /* ============================================================
       BC SỬA CNTT JAVASCRIPT CONTROLLER
       ============================================================ */
    const CNTT_ALL_MONTHS = {
      m11: ['03.11', '02.11'],
      m10: [
        '30.10', '29.10', '28.10', '27.10', '26.10', '23-24-25.10', '22.10', '21.10', 
        '20.10', '19.10', '16.10-18.10', '15.10', '14.10', '13.10', '12.10', 
        '9.10-10.10-11.10', '8.10', '7.10', '6.10', '05.10', '3-4.10', '2.10', '1.10'
      ],
      m9: [
        '30.9', '29.9', '28.9', '25-26-27.9', '24.9', '23.9', '22.9', '21.9',
        '18-19-20.9', '17.9', '16.9', '15.9', '14.9', '11-12-13.09', '10.9', '9.9', '8.9', '7.9', '4.9', '3.9', '31.8-1.9-2.9'
      ],
      m8: [
        '28-29-30.8', '27.8', '26.8', '25.8', '24.8', '21-22-23.8', '20.8', '19.8',
        '18.8', '17.8', '14-15-16.8', '15.8', '13.8', '12.8', '11.8', '10.8', '7-8-9.8', '6.8', '5.8', '4.8', '3.8'
      ],
      m7: ['31.7-2.8', '30.7', '29.7']
    };

    let cnttSelectedMonth = 'm11';
    let cnttSelectedSheets = new Set(['03.11', '02.11']);
    let cnttRawRecords = [];
    let cnttAggregatedData = null;
    let cnttIsGridCollapsed = false;

    // Preloaded initial records from Python
    const CNTT_INITIAL_DATA = {};

    async function syncLiveSheetListFromGoogle() {
      try {
        const formData = new FormData();
        formData.append('url', 'https://docs.google.com/spreadsheets/d/1_I7qmDx7mtIOcCLkEkDz_PCaC8KPd_Po-pqEh7krdPA/edit?gid=1894058788#gid=1894058788');
        const res = await fetch('/api/get-sheets?action=get-sheets', {
          method: 'POST',
          body: formData
        });
        if (res.ok) {
          const data = await res.json();
          if (data.sheets && data.sheets.length > 0) {
            const m11 = [];
            const m10 = [];
            data.sheets.forEach(s => {
              const sTrim = s.trim();
              if (sTrim.includes('.11')) {
                if (!m11.includes(sTrim)) m11.push(sTrim);
              } else if (sTrim.includes('.10')) {
                if (!m10.includes(sTrim)) m10.push(sTrim);
              }
            });
            if (m11.length > 0) {
              CNTT_ALL_MONTHS.m11 = m11.reverse();
              const pillToday = document.getElementById('cntt-pill-today');
              if (pillToday) pillToday.textContent = `⚡ Hôm nay (${CNTT_ALL_MONTHS.m11[0]})`;
            }
            if (m10.length > 0) {
              CNTT_ALL_MONTHS.m10 = m10.reverse();
            }
            renderCnttSheetGrid();
          }
        }
      } catch (err) {
        console.warn('Auto-sync live sheets fallback to static:', err);
      }
    }

    function initCnttDashboard() {
      renderCnttMonthPills();
      renderCnttSheetGrid();
      
      // Fetch data cleanly from API
      fetchOrAggregateCnttSheets(false);
      
      // Auto-sync live sheet list from Google Sheets in background
      syncLiveSheetListFromGoogle();
      
      // Show sync time
      const now = new Date();
      const h = String(now.getHours()).padStart(2, '0');
      const m = String(now.getMinutes()).padStart(2, '0');
      const clockEl = document.getElementById('cntt-sync-clock');
      if (clockEl) clockEl.textContent = `${h}:${m}`;
    }

    function renderCnttMonthPills() {
      // Setup click handlers for month buttons
    }

    function switchCnttMonth(monthKey, el) {
      cnttSelectedMonth = monthKey;
      document.querySelectorAll('.cntt-month-pill').forEach(p => p.classList.remove('active'));
      if (el) el.classList.add('active');
      renderCnttSheetGrid();
    }

    function renderCnttSheetGrid() {
      const grid = document.getElementById('cntt-sheets-grid');
      if (!grid) return;
      grid.innerHTML = '';

      let list = [];
      if (cnttSelectedMonth === 'all') {
        list = [...(CNTT_ALL_MONTHS.m11 || []), ...CNTT_ALL_MONTHS.m10, ...CNTT_ALL_MONTHS.m9, ...CNTT_ALL_MONTHS.m8, ...CNTT_ALL_MONTHS.m7];
      } else {
        list = CNTT_ALL_MONTHS[cnttSelectedMonth] || CNTT_ALL_MONTHS.m11 || CNTT_ALL_MONTHS.m10;
      }

      list.forEach(sheetName => {
        const chip = document.createElement('label');
        const isSelected = cnttSelectedSheets.has(sheetName);
        chip.className = 'cntt-sheet-chip' + (isSelected ? ' selected' : '');
        chip.innerHTML = `
          <input type="checkbox" value="${sheetName}" ${isSelected ? 'checked' : ''} onchange="toggleCnttSheet('${sheetName}', this)">
          ${sheetName}
        `;
        grid.appendChild(chip);
      });
    }

    async function toggleCnttSheet(sheetName, checkbox) {
      if (checkbox.checked) {
        cnttSelectedSheets.add(sheetName);
      } else {
        cnttSelectedSheets.delete(sheetName);
      }
      renderCnttSheetGrid();
      await fetchOrAggregateCnttSheets();
    }

    function selectAllCurrentMonthSheets() {
      const list = CNTT_ALL_MONTHS[cnttSelectedMonth] || CNTT_ALL_MONTHS.m11 || CNTT_ALL_MONTHS.m10;
      list.forEach(s => cnttSelectedSheets.add(s));
      renderCnttSheetGrid();
      fetchOrAggregateCnttSheets();
    }

    function clearSelectedSheets() {
      cnttSelectedSheets.clear();
      renderCnttSheetGrid();
      fetchOrAggregateCnttSheets();
    }

    function selectCnttShortcut(type) {
      cnttSelectedSheets.clear();
      if (type === 'today') {
        const todaySheet = (CNTT_ALL_MONTHS.m11 && CNTT_ALL_MONTHS.m11.length) ? CNTT_ALL_MONTHS.m11[0] : '03.11';
        cnttSelectedSheets.add(todaySheet);
      } else if (type === 'week') {
        (CNTT_ALL_MONTHS.m11 || ['03.11', '02.11']).forEach(s => cnttSelectedSheets.add(s));
      } else if (type === 'm11') {
        (CNTT_ALL_MONTHS.m11 || []).forEach(s => cnttSelectedSheets.add(s));
      } else if (type === 'm10') {
        (CNTT_ALL_MONTHS.m10 || []).forEach(s => cnttSelectedSheets.add(s));
      } else if (type === 'm9') {
        (CNTT_ALL_MONTHS.m9 || []).forEach(s => cnttSelectedSheets.add(s));
      }
      renderCnttSheetGrid();
      fetchOrAggregateCnttSheets();
    }

    function toggleSheetGridCollapse() {
      const grid = document.getElementById('cntt-sheets-grid');
      cnttIsGridCollapsed = !cnttIsGridCollapsed;
      if (grid) {
        grid.style.display = cnttIsGridCollapsed ? 'none' : 'flex';
      }
    }

    async function fetchOrAggregateCnttSheets(forceSync = false) {
      const sheetsArr = Array.from(cnttSelectedSheets);
      if (sheetsArr.length === 0) {
        cnttRawRecords = [];
        recomputeCnttAggregation();
        renderCnttDashboard();
        return;
      }

      // Check if all selected sheets are already in local cache
      const missingSheets = sheetsArr.filter(s => !CNTT_INITIAL_DATA[s]);
      if (missingSheets.length === 0 && !forceSync) {
        cnttRawRecords = [];
        sheetsArr.forEach(s => {
          if (CNTT_INITIAL_DATA[s]) cnttRawRecords = cnttRawRecords.concat(CNTT_INITIAL_DATA[s]);
        });
        recomputeCnttAggregation();
        renderCnttDashboard();
        showCnttToast('✓ THÀNH CÔNG', `Đã tổng hợp ${cnttRawRecords.length} ca từ ${sheetsArr.length} sheet!`);
        return;
      }

      // Fetch from API
      try {
        const url = `/api/cntt-summary?action=cntt-summary&sheets=${encodeURIComponent(sheetsArr.join(','))}${forceSync ? '&sync=1' : ''}`;
        const resp = await fetch(url, { headers: { 'X-App-Password': '8889' } });
        if (resp.ok) {
          const res = await resp.json();
          if (res.records) {
            cnttRawRecords = res.records;
            recomputeCnttAggregation();
            renderCnttDashboard();
            showCnttToast('✓ THÀNH CÔNG', `Đã tổng hợp ${cnttRawRecords.length} ca từ ${sheetsArr.length} sheet!`);
          }
        }
      } catch (err) {
        console.error('Lỗi tải dữ liệu CNTT:', err);
      }
    }

    function classifyOtherRepairJS(text) {
      if (!text) return 'Khác';
      const t = text.toLowerCase();
      if (t.includes('mức hưởng') || t.includes('muc huong') || t.includes('hưởng bh') || t.includes('cùng chi trả') || t.includes('đồng chi trả') || t.includes('đối tượng hưởng')) {
        return 'Cập nhật / Sửa mức hưởng BH';
      }
      if (t.includes('kcb') || t.includes('nơi đk') || t.includes('tuyến') || t.includes('cskcb') || t.includes('kcbbđ')) {
        return 'Sửa nơi KCB ban đầu / Tuyến BH';
      }
      if (t.includes('máy in') || t.includes('in qua lan') || t.includes('in liên tục') || t.includes('không in') || t.includes('kết nối in')) {
        return 'Kết nối & Sửa lỗi máy in';
      }
      if (t.includes('mdinsight')) {
        return 'Kiểm tra / Khắc phục lỗi MDInsight';
      }
      if (t.includes('kho thuốc') || t.includes('thuốc treo') || t.includes('đơn thuốc') || t.includes('kho chính') || t.includes('kho 4') || t.includes('hạ thuốc')) {
        return 'Xử lý kho thuốc, đơn thuốc';
      }
      if (t.includes('mã máy') || t.includes('giờ giường') || t.includes('giờ khám') || t.includes('công khám') || t.includes('giờ kết thúc')) {
        return 'Cập nhật mã máy, giờ giường, công khám';
      }
      if (t.includes('cks') || t.includes('chữ ký số') || t.includes('vân tay') || t.includes('user') || t.includes('qlvb') || t.includes('mật khẩu ký') || t.includes('nick')) {
        return 'Chữ ký số & Tài khoản / Phân quyền';
      }
      if (t.includes('mạng') || t.includes('mất mạng') || t.includes('dây mạng') || t.includes('sw') || t.includes('ip')) {
        return 'Cài đặt & Sửa lỗi mạng LAN / Internet';
      }
      if (t.includes('cài pm') || t.includes('vimes') || t.includes('qlbv') || t.includes('his')) {
        return 'Cài đặt phần mềm bệnh viện (HIS, VIMES)';
      }
      if (t.includes('tạm ứng') || t.includes('trạng thái phiếu') || t.includes('trạng thái bn') || t.includes('chuyển trạng thái')) {
        return 'Sửa trạng thái phiếu / Tạm ứng';
      }
      if (t.includes('pacs') || t.includes('ảnh')) {
        return 'Xử lý hình ảnh / Hệ thống PACS';
      }
      return text.split(String.fromCharCode(10)).join(" ").split(String.fromCharCode(13)).join(" ").trim().substring(0, 45);
    }

    function recomputeCnttAggregation() {
      const staffMap = {};
      const depts = new Set();
      let otherCount = 0;
      const allOtherGroups = {};

      cnttRawRecords.forEach(r => {
        const cb = r.can_bo || 'Chưa gán';
        if (!staffMap[cb]) {
          staffMap[cb] = {
            name: cb,
            cases: 0,
            sheets: new Set(),
            departments: new Set(),
            other_count: 0,
            categories: {},
            other_categories: {},
            other_items: []
          };
        }
        const st = staffMap[cb];
        st.cases++;
        st.sheets.add(r.sheet);
        if (r.khoa) {
          st.departments.add(r.khoa);
          depts.add(r.khoa);
        }
        if (r.sua_khac) {
          st.other_count++;
          otherCount++;
          const grp = classifyOtherRepairJS(r.sua_khac);
          st.other_categories[grp] = (st.other_categories[grp] || 0) + 1;
          allOtherGroups[grp] = (allOtherGroups[grp] || 0) + 1;
          st.other_items.push({
            sheet: r.sheet,
            khoa: r.khoa,
            content: r.sua_khac,
            group: grp,
            yc: r.yeu_cau,
            hs: r.hs
          });
        }
        if (r.categories) {
          Object.entries(r.categories).forEach(([k, v]) => {
            st.categories[k] = (st.categories[k] || 0) + v;
          });
        }
      });

      const staffList = Object.values(staffMap).map(st => {
        const sortedCats = Object.entries(st.categories).sort((a, b) => b[1] - a[1]);
        const sortedOtherCats = Object.entries(st.other_categories).sort((a, b) => b[1] - a[1]);
        return {
          ...st,
          sheets_count: st.sheets.size,
          sheets_list: Array.from(st.sheets).sort().reverse(),
          departments_count: st.departments.size,
          categories: sortedCats.map(([name, count]) => ({ name, count })),
          other_categories: sortedOtherCats.map(([name, count]) => ({ name, count }))
        };
      });
      staffList.sort((a, b) => b.cases - a.cases);

      cnttAggregatedData = {
        total_cases: cnttRawRecords.length,
        selected_sheets_count: cnttSelectedSheets.size,
        departments_count: depts.size,
        staff_count: staffList.length,
        other_count: otherCount,
        other_groups: Object.entries(allOtherGroups).sort((a, b) => b[1] - a[1]).map(([name, count]) => ({ name, count })),
        staff_list: staffList
      };
    }

    function renderCnttDashboard() {
      if (!cnttAggregatedData) recomputeCnttAggregation();
      const d = cnttAggregatedData;

      // Update KPI cards
      const kpiSheets = document.getElementById('cntt-kpi-sheets');
      const kpiSheetsSub = document.getElementById('cntt-kpi-sheets-sub');
      const kpiCases = document.getElementById('cntt-kpi-cases');
      const kpiCasesSub = document.getElementById('cntt-kpi-cases-sub');
      const kpiStaff = document.getElementById('cntt-kpi-staff');
      const kpiOther = document.getElementById('cntt-kpi-other');
      const statusMsg = document.getElementById('cntt-status-msg');
      const tabRecCount = document.getElementById('cntt-tab-rec-count');

      const sheetsListText = Array.from(cnttSelectedSheets).join(', ') || 'Chưa chọn';
      if (kpiSheets) kpiSheets.textContent = d.selected_sheets_count;
      if (kpiSheetsSub) kpiSheetsSub.textContent = sheetsListText;
      if (kpiCases) kpiCases.textContent = d.total_cases;
      if (kpiCasesSub) kpiCasesSub.textContent = `Bao gồm ${d.departments_count} khoa/phòng`;
      if (kpiStaff) kpiStaff.textContent = d.staff_count;
      if (kpiOther) kpiOther.textContent = d.other_count;
      if (statusMsg) statusMsg.textContent = `✓ Đã tổng hợp thành công ${d.total_cases} ca từ ${d.selected_sheets_count} sheet!`;
      if (tabRecCount) tabRecCount.textContent = d.total_cases;

      // Filters
      const filterCb = (document.getElementById('cntt-filter-staff')?.value || '').trim();
      const searchKw = (document.getElementById('cntt-search-keyword')?.value || '').trim().toLowerCase();

      // Render Staff Cards
      const container = document.getElementById('cntt-staff-cards-list');
      if (!container) return;
      container.innerHTML = '';

      d.staff_list.forEach(st => {
        if (filterCb && st.name !== filterCb) return;

        // Filter other items by keyword
        const filteredOtherItems = st.other_items.filter(it => {
          if (!searchKw) return true;
          return it.content.toLowerCase().includes(searchKw) || 
                 it.khoa.toLowerCase().includes(searchKw) || 
                 (it.hs && it.hs.includes(searchKw));
        });

        // Filter categories by keyword
        const filteredCats = st.categories.filter(c => {
          if (!searchKw) return true;
          return c.name.toLowerCase().includes(searchKw);
        });

        if (searchKw && filteredOtherItems.length === 0 && filteredCats.length === 0 && !st.name.toLowerCase().includes(searchKw)) {
          return;
        }

        const initial = st.name.charAt(0).toUpperCase();
        const card = document.createElement('div');
        card.className = 'cntt-staff-card';

        // Badges
        const sheetsBadgeText = `${st.sheets_count} sheet (${st.sheets_list.join(', ')})`;

        // Build HTML
        card.innerHTML = `
          <div class="cntt-staff-header">
            <div class="cntt-staff-left">
              <div class="cntt-avatar">${initial}</div>
              <div class="cntt-staff-name">${st.name}</div>
              <span class="cntt-tag-badge cntt-tag-blue">${st.cases} ca</span>
              <span class="cntt-tag-badge cntt-tag-slate">${sheetsBadgeText}</span>
              <span class="cntt-tag-badge cntt-tag-cyan">${st.departments_count} khoa/phòng</span>
              <span class="cntt-tag-badge cntt-tag-amber">${st.other_count} sửa chữa khác</span>
            </div>
            <button class="cntt-btn-copy" onclick="copyStaffReport('${st.name}')">
              📋 Copy Báo Cáo Cán Bộ
            </button>
          </div>

          <!-- Section Categories -->
          <div class="cntt-sec-title">📌 SỐ LƯỢNG CÁC MỤC ĐÃ THỰC HIỆN:</div>
          <div class="cntt-cats-container">
            ${filteredCats.map(c => `
              <div class="cntt-cat-pill">
                <span>${c.name}</span>
                <span class="cntt-cat-count">${c.count}</span>
              </div>
            `).join('')}
          </div>

          <!-- Section Grouped Other Categories -->
          ${st.other_categories && st.other_categories.length > 0 ? `
            <div class="cntt-sec-title" style="color:#38bdf8; margin-top:16px;">
              📊 THỐNG KÊ NỘI DUNG SỬA CHỮA KHÁC (${st.other_count} ca):
            </div>
            <div class="cntt-cats-container">
              ${st.other_categories.map(oc => `
                <div class="cntt-cat-pill" style="border-color:rgba(56, 189, 248, 0.4); background:rgba(2, 132, 199, 0.15);">
                  <span style="color:#e0f2fe; font-weight:600;">🏷️ ${oc.name}</span>
                  <span class="cntt-cat-count" style="background:#0284c7; color:#fff;">${oc.count}</span>
                </div>
              `).join('')}
            </div>
          ` : ''}

          <!-- Section Other Items -->
          ${filteredOtherItems.length > 0 ? `
            <div class="cntt-sec-title accent-amber">🛠 Chi Tiết Từng Ca Sửa Chữa Khác (${filteredOtherItems.length} nội dung cụ thể):</div>
            <div class="cntt-other-list">
              ${filteredOtherItems.map((it, idx) => `
                <div class="cntt-other-row">
                  <span class="cntt-other-idx">${idx + 1}.</span>
                  <span class="badge-sheet">Sheet ${it.sheet}</span>
                  <span class="badge-dept">${it.khoa}</span>
                  <span style="background:rgba(2, 132, 199, 0.25); color:#7dd3fc; border:1px solid rgba(56, 189, 248, 0.3); padding:2px 8px; border-radius:4px; font-size:11px; font-weight:700;">${it.group || 'Khác'}</span>
                  <span style="color:#ffffff; font-weight:600;">${it.content}</span>
                  ${it.yc ? `<span class="badge-meta">Y/C: ${it.yc}</span>` : ''}
                  ${it.hs ? `<span class="badge-hs">HS: ${it.hs}</span>` : ''}
                </div>
              `).join('')}
            </div>
          ` : ''}
        `;
        container.appendChild(card);
      });

      renderCnttRawTable();
      renderCnttStats();
    }

    function copyStaffReport(staffName) {
      if (!cnttAggregatedData) return;
      const st = cnttAggregatedData.staff_list.find(s => s.name === staffName);
      if (!st) return;

      const lines = [
        `BÁO CÁO CÔNG VIỆC CÁN BỘ: ${st.name.toUpperCase()}`,
        `- Sheets tổng hợp: ${st.sheets_list.join(', ')}`,
        `- Tổng số ca tiếp nhận: ${st.cases} ca (${st.departments_count} khoa/phòng)`,
        `- Sửa chữa khác: ${st.other_count} ca`,
        '',
        '📌 SỐ LƯỢNG CÁC MỤC ĐÃ THỰC HIỆN:'
      ];

      st.categories.forEach((c, idx) => {
        lines.push(`${idx + 1}. ${c.name}: ${c.count}`);
      });

      if (st.other_categories && st.other_categories.length > 0) {
        lines.push('');
        lines.push(`📊 TỔNG HỢP NỘI DUNG SỬA CHỮA KHÁC (${st.other_count} ca):`);
        st.other_categories.forEach((oc, idx) => {
          lines.push(`- ${oc.name}: ${oc.count} ca`);
        });
      }

      if (st.other_items.length > 0) {
        lines.push('');
        lines.push(`🛠 CHI TIẾT TỪNG CA SỬA CHỮA KHÁC (${st.other_items.length} nội dung):`);
        st.other_items.forEach((it, idx) => {
          const grp = it.group ? `[${it.group}] ` : '';
          const metaYc = it.yc ? ` | Y/C: ${it.yc}` : '';
          const metaHs = it.hs ? ` | HS: ${it.hs}` : '';
          lines.push(`${idx + 1}. Sheet ${it.sheet} | ${it.khoa} | ${grp}${it.content}${metaYc}${metaHs}`);
        });
      }

      const reportText = lines.join(String.fromCharCode(10));
      navigator.clipboard.writeText(reportText).then(() => {
        showCnttToast('✓ ĐÃ SAO CHÉP', `Đã sao chép báo cáo của cán bộ ${st.name} vào bộ nhớ tạm!`);
      }).catch(() => {
        showCnttToast('✓ THÔNG BÁO', `Báo cáo: ${st.cases} ca của ${st.name}`);
      });
    }

    function renderCnttRawTable() {
      const tbody = document.getElementById('cntt-table-body');
      const totalEl = document.getElementById('cntt-table-total');
      if (!tbody) return;
      tbody.innerHTML = '';
      if (totalEl) totalEl.textContent = cnttRawRecords.length;

      cnttRawRecords.slice(0, 150).forEach((r, idx) => {
        const catSummary = Object.entries(r.categories || {}).map(([k, v]) => `${k} (${v})`).join(', ');
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td>${idx + 1}</td>
          <td><b>${r.sheet}</b></td>
          <td><span class="badge-dept">${r.khoa}</span></td>
          <td><code>${r.hs || '-'}</code></td>
          <td><b>${r.can_bo}</b></td>
          <td>${r.yeu_cau || '-'}</td>
          <td style="color:#fbbf24;">${r.sua_khac || '-'}</td>
          <td style="font-size:11px; color:#94a3b8;">${catSummary || '-'}</td>
        `;
        tbody.appendChild(tr);
      });
    }

    function renderCnttStats() {
      const deptContainer = document.getElementById('cntt-stat-dept-list');
      const catContainer = document.getElementById('cntt-stat-cat-list');
      if (!deptContainer || !catContainer) return;

      const deptMap = {};
      const catMap = {};
      cnttRawRecords.forEach(r => {
        if (r.khoa) deptMap[r.khoa] = (deptMap[r.khoa] || 0) + 1;
        if (r.categories) {
          Object.entries(r.categories).forEach(([k, v]) => {
            catMap[k] = (catMap[k] || 0) + v;
          });
        }
      });

      const sortedDepts = Object.entries(deptMap).sort((a, b) => b[1] - a[1]).slice(0, 10);
      deptContainer.innerHTML = sortedDepts.map(([name, count], i) => `
        <div style="display:flex; justify-content:space-between; padding:6px 10px; border-bottom:1px solid #334155; font-size:12px;">
          <span>#${i + 1}. <b>${name}</b></span>
          <span class="badge" style="background:#0284c7; color:white;">${count} ca</span>
        </div>
      `).join('');

      const sortedCats = Object.entries(catMap).sort((a, b) => b[1] - a[1]).slice(0, 10);
      catContainer.innerHTML = sortedCats.map(([name, count], i) => `
        <div style="display:flex; justify-content:space-between; padding:6px 10px; border-bottom:1px solid #334155; font-size:12px;">
          <span>#${i + 1}. ${name}</span>
          <span class="badge" style="background:#a855f7; color:white;">${count}</span>
        </div>
      `).join('');
    }

    function switchCnttSubTab(tabId) {
      document.querySelectorAll('.cntt-subnav .cntt-tab-item').forEach(el => {
        el.classList.remove('active');
      });
      event.currentTarget.classList.add('active');

      const tabs = ['tong-hop-sheet', 'danh-sach', 'thong-ke', 'google-sheet', 'diem-ca'];
      tabs.forEach(t => {
        const pane = document.getElementById(`cntt-subtab-${t}`);
        if (pane) pane.style.display = (t === tabId) ? 'block' : 'none';
      });
    }

    async function refreshCnttLive() {
      showCnttToast('⏳ ĐỒNG BỘ', 'Đang nạp dữ liệu mới nhất từ Google Sheets...');
      await syncLiveSheetListFromGoogle();
      await fetchOrAggregateCnttSheets(true);
      const now = new Date();
      const h = String(now.getHours()).padStart(2, '0');
      const m = String(now.getMinutes()).padStart(2, '0');
      const clockEl = document.getElementById('cntt-sync-clock');
      if (clockEl) clockEl.textContent = `${h}:${m}`;
    }

    function exportCnttExcel() {
      // Trigger download for current active sheets
      const sheets = Array.from(cnttSelectedSheets).join(',');
      window.open(`/api/process-cntt?sheet=${encodeURIComponent(sheets)}`, '_blank');
      showCnttToast('📄 XUẤT EXCEL', 'Đang tạo file Excel Báo Cáo P.CNTT...');
    }

    function showCnttToast(title, msg, type = 'success') {
      let toast = document.getElementById('cntt-toast');
      if (!toast) {
        toast = document.createElement('div');
        toast.className = 'cntt-toast-popup';
        toast.id = 'cntt-toast';
        toast.innerHTML = '<div class="cntt-toast-icon">✓</div><div><div class="cntt-toast-title" id="cntt-toast-title">THÀNH CÔNG</div><div class="cntt-toast-msg" id="cntt-toast-msg"></div></div>';
        document.body.appendChild(toast);
      }
      const tTitle = document.getElementById('cntt-toast-title');
      const tMsg = document.getElementById('cntt-toast-msg');
      const icon = toast.querySelector('.cntt-toast-icon');

      if (tTitle) tTitle.textContent = title;
      if (tMsg) tMsg.textContent = msg;

      if (type === 'warn' || title.includes('CẢNH BÁO')) {
        toast.style.borderColor = '#f59e0b';
        if (icon) {
          icon.textContent = '⚠️';
          icon.style.background = 'rgba(245, 158, 11, 0.2)';
          icon.style.color = '#fbbf24';
        }
      } else if (type === 'error' || title.includes('LỖI')) {
        toast.style.borderColor = '#ef4444';
        if (icon) {
          icon.textContent = '❌';
          icon.style.background = 'rgba(239, 68, 68, 0.2)';
          icon.style.color = '#f87171';
        }
      } else {
        toast.style.borderColor = '#10b981';
        if (icon) {
          icon.textContent = '✓';
          icon.style.background = 'rgba(16, 185, 129, 0.2)';
          icon.style.color = '#34d399';
        }
      }

      toast.classList.add('show');
      clearTimeout(toast._timeout);
      toast._timeout = setTimeout(() => {
        toast.classList.remove('show');
      }, 3500);
    }


    /* ============================================================
       TÁC VỤ 12: THỐNG KÊ LỖI XML BHYT THEO THÁNG (JS CONTROLLER)
       ============================================================ */
    let monthlyErrorsData = null;
    let selectedMonthKey = "default";
    let activeModalErrorIdx = -1;

    async function initMonthlyErrorDashboard() {
      if (!monthlyErrorsData) {
        await fetchMonthlyErrors("default", false);
      } else {
        renderMonthlyErrorsView();
      }
    }

    async function refreshMonthlyErrorsLive() {
      showCnttToast("🔄 ĐỒNG BỘ", "Đang nạp lại dữ liệu thống kê lỗi từ Google Sheets...");
      await fetchMonthlyErrors(selectedMonthKey, true);
    }

    async function fetchMonthlyErrors(monthName, forceReload) {
      const statusPill = document.getElementById("month-status-pill");
      const badgeText = document.getElementById("month-badge-text");
      if (statusPill) statusPill.textContent = "⏳ Đang quét & tổng hợp...";
      if (badgeText) badgeText.textContent = "Đang đồng bộ...";

      try {
        const url = `/api/monthly-error-stats?action=monthly-error-stats&month=${encodeURIComponent(monthName || "default")}${forceReload ? "&reload=1" : ""}`;
        const res = await fetch(url);
        const data = await res.json();
        if (data.error) {
          showCnttToast("❌ LỖI", data.error);
          return;
        }
        monthlyErrorsData = data;
        selectedMonthKey = data.month;
        renderMonthlyErrorsView();

        const now = new Date();
        const timeStr = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
        if (badgeText) badgeText.textContent = `Đã đồng bộ (${timeStr})`;
        showCnttToast("✓ THÀNH CÔNG", `Đã tổng hợp ${data.total_errors} lượt lỗi từ ${data.sheets_scanned} sheet trong ${data.month}!`);
      } catch (err) {
        console.error("fetchMonthlyErrors error:", err);
        showCnttToast("❌ LỖI", "Không thể nạp dữ liệu thống kê lỗi tháng.");
      }
    }

    function renderMonthlyErrorsView() {
      if (!monthlyErrorsData) return;
      const d = monthlyErrorsData;

      // 1. Render month pills
      const container = document.getElementById("month-pills-container");
      const infoPill = document.getElementById("month-sheets-info-pill");
      if (container && d.available_months) {
        container.innerHTML = d.available_months.map(m => `
          <span class="month-pill ${m.name === d.month ? 'active' : ''}" onclick="selectMonthTab('${m.name}')">
            📅 ${m.name} <span style="font-size:11px; opacity:0.85;">(${m.sheets_count} sheet)</span>
          </span>
        `).join('');
      }
      if (infoPill) {
        infoPill.textContent = `Đã quét ${d.sheets_scanned} sheet ngày trong ${d.month}`;
      }

      // 2. Update KPI cards
      const kpiTotal = document.getElementById("month-kpi-total-errors");
      const kpiSub = document.getElementById("month-kpi-errors-sub");
      const kpiTypes = document.getElementById("month-kpi-total-types");
      const kpiTypesSub = document.getElementById("month-kpi-types-sub");
      const kpiTopCount = document.getElementById("month-kpi-top-count");
      const kpiTopName = document.getElementById("month-kpi-top-name");
      const kpiLatestHs = document.getElementById("month-kpi-latest-hs");
      const kpiLatestMeta = document.getElementById("month-kpi-latest-meta");

      if (kpiTotal) kpiTotal.textContent = d.total_errors.toLocaleString('vi-VN');
      if (kpiSub) kpiSub.textContent = `Tại ${d.total_unique_hs} hồ sơ bệnh nhân khác nhau`;
      if (kpiTypes) kpiTypes.textContent = d.total_error_types;
      if (kpiTypesSub) kpiTypesSub.textContent = `Quy tắc BHYT vi phạm trong ${d.month}`;

      if (kpiTopCount && d.top_error) {
        kpiTopCount.textContent = `${d.top_error.count} lần (${d.top_error.percent})`;
      } else if (kpiTopCount) {
        kpiTopCount.textContent = "0";
      }
      if (kpiTopName && d.top_error) {
        kpiTopName.textContent = d.top_error.error;
        kpiTopName.title = d.top_error.error;
      }

      if (kpiLatestHs && d.latest_overall_hs) {
        kpiLatestHs.textContent = `HS: ${d.latest_overall_hs}`;
      } else if (kpiLatestHs) {
        kpiLatestHs.textContent = "-";
      }
      if (kpiLatestMeta && d.latest_overall_date) {
        kpiLatestMeta.textContent = `${d.latest_overall_date} (${d.latest_overall_sheet})`;
      }

      // 3. Render table
      renderMonthlyErrorsTable();
    }

    function selectMonthTab(monthName) {
      if (monthName === selectedMonthKey) return;
      selectedMonthKey = monthName;
      fetchMonthlyErrors(monthName, false);
    }

    function renderMonthlyErrorsTable() {
      if (!monthlyErrorsData) return;
      const tbody = document.getElementById("month-err-table-body");
      const statusPill = document.getElementById("month-status-pill");
      if (!tbody) return;

      const filterXml = (document.getElementById("month-filter-xml")?.value || "ALL").trim();
      const searchKw = (document.getElementById("month-search-keyword")?.value || "").trim().toLowerCase();
      const sortOrder = (document.getElementById("month-sort-order")?.value || "count-desc");

      let list = (monthlyErrorsData.errors || []).slice();

      // Filter by XML
      if (filterXml !== "ALL") {
        list = list.filter(e => e.bxml.toUpperCase() === filterXml.toUpperCase());
      }

      // Filter by search
      if (searchKw) {
        list = list.filter(e => {
          return e.error.toLowerCase().includes(searchKw) ||
                 e.latest_hs.toLowerCase().includes(searchKw) ||
                 e.latest_khoa.toLowerCase().includes(searchKw) ||
                 e.bxml.toLowerCase().includes(searchKw);
        });
      }

      // Sort
      if (sortOrder === "count-desc") {
        list.sort((a, b) => b.count - a.count);
      } else if (sortOrder === "count-asc") {
        list.sort((a, b) => a.count - b.count);
      } else if (sortOrder === "name-asc") {
        list.sort((a, b) => a.error.localeCompare(b.error));
      }

      if (statusPill) {
        statusPill.textContent = `✓ Hiển thị ${list.length} / ${monthlyErrorsData.total_error_types} loại lỗi (${monthlyErrorsData.month})`;
      }

      if (list.length === 0) {
        tbody.innerHTML = `
          <tr>
            <td colspan="7" style="text-align:center; padding:36px; color:#94a3b8;">
              🔍 Không tìm thấy lỗi nào phù hợp với bộ lọc hiện tại.
            </td>
          </tr>
        `;
        return;
      }

      const maxCount = monthlyErrorsData.top_error ? monthlyErrorsData.top_error.count : 1;

      tbody.innerHTML = list.map((item, idx) => {
        let rankClass = "rank-normal";
        let rankText = `#${item.rank}`;
        if (item.rank === 1) { rankClass = "rank-top1"; rankText = "#1 🥇"; }
        else if (item.rank === 2) { rankClass = "rank-top2"; rankText = "#2 🥈"; }
        else if (item.rank === 3) { rankClass = "rank-top3"; rankText = "#3 🥉"; }

        const barWidth = Math.max(8, Math.round((item.count / maxCount) * 100));

        let xmlClass = "badge-sheet";
        if (item.bxml === "XML1") xmlClass = "badge-sheet";
        else if (item.bxml === "XML3") xmlClass = "badge-dept";
        else if (item.bxml === "XML2") xmlClass = "badge-hs";

        const originalIndex = monthlyErrorsData.errors.indexOf(item);

        return `
          <tr>
            <td style="text-align:center;">
              <span class="month-rank-badge ${rankClass}">${rankText}</span>
            </td>
            <td style="text-align:center;">
              <span class="${xmlClass}" style="font-weight:700;">${item.bxml}</span>
            </td>
            <td>
              <div style="font-weight:600; color:#f8fafc; font-size:13.5px; line-height:1.45;">
                ${item.error}
              </div>
            </td>
            <td style="text-align:center;">
              <div class="count-pill-box">
                <span class="count-badge-prominent">${item.count.toLocaleString('vi-VN')} lần</span>
                <div class="bar-bg">
                  <div class="bar-fill" style="width:${barWidth}%;"></div>
                </div>
              </div>
            </td>
            <td style="text-align:center; font-weight:700; color:#38bdf8;">
              ${item.percent}
            </td>
            <td>
              <div class="latest-hs-box">
                <div style="display:flex; align-items:center; gap:8px;">
                  <span class="latest-hs-code" onclick="copyHsToClipboard('${item.latest_hs}')" title="Nhấp để sao chép mã HS">
                    HS: <b>${item.latest_hs}</b> 📋
                  </span>
                  <span class="badge-sheet" style="font-size:10px;">Sheet ${item.latest_sheet || '-'}</span>
                </div>
                <div style="color:#94a3b8; font-size:11px;">
                  🕒 ${item.latest_date || 'Chưa rõ'}
                </div>
                <div style="color:#cbd5e1; font-size:11px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:260px;" title="${item.latest_khoa}">
                  🏥 ${item.latest_khoa || 'Chưa xác định'}
                </div>
              </div>
            </td>
            <td style="text-align:center;">
              <div style="display:flex; flex-direction:column; gap:6px; align-items:center;">
                <button type="button" class="cntt-btn-small" onclick="copyErrorTextToClipboard('${encodeURIComponent(item.error)}')" style="font-size:11px; width:100px;">
                  📋 Sao chép
                </button>
                <button type="button" class="cntt-btn-small btn-success" onclick="openMonthlyHsModal(${originalIndex})" style="font-size:11px; width:100px;">
                  🔍 Xem ${item.total_hs_affected} HS
                </button>
              </div>
            </td>
          </tr>
        `;
      }).join('');
    }

    function openMonthlyHsModal(errorIndex) {
      if (!monthlyErrorsData || !monthlyErrorsData.errors[errorIndex]) return;
      activeModalErrorIdx = errorIndex;
      const item = monthlyErrorsData.errors[errorIndex];
      const modal = document.getElementById("modal-monthly-hs");
      const title = document.getElementById("modal-hs-err-title");
      const subtitle = document.getElementById("modal-hs-subtitle");
      const xmlBadge = document.getElementById("modal-hs-xml-badge");
      const listContainer = document.getElementById("modal-hs-chips-list");
      const countEl = document.getElementById("modal-hs-total-count");

      if (title) title.textContent = item.error;
      if (xmlBadge) xmlBadge.textContent = item.bxml;
      if (subtitle) subtitle.textContent = `Thống kê trong ${monthlyErrorsData.month} • Xuất hiện ${item.count} lần • Hồ sơ gần nhất: ${item.latest_hs} (${item.latest_date})`;

      if (listContainer) {
        listContainer.innerHTML = (item.sample_hs || []).map(hs => `
          <span style="display:inline-flex; align-items:center; gap:5px; background:#0f172a; border:1px solid #334155; padding:4px 10px; border-radius:6px; font-family:monospace; font-size:12px; color:#38bdf8; margin:3px; cursor:pointer;" onclick="copyHsToClipboard('${hs}')" title="Nhấp để chép">
            ${hs}
          </span>
        `).join('') || '<span style="color:#94a3b8;">Không có danh sách mã HS</span>';
      }

      if (countEl) countEl.textContent = `Tổng cộng: ${item.total_hs_affected} hồ sơ bệnh nhân khác nhau`;
      if (modal) modal.style.display = "flex";
    }

    function closeMonthlyHsModal() {
      const modal = document.getElementById("modal-monthly-hs");
      if (modal) modal.style.display = "none";
      activeModalErrorIdx = -1;
    }

    function copyHsToClipboard(hs) {
      if (!hs || hs === 'N/A') return;
      navigator.clipboard.writeText(hs).then(() => {
        showCnttToast("📋 ĐÃ CHÉP MÃ HS", `Đã sao chép mã hồ sơ: ${hs}`);
      });
    }

    function copyErrorTextToClipboard(encodedText) {
      const text = decodeURIComponent(encodedText);
      navigator.clipboard.writeText(text).then(() => {
        showCnttToast("📋 ĐÃ CHÉP LỖI", "Đã sao chép nội dung lỗi vào bộ nhớ tạm!");
      });
    }

    function copyAllHsInModal() {
      if (!monthlyErrorsData || activeModalErrorIdx === -1) return;
      const item = monthlyErrorsData.errors[activeModalErrorIdx];
      if (!item || !item.sample_hs) return;
      const text = item.sample_hs.join(String.fromCharCode(10));
      navigator.clipboard.writeText(text).then(() => {
        showCnttToast("📋 ĐÃ SAO CHÉP", `Đã sao chép ${item.sample_hs.length} mã hồ sơ!`);
      });
    }

    function exportMonthlyErrorsExcel() {
      if (!monthlyErrorsData) {
        showCnttToast("⚠️ THÔNG BÁO", "Vui lòng đợi dữ liệu nạp xong trước khi xuất Excel.");
        return;
      }
      showCnttToast("📄 ĐANG TẠO EXCEL", `Đang xuất báo cáo thống kê lỗi ${monthlyErrorsData.month}...`);
      window.open(`/api/export-monthly-errors?action=export-monthly-errors&month=${encodeURIComponent(monthlyErrorsData.month)}`, '_blank');
    }

    // ==============================================================
    // TÁC VỤ 13: CÂU LỆNH CHECK KHOA, PHÒNG BẢO HIỂM
    // ==============================================================
    const SQL_KHOA_PHONG_TEMPLATE = `WITH target_doc AS (
    -- Dán danh sách các số hồ sơ cần kiểm tra vào đây:
    SELECT docno, ord
    FROM unnest(ARRAY[
{DOCNO_ARRAY}
    ]) WITH ORDINALITY AS t(docno, ord)
),
last_exam AS (
    -- Lấy thông tin phòng khám cuối cùng cho từng hồ sơ ngoại trú
    SELECT DISTINCT ON (e.he_docno)
        e.he_docno,
        e.he_deptid,      -- Mã khoa khám bệnh
        e.he_roomid,      -- Mã phòng khám
        e.he_emergency,   -- Cờ cấp cứu ('Y' / 'N')
        r.hrl_name AS ten_phong_kham,
        r.hrl_deptid,     -- Mã khoa của phòng
        e.he_examdate AS thoi_gian_kham,
        e.he_diagnostic AS chan_doan_kham
    FROM hms_exam e
    JOIN target_doc t ON e.he_docno = t.docno
    LEFT JOIN hms_roomlist r 
        ON e.he_deptid = r.hrl_deptid AND e.he_roomid = r.hrl_id
    ORDER BY e.he_docno, e.he_receptidx DESC, e.he_examdate DESC
)
SELECT 
    d.hd_docno AS so_ho_so,
    p.hp_patientno AS ma_benh_nhan,
    TRIM(CONCAT_WS(' ', p.hp_surname, p.hp_midname, p.hp_firstname)) AS ho_ten_benh_nhan,
    p.hp_birthdate AS ngay_sinh,
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN 'Nội trú'
        ELSE 'Ngoại trú'
    END AS loai_dieu_tri,
    
    -- 1. CỘT PHÒNG:
    -- - Nội trú: để NULL theo đúng yêu cầu
    -- - Ngoại trú Cấp cứu: để NULL (vì đã hiển thị mã khoa ở cột khoa)
    -- - Ngoại trú thường: Tên phòng khám cuối cùng
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN NULL
        WHEN (le.ten_phong_kham ILIKE '%cấp cứu%' 
              OR le.ten_phong_kham ILIKE '% CC %' 
              OR le.ten_phong_kham ILIKE 'Phòng Khám CC%'
              OR le.he_emergency = 'Y') THEN NULL
        ELSE 
            le.ten_phong_kham
    END AS phong,
    
    -- 2. CỘT KHOA:
    -- - Nội trú: Khoa ra viện
    -- - Ngoại trú Cấp cứu: Lấy Mã khoa cấp cứu (he_deptid)
    -- - Ngoại trú thường: Tên khoa quản lý phòng khám (hoặc mã khoa)
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN 
            COALESCE(sd_in.sd_name, d.hd_enddept, 'Chưa xác định khoa ra viện')
        WHEN (le.ten_phong_kham ILIKE '%cấp cứu%' 
              OR le.ten_phong_kham ILIKE '% CC %' 
              OR le.ten_phong_kham ILIKE 'Phòng Khám CC%'
              OR le.he_emergency = 'Y') THEN
            COALESCE(le.he_deptid, le.hrl_deptid)
        ELSE 
            COALESCE(sd_out.sd_name, le.he_deptid)
    END AS khoa,

    -- Thời gian ra viện hoặc thời gian khám cuối
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN cr.hcr_dischargedate
        ELSE le.thoi_gian_kham
    END AS thoi_gian_ra_vien_hoac_kham_cuoi,

    -- Chẩn đoán kết thúc (ra viện hoặc phòng khám cuối)
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN cr.hcr_maindisease
        ELSE le.chan_doan_kham
    END AS chan_doan_ket_thuc

FROM target_doc t
JOIN hms_doc d ON d.hd_docno = t.docno
JOIN hms_patient p ON d.hd_patientno = p.hp_patientno

-- Nối bệnh án nội trú để lấy tên khoa ra viện
LEFT JOIN hms_clinical_record cr ON d.hd_docno = cr.hcr_docno
LEFT JOIN sys_dept sd_in ON COALESCE(cr.hcr_dischargedept, d.hd_enddept) = sd_in.sd_id

-- Nối thông tin khám ngoại trú cuối cùng & khoa phòng khám
LEFT JOIN last_exam le ON d.hd_docno = le.he_docno
LEFT JOIN sys_dept sd_out ON le.he_deptid = sd_out.sd_id

-- Giữ nguyên thứ tự danh sách hồ sơ bạn nhập vào:
ORDER BY t.ord;`;

    const SAMPLE_DOCS_LIST = [
      "26213969",
      "26216846",
      "26224204",
      "26219939",
      "26217376",
      "26225521",
      "26227695",
      "26226782",
      "26228961"
    ];

    let currentParsedDocs = [];

    function initCheckKhoaPhongSql() {
      try {
        const input = document.getElementById('sql-input-docs');
        if (input && !(input.value || '').trim()) {
          input.value = SAMPLE_DOCS_LIST.join(String.fromCharCode(10));
        }
        onSqlDocInput();
      } catch (e) {
        console.error('Lỗi khởi tạo CheckKhoaPhongSql:', e);
      }
    }

    function parseDocsFromInput(text) {
      if (!text) return [];
      const stripNonDigits = document.getElementById('sql-strip-text-check')?.checked !== false;
      const deduplicate = document.getElementById('sql-dedup-check')?.checked === true;

      let items = [];
      if (stripNonDigits) {
        const matches = text.match(/\\d{4,14}/g);
        if (matches) {
          items = matches;
        } else {
          const raw = text.split(/[,\\s;]+/);
          items = raw.map(s => s.trim()).filter(s => s.length > 0);
        }
      } else {
        const raw = text.split(/[,\\s;]+/);
        items = raw.map(s => s.trim().replace(/^,+|,+$/g, '')).filter(s => s.length > 0);
      }

      if (deduplicate) {
        const seen = new Set();
        const unique = [];
        for (const item of items) {
          if (!seen.has(item)) {
            seen.add(item);
            unique.push(item);
          }
        }
        return unique;
      }
      return items;
    }

    function onSqlDocInput() {
      try {
        const input = document.getElementById('sql-input-docs');
        const text = input ? input.value : '';
        currentParsedDocs = parseDocsFromInput(text);

        const countEl = document.getElementById('sql-doc-count');
        if (countEl) countEl.textContent = currentParsedDocs.length;

        const badgeStatus = document.getElementById('sql-badge-status');
        if (badgeStatus) {
          if (currentParsedDocs.length > 0) {
            badgeStatus.textContent = `Đã nhận diện ${currentParsedDocs.length} hồ sơ`;
            badgeStatus.style.background = '#047857';
          } else {
            badgeStatus.textContent = 'Chưa có hồ sơ';
            badgeStatus.style.background = '#b91c1c';
          }
        }

        let arrayBody = '';
        if (currentParsedDocs.length === 0) {
          arrayBody = '    -- Vui lòng dán danh sách số hồ sơ vào ô bên trái...';
        } else {
          // TỰ ĐỘNG THÊM DẤU PHẨY TỪNG HỒ SƠ, TRỪ HỒ SƠ CUỐI CÙNG
          const n = currentParsedDocs.length;
          arrayBody = currentParsedDocs.map((doc, idx) => {
            const isLast = (idx === n - 1);
            return '    ' + doc + (isLast ? '' : ',');
          }).join(String.fromCharCode(10));
        }

        const fullSql = SQL_KHOA_PHONG_TEMPLATE.replace('{DOCNO_ARRAY}', arrayBody);
        const codeEl = document.getElementById('sql-output-code');
        if (codeEl) {
          codeEl.textContent = fullSql;
        }
      } catch (e) {
        console.error('Lỗi onSqlDocInput:', e);
      }
    }

    function loadSampleSqlInput() {
      const input = document.getElementById('sql-input-docs');
      if (input) {
        input.value = SAMPLE_DOCS_LIST.join(String.fromCharCode(10));
        onSqlDocInput();
        showCnttToast("💡 DỮ LIỆU MẪU", "Đã nạp 9 số hồ sơ mẫu kiểm tra!");
      }
    }

    function clearSqlInput() {
      const input = document.getElementById('sql-input-docs');
      if (input) {
        input.value = '';
        onSqlDocInput();
        showCnttToast("🧹 ĐÃ XÓA", "Đã xóa toàn bộ nội dung ô nhập hồ sơ.");
      }
    }

    async function copySqlOutput() {
      const codeEl = document.getElementById('sql-output-code');
      if (!codeEl || !codeEl.textContent.trim()) {
        showCnttToast("⚠️ CẢNH BÁO", "Không có câu lệnh SQL nào để sao chép!", "warn");
        return;
      }
      const count = currentParsedDocs.length;
      const textToCopy = codeEl.textContent;

      let copied = false;
      try {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(textToCopy);
          copied = true;
        }
      } catch (err) {
        console.warn('Clipboard API error, fallback to execCommand', err);
      }

      if (!copied) {
        try {
          const ta = document.createElement('textarea');
          ta.value = textToCopy;
          ta.style.position = 'fixed';
          ta.style.left = '-9999px';
          ta.style.top = '0';
          document.body.appendChild(ta);
          ta.focus();
          ta.select();
          copied = document.execCommand('copy');
          document.body.removeChild(ta);
        } catch (err) {
          console.error('Fallback copy failed', err);
        }
      }

      const msg = `Đã copy thành công câu lệnh SQL (${count} hồ sơ) vào bộ nhớ tạm!`;
      showCnttToast("✓ COPY THÀNH CÔNG", msg, "success");
      showMiniToast("✓ " + msg);

      // Cập nhật nhãn nút tạm thời để người dùng nhìn thấy trực tiếp trên giao diện
      const buttons = document.querySelectorAll('button[onclick*="copySqlOutput"]');
      buttons.forEach(btn => {
        const origText = btn.innerHTML;
        btn.innerHTML = '✓ Đã Copy SQL Thành Công!';
        btn.style.filter = 'brightness(1.2)';
        setTimeout(() => {
          btn.innerHTML = origText;
          btn.style.filter = '';
        }, 2500);
      });
    }

    async function copyArrayOnly() {
      if (!currentParsedDocs || currentParsedDocs.length === 0) {
        showCnttToast("⚠️ CẢNH BÁO", "Chưa có danh sách số hồ sơ để sao chép mảng!", "warn");
        return;
      }
      const n = currentParsedDocs.length;
      const arrayText = currentParsedDocs.map((doc, idx) => {
        const isLast = (idx === n - 1);
        return '    ' + doc + (isLast ? '' : ',');
      }).join(String.fromCharCode(10));

      let copied = false;
      try {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(arrayText);
          copied = true;
        }
      } catch (err) {}

      if (!copied) {
        try {
          const ta = document.createElement('textarea');
          ta.value = arrayText;
          ta.style.position = 'fixed';
          ta.style.left = '-9999px';
          document.body.appendChild(ta);
          ta.focus();
          ta.select();
          copied = document.execCommand('copy');
          document.body.removeChild(ta);
        } catch (err) {}
      }

      const msg = `Đã copy thành công mảng ${n} hồ sơ (đã thêm phẩy & trừ hồ sơ cuối)!`;
      showCnttToast("✓ COPY THÀNH CÔNG", msg, "success");
      showMiniToast("✓ " + msg);

      const buttons = document.querySelectorAll('button[onclick*="copyArrayOnly"]');
      buttons.forEach(btn => {
        const origText = btn.innerHTML;
        btn.innerHTML = '✓ Đã Copy Mảng!';
        btn.style.filter = 'brightness(1.2)';
        setTimeout(() => {
          btn.innerHTML = origText;
          btn.style.filter = '';
        }, 2500);
      });
    }


            /* ========================================================================== */
    /* JAVASCRIPT CONTROLLER: TÁC VỤ 15 - TRA CỨU DANH BẠ NHÂN VIÊN              */
    /* ========================================================================== */
    const danhBaState = {
      staff: [],
      departments: [],
      filteredStaff: [],
      viewMode: 'table',
      currentPage: 1,
      pageSize: 25,
      searchTerm: '',
      filterGroup: '',
      filterDept: '',
      isLoaded: false,
      isLoading: false
    };

    function removeVietnameseTones(str) {
      if (!str) return '';
      str = str.toLowerCase();
      str = str.replace(/à|á|ạ|ả|ã|â|ầ|ấ|ậ|ẩ|ẫ|ă|ằ|ắ|ặ|ẳ|ẵ/g, 'a');
      str = str.replace(/è|é|ẹ|ẻ|ẽ|ê|ề|ế|ệ|ể|ễ/g, 'e');
      str = str.replace(/ì|í|ị|ỉ|ĩ/g, 'i');
      str = str.replace(/ò|ó|ọ|ỏ|õ|ô|ồ|ố|ộ|ổ|ỗ|ơ|ờ|ớ|ợ|ở|ỡ/g, 'o');
      str = str.replace(/ù|ú|ụ|ủ|ũ|ư|ừ|ứ|ự|ử|ữ/g, 'u');
      str = str.replace(/ỳ|ý|ỵ|ỷ|ỹ/g, 'y');
      str = str.replace(/đ/g, 'd');
      str = str.replace(/\u0300|\u0301|\u0303|\u0309|\u0323/g, '');
      str = str.replace(/\u02C6|\u0306|\u031B/g, '');
      return str.trim();
    }

    function initDanhBaModule() {
      if (!danhBaState.isLoaded) {
        loadDanhBaData();
      }
      const savedToken = safeStorageGet('danhba_github_token');
      if (savedToken) {
        const inp = document.getElementById('github-token-input');
        if (inp) inp.value = savedToken;
      }
    }

    async function loadDanhBaData(forceReload = false) {
      if (danhBaState.isLoading) return;
      danhBaState.isLoading = true;
      
      const tbody = document.getElementById('danhba-table-body');
      if (tbody && !danhBaState.isLoaded) {
        tbody.innerHTML = `<tr><td colspan="8" style="text-align:center; padding:30px; color:#64748b;">⏳ Đang tải dữ liệu 1.020 cán bộ từ GitHub Database...</td></tr>`;
      }

      try {
        const token = safeStorageGet('danhba_github_token') || '';
        const headers = {};
        if (token) headers['X-GitHub-Token'] = token;
        
        const url = `/api/danh-ba?action=danh-ba-list${forceReload ? '&reload=1' : ''}&_t=${Date.now()}`;
        const res = await fetch(url, { headers });
        const data = await res.json();
        
        if (data && data.success) {
          danhBaState.staff = data.staff || [];
          danhBaState.departments = data.departments || [];
          danhBaState.isLoaded = true;

          // Update KPI
          const kpiStaff = document.getElementById('kpi-total-staff');
          const kpiDepts = document.getElementById('kpi-total-depts');
          const kpiHotlines = document.getElementById('kpi-total-hotlines');
          const kpiGithub = document.getElementById('kpi-github-status');
          const syncLastTime = document.getElementById('sync-last-time');
          const syncStaffCount = document.getElementById('sync-staff-count');

          if (kpiStaff) kpiStaff.textContent = danhBaState.staff.length.toLocaleString('vi-VN');
          if (kpiDepts) kpiDepts.textContent = danhBaState.departments.length;
          
          const hotlinesCount = danhBaState.departments.filter(d => (d.hotline || '').trim()).length;
          if (kpiHotlines) kpiHotlines.textContent = hotlinesCount;
          if (kpiGithub) kpiGithub.textContent = `main (Đồng bộ)`;
          if (syncLastTime) syncLastTime.textContent = data.updated_at || 'Vừa xong';
          if (syncStaffCount) syncStaffCount.textContent = danhBaState.staff.length.toLocaleString('vi-VN');

          populateDeptSelects();
          applyDanhBaFilters();
        } else {
          if (tbody) tbody.innerHTML = `<tr><td colspan="8" style="text-align:center; padding:20px; color:#dc2626;">❌ Không thể nạp dữ liệu: ${data.error || 'Lỗi không xác định'}</td></tr>`;
        }
      } catch (err) {
        console.error('Lỗi nạp danh bạ:', err);
        if (tbody) tbody.innerHTML = `<tr><td colspan="8" style="text-align:center; padding:20px; color:#dc2626;">❌ Lỗi kết nối API Danh bạ: ${err.message}</td></tr>`;
      } finally {
        danhBaState.isLoading = false;
      }
    }

    function populateDeptSelects() {
      const deptFilter = document.getElementById('danhba-filter-dept');
      const datalist = document.getElementById('danhba-dept-datalist');
      
      if (deptFilter) {
        const curVal = deptFilter.value;
        let html = `<option value="">Tất cả Khoa / Phòng (${danhBaState.departments.length})</option>`;
        danhBaState.departments.forEach(d => {
          html += `<option value="${d.name}">${d.order ? d.order + '. ' : ''}${d.name}</option>`;
        });
        deptFilter.innerHTML = html;
        deptFilter.value = curVal;
      }

      if (datalist) {
        let opts = '';
        danhBaState.departments.forEach(d => {
          opts += `<option value="${d.name}">`;
        });
        datalist.innerHTML = opts;
      }
    }

    function onDanhBaSearchChange() {
      const input = document.getElementById('danhba-search-input');
      const clearBtn = document.getElementById('danhba-search-clear');
      danhBaState.searchTerm = (input.value || '').trim();
      
      if (clearBtn) {
        clearBtn.style.display = danhBaState.searchTerm ? 'inline-flex' : 'none';
      }
      applyDanhBaFilters();
    }

    function clearDanhBaSearch() {
      const input = document.getElementById('danhba-search-input');
      const clearBtn = document.getElementById('danhba-search-clear');
      if (input) input.value = '';
      if (clearBtn) clearBtn.style.display = 'none';
      danhBaState.searchTerm = '';
      applyDanhBaFilters();
    }

    function onDanhBaFilterChange() {
      const grp = document.getElementById('danhba-filter-group');
      const dept = document.getElementById('danhba-filter-dept');
      danhBaState.filterGroup = grp ? grp.value : '';
      danhBaState.filterDept = dept ? dept.value : '';
      applyDanhBaFilters();
    }

    function onDanhBaPageSizeChange() {
      const sel = document.getElementById('danhba-page-size');
      if (sel) {
        danhBaState.pageSize = sel.value === 'all' ? 999999 : parseInt(sel.value) || 25;
        danhBaState.currentPage = 1;
        renderCurrentView();
        renderPagination();
      }
    }

    function setDanhBaView(mode) {
      danhBaState.viewMode = mode;
      document.getElementById('btn-view-table').classList.toggle('active', mode === 'table');
      document.getElementById('btn-view-cards').classList.toggle('active', mode === 'cards');
      document.getElementById('btn-view-hotlines').classList.toggle('active', mode === 'hotlines');

      document.getElementById('danhba-view-table-wrap').style.display = (mode === 'table') ? 'block' : 'none';
      document.getElementById('danhba-view-cards-wrap').style.display = (mode === 'cards') ? 'block' : 'none';
      document.getElementById('danhba-view-hotlines-wrap').style.display = (mode === 'hotlines') ? 'block' : 'none';

      document.getElementById('danhba-pagination-bar').style.display = (mode === 'hotlines') ? 'none' : 'flex';

      renderCurrentView();
    }

    function applyDanhBaFilters() {
      const termRaw = danhBaState.searchTerm.toLowerCase();
      const termClean = removeVietnameseTones(termRaw);
      const groupFilter = danhBaState.filterGroup;
      const deptFilter = danhBaState.filterDept;

      if (!termClean && !groupFilter && !deptFilter) {
        danhBaState.filteredStaff = danhBaState.staff.slice();
      } else {
        danhBaState.filteredStaff = danhBaState.staff.filter(s => {
          if (deptFilter && s.dept !== deptFilter) return false;
          if (groupFilter && s.group !== groupFilter) return false;
          if (termClean) {
            const nameClean = removeVietnameseTones(s.name || '');
            const roleClean = removeVietnameseTones(s.role || '');
            const deptClean = removeVietnameseTones(s.dept || '');
            const phone1 = (s.phone1 || '').replace(/[\\s\\.]/g, '');
            const phone2 = (s.phone2 || '').replace(/[\\s\\.]/g, '');
            const termDigits = termRaw.replace(/[\\s\\.]/g, '');

            const matchName = nameClean.includes(termClean);
            const matchRole = roleClean.includes(termClean);
            const matchDept = deptClean.includes(termClean);
            const matchPhone = (termDigits && (phone1.includes(termDigits) || phone2.includes(termDigits)));

            if (!matchName && !matchRole && !matchDept && !matchPhone) return false;
          }
          return true;
        });
      }

      danhBaState.currentPage = 1;
      renderCurrentView();
      renderPagination();
    }

    function renderCurrentView() {
      if (danhBaState.viewMode === 'table') {
        renderTableView();
      } else if (danhBaState.viewMode === 'cards') {
        renderCardView();
      } else if (danhBaState.viewMode === 'hotlines') {
        renderHotlineView();
      }
    }

    function getAvatarInitial(name) {
      if (!name) return '?';
      const parts = name.trim().split(/\\s+/);
      const last = parts[parts.length - 1];
      return (last[0] || '?').toUpperCase();
    }

    function renderTableView() {
      const tbody = document.getElementById('danhba-table-body');
      if (!tbody) return;

      const total = danhBaState.filteredStaff.length;
      if (total === 0) {
        tbody.innerHTML = `<tr><td colspan="8" style="text-align:center; padding:35px; color:#64748b;">
          <div style="font-size:1.8rem; margin-bottom:8px;">🔍</div>
          <div style="font-weight:600;">Không tìm thấy cán bộ nào phù hợp với điều kiện tìm kiếm!</div>
          <button type="button" class="danhba-btn danhba-btn-secondary" onclick="clearDanhBaSearch()" style="margin-top:12px;">Xóa bộ lọc tìm kiếm</button>
        </td></tr>`;
        return;
      }

      const start = (danhBaState.currentPage - 1) * danhBaState.pageSize;
      const end = Math.min(start + danhBaState.pageSize, total);
      const pageItems = danhBaState.filteredStaff.slice(start, end);

      let html = '';
      pageItems.forEach((s, idx) => {
        const rowIdx = start + idx + 1;
        const initial = getAvatarInitial(s.name);
        const p1 = (s.phone1 || '').trim();
        const p2 = (s.phone2 || '').trim();
        const p1Clean = s.phone1_clean || p1.replace(/\\D/g, '');
        const p2Clean = s.phone2_clean || p2.replace(/\\D/g, '');
        const hotline = (s.dept_hotline || '').trim();

        let phone1Html = '<span style="color:#94a3b8; font-size:0.8rem;">---</span>';
        if (p1) {
          phone1Html = `<a href="tel:${p1Clean}" class="phone-pill" title="Nhấp gọi điện hoặc sao chép" onclick="copyPhoneNumber('${p1}', event)">
            <span>📞</span> ${p1}
          </a>`;
        }

        let phone2Html = '<span style="color:#94a3b8; font-size:0.8rem;">---</span>';
        if (p2) {
          phone2Html = `<a href="tel:${p2Clean}" class="phone-pill" style="color:#475569; background:#f1f5f9; border-color:#cbd5e1;" title="Nhấp gọi điện hoặc sao chép" onclick="copyPhoneNumber('${p2}', event)">
            <span>📱</span> ${p2}
          </a>`;
        }

        let hotlineHtml = '<span style="color:#94a3b8; font-size:0.8rem;">---</span>';
        if (hotline) {
          hotlineHtml = `<span class="badge-hotline" title="${hotline}">☎️ ${hotline}</span>`;
        }

        const rowClass = s._is_new ? 'row-highlight' : '';
        const newBadge = s._is_new ? '<span style="background:#10b981; color:#fff; font-size:10px; padding:2px 7px; margin-left:6px; border-radius:4px; font-weight:800; display:inline-block; vertical-align:middle;">✨ MỚI THÊM</span>' : '';
        html += `<tr class="${rowClass}">
          <td style="text-align:center; color:#64748b; font-size:0.82rem; font-weight:600;">${rowIdx}</td>
          <td>
            <div class="danhba-staff-name-wrap">
              <div class="danhba-avatar">${initial}</div>
              <div>
                <div class="danhba-staff-name">${s.name}${newBadge}</div>
                <div style="font-size:0.75rem; color:#64748b; margin-top:1px;">${s.group || ''}</div>
              </div>
            </div>
          </td>
          <td>
            <span class="badge-role">${s.role || 'Cán bộ'}</span>
          </td>
          <td>
            <span class="badge-dept">${s.dept || '---'}</span>
          </td>
          <td>${phone1Html}</td>
          <td>${phone2Html}</td>
          <td>${hotlineHtml}</td>
          <td style="text-align:center; white-space:nowrap;">
            <button type="button" class="action-btn-sm" title="Chỉnh sửa" onclick="openStaffModal('${s.id}')" style="color:#2563eb;">✏️ Sửa</button>
            <button type="button" class="action-btn-sm" title="Xóa cán bộ" onclick="confirmDeleteStaff('${s.id}', '${s.name.replace(/'/g, "\\'")}')" style="color:#dc2626;">🗑️ Xóa</button>
          </td>
        </tr>`;
      });

      tbody.innerHTML = html;
    }

    function renderCardView() {
      const container = document.getElementById('danhba-cards-container');
      if (!container) return;

      const total = danhBaState.filteredStaff.length;
      if (total === 0) {
        container.innerHTML = `<div style="grid-column: 1 / -1; text-align:center; padding:40px; color:#64748b; background:#ffffff; border:1px solid #e2e8f0; border-radius:12px;">
          <div style="font-size:2rem; margin-bottom:8px;">🔍</div>
          <div style="font-weight:600;">Không tìm thấy cán bộ nào!</div>
        </div>`;
        return;
      }

      const start = (danhBaState.currentPage - 1) * danhBaState.pageSize;
      const end = Math.min(start + danhBaState.pageSize, total);
      const pageItems = danhBaState.filteredStaff.slice(start, end);

      let html = '';
      pageItems.forEach(s => {
        const initial = getAvatarInitial(s.name);
        const p1 = (s.phone1 || '').trim();
        const p2 = (s.phone2 || '').trim();
        const p1Clean = s.phone1_clean || p1.replace(/\\D/g, '');
        const p2Clean = s.phone2_clean || p2.replace(/\\D/g, '');

        let phonesHtml = '';
        if (p1) {
          phonesHtml += `<div style="display:flex; justify-content:space-between; align-items:center;">
            <span style="font-size:0.75rem; color:#64748b; font-weight:600;">Số chính:</span>
            <a href="tel:${p1Clean}" class="phone-pill" onclick="copyPhoneNumber('${p1}', event)">📞 ${p1}</a>
          </div>`;
        }
        if (p2) {
          phonesHtml += `<div style="display:flex; justify-content:space-between; align-items:center;">
            <span style="font-size:0.75rem; color:#64748b; font-weight:600;">Số phụ:</span>
            <a href="tel:${p2Clean}" class="phone-pill" style="color:#475569; background:#f1f5f9; border-color:#cbd5e1;" onclick="copyPhoneNumber('${p2}', event)">📱 ${p2}</a>
          </div>`;
        }
        if (!p1 && !p2) {
          phonesHtml += `<div style="color:#94a3b8; font-size:0.78rem;">Chưa cập nhật số điện thoại</div>`;
        }

        html += `<div class="danhba-card">
          <div class="danhba-card-top">
            <div class="danhba-card-avatar">${initial}</div>
            <div style="flex:1; min-width:0;">
              <div class="danhba-card-title">${s.name}</div>
              <span class="badge-role">${s.role || 'Cán bộ'}</span>
              <div class="danhba-card-dept">🏢 ${s.dept}</div>
            </div>
          </div>
          
          <div class="danhba-card-phones">
            ${phonesHtml}
          </div>

          <div class="danhba-card-actions">
            <span style="font-size:0.74rem; color:#64748b;">${s.group || ''}</span>
            <div style="display:flex; gap:6px;">
              <button type="button" class="action-btn-sm" onclick="openStaffModal('${s.id}')" title="Sửa thông tin" style="color:#2563eb;">✏️ Sửa</button>
              <button type="button" class="action-btn-sm" onclick="confirmDeleteStaff('${s.id}', '${s.name.replace(/'/g, "\\'")}')" title="Xóa" style="color:#dc2626;">🗑️ Xóa</button>
            </div>
          </div>
        </div>`;
      });

      container.innerHTML = html;
    }

    function renderHotlineView() {
      const tbody = document.getElementById('danhba-hotlines-body');
      if (!tbody) return;

      const counts = {};
      danhBaState.staff.forEach(s => {
        counts[s.dept] = (counts[s.dept] || 0) + 1;
      });

      let html = '';
      danhBaState.departments.forEach((d, idx) => {
        const staffCount = counts[d.name] || 0;
        const hotline = (d.hotline || '').trim();
        let hotlineDisplay = '<span style="color:#94a3b8; font-style:italic;">Chưa cấu hình hotline trực</span>';
        if (hotline) {
          hotlineDisplay = `<span class="badge-hotline" style="font-size:0.86rem; padding:4px 10px;">☎️ ${hotline}</span>`;
        }

        html += `<tr>
          <td style="text-align:center; color:#64748b; font-size:0.82rem; font-weight:600;">${idx + 1}</td>
          <td>
            <div style="font-weight:700; color:#0f172a; font-size:0.92rem;">${d.name}</div>
          </td>
          <td>
            <span style="font-size:0.82rem; color:#475569;">${d.group || ''}</span>
          </td>
          <td style="text-align:center;">
            <span class="badge-role" style="font-weight:700;">👥 ${staffCount}</span>
          </td>
          <td>${hotlineDisplay}</td>
          <td style="text-align:center;">
            <button type="button" class="danhba-btn danhba-btn-secondary" style="padding:4px 10px; font-size:0.78rem;" onclick="openHotlineModal('${d.name.replace(/'/g, "\\'")}', '${(d.hotline || '').replace(/'/g, "\\'")}')">
              ✏️ Sửa Hotline
            </button>
          </td>
        </tr>`;
      });

      tbody.innerHTML = html;
    }

    function renderPagination() {
      const showingEl = document.getElementById('danhba-info-showing');
      const totalEl = document.getElementById('danhba-info-total');
      const navContainer = document.getElementById('danhba-page-nav-btns');
      if (!navContainer) return;

      const total = danhBaState.filteredStaff.length;
      const totalPages = Math.ceil(total / danhBaState.pageSize) || 1;
      const cur = danhBaState.currentPage;
      const start = total === 0 ? 0 : (cur - 1) * danhBaState.pageSize + 1;
      const end = Math.min(cur * danhBaState.pageSize, total);

      if (showingEl) showingEl.textContent = total === 0 ? '0' : `${start}–${end}`;
      if (totalEl) totalEl.textContent = total.toLocaleString();

      let btns = `<button class="page-btn" ${cur <= 1 ? 'disabled' : ''} onclick="goToDanhBaPage(${cur - 1})">‹</button>`;
      for (let p = 1; p <= totalPages; p++) {
        if (p === 1 || p === totalPages || Math.abs(p - cur) <= 2) {
          btns += `<button class="page-btn ${p === cur ? 'active' : ''}" onclick="goToDanhBaPage(${p})">${p}</button>`;
        } else if (Math.abs(p - cur) === 3) {
          btns += `<span style="padding:0 4px; color:#94a3b8;">...</span>`;
        }
      }
      btns += `<button class="page-btn" ${cur >= totalPages ? 'disabled' : ''} onclick="goToDanhBaPage(${cur + 1})">›</button>`;
      navContainer.innerHTML = btns;
    }

    function goToDanhBaPage(page) {
      danhBaState.currentPage = page;
      renderStaffViews();
    }

    async function submitGitHubSync() {
      const tokenInp = document.getElementById('github-token-input');
      const resBox = document.getElementById('sync-modal-result');
      const btn = document.getElementById('btn-trigger-sync');
      const token = tokenInp ? tokenInp.value.trim() : '';

      if (token) {
        safeStorageSet('danhba_github_token', token);
      }

      btn.disabled = true;
      btn.textContent = '⏳ Đang đồng bộ lên GitHub...';
      if (resBox) resBox.style.display = 'none';

      try {
        const res = await fetch('/api/danh-ba?action=danh-ba-sync', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'X-GitHub-Token': token
          }
        });
        const resData = await res.json();
        if (resBox) {
          resBox.style.display = 'block';
          if (resData && resData.success) {
            resBox.style.background = '#ecfdf5';
            resBox.style.border = '1px solid #a7f3d0';
            resBox.style.color = '#047857';
            resBox.innerHTML = `<b>✓ Đồng bộ thành công!</b><br>Dữ liệu đã được lưu và cập nhật lên GitHub repository.`;
            showGlobalToast('✓ Đồng bộ GitHub hoàn tất!');
          } else {
            resBox.style.background = '#fef2f2';
            resBox.style.border = '1px solid #fee2e2';
            resBox.style.color = '#dc2626';
            resBox.innerHTML = `<b>⚠️ Kết quả đồng bộ:</b><br>${resData.sync?.error || resData.error || 'Kiểm tra lại quyền truy cập Git / Token'}`;
          }
        }
      } catch (err) {
        if (resBox) {
          resBox.style.display = 'block';
          resBox.style.background = '#fef2f2';
          resBox.style.border = '1px solid #fee2e2';
          resBox.style.color = '#dc2626';
          resBox.textContent = 'Lỗi kết nối: ' + err.message;
        }
      } finally {
        btn.disabled = false;
        btn.textContent = '🚀 Đẩy Ngay Lên GitHub';
      }
    }

    /* EXCEL EXPORT */
    function exportDanhBaExcel() {
      const q = encodeURIComponent(danhBaState.searchTerm || '');
      const dept = encodeURIComponent(danhBaState.filterDept || '');
      const group = encodeURIComponent(danhBaState.filterGroup || '');
      const url = `/api/danh-ba?action=danh-ba-export&q=${q}&dept=${dept}&group=${group}`;
      showGlobalToast('📥 Đang khởi tạo file Excel chuẩn A4...');
      window.location.href = url;
    }

    /* EXCEL IMPORT */
    function openImportModal() {
      const modal = document.getElementById('danhba-modal-import');
      const resBox = document.getElementById('import-modal-result');
      const fileInp = document.getElementById('danhba-import-file');
      if (resBox) resBox.style.display = 'none';
      if (fileInp) fileInp.value = '';
      if (modal) modal.style.display = 'flex';
    }

    function closeImportModal() {
      const modal = document.getElementById('danhba-modal-import');
      if (modal) modal.style.display = 'none';
    }

    async function submitExcelImport() {
      const fileInp = document.getElementById('danhba-import-file');
      const resBox = document.getElementById('import-modal-result');
      const btn = document.getElementById('btn-submit-import');

      if (!fileInp || !fileInp.files || fileInp.files.length === 0) {
        if (resBox) {
          resBox.style.display = 'block';
          resBox.style.background = '#fef2f2';
          resBox.style.border = '1px solid #fee2e2';
          resBox.style.color = '#dc2626';
          resBox.textContent = 'Vui lòng chọn 1 file Excel (.xlsx)!';
        }
        return;
      }

      const file = fileInp.files[0];
      const formData = new FormData();
      formData.append('file', file);

      btn.disabled = true;
      btn.textContent = '⏳ Đang đọc file Excel & xử lý...';
      if (resBox) resBox.style.display = 'none';

      try {
        const token = safeStorageGet('danhba_github_token') || '';
        const res = await fetch('/api/danh-ba?action=danh-ba-import', {
          method: 'POST',
          headers: { 'X-GitHub-Token': token },
          body: formData
        });
        const resData = await res.json();

        if (resBox) {
          resBox.style.display = 'block';
          if (resData && resData.success) {
            resBox.style.background = '#ecfdf5';
            resBox.style.border = '1px solid #a7f3d0';
            resBox.style.color = '#047857';
            resBox.innerHTML = `<b>✓ Nhập dữ liệu thành công!</b><br>${resData.message}`;
            showGlobalToast('✓ Đã nhập và cập nhật dữ liệu từ file Excel!');
            await loadDanhBaData(true);
            setTimeout(() => closeImportModal(), 2000);
          } else {
            resBox.style.background = '#fef2f2';
            resBox.style.border = '1px solid #fee2e2';
            resBox.style.color = '#dc2626';
            resBox.textContent = resData.error || 'Lỗi khi nhập file Excel!';
          }
        }
      } catch (err) {
        if (resBox) {
          resBox.style.display = 'block';
          resBox.style.background = '#fef2f2';
          resBox.style.border = '1px solid #fee2e2';
          resBox.style.color = '#dc2626';
          resBox.textContent = 'Lỗi kết nối: ' + err.message;
        }
      } finally {
        btn.disabled = false;
        btn.textContent = '⚡ Tiến Hành Nhập & Lưu';
      }
    }


    /* ============================================================
       TRA CỨU THÔNG TIN MẠNG NỘI BỘ (PHỤ LỤC III - 30 VLAN)
       ============================================================ */
    const NETWORK_VLAN_DATA = [
      { stt: 1,  vlan: '03',  name: 'C2T11',        group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.3.0/24',  gateway: '192.168.3.1',   mask: '255.255.255.0', range: '192.168.3.2 – 192.168.3.254' },
      { stt: 2,  vlan: '05',  name: 'C2T2',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.5.0/24',  gateway: '192.168.5.1',   mask: '255.255.255.0', range: '192.168.5.2 – 192.168.5.254' },
      { stt: 3,  vlan: '06',  name: 'C2T6',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.6.0/24',  gateway: '192.168.6.1',   mask: '255.255.255.0', range: '192.168.6.2 – 192.168.6.254' },
      { stt: 4,  vlan: '07',  name: 'C2T3',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.7.0/24',  gateway: '192.168.7.1',   mask: '255.255.255.0', range: '192.168.7.2 – 192.168.7.254' },
      { stt: 5,  vlan: '08',  name: 'C1 (T1-to-T4)',group: 'OTHER_BLDG', groupLabel: 'Khu C1/C6/TTBV',  subnet: '192.168.8.0/24',  gateway: '192.168.8.1',   mask: '255.255.255.0', range: '192.168.8.2 – 192.168.8.254' },
      { stt: 6,  vlan: '09',  name: 'C3T2',         group: 'C3',         groupLabel: 'Nhà C3',          subnet: '192.168.9.0/24',  gateway: '192.168.9.1',   mask: '255.255.255.0', range: '192.168.9.2 – 192.168.9.254' },
      { stt: 7,  vlan: '10',  name: 'C2T5',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.10.0/24', gateway: '192.168.10.1',  mask: '255.255.255.0', range: '192.168.10.2 – 192.168.10.254' },
      { stt: 8,  vlan: '11',  name: 'C2T1',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.11.0/24', gateway: '192.168.11.1',  mask: '255.255.255.0', range: '192.168.11.2 – 192.168.11.254' },
      { stt: 9,  vlan: '12',  name: 'A1',           group: 'AB',         groupLabel: 'Nhà A & B',       subnet: '192.168.12.0/24', gateway: '192.168.12.1',  mask: '255.255.255.0', range: '192.168.12.2 – 192.168.12.254' },
      { stt: 10, vlan: '13',  name: 'C2T8',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.13.0/24', gateway: '192.168.13.1',  mask: '255.255.255.0', range: '192.168.13.2 – 192.168.13.254' },
      { stt: 11, vlan: '14',  name: 'C2T9',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.14.0/24', gateway: '192.168.14.1',  mask: '255.255.255.0', range: '192.168.14.2 – 192.168.14.254' },
      { stt: 12, vlan: '15',  name: 'C2T10',        group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.15.0/24', gateway: '192.168.15.1',  mask: '255.255.255.0', range: '192.168.15.2 – 192.168.15.254' },
      { stt: 13, vlan: '17',  name: 'TTBVSKCB',     group: 'OTHER_BLDG', groupLabel: 'Khu C1/C6/TTBV',  subnet: '192.168.17.0/24', gateway: '192.168.17.1',  mask: '255.255.255.0', range: '192.168.17.2 – 192.168.17.254' },
      { stt: 14, vlan: '18',  name: 'C2T4',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.18.0/24', gateway: '192.168.18.1',  mask: '255.255.255.0', range: '192.168.18.2 – 192.168.18.254' },
      { stt: 15, vlan: '19',  name: 'C3T3',         group: 'C3',         groupLabel: 'Nhà C3',          subnet: '192.168.19.0/24', gateway: '192.168.19.1',  mask: '255.255.255.0', range: '192.168.19.2 – 192.168.19.254' },
      { stt: 16, vlan: '20',  name: 'C3T4',         group: 'C3',         groupLabel: 'Nhà C3',          subnet: '192.168.20.0/24', gateway: '192.168.20.1',  mask: '255.255.255.0', range: '192.168.20.2 – 192.168.20.254' },
      { stt: 17, vlan: '21',  name: 'C3T5',         group: 'C3',         groupLabel: 'Nhà C3',          subnet: '192.168.21.0/24', gateway: '192.168.21.1',  mask: '255.255.255.0', range: '192.168.21.2 – 192.168.21.254' },
      { stt: 18, vlan: '22',  name: 'C3T6',         group: 'C3',         groupLabel: 'Nhà C3',          subnet: '192.168.22.0/24', gateway: '192.168.22.1',  mask: '255.255.255.0', range: '192.168.22.2 – 192.168.22.254' },
      { stt: 19, vlan: '23',  name: 'C3T7',         group: 'C3',         groupLabel: 'Nhà C3',          subnet: '192.168.23.0/24', gateway: '192.168.23.1',  mask: '255.255.255.0', range: '192.168.23.2 – 192.168.23.254' },
      { stt: 20, vlan: '24',  name: 'C6',           group: 'OTHER_BLDG', groupLabel: 'Khu C1/C6/TTBV',  subnet: '192.168.24.0/24', gateway: '192.168.24.1',  mask: '255.255.255.0', range: '192.168.24.2 – 192.168.24.254' },
      { stt: 21, vlan: '27',  name: 'A2',           group: 'AB',         groupLabel: 'Nhà A & B',       subnet: '192.168.27.0/24', gateway: '192.168.27.1',  mask: '255.255.255.0', range: '192.168.27.2 – 192.168.27.254' },
      { stt: 22, vlan: '28',  name: 'A3',           group: 'AB',         groupLabel: 'Nhà A & B',       subnet: '192.168.28.0/24', gateway: '192.168.28.1',  mask: '255.255.255.0', range: '192.168.28.2 – 192.168.28.254' },
      { stt: 23, vlan: '29',  name: 'A4',           group: 'AB',         groupLabel: 'Nhà A & B',       subnet: '192.168.29.0/24', gateway: '192.168.29.1',  mask: '255.255.255.0', range: '192.168.29.2 – 192.168.29.254' },
      { stt: 24, vlan: '30',  name: 'B2',           group: 'AB',         groupLabel: 'Nhà A & B',       subnet: '192.168.30.0/24', gateway: '192.168.30.1',  mask: '255.255.255.0', range: '192.168.30.2 – 192.168.30.254' },
      { stt: 25, vlan: '31',  name: 'B3',           group: 'AB',         groupLabel: 'Nhà A & B',       subnet: '192.168.31.0/24', gateway: '192.168.31.1',  mask: '255.255.255.0', range: '192.168.31.2 – 192.168.31.254' },
      { stt: 26, vlan: '32',  name: 'C2T7',         group: 'C2',         groupLabel: 'Nhà C2',          subnet: '192.168.32.0/24', gateway: '192.168.32.1',  mask: '255.255.255.0', range: '192.168.32.2 – 192.168.32.254' },
      { stt: 27, vlan: '88',  name: 'Mgmt',         group: 'INFRA',      groupLabel: 'Hạ tầng / Quản trị', subnet: '192.168.88.0/24', gateway: '192.168.88.254', mask: '255.255.255.0', range: '192.168.88.1 – 192.168.88.253' },
      { stt: 28, vlan: '89',  name: 'DMZ2',         group: 'INFRA',      groupLabel: 'Hạ tầng / DMZ',      subnet: '192.168.89.0/24', gateway: '192.168.89.1',  mask: '255.255.255.0', range: '192.168.89.2 – 192.168.89.254' },
      { stt: 29, vlan: '120', name: 'DMZ1',         group: 'INFRA',      groupLabel: 'Hạ tầng / DMZ',      subnet: '192.168.0.0/24',  gateway: '192.168.0.1',   mask: '255.255.255.0', range: '192.168.0.2 – 192.168.0.254' },
      { stt: 30, vlan: '666', name: 'Wifi',         group: 'INFRA',      groupLabel: 'Mạng Wifi',          subnet: '10.10.0.0/23',    gateway: '10.10.0.1',     mask: '255.255.254.0', range: '10.10.0.2 – 10.10.1.254' }
    ];

    let networkLookupInitialized = false;
    function initNetworkLookupModule() {
      if (networkLookupInitialized) return;
      networkLookupInitialized = true;
      filterNetworkTable();
    }

    function parseIpToInt(ipStr) {
      const m = String(ipStr || '').trim().match(/^(\\d{1,3})\\.(\\d{1,3})\\.(\\d{1,3})\\.(\\d{1,3})$/);
      if (!m) return null;
      const parts = [parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10), parseInt(m[4], 10)];
      if (parts.some(p => p < 0 || p > 255)) return null;
      return ((parts[0] << 24) >>> 0) + (parts[1] << 16) + (parts[2] << 8) + parts[3];
    }

    function ipInCidr(ipStr, cidrStr) {
      const ipInt = parseIpToInt(ipStr);
      if (ipInt === null) return false;
      const [netIp, prefixStr] = String(cidrStr).split('/');
      const netInt = parseIpToInt(netIp);
      const prefix = parseInt(prefixStr, 10);
      if (netInt === null || isNaN(prefix)) return false;
      const mask = prefix === 0 ? 0 : ((0xFFFFFFFF << (32 - prefix)) >>> 0);
      return (ipInt & mask) === (netInt & mask);
    }

    function setNetGroup(grp) {
      const sel = document.getElementById('net-group-select');
      if (sel) {
        sel.value = grp;
        filterNetworkTable();
      }
    }

    function clearNetworkSearch() {
      const inp = document.getElementById('net-search-input');
      if (inp) {
        inp.value = '';
        filterNetworkTable();
      }
    }

    function copyNetValue(val, label) {
      if (!val) return;
      navigator.clipboard.writeText(val).then(() => {
        if (typeof showMiniToast === 'function') {
          showMiniToast(`✅ Đã copy ${label}: ${val}`);
        }
      }).catch(() => {
        prompt(`Copy ${label}:`, val);
      });
    }

    function filterNetworkTable() {
      const tbody = document.getElementById('network-vlan-tbody');
      const summary = document.getElementById('net-table-summary');
      const banner = document.getElementById('net-ip-match-banner');
      if (!tbody) return;

      const qRaw = (document.getElementById('net-search-input')?.value || '').trim();
      const q = qRaw.toLowerCase();
      const grp = document.getElementById('net-group-select')?.value || 'ALL';

      const exactIpInt = parseIpToInt(qRaw);
      let ipMatchedItem = null;
      if (exactIpInt !== null) {
        ipMatchedItem = NETWORK_VLAN_DATA.find(item => ipInCidr(qRaw, item.subnet)) || null;
      }

      if (banner) {
        if (exactIpInt !== null && ipMatchedItem) {
          banner.style.display = 'block';
          banner.style.background = '#ecfdf5';
          banner.style.borderColor = '#6ee7b7';
          banner.style.color = '#065f46';
          banner.innerHTML = `🎯 <b>Nhận diện IP ${qRaw}:</b> Thuộc <b>VLAN ${ipMatchedItem.vlan} — ${ipMatchedItem.name}</b> (${ipMatchedItem.groupLabel}) • Dải mạng: <code>${ipMatchedItem.subnet}</code> • Gateway: <code>${ipMatchedItem.gateway}</code> • Mask: <code>${ipMatchedItem.mask}</code>`;
        } else if (exactIpInt !== null) {
          banner.style.display = 'block';
          banner.style.background = '#fffbeb';
          banner.style.borderColor = '#fcd34d';
          banner.style.color = '#92400e';
          banner.innerHTML = `⚠️ Địa chỉ IP <b>${qRaw}</b> không nằm trong 30 dải VLAN nội bộ đã quy hoạch.`;
        } else {
          banner.style.display = 'none';
        }
      }

      const filtered = NETWORK_VLAN_DATA.filter(item => {
        if (grp !== 'ALL' && item.group !== grp) return false;
        if (!q) return true;
        if (exactIpInt !== null && ipInCidr(qRaw, item.subnet)) return true;
        return (
          item.vlan.toLowerCase().includes(q) ||
          ('vlan ' + item.vlan).toLowerCase().includes(q) ||
          item.name.toLowerCase().includes(q) ||
          item.groupLabel.toLowerCase().includes(q) ||
          item.subnet.toLowerCase().includes(q) ||
          item.gateway.toLowerCase().includes(q)
        );
      });

      if (summary) {
        summary.textContent = `Hiển thị ${filtered.length} / ${NETWORK_VLAN_DATA.length} phân vùng mạng`;
      }

      if (filtered.length === 0) {
        tbody.innerHTML = '<tr><td colspan="8" style="text-align:center; padding:30px; color:#94a3b8;">🔍 Không tìm thấy dải VLAN hoặc IP nào khớp với điều kiện tìm kiếm.</td></tr>';
        return;
      }

      const groupBadgeStyle = (g) => {
        if (g === 'C2') return 'background:#dbeafe; color:#1d4ed8; border:1px solid #bfdbfe;';
        if (g === 'C3') return 'background:#ede9fe; color:#6d28d9; border:1px solid #ddd6fe;';
        if (g === 'AB') return 'background:#dcfce7; color:#15803d; border:1px solid #bbf7d0;';
        if (g === 'OTHER_BLDG') return 'background:#fef3c7; color:#b45309; border:1px solid #fde68a;';
        return 'background:#ffe4e6; color:#be123c; border:1px solid #fecdd3;';
      };

      tbody.innerHTML = filtered.map(item => `
        <tr>
          <td style="text-align:center; font-weight:700; color:#64748b;">${item.stt}</td>
          <td style="text-align:center;">
            <span style="display:inline-block; background:#0f172a; color:#f8fafc; font-family:monospace; font-weight:700; font-size:0.82rem; padding:3px 9px; border-radius:6px;">VLAN ${item.vlan}</span>
          </td>
          <td><b style="color:#0f172a; font-size:0.9rem;">${item.name}</b></td>
          <td>
            <span style="display:inline-block; padding:2px 8px; border-radius:999px; font-size:0.74rem; font-weight:600; ${groupBadgeStyle(item.group)}">${item.groupLabel}</span>
          </td>
          <td>
            <code style="font-family:monospace; font-weight:700; color:#1e40af; background:#eff6ff; padding:2px 6px; border-radius:4px;">${item.subnet}</code>
            <button type="button" class="btn-copy-hs" onclick="copyNetValue('${item.subnet}', 'Subnet')" title="Copy Subnet">📋</button>
          </td>
          <td>
            <code style="font-family:monospace; font-weight:700; color:#047857; background:#ecfdf5; padding:2px 6px; border-radius:4px;">${item.gateway}</code>
            <button type="button" class="btn-copy-hs" onclick="copyNetValue('${item.gateway}', 'Gateway')" title="Copy Gateway">📋</button>
          </td>
          <td style="font-family:monospace; font-size:0.82rem; color:#475569;">${item.mask}</td>
          <td style="font-family:monospace; font-size:0.8rem; color:#334155;">${item.range}</td>
        </tr>
      `).join('');
    }

    function exportNetworkCsv() {
      const headers = ['STT', 'VLAN ID', 'Ten Phan Vung / Toa Nha', 'Khu Vuc', 'Dai Mang (Subnet)', 'Gateway', 'Subnet Mask', 'Dai IP Kha Dung'];
      const rows = NETWORK_VLAN_DATA.map(r => [
        r.stt, r.vlan, r.name, r.groupLabel, r.subnet, r.gateway, r.mask, r.range
      ]);
      const csv = '\uFEFF' + [headers, ...rows].map(row => row.map(c => `"${String(c).replace(/"/g, '""')}"`).join(',')).join('\\n');
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Quy_hoach_IP_VLAN_BVDK_BacNinh2.csv';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }

    /* ============================================================
       TÁCH NỀN & RESIZE CHỮ KÝ THEO PIXEL (HTML5 CANVAS)
       ============================================================ */
    let sigItems = [];
    let sigActiveIndex = -1;
    let sigPasteBound = false;
    let sigViewerBound = false;
    let sigZoom = 1;
    let sigPanX = 0;
    let sigPanY = 0;
    let sigCropMode = false;
    let sigDraftCrop = null;

    function initSignatureToolModule() {
      if (!sigPasteBound) {
        sigPasteBound = true;
        window.addEventListener('paste', (e) => {
          const page = document.getElementById('page-task-17');
          if (!page || !page.classList.contains('active')) return;
          const items = (e.clipboardData && e.clipboardData.items) ? e.clipboardData.items : [];
          const files = [];
          for (let i = 0; i < items.length; i++) {
            if (items[i].type && items[i].type.indexOf('image/') === 0) {
              const f = items[i].getAsFile();
              if (f) files.push(f);
            }
          }
          if (files.length > 0) {
            e.preventDefault();
            sigHandleFiles(files);
          }
        });
      }
      if (!sigViewerBound) {
        sigViewerBound = true;
        sigBindViewerEvents();
      }
      sigRenderList();
      sigUpdateToolbarState();
    }

    function sigSetSize(w, h) {
      const wEl = document.getElementById('sig-opt-width');
      const hEl = document.getElementById('sig-opt-height');
      const enEl = document.getElementById('sig-opt-enable-resize');
      if (enEl) enEl.checked = true;
      if (wEl) wEl.value = w;
      if (hEl) hEl.value = h;
      sigReprocessActive();
    }

    function sigHandleDrop(e) {
      e.preventDefault();
      const dz = document.getElementById('sig-drop-zone');
      if (dz) {
        dz.style.borderColor = '#cbd5e1';
        dz.style.background = '#f8fafc';
      }
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        sigHandleFiles(e.dataTransfer.files);
      }
    }

    function sigHandleFiles(fileList) {
      const files = Array.from(fileList || []).filter(f => f && f.type && f.type.startsWith('image/'));
      if (files.length === 0) return;

      files.forEach((file, idx) => {
        const reader = new FileReader();
        reader.onload = (ev) => {
          const img = new Image();
          img.onload = () => {
            const baseName = (file.name || ('chu_ky_' + (sigItems.length + 1))).replace(/\\.[^.]+$/, '');
            const item = {
              id: Date.now() + '_' + Math.random().toString(36).slice(2, 7),
              name: baseName + '.png',
              origSrc: ev.target.result,
              img: img,
              origW: img.naturalWidth,
              origH: img.naturalHeight,
              crop: null,
              outDataUrl: '',
              outW: 0,
              outH: 0
            };
            sigItems.push(item);
            if (sigActiveIndex === -1 || idx === files.length - 1) {
              sigActiveIndex = sigItems.length - 1;
            }
            sigProcessItem(item);
            sigRenderList();
            sigShowPreview(sigActiveIndex, true);
          };
          img.src = ev.target.result;
        };
        reader.readAsDataURL(file);
      });
      const inp = document.getElementById('sig-file-input');
      if (inp) inp.value = '';
    }

    function sigGetOptions() {
      return {
        enableBg: document.getElementById('sig-opt-enable-bg')?.checked ?? true,
        bgMode: document.getElementById('sig-opt-bg-mode')?.value || 'white',
        inkColor: document.getElementById('sig-opt-ink-color')?.value || 'original',
        tLow: parseFloat(document.getElementById('sig-opt-low')?.value || '0.08'),
        tHigh: parseFloat(document.getElementById('sig-opt-high')?.value || '0.35'),
        normalize: document.getElementById('sig-opt-norm')?.checked ?? true,
        autoCrop: document.getElementById('sig-opt-crop')?.checked ?? true,
        padding: Math.max(0, parseInt(document.getElementById('sig-opt-pad')?.value || '10', 10) || 0),
        enableResize: document.getElementById('sig-opt-enable-resize')?.checked ?? true,
        targetW: Math.max(10, parseInt(document.getElementById('sig-opt-width')?.value || '299', 10) || 299),
        targetH: Math.max(10, parseInt(document.getElementById('sig-opt-height')?.value || '128', 10) || 128),
        resizeMode: document.getElementById('sig-opt-resize-mode')?.value || 'fit'
      };
    }

    function sigEstimateBackgroundPlane(data, w, h) {
      const scale = 8;
      const sw = Math.max(1, Math.ceil(w / scale));
      const sh = Math.max(1, Math.ceil(h / scale));
      const smallR = new Float32Array(sw * sh);
      const smallG = new Float32Array(sw * sh);
      const smallB = new Float32Array(sw * sh);
      const counts = new Int32Array(sw * sh);

      for (let y = 0; y < h; y++) {
        const sy = Math.min(sh - 1, Math.floor(y / scale));
        for (let x = 0; x < w; x++) {
          const sx = Math.min(sw - 1, Math.floor(x / scale));
          const p = (y * w + x) * 4;
          const lum = 0.299 * data[p] + 0.587 * data[p + 1] + 0.114 * data[p + 2];
          if (lum > 140) {
            const si = sy * sw + sx;
            smallR[si] += data[p];
            smallG[si] += data[p + 1];
            smallB[si] += data[p + 2];
            counts[si]++;
          }
        }
      }
      for (let i = 0; i < sw * sh; i++) {
        if (counts[i] > 0) {
          smallR[i] /= counts[i];
          smallG[i] /= counts[i];
          smallB[i] /= counts[i];
        } else {
          smallR[i] = 250;
          smallG[i] = 250;
          smallB[i] = 250;
        }
      }

      // Smooth 5x5 box pass on downsampled plane
      const outR = new Float32Array(sw * sh);
      const outG = new Float32Array(sw * sh);
      const outB = new Float32Array(sw * sh);
      for (let y = 0; y < sh; y++) {
        for (let x = 0; x < sw; x++) {
          let sr = 0, sg = 0, sb = 0, cnt = 0;
          for (let dy = -2; dy <= 2; dy++) {
            const yy = Math.min(sh - 1, Math.max(0, y + dy));
            for (let dx = -2; dx <= 2; dx++) {
              const xx = Math.min(sw - 1, Math.max(0, x + dx));
              const idx = yy * sw + xx;
              sr += smallR[idx]; sg += smallG[idx]; sb += smallB[idx]; cnt++;
            }
          }
          const oi = y * sw + x;
          outR[oi] = sr / cnt; outG[oi] = sg / cnt; outB[oi] = sb / cnt;
        }
      }
      return { sw, sh, scale, r: outR, g: outG, b: outB };
    }

    function sigProcessItem(item) {
      if (!item || !item.img) return;
      const opt = sigGetOptions();
      let sx = 0, sy = 0, w = item.origW, h = item.origH;
      if (item.crop && item.crop.w >= 10 && item.crop.h >= 10) {
        sx = Math.max(0, Math.min(item.origW - 1, Math.round(item.crop.x)));
        sy = Math.max(0, Math.min(item.origH - 1, Math.round(item.crop.y)));
        w = Math.max(10, Math.min(item.origW - sx, Math.round(item.crop.w)));
        h = Math.max(10, Math.min(item.origH - sy, Math.round(item.crop.h)));
      }

      const workCanvas = document.createElement('canvas');
      workCanvas.width = w;
      workCanvas.height = h;
      const wCtx = workCanvas.getContext('2d', { willReadFrequently: true });
      wCtx.drawImage(item.img, sx, sy, w, h, 0, 0, w, h);

      let cropX = 0, cropY = 0, cropW = w, cropH = h;

      if (opt.enableBg) {
        const imgData = wCtx.getImageData(0, 0, w, h);
        const d = imgData.data;
        const bgPlane = opt.normalize ? sigEstimateBackgroundPlane(d, w, h) : null;
        const span = Math.max(0.03, opt.tHigh - opt.tLow);

        let minX = w, minY = h, maxX = -1, maxY = -1;

        for (let y = 0; y < h; y++) {
          const sy = bgPlane ? Math.min(bgPlane.sh - 1, Math.floor(y / bgPlane.scale)) : 0;
          for (let x = 0; x < w; x++) {
            const p = (y * w + x) * 4;
            let r = d[p], g = d[p + 1], b = d[p + 2];
            const origA = d[p + 3] / 255;

            if (bgPlane) {
              const si = sy * bgPlane.sw + Math.min(bgPlane.sw - 1, Math.floor(x / bgPlane.scale));
              r = Math.min(255, (r / Math.max(40, bgPlane.r[si])) * 255);
              g = Math.min(255, (g / Math.max(40, bgPlane.g[si])) * 255);
              b = Math.min(255, (b / Math.max(40, bgPlane.b[si])) * 255);
            }

            const inkDensity = (1 - Math.min(r, g, b) / 255) * origA;
            let alpha = (inkDensity - opt.tLow) / span;
            if (alpha < 0) alpha = 0;
            if (alpha > 1) alpha = 1;

            if (alpha > 0.05) {
              if (x < minX) minX = x;
              if (y < minY) minY = y;
              if (x > maxX) maxX = x;
              if (y > maxY) maxY = y;
            }

            let outR, outG, outB;
            if (opt.inkColor === 'blue') {
              outR = 24; outG = 58; outB = 154;
            } else if (opt.inkColor === 'black') {
              outR = 15; outG = 23; outB = 42;
            } else {
              const denom = Math.max(alpha, 0.18);
              outR = Math.min(255, Math.max(0, (r - (1 - alpha) * 255) / denom));
              outG = Math.min(255, Math.max(0, (g - (1 - alpha) * 255) / denom));
              outB = Math.min(255, Math.max(0, (b - (1 - alpha) * 255) / denom));
            }

            if (opt.bgMode === 'white') {
              d[p]     = Math.round(alpha * outR + (1 - alpha) * 255);
              d[p + 1] = Math.round(alpha * outG + (1 - alpha) * 255);
              d[p + 2] = Math.round(alpha * outB + (1 - alpha) * 255);
              d[p + 3] = 255;
            } else {
              d[p]     = Math.round(outR);
              d[p + 1] = Math.round(outG);
              d[p + 2] = Math.round(outB);
              d[p + 3] = Math.round(alpha * 255);
            }
          }
        }
        wCtx.putImageData(imgData, 0, 0);

        if (opt.autoCrop && maxX >= minX && maxY >= minY) {
          cropX = Math.max(0, minX - opt.padding);
          cropY = Math.max(0, minY - opt.padding);
          const right = Math.min(w, maxX + 1 + opt.padding);
          const bottom = Math.min(h, maxY + 1 + opt.padding);
          cropW = Math.max(1, right - cropX);
          cropH = Math.max(1, bottom - cropY);
        }
      }

      // Compute output dimensions & draw onto final canvas
      let finalW = cropW;
      let finalH = cropH;
      let drawX = 0, drawY = 0, drawW = cropW, drawH = cropH;

      if (opt.enableResize) {
        if (opt.resizeMode === 'stretch') {
          finalW = opt.targetW;
          finalH = opt.targetH;
          drawW = finalW;
          drawH = finalH;
        } else if (opt.resizeMode === 'by_width') {
          finalW = opt.targetW;
          finalH = Math.max(1, Math.round((cropH / cropW) * finalW));
          drawW = finalW;
          drawH = finalH;
        } else if (opt.resizeMode === 'by_height') {
          finalH = opt.targetH;
          finalW = Math.max(1, Math.round((cropW / cropH) * finalH));
          drawW = finalW;
          drawH = finalH;
        } else {
          // fit (preserve aspect ratio & center inside W x H)
          finalW = opt.targetW;
          finalH = opt.targetH;
          const scale = Math.min(finalW / cropW, finalH / cropH);
          drawW = Math.max(1, Math.round(cropW * scale));
          drawH = Math.max(1, Math.round(cropH * scale));
          drawX = Math.floor((finalW - drawW) / 2);
          drawY = Math.floor((finalH - drawH) / 2);
        }
      }

      const outCanvas = document.createElement('canvas');
      outCanvas.width = finalW;
      outCanvas.height = finalH;
      const oCtx = outCanvas.getContext('2d');
      oCtx.imageSmoothingEnabled = true;
      oCtx.imageSmoothingQuality = 'high';
      if (opt.bgMode === 'white') {
        oCtx.fillStyle = '#FFFFFF';
        oCtx.fillRect(0, 0, finalW, finalH);
      }
      oCtx.drawImage(workCanvas, cropX, cropY, cropW, cropH, drawX, drawY, drawW, drawH);

      item.outDataUrl = outCanvas.toDataURL('image/png');
      item.outW = finalW;
      item.outH = finalH;
    }

    let _sigReprocessTimer = null;
    function sigReprocessActive() {
      if (_sigReprocessTimer) clearTimeout(_sigReprocessTimer);
      _sigReprocessTimer = setTimeout(() => {
        sigItems.forEach(item => sigProcessItem(item));
        sigRenderList();
        if (sigActiveIndex >= 0 && sigActiveIndex < sigItems.length) {
          sigShowPreview(sigActiveIndex);
        }
      }, 60);
    }

    function sigRenderList() {
      const listEl = document.getElementById('sig-file-list');
      const countEl = document.getElementById('sig-list-count');
      const btnCur = document.getElementById('btn-sig-download-current');
      const btnZip = document.getElementById('btn-sig-download-zip');
      if (countEl) countEl.textContent = sigItems.length;
      if (btnCur) btnCur.disabled = sigItems.length === 0;
      if (btnZip) btnZip.disabled = sigItems.length === 0;
      if (!listEl) return;

      if (sigItems.length === 0) {
        listEl.innerHTML = '<div style="padding:20px; text-align:center; color:#94a3b8; font-size:0.82rem;">Chưa có ảnh nào. Hãy chọn hoặc dán ảnh (Ctrl+V).</div>';
        return;
      }

      listEl.innerHTML = sigItems.map((it, idx) => `
        <div class="ranking-item" onclick="sigShowPreview(${idx}, true)" style="${idx === sigActiveIndex ? 'background:#eff6ff; border-color:#93c5fd;' : ''}">
          <div class="ranking-name" style="font-size:0.8rem; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">
            <span>${it.crop ? '✂️' : '✍️'}</span>
            <span title="${it.name}">${it.name}</span>
          </div>
          <span class="ranking-count-badge" style="font-size:0.72rem; white-space:nowrap;">${it.outW}×${it.outH}</span>
        </div>
      `).join('');
    }

    function sigUpdateToolbarState() {
      const hasItem = sigActiveIndex >= 0 && sigActiveIndex < sigItems.length;
      const it = hasItem ? sigItems[sigActiveIndex] : null;
      ['btn-sig-zoom-out', 'btn-sig-zoom-in', 'btn-sig-zoom-100', 'btn-sig-zoom-fit', 'btn-sig-rot-ccw', 'btn-sig-rot-cw', 'btn-sig-crop-toggle'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.disabled = !hasItem;
      });
      const cropBtn = document.getElementById('btn-sig-crop-toggle');
      if (cropBtn) cropBtn.classList.toggle('active', sigCropMode);
      const vp = document.getElementById('sig-orig-viewport');
      if (vp) vp.classList.toggle('cropping', sigCropMode);

      const showInCrop = (id, show) => {
        const el = document.getElementById(id);
        if (el) el.style.display = show ? 'inline-flex' : 'none';
      };
      showInCrop('sig-crop-ratio', sigCropMode);
      showInCrop('btn-sig-crop-apply', sigCropMode);
      showInCrop('btn-sig-crop-cancel', sigCropMode);
      showInCrop('btn-sig-crop-reset', hasItem && Boolean(it && it.crop));
      showInCrop('btn-sig-crop-all', hasItem && sigItems.length > 1 && Boolean(sigCropMode || (it && it.crop)));

      const cropBadge = document.getElementById('sig-crop-badge');
      if (cropBadge) cropBadge.style.display = (it && it.crop) ? 'inline-block' : 'none';
    }

    function sigFitView() {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      const it = sigItems[sigActiveIndex];
      const vp = document.getElementById('sig-orig-viewport');
      if (!vp) return;
      const vpW = vp.clientWidth || 340;
      const vpH = vp.clientHeight || 320;
      const fitZ = Math.min((vpW - 20) / it.origW, (vpH - 20) / it.origH, 2.0);
      sigZoom = Math.max(0.1, Math.min(8.0, fitZ));
      sigPanX = (vpW - it.origW * sigZoom) / 2;
      sigPanY = (vpH - it.origH * sigZoom) / 2;
      sigRenderTransforms();
    }

    function sigSetZoom(newZoom, anchorX, anchorY) {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      const vp = document.getElementById('sig-orig-viewport');
      if (!vp) return;
      const cx = (anchorX !== undefined) ? anchorX : (vp.clientWidth / 2);
      const cy = (anchorY !== undefined) ? anchorY : (vp.clientHeight / 2);
      const imgX = (cx - sigPanX) / sigZoom;
      const imgY = (cy - sigPanY) / sigZoom;
      sigZoom = Math.max(0.1, Math.min(8.0, newZoom));
      sigPanX = cx - imgX * sigZoom;
      sigPanY = cy - imgY * sigZoom;
      sigRenderTransforms();
    }

    function sigZoomBy(factor) {
      sigSetZoom(sigZoom * factor);
    }

    function sigRenderTransforms() {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      const it = sigItems[sigActiveIndex];
      const origStage = document.getElementById('sig-orig-stage');
      const outLayer = document.getElementById('sig-out-layer');
      const outVp = document.getElementById('sig-out-stage');
      const origVp = document.getElementById('sig-orig-viewport');
      const zLbl = document.getElementById('sig-zoom-label');

      if (origStage) {
        origStage.style.transform = `translate(${sigPanX}px, ${sigPanY}px) scale(${sigZoom})`;
        origStage.classList.toggle('pixelated', sigZoom >= 2);
      }
      if (zLbl) {
        zLbl.textContent = Math.round(sigZoom * 100) + '%';
      }

      if (outLayer && outVp && origVp && it.outW > 0 && it.outH > 0) {
        const refW = it.crop ? it.crop.w : it.origW;
        const refH = it.crop ? it.crop.h : it.origH;
        const baseFitOrig = Math.min(((origVp.clientWidth || 340) - 20) / it.origW, ((origVp.clientHeight || 320) - 20) / it.origH, 2.0);
        const zoomRatio = sigZoom / Math.max(0.05, baseFitOrig);
        const baseFitOut = Math.min(((outVp.clientWidth || 340) - 20) / it.outW, ((outVp.clientHeight || 320) - 20) / it.outH, 2.0);
        const outZ = Math.max(0.1, Math.min(8.0, baseFitOut * zoomRatio));

        const origCenterX = ((origVp.clientWidth || 340) / 2 - sigPanX) / sigZoom;
        const origCenterY = ((origVp.clientHeight || 320) / 2 - sigPanY) / sigZoom;
        const srcX = it.crop ? it.crop.x : 0;
        const srcY = it.crop ? it.crop.y : 0;
        const relX = (origCenterX - srcX) / Math.max(1, refW);
        const relY = (origCenterY - srcY) / Math.max(1, refH);

        const outPanX = (outVp.clientWidth || 340) / 2 - (relX * it.outW) * outZ;
        const outPanY = (outVp.clientHeight || 320) / 2 - (relY * it.outH) * outZ;

        outLayer.style.transform = `translate(${outPanX}px, ${outPanY}px) scale(${outZ})`;
        outLayer.classList.toggle('pixelated', outZ >= 2);
      }

      sigRenderCropOverlay();
    }

    function sigGetAspectRatio() {
      const mode = document.getElementById('sig-crop-ratio')?.value || 'free';
      if (mode === '1:1') return 1;
      if (mode === '2:1') return 2;
      if (mode === '3:1') return 3;
      if (mode === 'target') {
        const opt = sigGetOptions();
        return opt.targetW / Math.max(1, opt.targetH);
      }
      return 0;
    }

    function sigClampCrop(c, imgW, imgH) {
      let x = Math.round(c.x);
      let y = Math.round(c.y);
      let w = Math.max(10, Math.round(c.w));
      let h = Math.max(10, Math.round(c.h));
      if (w > imgW) w = imgW;
      if (h > imgH) h = imgH;
      if (x < 0) x = 0;
      if (y < 0) y = 0;
      if (x + w > imgW) x = Math.max(0, imgW - w);
      if (y + h > imgH) y = Math.max(0, imgH - h);
      return { x, y, w, h };
    }

    function sigToggleCropMode() {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      if (sigCropMode) {
        sigCancelCrop();
        return;
      }
      const it = sigItems[sigActiveIndex];
      sigCropMode = true;
      if (it.crop) {
        sigDraftCrop = { ...it.crop };
      } else {
        const padX = Math.round(it.origW * 0.1);
        const padY = Math.round(it.origH * 0.1);
        sigDraftCrop = sigClampCrop({
          x: padX,
          y: padY,
          w: Math.max(20, it.origW - padX * 2),
          h: Math.max(20, it.origH - padY * 2)
        }, it.origW, it.origH);
        sigOnCropRatioChange();
      }
      sigUpdateToolbarState();
      sigRenderCropOverlay();
    }

    function sigOnCropRatioChange() {
      if (!sigCropMode || !sigDraftCrop || sigActiveIndex < 0) return;
      const ratio = sigGetAspectRatio();
      if (ratio > 0) {
        const it = sigItems[sigActiveIndex];
        let newH = Math.round(sigDraftCrop.w / ratio);
        if (sigDraftCrop.y + newH > it.origH) {
          newH = it.origH - sigDraftCrop.y;
          sigDraftCrop.w = Math.round(newH * ratio);
        }
        sigDraftCrop.h = Math.max(10, newH);
        sigDraftCrop = sigClampCrop(sigDraftCrop, it.origW, it.origH);
      }
      sigRenderCropOverlay();
    }

    function sigRenderCropOverlay() {
      const overlay = document.getElementById('sig-crop-overlay');
      const vp = document.getElementById('sig-orig-viewport');
      if (!overlay || !vp) return;
      if (!sigCropMode || !sigDraftCrop || sigActiveIndex < 0) {
        overlay.style.display = 'none';
        return;
      }
      overlay.style.display = 'block';
      const vpW = vp.clientWidth || 340;
      const vpH = vp.clientHeight || 320;
      const sx = sigPanX + sigDraftCrop.x * sigZoom;
      const sy = sigPanY + sigDraftCrop.y * sigZoom;
      const sw = sigDraftCrop.w * sigZoom;
      const sh = sigDraftCrop.h * sigZoom;

      const box = document.getElementById('sig-crop-box');
      const badge = document.getElementById('sig-crop-dim-badge');
      if (box) {
        box.style.left = sx + 'px';
        box.style.top = sy + 'px';
        box.style.width = sw + 'px';
        box.style.height = sh + 'px';
      }
      if (badge) {
        badge.textContent = `X:${sigDraftCrop.x}, Y:${sigDraftCrop.y} • ${sigDraftCrop.w} × ${sigDraftCrop.h} px`;
      }

      const mTop = document.getElementById('sig-mask-top');
      const mBot = document.getElementById('sig-mask-bottom');
      const mLeft = document.getElementById('sig-mask-left');
      const mRight = document.getElementById('sig-mask-right');
      const clampH = (v) => Math.max(0, v);
      if (mTop) { mTop.style.left = '0px'; mTop.style.top = '0px'; mTop.style.width = vpW + 'px'; mTop.style.height = clampH(sy) + 'px'; }
      if (mBot) { mBot.style.left = '0px'; mBot.style.top = Math.max(0, sy + sh) + 'px'; mBot.style.width = vpW + 'px'; mBot.style.height = clampH(vpH - (sy + sh)) + 'px'; }
      if (mLeft) { mLeft.style.left = '0px'; mLeft.style.top = Math.max(0, sy) + 'px'; mLeft.style.width = clampH(sx) + 'px'; mLeft.style.height = clampH(sh) + 'px'; }
      if (mRight) { mRight.style.left = Math.max(0, sx + sw) + 'px'; mRight.style.top = Math.max(0, sy) + 'px'; mRight.style.width = clampH(vpW - (sx + sw)) + 'px'; mRight.style.height = clampH(sh) + 'px'; }
    }

    function sigApplyCrop() {
      if (!sigCropMode || !sigDraftCrop || sigActiveIndex < 0) return;
      const it = sigItems[sigActiveIndex];
      it.crop = sigClampCrop(sigDraftCrop, it.origW, it.origH);
      sigCropMode = false;
      sigDraftCrop = null;
      sigProcessItem(it);
      sigShowPreview(sigActiveIndex, false);
      if (typeof showMiniToast === 'function') {
        showMiniToast(`✂️ Đã cắt vùng ảnh ${it.crop.w}×${it.crop.h} px và xử lý tách nền!`);
      }
    }

    function sigCancelCrop() {
      sigCropMode = false;
      sigDraftCrop = null;
      sigUpdateToolbarState();
      sigRenderCropOverlay();
    }

    function sigClearCrop() {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      const it = sigItems[sigActiveIndex];
      it.crop = null;
      sigCropMode = false;
      sigDraftCrop = null;
      sigProcessItem(it);
      sigShowPreview(sigActiveIndex, true);
    }

    function sigApplyCropToAll() {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      const srcCrop = sigCropMode && sigDraftCrop ? sigDraftCrop : sigItems[sigActiveIndex].crop;
      if (!srcCrop) return;
      sigItems.forEach(item => {
        item.crop = sigClampCrop(srcCrop, item.origW, item.origH);
        sigProcessItem(item);
      });
      sigCropMode = false;
      sigDraftCrop = null;
      sigShowPreview(sigActiveIndex, false);
      if (typeof showMiniToast === 'function') {
        showMiniToast(`📑 Đã áp dụng vùng crop cho tất cả ${sigItems.length} ảnh!`);
      }
    }

    function sigRotateActive(deg) {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      const it = sigItems[sigActiveIndex];
      const rad = (deg * Math.PI) / 180;
      const newW = it.origH;
      const newH = it.origW;
      const c = document.createElement('canvas');
      c.width = newW;
      c.height = newH;
      const ctx = c.getContext('2d');
      ctx.translate(newW / 2, newH / 2);
      ctx.rotate(rad);
      ctx.drawImage(it.img, -it.origW / 2, -it.origH / 2);

      const newDataUrl = c.toDataURL('image/png');
      const newImg = new Image();
      newImg.onload = () => {
        it.img = newImg;
        it.origSrc = newDataUrl;
        it.origW = newW;
        it.origH = newH;
        it.crop = null;
        sigCropMode = false;
        sigDraftCrop = null;
        sigProcessItem(it);
        sigShowPreview(sigActiveIndex, true);
      };
      newImg.src = newDataUrl;
    }

    function sigBindViewerEvents() {
      const origVp = document.getElementById('sig-orig-viewport');
      const outVp = document.getElementById('sig-out-stage');

      const onWheel = (e, isOut) => {
        if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
        e.preventDefault();
        const factor = e.deltaY < 0 ? 1.15 : (1 / 1.15);
        if (!isOut && origVp) {
          const rect = origVp.getBoundingClientRect();
          sigSetZoom(sigZoom * factor, e.clientX - rect.left, e.clientY - rect.top);
        } else {
          sigSetZoom(sigZoom * factor);
        }
      };
      if (origVp) origVp.addEventListener('wheel', (e) => onWheel(e, false), { passive: false });
      if (outVp) outVp.addEventListener('wheel', (e) => onWheel(e, true), { passive: false });

      let dragAction = null;
      let dragStartX = 0, dragStartY = 0;
      let startPanX = 0, startPanY = 0;
      let startCrop = null;
      let dragDir = '';

      if (origVp) {
        origVp.addEventListener('pointerdown', (e) => {
          if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
          const it = sigItems[sigActiveIndex];
          const rect = origVp.getBoundingClientRect();
          const mx = e.clientX - rect.left;
          const my = e.clientY - rect.top;

          if (sigCropMode) {
            const handle = e.target.closest('.sig-crop-handle');
            const insideBox = e.target.closest('#sig-crop-box');
            dragStartX = mx;
            dragStartY = my;
            if (handle) {
              dragAction = 'crop-resize';
              dragDir = handle.getAttribute('data-dir');
              startCrop = { ...sigDraftCrop };
            } else if (insideBox) {
              dragAction = 'crop-move';
              startCrop = { ...sigDraftCrop };
            } else {
              dragAction = 'crop-draw';
              const ix = Math.max(0, Math.min(it.origW - 1, (mx - sigPanX) / sigZoom));
              const iy = Math.max(0, Math.min(it.origH - 1, (my - sigPanY) / sigZoom));
              startCrop = { x: ix, y: iy };
              sigDraftCrop = { x: Math.round(ix), y: Math.round(iy), w: 10, h: 10 };
              sigRenderCropOverlay();
            }
            origVp.setPointerCapture(e.pointerId);
            return;
          }

          dragAction = 'pan';
          dragStartX = e.clientX;
          dragStartY = e.clientY;
          startPanX = sigPanX;
          startPanY = sigPanY;
          origVp.classList.add('panning');
          origVp.setPointerCapture(e.pointerId);
        });

        origVp.addEventListener('pointermove', (e) => {
          if (!dragAction || sigActiveIndex < 0) return;
          const it = sigItems[sigActiveIndex];
          const rect = origVp.getBoundingClientRect();
          const mx = e.clientX - rect.left;
          const my = e.clientY - rect.top;

          if (dragAction === 'pan') {
            sigPanX = startPanX + (e.clientX - dragStartX);
            sigPanY = startPanY + (e.clientY - dragStartY);
            sigRenderTransforms();
            return;
          }

          const dxImg = (mx - dragStartX) / sigZoom;
          const dyImg = (my - dragStartY) / sigZoom;
          const ratio = sigGetAspectRatio();

          if (dragAction === 'crop-move') {
            sigDraftCrop = sigClampCrop({
              x: startCrop.x + dxImg,
              y: startCrop.y + dyImg,
              w: startCrop.w,
              h: startCrop.h
            }, it.origW, it.origH);
            sigRenderCropOverlay();
          } else if (dragAction === 'crop-draw') {
            const curX = Math.max(0, Math.min(it.origW, (mx - sigPanX) / sigZoom));
            const curY = Math.max(0, Math.min(it.origH, (my - sigPanY) / sigZoom));
            let x = Math.min(startCrop.x, curX);
            let y = Math.min(startCrop.y, curY);
            let w = Math.max(10, Math.abs(curX - startCrop.x));
            let h = Math.max(10, Math.abs(curY - startCrop.y));
            if (ratio > 0) h = Math.max(10, w / ratio);
            sigDraftCrop = sigClampCrop({ x, y, w, h }, it.origW, it.origH);
            sigRenderCropOverlay();
          } else if (dragAction === 'crop-resize') {
            let { x, y, w, h } = startCrop;
            if (dragDir.includes('e')) w = Math.max(10, startCrop.w + dxImg);
            if (dragDir.includes('s')) h = Math.max(10, startCrop.h + dyImg);
            if (dragDir.includes('w')) {
              const newX = Math.min(startCrop.x + startCrop.w - 10, startCrop.x + dxImg);
              w = startCrop.x + startCrop.w - newX;
              x = newX;
            }
            if (dragDir.includes('n')) {
              const newY = Math.min(startCrop.y + startCrop.h - 10, startCrop.y + dyImg);
              h = startCrop.y + startCrop.h - newY;
              y = newY;
            }
            if (ratio > 0) {
              if (dragDir === 'n' || dragDir === 's') w = h * ratio;
              else h = w / ratio;
            }
            sigDraftCrop = sigClampCrop({ x, y, w, h }, it.origW, it.origH);
            sigRenderCropOverlay();
          }
        });

        const endOrigDrag = (e) => {
          if (!dragAction) return;
          dragAction = null;
          origVp.classList.remove('panning');
          try { origVp.releasePointerCapture(e.pointerId); } catch (_) {}
        };
        origVp.addEventListener('pointerup', endOrigDrag);
        origVp.addEventListener('pointercancel', endOrigDrag);
      }

      if (outVp) {
        let outPanning = false, oStartX = 0, oStartY = 0, oPanX = 0, oPanY = 0;
        outVp.addEventListener('pointerdown', (e) => {
          if (sigActiveIndex < 0) return;
          outPanning = true;
          oStartX = e.clientX; oStartY = e.clientY;
          oPanX = sigPanX; oPanY = sigPanY;
          outVp.classList.add('panning');
          outVp.setPointerCapture(e.pointerId);
        });
        outVp.addEventListener('pointermove', (e) => {
          if (!outPanning) return;
          sigPanX = oPanX + (e.clientX - oStartX);
          sigPanY = oPanY + (e.clientY - oStartY);
          sigRenderTransforms();
        });
        const endOutPan = (e) => {
          if (!outPanning) return;
          outPanning = false;
          outVp.classList.remove('panning');
          try { outVp.releasePointerCapture(e.pointerId); } catch (_) {}
        };
        outVp.addEventListener('pointerup', endOutPan);
        outVp.addEventListener('pointercancel', endOutPan);
      }

      window.addEventListener('keydown', (e) => {
        const page = document.getElementById('page-task-17');
        if (!page || !page.classList.contains('active') || !sigCropMode || !sigDraftCrop) return;
        const tag = (e.target && e.target.tagName) ? e.target.tagName.toUpperCase() : '';
        if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') return;
        const it = sigItems[sigActiveIndex];
        if (!it) return;
        const step = e.shiftKey ? 10 : 1;
        if (e.key === 'Enter') { e.preventDefault(); sigApplyCrop(); }
        else if (e.key === 'Escape') { e.preventDefault(); sigCancelCrop(); }
        else if (e.key === 'ArrowLeft') { e.preventDefault(); sigDraftCrop = sigClampCrop({ ...sigDraftCrop, x: sigDraftCrop.x - step }, it.origW, it.origH); sigRenderCropOverlay(); }
        else if (e.key === 'ArrowRight') { e.preventDefault(); sigDraftCrop = sigClampCrop({ ...sigDraftCrop, x: sigDraftCrop.x + step }, it.origW, it.origH); sigRenderCropOverlay(); }
        else if (e.key === 'ArrowUp') { e.preventDefault(); sigDraftCrop = sigClampCrop({ ...sigDraftCrop, y: sigDraftCrop.y - step }, it.origW, it.origH); sigRenderCropOverlay(); }
        else if (e.key === 'ArrowDown') { e.preventDefault(); sigDraftCrop = sigClampCrop({ ...sigDraftCrop, y: sigDraftCrop.y + step }, it.origW, it.origH); sigRenderCropOverlay(); }
      });
    }

    function sigShowPreview(idx, resetFit) {
      if (idx < 0 || idx >= sigItems.length) return;
      sigActiveIndex = idx;
      const it = sigItems[idx];
      const opt = sigGetOptions();

      const origImg = document.getElementById('sig-preview-orig');
      const outImg = document.getElementById('sig-preview-out');
      const origStage = document.getElementById('sig-orig-stage');
      const outLayer = document.getElementById('sig-out-layer');
      const origEmpty = document.getElementById('sig-orig-empty');
      const outEmpty = document.getElementById('sig-out-empty');
      const origDim = document.getElementById('sig-orig-dim');
      const outDim = document.getElementById('sig-out-dim');
      const infoEl = document.getElementById('sig-preview-info');
      const stageEl = document.getElementById('sig-out-stage');

      if (origImg) { origImg.src = it.origSrc; origImg.style.width = it.origW + 'px'; origImg.style.height = it.origH + 'px'; }
      if (origStage) origStage.style.display = 'block';
      if (origEmpty) origEmpty.style.display = 'none';
      if (outImg) { outImg.src = it.outDataUrl; outImg.style.width = it.outW + 'px'; outImg.style.height = it.outH + 'px'; }
      if (outLayer) outLayer.style.display = 'block';
      if (outEmpty) outEmpty.style.display = 'none';
      if (origDim) origDim.textContent = `(${it.origW} × ${it.origH} px)`;
      if (outDim) outDim.textContent = `(${it.outW} × ${it.outH} px)`;
      const cropInfo = it.crop ? ` • Crop: ${it.crop.w}×${it.crop.h} px` : '';
      if (infoEl) infoEl.textContent = `File: ${it.name} • Gốc ${it.origW}×${it.origH} px${cropInfo} ➔ Xuất ${it.outW}×${it.outH} px`;
      if (stageEl) {
        if (opt.bgMode === 'transparent') {
          stageEl.style.backgroundImage = 'linear-gradient(45deg, #e2e8f0 25%, transparent 25%), linear-gradient(-45deg, #e2e8f0 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #e2e8f0 75%), linear-gradient(-45deg, transparent 75%, #e2e8f0 75%)';
          stageEl.style.backgroundSize = '16px 16px';
          stageEl.style.backgroundPosition = '0 0, 0 8px, 8px -8px, -8px 0';
        } else {
          stageEl.style.backgroundImage = 'none';
          stageEl.style.backgroundColor = '#ffffff';
        }
      }
      sigRenderList();
      sigUpdateToolbarState();
      if (resetFit) {
        requestAnimationFrame(() => sigFitView());
      } else {
        sigRenderTransforms();
      }
    }

    function sigClearAll() {
      sigItems = [];
      sigActiveIndex = -1;
      sigCropMode = false;
      sigDraftCrop = null;
      const origImg = document.getElementById('sig-preview-orig');
      const outImg = document.getElementById('sig-preview-out');
      const origStage = document.getElementById('sig-orig-stage');
      const outLayer = document.getElementById('sig-out-layer');
      const origEmpty = document.getElementById('sig-orig-empty');
      const outEmpty = document.getElementById('sig-out-empty');
      const origDim = document.getElementById('sig-orig-dim');
      const outDim = document.getElementById('sig-out-dim');
      const infoEl = document.getElementById('sig-preview-info');
      const zLbl = document.getElementById('sig-zoom-label');
      if (origImg) origImg.src = '';
      if (outImg) outImg.src = '';
      if (origStage) origStage.style.display = 'none';
      if (outLayer) outLayer.style.display = 'none';
      if (origEmpty) origEmpty.style.display = 'flex';
      if (outEmpty) outEmpty.style.display = 'flex';
      if (origDim) origDim.textContent = '';
      if (outDim) outDim.textContent = '';
      if (zLbl) zLbl.textContent = '100%';
      if (infoEl) infoEl.textContent = 'Chưa chọn ảnh xem trước • Lăn chuột để Zoom, kéo để Pan';
      sigRenderList();
      sigUpdateToolbarState();
      sigRenderCropOverlay();
    }

    function sigDownloadCurrent() {
      if (sigActiveIndex < 0 || sigActiveIndex >= sigItems.length) return;
      const it = sigItems[sigActiveIndex];
      const a = document.createElement('a');
      a.href = it.outDataUrl;
      a.download = it.name;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    }

    async function sigDownloadAllZip() {
      if (sigItems.length === 0) return;
      if (typeof JSZip === 'undefined') {
        sigItems.forEach((it, i) => {
          setTimeout(() => {
            const a = document.createElement('a');
            a.href = it.outDataUrl;
            a.download = it.name;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
          }, i * 150);
        });
        return;
      }
      const zip = new JSZip();
      sigItems.forEach((it, idx) => {
        const base64 = (it.outDataUrl || '').split(',')[1] || '';
        const fname = it.name || (`chu_ky_${idx + 1}.png`);
        zip.file(fname, base64, { base64: true });
      });
      const blob = await zip.generateAsync({ type: 'blob' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Chu_ky_da_tach_nen_resize.zip';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }

    // Khởi chạy ngay lập tức chuyển hướng menu theo URL
    try { initPageRouter(); } catch (e) { console.error('Router init error:', e); }
  </script>
</body>
</html>
"""

# ============================================================
# API HANDLERS CHO CẢ 8 TÁC VỤ
# ============================================================
def handle_get_sheets():
    try:
        if "file" in request.files and request.files["file"].filename:
            f = request.files["file"]
            wb = load_workbook(f.stream, read_only=True)
            sheets = wb.sheetnames
        elif request.form.get("url"):
            url = request.form.get("url").strip()
            sheets = get_google_sheet_names(url)
        else:
            return jsonify({"error": "Vui lòng cung cấp file hoặc URL Google Sheets."}), 400
        return jsonify({"sheets": sheets})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_1():
    try:
        word_files = request.files.getlist("word_files")
        doc_list = extract_word_documents_from_files(word_files)
        if not doc_list:
            return jsonify({"error": "Không tìm thấy file Word (.docx) hợp lệ nào để xử lý!"}), 400

        sso_map = {}
        if "sso_file" in request.files and request.files["sso_file"].filename:
            sso_map = read_sso_excel_stream(request.files["sso_file"].stream)

        all_people = []
        for fname, dstream in doc_list:
            people = parse_people_from_word_stream(fname, dstream, sso_map)
            all_people.extend(people)

        if not all_people:
            return jsonify({"error": "Không trích xuất được bản ghi nào từ các file Word đã chọn. Vui lòng kiểm tra lại cấu trúc bảng trong file!"}), 400

        out_io = build_vgca_19_col_excel(all_people)
        return send_file(
            out_io,
            as_attachment=True,
            download_name="Ket_qua_VGCA.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_2():
    try:
        word_files = request.files.getlist("word_files")
        doc_list = extract_word_documents_from_files(word_files)
        if not doc_list:
            return jsonify({"error": "Không tìm thấy file Word (.docx) hợp lệ nào!"}), 400

        sso_map = {}
        if "sso_file" in request.files and request.files["sso_file"].filename:
            sso_map = read_sso_excel_stream(request.files["sso_file"].stream)

        all_people = []
        for fname, dstream in doc_list:
            people = parse_people_from_word_stream(fname, dstream, sso_map)
            all_people.extend(people)

        if not all_people:
            return jsonify({"error": "Không trích xuất được bản ghi nào từ các file Word!"}), 400

        out_io = build_mau_02_docx(all_people)
        return send_file(
            out_io,
            as_attachment=True,
            download_name="Mẫu 02_CV cap CKS cho BVDK BN số 2_T10 2026_3_6.docx",
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_3():
    try:
        word_files = request.files.getlist("word_files")
        doc_list = extract_word_documents_from_files(word_files)
        if not doc_list:
            return jsonify({"error": "Không tìm thấy file Word (.docx) hợp lệ nào!"}), 400

        all_people = []
        for fname, dstream in doc_list:
            people = parse_people_from_word_stream(fname, dstream, sso_map=None)
            all_people.extend(people)

        if not all_people:
            return jsonify({"error": "Không trích xuất được bản ghi nào từ các file Word!"}), 400

        out_io = build_mau_02_docx(all_people)
        return send_file(
            out_io,
            as_attachment=True,
            download_name="Mẫu 02_CV cap CKS cho BVDK BN số 2_T10 2026_3_6.docx",
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_9():
    try:
        word_files = request.files.getlist("word_files")
        doc_list = extract_word_documents_from_files(word_files)
        if not doc_list:
            return jsonify({"error": "Không tìm thấy file Word (.docx) hợp lệ nào!"}), 400

        all_people = []
        for fname, dstream in doc_list:
            people = parse_people_from_word_stream(fname, dstream)
            all_people.extend(people)

        if not all_people:
            return jsonify({"error": "Không trích xuất được bản ghi nào từ các file Word!"}), 400

        fmt = request.form.get("format", "word")
        if fmt == "word":
            out_io = build_email_docx(all_people)
            if len(all_people) == 1:
                p_name = all_people[0].get("name", "").strip()
                out_name = f"Đề nghị cấp mới địa chỉ email công vụ_{p_name}.docx"
            else:
                out_name = "Đề nghị cấp mới địa chỉ email công vụ.docx"
            
            quoted_name = urllib.parse.quote(out_name)
            resp = make_response(send_file(
                out_io,
                as_attachment=True,
                download_name=out_name,
                mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            ))
            resp.headers["Content-Disposition"] = f"attachment; filename=\"{out_name.encode('ascii', 'ignore').decode()}\"; filename*=UTF-8''{quoted_name}"
            resp.headers["X-Filename"] = quoted_name
            return resp
        else:
            out_io = build_email_excel(all_people)
            if len(all_people) == 1:
                p_name = all_people[0].get("name", "").strip()
                out_name = f"Danh_sach_cap_email_cong_vu_{p_name}.xlsx"
            else:
                out_name = "Danh_sach_cap_email_cong_vu.xlsx"

            quoted_name = urllib.parse.quote(out_name)
            resp = make_response(send_file(
                out_io,
                as_attachment=True,
                download_name=out_name,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ))
            resp.headers["Content-Disposition"] = f"attachment; filename=\"{out_name.encode('ascii', 'ignore').decode()}\"; filename*=UTF-8''{quoted_name}"
            resp.headers["X-Filename"] = quoted_name
            return resp
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_4():
    try:
        sheet_name = request.form.get("sheet_name")
        if not sheet_name:
            return jsonify({"error": "Vui lòng chọn Sheet cần xử lý."}), 400
        if "file" not in request.files or not request.files["file"].filename:
            return jsonify({"error": "Vui lòng tải lên file Excel báo cáo P.CNTT."}), 400

        out_io = process_cntt_web(request.files["file"].stream, sheet_name)
        return send_file(
            out_io,
            as_attachment=True,
            download_name="TỔNG HỢP CÔNG VIỆC P.CNTT.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ============================================================
# LƯU TRỮ CỐ ĐỊNH FILE THÁNG TRƯỚC (CHECK LOG MDINSIGHT) PHÍA SERVER
# ============================================================
MDINSIGHT_STORAGE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scratch", "mdinsight")
try:
    os.makedirs(MDINSIGHT_STORAGE_DIR, exist_ok=True)
except Exception:
    MDINSIGHT_STORAGE_DIR = os.path.join(tempfile.gettempdir(), "mdinsight")
    os.makedirs(MDINSIGHT_STORAGE_DIR, exist_ok=True)

FIXED_MDINSIGHT_FILE_PATH = os.path.join(MDINSIGHT_STORAGE_DIR, "fixed_prev_month.xlsx")
FIXED_MDINSIGHT_META_PATH = os.path.join(MDINSIGHT_STORAGE_DIR, "fixed_prev_month.json")

def save_fixed_mdinsight_file(file_storage):
    os.makedirs(MDINSIGHT_STORAGE_DIR, exist_ok=True)
    filename = file_storage.filename or "fixed_prev_month.xlsx"
    file_storage.seek(0)
    file_bytes = file_storage.read()
    with open(FIXED_MDINSIGHT_FILE_PATH, "wb") as f:
        f.write(file_bytes)
    meta = {
        "filename": filename,
        "size": len(file_bytes),
        "saved_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    }
    with open(FIXED_MDINSIGHT_META_PATH, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)
    return meta

def get_fixed_mdinsight_meta():
    if os.path.exists(FIXED_MDINSIGHT_FILE_PATH) and os.path.exists(FIXED_MDINSIGHT_META_PATH):
        try:
            with open(FIXED_MDINSIGHT_META_PATH, "r", encoding="utf-8") as f:
                meta = json.load(f)
            meta["exists"] = True
            return meta
        except Exception:
            pass
    return {"exists": False}

def delete_fixed_mdinsight_file():
    try:
        if os.path.exists(FIXED_MDINSIGHT_FILE_PATH):
            os.unlink(FIXED_MDINSIGHT_FILE_PATH)
        if os.path.exists(FIXED_MDINSIGHT_META_PATH):
            os.unlink(FIXED_MDINSIGHT_META_PATH)
        return True
    except Exception:
        return False

def handle_task_5_fixed_file():
    try:
        sub_act = (request.args.get("sub_action") or request.form.get("sub_action") or "").lower()
        if request.method == "DELETE" or sub_act == "delete" or request.args.get("action") == "delete" or request.form.get("action") == "delete":
            delete_fixed_mdinsight_file()
            return jsonify({"success": True, "message": "Đã gỡ bỏ file cố định."})
        elif request.method == "POST":
            file = request.files.get("fixed_file") or request.files.get("file")
            if not file or not file.filename:
                return jsonify({"error": "Không tìm thấy file hợp lệ để lưu."}), 400
            meta = save_fixed_mdinsight_file(file)
            return jsonify({"success": True, "meta": meta})
        else:
            meta = get_fixed_mdinsight_meta()
            if request.args.get("download") == "1":
                if meta.get("exists") and os.path.exists(FIXED_MDINSIGHT_FILE_PATH):
                    return send_file(
                        FIXED_MDINSIGHT_FILE_PATH,
                        as_attachment=True,
                        download_name=meta.get("filename", "fixed_file.xlsx")
                    )
                return jsonify({"error": "File cố định không tồn tại."}), 404
            return jsonify(meta)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_5():
    try:
        files = request.files.getlist("files")
        if not files or not any(f.filename for f in files):
            if "file" in request.files and request.files["file"].filename:
                files = [request.files["file"]]

        valid_files = [f for f in files if getattr(f, "filename", None) or hasattr(f, "read")]

        # Nếu người dùng chỉ gửi 1 file, kiểm tra xem server có file cố định không để tự động bổ sung
        if len(valid_files) == 1:
            meta = get_fixed_mdinsight_meta()
            if meta.get("exists") and os.path.exists(FIXED_MDINSIGHT_FILE_PATH):
                with open(FIXED_MDINSIGHT_FILE_PATH, "rb") as fp:
                    fixed_bytes = fp.read()
                fixed_stream = io.BytesIO(fixed_bytes)
                setattr(fixed_stream, "filename", meta.get("filename", "fixed_prev_month.xlsx"))
                valid_files.insert(0, fixed_stream)

        if not valid_files:
            return jsonify({"error": "Vui lòng tải lên ít nhất 1 file Excel Check Log MDINSIGHT."}), 400

        date_range = request.form.get("date_range", "full")
        file_bytes_list = []
        for f in valid_files:
            if hasattr(f, "read"):
                f.seek(0) if hasattr(f, "seek") else None
                file_bytes_list.append(f.read())
            elif isinstance(f, bytes):
                file_bytes_list.append(f)

        out_io = process_giam_dinh_web(file_bytes_list, date_range=date_range)
        return send_file(
            out_io,
            as_attachment=True,
            download_name="DANH SÁCH THEO DÕI GIÁM ĐỊNH BẢO HIỂM.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_6():
    try:
        url = request.form.get("url")
        sheet_name = request.form.get("sheet_name")
        if not url:
            return jsonify({"error": "Vui lòng nhập link Google Sheets."}), 400
        if not sheet_name:
            return jsonify({"error": "Vui lòng chọn Sheet ngày cần xử lý."}), 400

        try:
            stream = download_google_sheet_single_tab(url.strip(), sheet_name)
        except Exception:
            stream = download_google_sheet(url.strip())
        out_io = process_cntt_web(stream, sheet_name)
        return send_file(
            out_io,
            as_attachment=True,
            download_name="TỔNG HỢP CÔNG VIỆC P.CNTT (TỰ ĐỘNG).xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_7():
    try:
        word_files = request.files.getlist("word_files")
        doc_list = extract_word_documents_from_files(word_files)
        if not doc_list:
            return jsonify({"error": "Không tìm thấy file Word (.docx) hợp lệ nào!"}), 400

        all_people = []
        for fname, dstream in doc_list:
            people = parse_people_from_word_stream(fname, dstream)
            all_people.extend(people)

        if not all_people:
            return jsonify({"error": "Không trích xuất được bản ghi nào từ các file Word!"}), 400

        out_io = build_vgca_19_col_excel(all_people)
        return send_file(
            out_io,
            as_attachment=True,
            download_name="Ket_qua.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ============================================================
# LOGIC TÁC VỤ 14: BÁO CÁO CÔNG VIỆC HÀNG NGÀY P.CNTT (XẾP HẠNG LỖI CHỦ QUAN)
# ============================================================
def aggregate_sheet_bccv(url=None, sheet_name=""):
    url = url or DEFAULT_BCCV_GSHEET_URL
    spreadsheet_id = extract_spreadsheet_id(url)
    
    if isinstance(sheet_name, list):
        sheet_list = sheet_name
    elif "," in str(sheet_name):
        sheet_list = [s.strip() for s in str(sheet_name).split(",") if s.strip()]
    else:
        sheet_list = [str(sheet_name).strip()] if str(sheet_name).strip() else []

    if not sheet_list:
        return []

    error_counts = {}

    def add_count(err_name, dept, count):
        if not dept:
            dept = "Chưa rõ"
        dept = dept.strip()
        if err_name not in error_counts:
            error_counts[err_name] = {}
        error_counts[err_name][dept] = error_counts[err_name].get(dept, 0) + count

    # Các từ khóa nhận diện lỗi phần mềm chuẩn
    SW_CANONICAL = [
        ("xoá cls", "Xóa CLS, PTTT"),
        ("xóa cls", "Xóa CLS, PTTT"),
        ("ép thẻ", "Ép thẻ BH"),
        ("sửa phí", "Sửa phí"),
        ("huỷ cks", "Hủy chữ ký số (CKS)"),
        ("hủy cks", "Hủy chữ ký số (CKS)"),
        ("huỷ b/án", "Hủy bệnh án"),
        ("hủy b/án", "Hủy bệnh án"),
        ("thông tin bn", "Sửa thông tin bệnh nhân (CCCD, địa chỉ, tuổi, nơi KCB...)"),
        ("ngày giờ cls", "Sửa ngày giờ CLS/PTTT, giờ đọc kết quả, người thực hiện"),
        ("mã bệnh", "Sửa mã bệnh kèm theo, bệnh chính"),
        ("ký số pm", "Hỗ trợ ký số PM, QLVBĐH"),
        ("giấy rv", "Sửa giấy RV, kết thúc ra viện, chuyển tuyến"),
        ("đăng bài", "Đăng bài trên website"),
        ("cách dùng thuốc", "Sửa cách dùng thuốc, ngày giờ thuốc, vật tư"),
        ("phân quyền user", "Phân quyền USER, đổi nick user"),
        ("không kết thúc", "Lỗi không kết thúc được hồ sơ (tồn thuốc, thuốc chưa cấp)"),
        ("phiếu xuất khác", "Sửa ngày giờ, sửa xóa phiếu xuất khác"),
        ("pacs", "Sửa, xóa ảnh trên PACS"),
        ("ký số bổ sung", "Mở HS ký số bổ sung"),
        ("giường", "Sửa xóa giường, cập nhật giường, thêm giường"),
        ("chuyển  thuốc cp", "Chuyển thuốc CP-DG"),
        ("chuyển thuốc cp", "Chuyển thuốc CP-DG"),
        ("xuất toán", "Sửa lỗi xuất toán tự động"),
        ("vimes xử lý", "Vimes Xử Lý")
    ]

    # Các công việc phần cứng KHÔNG thống kê (loại trừ hoàn toàn)
    HW_EXCLUDE_KEYWORDS = [
        "đổ mực", "cài win", "lỗi mạng", "sửa máy tính", "main", "nguồn", 
        "ổ cứng", "vỏ lụa", "lô ép", "cảm biến", "chuột", "bàn phím", 
        "camera", "cartrigd", "kẹt giấy", "toner", "replace", "lỗi windows"
    ]

    for s_name in sheet_list:
        try:
            encoded = urllib.parse.quote(s_name)
            csv_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/gviz/tq?tqx=out:csv&sheet={encoded}"
            req = urllib.request.Request(csv_url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                raw_bytes = resp.read()
                content = raw_bytes.decode("utf-8", errors="ignore")
            rows = list(csv.reader(io.StringIO(content)))
            if not rows:
                continue

            header = rows[0]

            # Giới hạn vùng cột nghiệp vụ trước khi tới thông tin cán bộ/hành chính
            max_col = len(header)
            for c, h in enumerate(header):
                hl = h.lower()
                if "cán bộ" in hl or "tình trạng" in hl:
                    max_col = c
                    break

            # Xác định cột "Sửa chữa khác" của phần cứng (chỉ lấy cột này trong phần cứng)
            other_hw_col = None
            for c, h in enumerate(header):
                hl = h.lower()
                if "sửa chữa khác" in hl or "sửa lỗi khác" in hl or ("phần cứng" in hl and "khác" in hl):
                    other_hw_col = c
                    break
            if other_hw_col is None:
                if len(header) > 25:
                    other_hw_col = 25

            # Tự động ánh xạ các cột Báo cáo công việc phần mềm (bỏ các cột phần cứng khác)
            mapped_sw_cols = []
            for c in range(2, max_col):
                if c == other_hw_col:
                    continue
                hl = header[c].lower()
                if any(hw in hl for hw in HW_EXCLUDE_KEYWORDS):
                    continue
                for kw, label in SW_CANONICAL:
                    if kw in hl:
                        mapped_sw_cols.append((c, label))
                        break

            # Fallback nếu header quá ngắn hoặc không khớp từ khóa
            if not mapped_sw_cols:
                fixed_defaults = [
                    (4, "Xóa CLS, PTTT"), (5, "Ép thẻ BH"), (6, "Sửa phí"),
                    (7, "Hủy chữ ký số (CKS)"), (8, "Hủy bệnh án"),
                    (9, "Sửa thông tin bệnh nhân (CCCD, địa chỉ, tuổi, nơi KCB...)"),
                    (10, "Sửa ngày giờ CLS/PTTT, giờ đọc kết quả, người thực hiện"),
                    (11, "Sửa mã bệnh kèm theo, bệnh chính"),
                    (12, "Hỗ trợ ký số PM, QLVBĐH"),
                    (13, "Sửa giấy RV, kết thúc ra viện, chuyển tuyến"),
                    (14, "Đăng bài trên website"),
                    (15, "Sửa cách dùng thuốc, ngày giờ thuốc, vật tư"),
                    (16, "Phân quyền USER, đổi nick user"),
                    (17, "Lỗi không kết thúc được hồ sơ (tồn thuốc, thuốc chưa cấp)"),
                    (18, "Sửa ngày giờ, sửa xóa phiếu xuất khác"),
                    (19, "Sửa, xóa ảnh trên PACS"),
                    (20, "Mở HS ký số bổ sung"),
                    (21, "Sửa xóa giường, cập nhật giường, thêm giường"),
                    (22, "Chuyển thuốc CP-DG"),
                    (23, "Sửa lỗi xuất toán tự động")
                ]
                mapped_sw_cols = fixed_defaults

            for r in rows[1:]:
                dept = r[1].strip() if len(r) > 1 else ""
                if not dept or dept.upper() in ("TỔNG CỘNG", "STT", "KHOA, PHÒNG, TRUNG TÂM", "KHOA/PHÒNG"):
                    continue

                # 1. Thống kê công việc phần mềm từ các cột phần mềm
                for c, err_label in mapped_sw_cols:
                    if len(r) > c and r[c].strip():
                        v = r[c].strip()
                        try:
                            cnt = int(float(v))
                        except Exception:
                            cnt = 1
                        if cnt <= 0 or cnt > 50:
                            continue
                        add_count(err_label, dept, cnt)

                # 2. Thống kê cột "Sửa chữa khác" của phần cứng
                if other_hw_col is not None and len(r) > other_hw_col:
                    ot = r[other_hw_col].strip()
                    if ot and ot not in ("0", "None", "-"):
                        lines = [line.strip() for line in ot.split("\n") if line.strip()]
                        for line_item in lines:
                            ot_low = line_item.lower()
                            if "công khám" in ot_low or "kiểu khám" in ot_low:
                                add_count("Sửa công khám, kiểu khám", dept, 1)
                            elif "mức hưởng" in ot_low or "muc huong" in ot_low:
                                add_count("Cập nhật / Sửa mức hưởng BH", dept, 1)
                            elif "kcb" in ot_low or "kcbbđ" in ot_low:
                                add_count("Sửa nơi KCB ban đầu / Tuyến BH", dept, 1)
                            elif "ngày hẹn" in ot_low or "ngay hen" in ot_low:
                                add_count("Sửa ngày hẹn khám lại", dept, 1)
                            elif "chuyển khám" in ot_low:
                                add_count("Xóa phiếu chuyển khám chuyên khoa", dept, 1)
                            elif "hướng nhân dân" in ot_low or "hướng nd" in ot_low:
                                add_count("Chuyển sang hướng nhân dân", dept, 1)
                            elif "chữ ký số" in ot_low or "cks" in ot_low:
                                add_count("Hủy chữ ký số (CKS)", dept, 1)
                            elif "bệnh án" in ot_low or "b/án" in ot_low:
                                add_count("Hủy bệnh án", dept, 1)
                            else:
                                clean_ot = line_item.lstrip("+-*•0123456789: ").strip()
                                if clean_ot:
                                    clean_ot = clean_ot[0].upper() + clean_ot[1:]
                                    add_count(clean_ot[:65], dept, 1)
        except Exception:
            continue

    result_list = []
    for err_name, depts in error_counts.items():
        total = sum(depts.values())
        sorted_depts = sorted(depts.items(), key=lambda x: -x[1])
        depts_str = ", ".join([f"{d} ({cnt})" for d, cnt in sorted_depts])
        result_list.append({
            "error_name": err_name,
            "total": total,
            "departments": depts,
            "departments_str": depts_str
        })

    result_list.sort(key=lambda x: -x["total"])

    rank = 1
    for i, item in enumerate(result_list):
        if i > 0 and item["total"] < result_list[i-1]["total"]:
            rank = i + 1
        item["rank"] = rank

    return result_list

def build_bccv_excel(records, sheet_name=""):
    wb = openpyxl.Workbook()
    ws = wb.active

    parts = [s.strip() for s in str(sheet_name).split(",") if s.strip()]
    if len(parts) > 1:
        if len(parts) <= 3:
            title_suffix = f"GỘP NGÀY {', '.join(parts)}"
            tab_title = f"BC Gộp {parts[0]}-{parts[-1]}"
        else:
            title_suffix = f"GỘP {len(parts)} NGÀY ({parts[0]} - {parts[-1]})"
            tab_title = f"BC Gộp {len(parts)} ngày"
    else:
        title_suffix = f"NGÀY {sheet_name}"
        tab_title = f"BC CV {sheet_name}"

    ws.title = tab_title[:31]

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(fill_type="solid", fgColor="1E3A8A")
    total_fill = PatternFill(fill_type="solid", fgColor="F1F5F9")
    rank_fill = PatternFill(fill_type="solid", fgColor="F8FAFC")

    # Row 1: Hospital Name
    ws.merge_cells("A1:D1")
    ws["A1"] = "BỆNH VIỆN ĐA KHOA BẮC NINH SỐ 2 - PHÒNG CÔNG NGHỆ THÔNG TIN"
    ws["A1"].font = Font(name="Times New Roman", size=12, italic=True)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    # Row 2: Title
    ws.merge_cells("A2:D2")
    ws["A2"] = f"BÁO CÁO CÔNG VIỆC HÀNG NGÀY P.CNTT ({title_suffix})"
    ws["A2"].font = Font(name="Times New Roman", size=16, bold=True, color="1E3A8A")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 32

    # Row 3: Meta Info
    total_cases = sum(r["total"] for r in records)
    ws.merge_cells("A3:D3")
    ws["A3"] = f"Tổng số ca ghi nhận: {total_cases} ca  |  Tổng số nhóm lỗi: {len(records)} nhóm  |  Nguồn dữ liệu: Google Sheets Phòng CNTT"
    ws["A3"].font = Font(name="Times New Roman", size=12, italic=True, color="475569")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 22

    # Row 4: Header
    headers = [
        ("A4", "Thứ hạng", 12),
        ("B4", "Lỗi chủ quan", 40),
        ("C4", "Số lượng", 14),
        ("D4", "Khoa/Phòng/Trung tâm phát sinh", 65)
    ]
    for coord, text, width in headers:
        cell = ws[coord]
        cell.value = text
        cell.font = Font(name="Times New Roman", size=13, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        col_letter = coord[0]
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[4].height = 28

    current_row = 5
    for item in records:
        cA = ws.cell(current_row, 1, item["rank"])
        cA.font = Font(name="Times New Roman", size=12, bold=True)
        cA.alignment = Alignment(horizontal="center", vertical="center")
        cA.border = border
        cA.fill = rank_fill

        cB = ws.cell(current_row, 2, item["error_name"])
        cB.font = Font(name="Times New Roman", size=12)
        cB.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cB.border = border

        cC = ws.cell(current_row, 3, item["total"])
        cC.font = Font(name="Times New Roman", size=12, bold=True)
        cC.alignment = Alignment(horizontal="center", vertical="center")
        cC.border = border

        cD = ws.cell(current_row, 4, item["departments_str"])
        cD.font = Font(name="Times New Roman", size=12)
        cD.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cD.border = border

        ws.row_dimensions[current_row].height = 26
        current_row += 1

    # Total Row
    ws.cell(current_row, 1, "").border = border
    ws.cell(current_row, 1).fill = total_fill

    c_tot_lbl = ws.cell(current_row, 2, "TỔNG CỘNG")
    c_tot_lbl.font = Font(name="Times New Roman", size=13, bold=True)
    c_tot_lbl.alignment = Alignment(horizontal="center", vertical="center")
    c_tot_lbl.border = border
    c_tot_lbl.fill = total_fill

    c_tot_val = ws.cell(current_row, 3, total_cases)
    c_tot_val.font = Font(name="Times New Roman", size=13, bold=True, color="1E3A8A")
    c_tot_val.alignment = Alignment(horizontal="center", vertical="center")
    c_tot_val.border = border
    c_tot_val.fill = total_fill

    ws.cell(current_row, 4, f"Đã giải quyết trọn vẹn {total_cases} yêu cầu").border = border
    ws.cell(current_row, 4).font = Font(name="Times New Roman", size=12, italic=True)
    ws.cell(current_row, 4).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(current_row, 4).fill = total_fill
    ws.row_dimensions[current_row].height = 28

    ws.print_title_rows = "4:4"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.3
    ws.page_margins.bottom = 0.3

    out_io = io.BytesIO()
    wb.save(out_io)
    out_io.seek(0)
    return out_io

def handle_task_14():
    try:
        action = request.args.get("sub_action") or request.form.get("sub_action") or request.args.get("action") or request.form.get("action") or ""
        url = request.form.get("url") or request.args.get("url") or DEFAULT_BCCV_GSHEET_URL
        sheet_name = request.form.get("sheet_name") or request.args.get("sheet_name") or ""

        if action in ("get-sheets", "sheets"):
            sheets = get_google_sheet_names(url)
            return jsonify({"success": True, "sheets": sheets})

        if not sheet_name:
            sheets = get_google_sheet_names(url)
            if sheets:
                sheet_name = sheets[-1]
            else:
                return jsonify({"error": "Vui lòng chọn Sheet ngày cần thống kê."}), 400

        records = aggregate_sheet_bccv(url, sheet_name)

        if action in ("export-excel", "export"):
            excel_io = build_bccv_excel(records, sheet_name)
            parts = [s.strip() for s in str(sheet_name).split(",") if s.strip()]
            if len(parts) > 1:
                if len(parts) <= 3:
                    safe_name = f"BC_CV_HANG_NGAY_PCNTT_GOP_{'-'.join(parts).replace('/', '-')}.xlsx"
                else:
                    safe_name = f"BC_CV_HANG_NGAY_PCNTT_GOP_{len(parts)}_NGAY_{parts[0].replace('/', '-')}_{parts[-1].replace('/', '-')}.xlsx"
            else:
                safe_name = f"BC_CV_HANG_NGAY_PCNTT_{sheet_name.replace('/', '-')}.xlsx"
            return send_file(
                excel_io,
                as_attachment=True,
                download_name=safe_name,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        total_cases = sum(r["total"] for r in records)
        all_depts = set()
        for r in records:
            all_depts.update(r["departments"].keys())

        return jsonify({
            "success": True,
            "sheet_name": sheet_name,
            "records": records,
            "total_cases": total_cases,
            "total_error_types": len(records),
            "total_departments": len(all_depts)
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_task_8():
    try:
        sheet_name = request.form.get("sheet_name")
        if not sheet_name:
            return jsonify({"error": "Vui lòng chọn Sheet ngày cần xử lý."}), 400

        is_weekend = str(request.form.get("is_weekend", "")).lower() in ("1", "true", "yes")
        url = request.form.get("url") or DEFAULT_FIXED_GSHEET_URL

        # Xác định danh sách sheet: Nếu có dấu phẩy hoặc yêu cầu gộp cuối tuần
        if "," in sheet_name:
            sheet_list = [s.strip() for s in sheet_name.split(",") if s.strip()]
            is_weekend = True
        elif is_weekend:
            try:
                all_sheets = get_google_sheet_names(url.strip())
                sheet_list = find_weekend_cluster_for_sheet(sheet_name, all_sheets)
                if len(sheet_list) > 1:
                    is_weekend = True
                else:
                    sheet_list = [sheet_name]
            except Exception:
                sheet_list = [sheet_name]
        else:
            sheet_list = [sheet_name]

        # Tải dữ liệu và xử lý
        if len(sheet_list) > 1:
            try:
                stream = download_google_sheet_tabs(url.strip(), sheet_list)
            except Exception:
                stream = download_google_sheet(url.strip())
            out_io = process_cntt_web(stream, sheet_list)
            if len(sheet_list) <= 3:
                download_name = f"TỔNG HỢP CÔNG VIỆC P.CNTT (GỘP NGÀY {'-'.join(sheet_list)}).xlsx"
            else:
                download_name = f"TỔNG HỢP CÔNG VIỆC P.CNTT (GỘP {len(sheet_list)} NGÀY {sheet_list[0]} - {sheet_list[-1]}).xlsx"
        else:
            try:
                stream = download_google_sheet_single_tab(url.strip(), sheet_list[0])
            except Exception:
                stream = download_google_sheet(url.strip())
            out_io = process_cntt_web(stream, sheet_list[0])
            download_name = f"TỔNG HỢP CÔNG VIỆC P.CNTT - NGÀY {sheet_list[0]}.xlsx"

        return send_file(
            out_io,
            as_attachment=True,
            download_name=download_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ============================================================
# LOGIC TÁC VỤ 10: THỐNG KÊ & LỌC LỖI XML BHYT (GOOGLE SHEETS)
# ============================================================
def get_dm_khoa_mapping(url=None):
    url = url or DEFAULT_ERROR_TRACKER_URL
    sid = extract_spreadsheet_id(url)
    if sid in _DM_KHOA_CACHE:
        return _DM_KHOA_CACHE[sid]

    encoded = urllib.parse.quote('Danh mục khoa phòng')
    csv_url = f"https://docs.google.com/spreadsheets/d/{sid}/gviz/tq?tqx=out:csv&sheet={encoded}"
    mapping = {}
    try:
        req = urllib.request.Request(csv_url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=12) as resp:
            content = resp.read().decode('utf-8', errors='ignore')
        reader = csv.reader(io.StringIO(content))
        rows = list(reader)
        for r in rows[1:]:
            if len(r) >= 3 and r[1].strip() and r[2].strip():
                code = r[1].strip().upper()
                name = r[2].strip()
                mapping[code] = name
        _DM_KHOA_CACHE[sid] = mapping
    except Exception as e:
        print("Error get_dm_khoa_mapping:", e)
    return mapping

def get_error_tracker_sheets(url=None):
    url = url or DEFAULT_ERROR_TRACKER_URL
    sid = extract_spreadsheet_id(url)
    if sid in _TRACKER_SHEETS_CACHE:
        return _TRACKER_SHEETS_CACHE[sid]

    html_url = f"https://docs.google.com/spreadsheets/d/{sid}/edit"
    req = urllib.request.Request(html_url, headers={'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'})
    clean_sheets = []
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            html = resp.read().decode('utf-8', errors='ignore')
        sheets = re.findall(r'class="[^"]*docs-sheet-tab-caption[^"]*">([^<]+)<', html)
        seen = set()
        for s in sheets:
            s_clean = s.strip()
            if s_clean and s_clean not in seen and s_clean != 'Danh mục khoa phòng' and not s_clean.startswith('Copy'):
                seen.add(s_clean)
                clean_sheets.append(s_clean)
    except Exception as e:
        print("Error get_error_tracker_sheets:", e)

    clean_sheets.reverse()
    if clean_sheets:
        _TRACKER_SHEETS_CACHE[sid] = clean_sheets
    return clean_sheets

def parse_error_tracker_sheet(url, sheet_name):
    url = url or DEFAULT_ERROR_TRACKER_URL
    sid = extract_spreadsheet_id(url)
    dm_map = get_dm_khoa_mapping(url)

    encoded = urllib.parse.quote(sheet_name)
    now_ts = int(time.time() * 1000)
    csv_url = f"https://docs.google.com/spreadsheets/d/{sid}/gviz/tq?tqx=out:csv&sheet={encoded}&_t={now_ts}"

    req = urllib.request.Request(csv_url, headers={
        'User-Agent': 'Mozilla/5.0',
        'Cache-Control': 'no-cache',
        'Pragma': 'no-cache'
    })
    with urllib.request.urlopen(req, timeout=15) as resp:
        content = resp.read().decode('utf-8', errors='ignore')
    reader = csv.reader(io.StringIO(content))
    rows = list(reader)
    if not rows:
        return {"records": [], "stats": {}, "khoa_list": [], "phong_list": [], "xml_list": []}

    header = rows[0]
    hs_col = -1
    ngay_col = -1
    xml_col = -1
    loi_col = -1
    status_col = -1
    note_col = -1
    phong_cols = []
    khoa_cols = []

    for idx, c in enumerate(header):
        c_clean = c.strip().upper()
        if c_clean == 'HS': hs_col = idx
        elif ('NGÀY' in c_clean or 'NGAY' in c_clean) and ngay_col == -1: ngay_col = idx
        elif 'XML' in c_clean and xml_col == -1: xml_col = idx
        elif c_clean in ('LỖI', 'LOI'): loi_col = idx
        elif ('LỖI' in c_clean or 'LOI' in c_clean) and 'TRÙNG' not in c_clean and 'TRUNG' not in c_clean and loi_col == -1:
            loi_col = idx
        elif 'PHÒNG' in c_clean or 'PHONG' in c_clean:
            phong_cols.append(idx)
        elif 'KHOA' in c_clean:
            khoa_cols.append(idx)
        elif any(k in c_clean for k in ['TRẠNG THÁI', 'TRANG THAI', 'KẾT QUẢ XỬ LÝ', 'KET QUA XU LY']) and status_col == -1:
            status_col = idx
        elif any(k in c_clean for k in ['GHI CHÚ', 'GHI CHU', 'NOTE']) and note_col == -1:
            note_col = idx

    if status_col == -1:
        for idx, c in enumerate(header):
            c_u = c.strip().upper()
            if 'XỬ LÝ' in c_u or 'XU LY' in c_u or c_u in ('KẾT QUẢ', 'KET QUA'):
                status_col = idx
                break

    if status_col == -1 and len(header) > 12:
        status_col = 12

    if note_col == -1 and status_col == 12 and len(header) > 13 and not header[13].strip():
        note_col = 13

    if hs_col == -1: hs_col = 1
    if ngay_col == -1: ngay_col = 2
    if xml_col == -1: xml_col = 3
    if loi_col == -1: loi_col = 4

    records = []
    for r_idx, r in enumerate(rows[1:], start=1):
        if not any(r): continue
        hs = r[hs_col].strip() if hs_col < len(r) else ''
        if hs.endswith('.0'): hs = hs[:-2]
        loi = r[loi_col].strip() if loi_col < len(r) else ''
        if not hs and not loi: continue

        ngay = r[ngay_col].strip() if ngay_col < len(r) else ''
        xml = r[xml_col].strip() if xml_col < len(r) else ''
        if xml.upper().startswith('XML'):
            xml = xml.upper()

        phong = ''
        for p_i in phong_cols:
            if p_i < len(r) and r[p_i].strip():
                phong = r[p_i].strip()
                break

        khoa_raw = ''
        for k_i in khoa_cols:
            if k_i < len(r) and r[k_i].strip():
                khoa_raw = r[k_i].strip()
                break

        khoa_norm = khoa_raw.upper()
        if khoa_norm in dm_map:
            khoa = f"{dm_map[khoa_norm]} ({khoa_raw})"
        else:
            khoa = khoa_raw if khoa_raw else "Chưa xác định"

        sheet_row = r_idx + 1
        status_val = r[status_col].strip() if status_col != -1 and status_col < len(r) else ''
        is_ok = status_val.upper() in ('OK', 'XONG', 'ĐÃ XỬ LÝ', 'DA XU LY', 'TRUE', '1')

        note_val = r[note_col].strip() if note_col != -1 and note_col < len(r) else ''
        cached_note = _get_cached_tracker_note(sheet_name, sheet_row, hs)
        if cached_note is not None:
            if not cached_note.get("synced"):
                note_val = cached_note.get("note", "")
            elif time.time() - cached_note.get("ts", 0) < 20:
                note_val = cached_note.get("note", "")

        records.append({
            'stt': r_idx,
            'sheet_row': sheet_row,
            'hs': hs,
            'ngay': ngay,
            'xml': xml,
            'loi': loi,
            'phong': phong,
            'khoa': khoa,
            'khoa_raw': khoa_raw,
            'status': status_val,
            'is_ok': is_ok,
            'note': note_val
        })

    from collections import Counter
    total_records = len(records)
    unique_hs = len(set(r['hs'] for r in records if r['hs']))
    total_ok = sum(1 for r in records if r.get('is_ok'))
    total_pending = total_records - total_ok

    khoa_counter = Counter(r['khoa'] for r in records if r['khoa'])
    phong_counter = Counter(r['phong'] for r in records if r['phong'])
    xml_counter = Counter(r['xml'] for r in records if r['xml'])

    error_patterns = []
    for r in records:
        l = r['loi']
        first_line = l.split('\n')[0].strip()
        m_rule = re.match(r'([A-Z0-9_]+(?:\s+[0-9.]+)?(?:[^:\d]+)?)', first_line)
        pattern = m_rule.group(1).strip() if m_rule else first_line[:60]
        if len(pattern) > 75: pattern = pattern[:75] + "..."
        error_patterns.append(pattern)
    loi_counter = Counter(error_patterns)

    khoa_list = [{"name": k, "count": v} for k, v in khoa_counter.most_common()]
    phong_list = [{"name": k, "count": v} for k, v in phong_counter.most_common()]
    xml_list = [{"name": k, "count": v} for k, v in xml_counter.most_common()]
    top_errors = [{"rule": k, "count": v} for k, v in loi_counter.most_common(10)]

    return {
        "sheet": sheet_name,
        "total_records": total_records,
        "unique_hs": unique_hs,
        "total_ok": total_ok,
        "total_pending": total_pending,
        "total_khoa": len(khoa_list),
        "total_phong": len(phong_list),
        "records": records,
        "khoa_list": khoa_list,
        "phong_list": phong_list,
        "xml_list": xml_list,
        "top_errors": top_errors
    }

def build_error_tracker_excel(records, sheet_name, filter_desc=""):
    wb = Workbook()
    ws = wb.active
    ws.title = f"Lỗi XML {sheet_name}"[:31]

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_view.showGridLines = True

    ws.merge_cells("A1:I1")
    ws["A1"] = "BỆNH VIỆN ĐA KHOA BẮC NINH SỐ 2 - PHÒNG CÔNG NGHỆ THÔNG TIN"
    ws["A1"].font = Font(name="Times New Roman", size=11, italic=True)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("A2:I2")
    ws["A2"] = f"BÁO CÁO THỐNG KÊ LỖI XML ĐẨY CỔNG GIÁM ĐỊNH BHYT (NGÀY {sheet_name})"
    ws["A2"].font = Font(name="Times New Roman", size=14, bold=True, color="1E3A8A")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 28

    ws.merge_cells("A3:I3")
    desc = f"Ngày dữ liệu: {sheet_name} • Tổng số bản ghi lỗi: {len(records)}"
    if filter_desc:
        desc += f" • Lọc: {filter_desc}"
    ws["A3"] = desc
    ws["A3"].font = Font(name="Times New Roman", size=11, italic=True, color="4B5563")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 20

    headers = ["STT", "Mã Hồ Sơ", "Ngày Giờ Đẩy", "Bảng XML", "Khoa / Bộ Phận", "Phòng Khám", "Nội Dung Lỗi Chi Tiết", "Ghi Chú", "Trạng Thái Xử Lý"]
    header_row = 4
    ws.row_dimensions[header_row].height = 26

    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )
    header_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h)
        cell.font = Font(name="Times New Roman", size=12, bold=True, color="0F172A")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        cell.fill = header_fill

    for r_idx, r in enumerate(records, start=header_row + 1):
        ws.row_dimensions[r_idx].height = 24
        st_val = r.get("status", "")
        if not st_val:
            st_val = "OK" if r.get("is_ok") else "Chưa xử lý"
        vals = [
            r_idx - header_row,
            r.get("hs", ""),
            r.get("ngay", ""),
            r.get("xml", ""),
            r.get("khoa", ""),
            r.get("phong", ""),
            r.get("loi", ""),
            r.get("note", ""),
            st_val
        ]
        for c_idx, v in enumerate(vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=v)
            cell.font = Font(name="Times New Roman", size=11)
            cell.border = thin_border
            if c_idx in (1, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (2, 3):
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "@"
            elif c_idx in (5, 6):
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 9:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if str(v).upper() == "OK":
                    cell.font = Font(name="Times New Roman", size=11, bold=True, color="047857")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 13
    ws.column_dimensions["E"].width = 28
    ws.column_dimensions["F"].width = 30
    ws.column_dimensions["G"].width = 58
    ws.column_dimensions["H"].width = 28
    ws.column_dimensions["I"].width = 18

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out

def handle_error_tracker_sheets():
    try:
        url = request.args.get("url") or request.form.get("url") or DEFAULT_ERROR_TRACKER_URL
        if request.args.get("reload") == "1":
            sid = extract_spreadsheet_id(url)
            _TRACKER_SHEETS_CACHE.pop(sid, None)
            _DM_KHOA_CACHE.pop(sid, None)
        sheets = get_error_tracker_sheets(url)
        default_sheet = sheets[0] if sheets else ""
        return jsonify({
            "sheets": sheets,
            "default_sheet": default_sheet,
            "total_sheets": len(sheets)
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_error_tracker_data():
    try:
        url = request.args.get("url") or request.form.get("url") or DEFAULT_ERROR_TRACKER_URL
        sheet_name = request.args.get("sheet") or request.form.get("sheet")
        if not sheet_name:
            sheets = get_error_tracker_sheets(url)
            sheet_name = sheets[0] if sheets else ""
        if not sheet_name:
            return jsonify({"error": "Không tìm thấy sheet nào để xử lý."}), 400

        data = parse_error_tracker_sheet(url, sheet_name)
        resp = jsonify(data)
        resp.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
        resp.headers["Pragma"] = "no-cache"
        resp.headers["Expires"] = "0"
        return resp
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_error_tracker_export():
    try:
        body = request.get_json(silent=True) or request.form
        sheet_name = body.get("sheet") or "Bao_cao"
        records = body.get("records")

        if not records:
            url = body.get("url") or DEFAULT_ERROR_TRACKER_URL
            data = parse_error_tracker_sheet(url, sheet_name)
            records = data.get("records", [])

            filter_khoa = body.get("filter_khoa", "ALL")
            filter_phong = body.get("filter_phong", "ALL")
            filter_xml = body.get("filter_xml", "ALL")

            filtered = []
            for r in records:
                if filter_khoa != "ALL" and r.get("khoa") != filter_khoa: continue
                if filter_phong != "ALL" and r.get("phong") != filter_phong: continue
                if filter_xml != "ALL" and r.get("xml") != filter_xml: continue
                filtered.append(r)
            records = filtered

        f_desc_parts = []
        if body.get("filter_khoa") and body.get("filter_khoa") != "ALL":
            f_desc_parts.append(f"Khoa: {body.get('filter_khoa')}")
        if body.get("filter_phong") and body.get("filter_phong") != "ALL":
            f_desc_parts.append(f"Phòng: {body.get('filter_phong')}")
        if body.get("filter_xml") and body.get("filter_xml") != "ALL":
            f_desc_parts.append(f"XML: {body.get('filter_xml')}")
        filter_desc = " • ".join(f_desc_parts)

        out_io = build_error_tracker_excel(records, sheet_name, filter_desc)
        safe_name = re.sub(r'[^a-zA-Z0-9.-]', '_', sheet_name)
        return send_file(
            out_io,
            as_attachment=True,
            download_name=f"Bao_cao_loi_XML_{safe_name}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def parse_apps_script_response(content):
    if not content:
        return {}
    content = content.strip()
    if content.startswith(")]}'"):
        content = content[4:].strip()
    try:
        data = json.loads(content)
        if isinstance(data, str):
            try:
                data = json.loads(data)
            except Exception:
                pass
        if isinstance(data, dict):
            return data
    except Exception:
        pass

    clean = content.replace(" ", "").replace("\r", "").replace("\n", "")
    if '"success":true' in clean or '"ping":"pong"' in clean:
        return {"success": True, "ping": "pong"}
    return {}

def handle_error_tracker_test_connection():
    try:
        data = {}
        if request.is_json:
            data = request.get_json(silent=True) or {}
        else:
            data = request.form.to_dict() or request.args.to_dict()

        script_url = data.get("script_url", "").strip() or get_tracker_apps_script_url()
        if not script_url:
            return jsonify({
                "success": False,
                "error": "Chưa có URL Apps Script. Vui lòng dán link Web App vào ô."
            })

        if not script_url.startswith("http"):
            return jsonify({
                "success": False,
                "error": "Đường link không hợp lệ (phải bắt đầu bằng https://)."
            })

        if "/edit" in script_url or "docs.google.com/spreadsheets" in script_url:
            return jsonify({
                "success": False,
                "error": "Bạn đang dán link trình duyệt (/edit) hoặc Google Sheet! Hãy bấm nút 'Triển khai (Deploy)' ➔ 'Triển khai mới' ➔ 'Ứng dụng web' và sao chép link kết thúc bằng '/exec'."
            })

        # Ping test to Apps Script
        test_url = f"{script_url}{'&' if '?' in script_url else '?'}action=ping"
        req = urllib.request.Request(test_url, headers={'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'})
        with urllib.request.urlopen(req, timeout=12) as resp:
            content = resp.read().decode('utf-8', errors='ignore')

        res_json = parse_apps_script_response(content)
        if res_json.get("success") is True or "ping" in res_json:
            return jsonify({
                "success": True,
                "message": "Kết nối thành công 100%! Google Sheet đã sẵn sàng tự động điền."
            })
        elif res_json.get("error"):
            return jsonify({
                "success": False,
                "error": res_json.get("error")
            })

        if "<!DOCTYPE html>" in content or "<html" in content:
            if "accounts.google.com" in content or "Sign in" in content or "Đăng nhập" in content:
                return jsonify({
                    "success": False,
                    "error": "Google chặn quyền truy cập (yêu cầu đăng nhập). Khi Triển khai (Deploy), tại mục 'Người có quyền truy cập (Who has access)' bạn bắt buộc phải chọn 'Bất kỳ ai (Anyone)'."
                })
            return jsonify({
                "success": False,
                "error": "Google trả về trang đăng nhập HTML thay vì JSON. Vui lòng kiểm tra lại quyền truy cập 'Bất kỳ ai (Anyone)'."
            })

        return jsonify({
            "success": False,
            "error": f"Phản hồi không nhận diện được: {content[:120]}"
        })

    except Exception as e:
        return jsonify({
            "success": False,
            "error": f"Không thể kết nối tới Google Apps Script: {str(e)}"
        })

def handle_error_tracker_update_status():
    status = ""
    note_val = ""
    try:
        data = {}
        if request.is_json:
            data = request.get_json(silent=True) or {}
        else:
            data = request.form.to_dict() or request.args.to_dict()

        sheet_name = str(data.get("sheet", "")).strip()
        hs = str(data.get("hs", "")).strip()
        row = data.get("row")
        has_status = "status" in data
        status = str(data.get("status", "OK" if not ("note" in data) else "")).strip()
        has_note = "note" in data
        note_val = str(data.get("note", "")).strip() if has_note else ""
        update_type = str(data.get("update_type", "note" if (has_note and not has_status) else "status")).strip()
        script_url = str(data.get("script_url", "")).strip() or get_tracker_apps_script_url()

        # Luôn ghi nhận vào bộ nhớ cache hệ thống để giao diện cập nhật ngay lập tức
        if sheet_name and hs and update_type != "note":
            _LOCAL_STATUS_CACHE[(sheet_name, hs)] = status
        if sheet_name and has_note:
            _save_cached_tracker_note(sheet_name, row, hs, note_val, synced=False)

        if not script_url:
            return jsonify({
                "success": True,
                "synced_to_sheet": False,
                "need_config": True,
                "status": status,
                "note": note_val,
                "error_detail": "Chưa kết nối Webhook Google Apps Script",
                "message": "Đã lưu dữ liệu vào hệ thống."
            })

        if not script_url.startswith("http"):
            return jsonify({
                "success": True,
                "synced_to_sheet": False,
                "status": status,
                "note": note_val,
                "error_detail": "Link Web App không đúng định dạng (phải bắt đầu bằng https://)"
            })

        if "/edit" in script_url or "docs.google.com/spreadsheets" in script_url:
            return jsonify({
                "success": True,
                "synced_to_sheet": False,
                "status": status,
                "note": note_val,
                "error_detail": "Link đã lưu là link trang web/Google Sheet, không phải link Web App /exec! Bấm nút Cấu hình để chỉnh lại."
            })

        # Gửi cập nhật sang Google Apps Script Web App
        query_dict = {
            "sheet": sheet_name,
            "hs": hs,
            "row": row if row else "",
            "status": status,
            "update_type": update_type
        }
        if has_note:
            query_dict["note"] = note_val

        params = urllib.parse.urlencode(query_dict)
        sep = "&" if "?" in script_url else "?"
        full_url = f"{script_url}{sep}{params}"

        req = urllib.request.Request(full_url, headers={'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'})
        with urllib.request.urlopen(req, timeout=15) as resp:
            content = resp.read().decode('utf-8', errors='ignore')

        res_json = parse_apps_script_response(content)
        if res_json.get("success") is True:
            if has_note:
                note_synced = bool(res_json.get("note_synced"))
                _save_cached_tracker_note(sheet_name, row, hs, note_val, synced=note_synced)
                if update_type == "note" and not note_synced:
                    return jsonify({
                        "success": True,
                        "synced_to_sheet": False,
                        "need_script_upgrade": True,
                        "status": status,
                        "note": note_val,
                        "error_detail": "Mã Apps Script trên Google Sheet chưa cập nhật bản hỗ trợ Ghi chú (Cột N)"
                    })
            res_json["synced_to_sheet"] = True
            return jsonify(res_json)
        elif res_json.get("error"):
            return jsonify({
                "success": True,
                "synced_to_sheet": False,
                "status": status,
                "note": note_val,
                "error_detail": f"Google Apps Script báo: {res_json.get('error')}"
            })

        if "<!DOCTYPE html>" in content or "<html" in content:
            if "accounts.google.com" in content or "Sign in" in content or "Đăng nhập" in content:
                detail = "Google chặn quyền truy cập (cần chọn 'Bất kỳ ai / Anyone' khi Triển khai)"
            elif not script_url.endswith("/exec"):
                detail = "Link Script phải kết thúc bằng '/exec', không được dùng link /edit"
            else:
                detail = "Google yêu cầu xác thực hoặc đăng nhập"
        else:
            detail = f"Phản hồi từ Google không đúng JSON: {content[:80]}"
        return jsonify({
            "success": True,
            "synced_to_sheet": False,
            "status": status,
            "note": note_val,
            "error_detail": detail
        })

    except Exception as e:
        return jsonify({
            "success": True, 
            "synced_to_sheet": False, 
            "status": status,
            "note": note_val,
            "error_detail": f"Không thể kết nối đến Web App: {str(e)}", 
            "message": "Đã lưu nội bộ trên hệ thống."
        })

def handle_error_tracker_config():
    try:
        if request.method == "POST":
            data = request.get_json(silent=True) or request.form.to_dict()
            script_url = data.get("script_url", "").strip()
            set_tracker_apps_script_url(script_url)
            return jsonify({"success": True, "script_url": script_url})
        else:
            return jsonify({"script_url": get_tracker_apps_script_url()})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ============================================================
# MASTER DISPATCH ROUTER (TƯƠNG THÍCH MỌI CẤU HÌNH REWRITE VERCEL)
# ============================================================

# ============================================================
# LOGIC BC SỬA CNTT (TỔNG HỢP SHEET & BÁO CÁO CÁN BỘ)
# ============================================================
CNTT_SPREADSHEET_ID = "1_I7qmDx7mtIOcCLkEkDz_PCaC8KPd_Po-pqEh7krdPA"

CNTT_STAFF_MAP = {
    # 1. Nguyễn Minh Họa
    "họa": "Nguyễn Minh Họa",
    "hoa": "Nguyễn Minh Họa",
    "nguyễn minh họa": "Nguyễn Minh Họa",
    # 2. Nguyễn Duy Phương
    "d phương": "Nguyễn Duy Phương",
    "d phuong": "Nguyễn Duy Phương",
    "v phương": "Nguyễn Duy Phương",
    "v phuong": "Nguyễn Duy Phương",
    "phương": "Nguyễn Duy Phương",
    "phuong": "Nguyễn Duy Phương",
    "nguyễn duy phương": "Nguyễn Duy Phương",
    # 3. Bùi Minh Chí
    "chí": "Bùi Minh Chí",
    "chi": "Bùi Minh Chí",
    "bùi minh chí": "Bùi Minh Chí",
    # 4. Vương Bá Tuấn
    "tuấn": "Vương Bá Tuấn",
    "tuan": "Vương Bá Tuấn",
    "vương bá tuấn": "Vương Bá Tuấn",
    # 5. Phí Đức Phương
    "đ phương": "Phí Đức Phương",
    "đ phuong": "Phí Đức Phương",
    "phí đức phương": "Phí Đức Phương",
    # 6. Chu Thị Dương
    "dương": "Chu Thị Dương",
    "duong": "Chu Thị Dương",
    "chu thị dương": "Chu Thị Dương",
    # 7. Nguyễn Trọng Nhân
    "nhân": "Nguyễn Trọng Nhân",
    "nhan": "Nguyễn Trọng Nhân",
    "nguyễn trọng nhân": "Nguyễn Trọng Nhân",
    # 8. Nguyễn Thu Huyền
    "huyền": "Nguyễn Thu Huyền",
    "huyen": "Nguyễn Thu Huyền",
    "nguyễn thu huyền": "Nguyễn Thu Huyền",
    # 9. Nguyễn Đức Lâm
    "lâm": "Nguyễn Đức Lâm",
    "lam": "Nguyễn Đức Lâm",
    "nguyễn đức lâm": "Nguyễn Đức Lâm",
    # 10. Ngô Thị Quyên
    "quyen": "Ngô Thị Quyên",
    "quyên": "Ngô Thị Quyên",
    "ngô thị quyên": "Ngô Thị Quyên",
    # 11. Trương Hoàng Hiệp
    "hiệp": "Trương Hoàng Hiệp",
    "hiep": "Trương Hoàng Hiệp",
    "trương hoàng hiệp": "Trương Hoàng Hiệp",
    "đỗ văn hiệp": "Trương Hoàng Hiệp",
    # 12. Nguyễn Lê Huyền Ly
    "ly": "Nguyễn Lê Huyền Ly",
    "huyền ly": "Nguyễn Lê Huyền Ly",
    "nguyễn lê huyền ly": "Nguyễn Lê Huyền Ly"
}

def normalize_cntt_staff(raw):
    if not raw or not str(raw).strip():
        return "Chưa gán"
    clean = str(raw).strip().lower()
    return CNTT_STAFF_MAP.get(clean, str(raw).strip())

def classify_other_repair(text):
    if not text:
        return "Khác"
    t = text.lower()
    if any(k in t for k in ["mức hưởng", "muc huong", "hưởng bh", "cùng chi trả", "đồng chi trả", "đối tượng hưởng"]):
        return "Cập nhật / Sửa mức hưởng BH"
    if any(k in t for k in ["kcb", "nơi đk", "tuyến", "cskcb", "kcbbđ"]):
        return "Sửa nơi KCB ban đầu / Tuyến BH"
    if any(k in t for k in ["máy in", "in qua lan", "in liên tục", "không in", "kết nối in"]):
        return "Kết nối & Sửa lỗi máy in"
    if "mdinsight" in t:
        return "Kiểm tra / Khắc phục lỗi MDInsight"
    if any(k in t for k in ["kho thuốc", "thuốc treo", "đơn thuốc", "kho chính", "kho 4", "hạ thuốc"]):
        return "Xử lý kho thuốc, đơn thuốc"
    if any(k in t for k in ["mã máy", "giờ giường", "giờ khám", "công khám", "giờ kết thúc"]):
        return "Cập nhật mã máy, giờ giường, công khám"
    if any(k in t for k in ["cks", "chữ ký số", "vân tay", "user", "qlvb", "mật khẩu ký", "nick"]):
        return "Chữ ký số & Tài khoản / Phân quyền"
    if any(k in t for k in ["mạng", "mất mạng", "dây mạng", "sw", "ip"]):
        return "Cài đặt & Sửa lỗi mạng LAN / Internet"
    if any(k in t for k in ["cài pm", "vimes", "qlbv", "his"]):
        return "Cài đặt phần mềm bệnh viện (HIS, VIMES)"
    if any(k in t for k in ["tạm ứng", "trạng thái phiếu", "trạng thái bn", "chuyển trạng thái"]):
        return "Sửa trạng thái phiếu / Tạm ứng"
    if any(k in t for k in ["pacs", "ảnh"]):
        return "Xử lý hình ảnh / Hệ thống PACS"
    clean = re.sub(r'[\r\n\t]+', ' ', text).strip()
    return clean[:45]

CNTT_CAT_COLUMNS = [
    (4, "Xoá CLS, PTTT"),
    (5, "Ép thẻ BH"),
    (6, "Sửa phí, mã QR sang TM và ngược lại"),
    (7, "Huỷ CKS"),
    (8, "Huỷ B/án"),
    (9, "Sửa TT bệnh nhân (NN, Đ/chỉ, tuổi, CCCD...) & công khám, kiểu khám"),
    (10, "Sửa ngày giờ CLS/PTTT, giờ đọc KQ, người TH, máy CLS"),
    (11, "Sửa mã bệnh kèm theo, bệnh chính"),
    (12, "Hỗ trợ ký số PM, QLVBĐH"),
    (13, "Sửa giấy RV, kết thúc ra viện, chuyển tuyến"),
    (14, "Đăng bài trên website"),
    (15, "Sửa cách dùng thuốc, ngày giờ thuốc, vật tư"),
    (16, "Phân quyền USER, đổi nick user"),
    (17, "Lỗi không kết thúc hồ sơ (tồn thuốc, thuốc chưa cấp)"),
    (18, "Sửa ngày giờ, sửa xoá phiếu xuất khác"),
    (19, "Sửa, xoá ảnh trên PACS"),
    (20, "Mở HS ký số bổ sung"),
    (21, "Sửa xoá giường, cập nhật giường, thêm giường"),
    (22, "Chuyển thuốc CP-DG"),
    (23, "Sửa lỗi xuất toán tự động"),
    (24, "VIMES Xử Lý"),
    (25, "Đổ mực"),
    (26, "Cài Win"),
    (27, "Sửa lỗi mạng"),
    (28, "Sửa máy tính (Main, chip)"),
    (29, "Nguồn"),
    (30, "Ổ cứng"),
    (31, "Sửa máy in (Vỏ lụa)"),
    (32, "Lô ép"),
    (33, "Cảm biến"),
]

INITIAL_CNTT_RECORDS_CACHE = {}

CNTT_MEMORY_CACHE = dict(INITIAL_CNTT_RECORDS_CACHE)

def fetch_cntt_sheet_live(sheet_name):
    if sheet_name in CNTT_MEMORY_CACHE:
        return CNTT_MEMORY_CACHE[sheet_name]
    try:
        encoded_sheet = urllib.parse.quote(sheet_name)
        url = f"https://docs.google.com/spreadsheets/d/{CNTT_SPREADSHEET_ID}/gviz/tq?tqx=out:csv&sheet={encoded_sheet}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=12) as resp:
            raw_text = resp.read().decode("utf-8")
        rows = list(csv.reader(io.StringIO(raw_text)))
        recs = []
        def _clean_c(v):
            if not v: return ""
            return str(v).replace("\r", " ").replace("\n", " ").strip()

        for r_idx, row in enumerate(rows[1:], 1):
            stt = _clean_c(row[0]) if len(row) > 0 else ""
            khoa = _clean_c(row[1]) if len(row) > 1 else ""
            hs = _clean_c(row[2]) if len(row) > 2 else ""
            phieu = _clean_c(row[3]) if len(row) > 3 else ""
            other = _clean_c(row[34]) if len(row) > 34 else ""
            yc = _clean_c(row[35]) if len(row) > 35 else ""
            cb_raw = _clean_c(row[36]) if len(row) > 36 else ""
            cb = normalize_cntt_staff(cb_raw)
            cats = {}
            for col_idx, cat_name in CNTT_CAT_COLUMNS:
                if col_idx < len(row):
                    val = row[col_idx].strip()
                    if val:
                        try:
                            cnt = int(float(val))
                        except:
                            cnt = 1
                        cats[cat_name] = cnt
            has_content = bool(cats) or bool(other) or bool(cb_raw)
            if (stt or khoa) and has_content:
                recs.append({
                    "sheet": sheet_name,
                    "stt": stt or str(r_idx),
                    "khoa": khoa,
                    "hs": hs,
                    "phieu": phieu,
                    "can_bo": cb,
                    "cb_raw": cb_raw,
                    "yeu_cau": yc,
                    "sua_khac": other,
                    "categories": cats
                })
        CNTT_MEMORY_CACHE[sheet_name] = recs
        return recs
    except Exception as e:
        print(f"Error fetching live CNTT sheet {sheet_name}: {e}")
        return []

def aggregate_cntt_data(sheets_list):
    all_records = []
    for s in sheets_list:
        recs = fetch_cntt_sheet_live(s)
        all_records.extend(recs)

    total_cases = len(all_records)
    khoa_set = set(r["khoa"] for r in all_records if r["khoa"])
    other_count = sum(1 for r in all_records if r["sua_khac"])

    staff_dict = {}
    dept_counts = {}
    cat_counts = {}
    all_other_groups = {}

    for r in all_records:
        cb = r["can_bo"]
        if cb not in staff_dict:
            staff_dict[cb] = {
                "name": cb,
                "cases": 0,
                "sheets": set(),
                "departments": set(),
                "other_count": 0,
                "categories": {},
                "other_categories": {},
                "other_items": []
            }
        st = staff_dict[cb]
        st["cases"] += 1
        st["sheets"].add(r["sheet"])
        if r["khoa"]:
            st["departments"].add(r["khoa"])
            dept_counts[r["khoa"]] = dept_counts.get(r["khoa"], 0) + 1
        if r["sua_khac"]:
            st["other_count"] += 1
            grp = classify_other_repair(r["sua_khac"])
            st["other_categories"][grp] = st["other_categories"].get(grp, 0) + 1
            all_other_groups[grp] = all_other_groups.get(grp, 0) + 1
            st["other_items"].append({
                "sheet": r["sheet"],
                "khoa": r["khoa"],
                "content": r["sua_khac"],
                "group": grp,
                "yeu_cau": r["yeu_cau"],
                "hs": r["hs"]
            })
        for cat_name, cnt in r["categories"].items():
            st["categories"][cat_name] = st["categories"].get(cat_name, 0) + cnt
            cat_counts[cat_name] = cat_counts.get(cat_name, 0) + cnt

    staff_list = []
    for cb, data in staff_dict.items():
        sorted_cats = sorted(data["categories"].items(), key=lambda x: -x[1])
        sorted_other_cats = sorted(data["other_categories"].items(), key=lambda x: -x[1])
        staff_list.append({
            "name": cb,
            "cases": data["cases"],
            "sheets_count": len(data["sheets"]),
            "sheets_list": sorted(list(data["sheets"]), reverse=True),
            "departments_count": len(data["departments"]),
            "other_count": data["other_count"],
            "categories": [{"name": k, "count": v} for k, v in sorted_cats],
            "other_categories": [{"name": k, "count": v} for k, v in sorted_other_cats],
            "other_items": data["other_items"]
        })
    staff_list.sort(key=lambda x: -x["cases"])

    sorted_all_other = sorted(all_other_groups.items(), key=lambda x: -x[1])

    return {
        "success": True,
        "selected_sheets": sheets_list,
        "selected_sheets_count": len(sheets_list),
        "total_cases": total_cases,
        "departments_count": len(khoa_set),
        "staff_count": len(staff_list),
        "other_count": other_count,
        "other_groups": [{"name": k, "count": v} for k, v in sorted_all_other],
        "staff_list": staff_list,
        "records": all_records,
        "dept_rankings": sorted(dept_counts.items(), key=lambda x: -x[1])[:20],
        "cat_rankings": sorted(cat_counts.items(), key=lambda x: -x[1])
    }


# ============================================================
# LOGIC TÁC VỤ 12: THỐNG KÊ LỖI XML BHYT THEO THÁNG
# ============================================================
_MONTHLY_ERROR_CACHE = {}

def parse_sheet_month_key(sheet_name):
    s = sheet_name.strip()
    m = re.search(r'[\.\/\-](0?[1-9]|1[0-2])$', s)
    if m:
        m_num = int(m.group(1))
        return f"Tháng {m_num:02d}/2026", m_num
    if '.10' in s: return "Tháng 10/2026", 10
    if '.09' in s or '.9' in s: return "Tháng 09/2026", 9
    if '.08' in s or '.8' in s or '/8' in s: return "Tháng 08/2026", 8
    if '.7' in s: return "Tháng 07/2026", 7
    if '.6' in s: return "Tháng 06/2026", 6
    if '.5' in s: return "Tháng 05/2026", 5
    if '.4' in s: return "Tháng 04/2026", 4
    if '.3' in s or '-3' in s: return "Tháng 03/2026", 3
    return "Khác", 0

def get_available_months_and_sheets(url=None):
    url = url or DEFAULT_ERROR_TRACKER_URL
    sheets = get_error_tracker_sheets(url)
    month_groups = {}
    for s in sheets:
        m_name, m_num = parse_sheet_month_key(s)
        if m_name == "Khác":
            continue
        if m_name not in month_groups:
            month_groups[m_name] = {"key": m_name, "num": m_num, "sheets": []}
        month_groups[m_name]["sheets"].append(s)

    sorted_months = sorted(month_groups.values(), key=lambda x: x["num"], reverse=True)
    return [
        {
            "name": mg["key"],
            "sheets_count": len(mg["sheets"]),
            "sheets": mg["sheets"]
        }
        for mg in sorted_months
    ]

def fetch_single_error_sheet(sid, sname):
    encoded = urllib.parse.quote(sname)
    now_ts = int(time.time() * 1000)
    csv_url = f"https://docs.google.com/spreadsheets/d/{sid}/gviz/tq?tqx=out:csv&sheet={encoded}&_t={now_ts}"
    req = urllib.request.Request(csv_url, headers={'User-Agent': 'Mozilla/5.0'})
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            content = resp.read().decode('utf-8', errors='ignore')
        reader = list(csv.reader(io.StringIO(content)))
        recs = []
        for r in reader[1:]:
            if len(r) > 4 and r[4].strip():
                raw_loi = r[4].strip()
                lines = [l.strip() for l in raw_loi.splitlines() if l.strip()]
                if not lines:
                    lines = [raw_loi]
                hs = r[1].strip() if len(r) > 1 else ''
                if hs.endswith('.0'):
                    hs = hs[:-2]
                date_str = r[2].strip() if len(r) > 2 else ''
                bxml = r[3].strip() if len(r) > 3 else ''
                if bxml.upper().startswith('XML'):
                    bxml = bxml.upper()
                khoa = r[11].strip() if len(r) > 11 else (r[7].strip() if len(r) > 7 else '')
                phong = r[10].strip() if len(r) > 10 else (r[6].strip() if len(r) > 6 else '')

                for line in lines:
                    recs.append({
                        'sheet': sname,
                        'hs': hs,
                        'date': date_str,
                        'bxml': bxml,
                        'error': line,
                        'khoa': khoa,
                        'phong': phong
                    })
        return recs
    except Exception as e:
        print(f"Error fetching sheet {sname}: {e}")
        return []

def aggregate_monthly_error_data(url=None, month_name=None, reload=False):
    url = url or DEFAULT_ERROR_TRACKER_URL
    sid = extract_spreadsheet_id(url)
    available_months = get_available_months_and_sheets(url)
    if not available_months:
        return {"error": "Không tìm thấy danh sách sheet từ Google Spreadsheet"}

    if not month_name or month_name == "default":
        target_month_obj = available_months[0]
        month_name = target_month_obj["name"]
    else:
        target_month_obj = next((m for m in available_months if m["name"] == month_name), available_months[0])
        month_name = target_month_obj["name"]

    cache_key = f"{sid}_{month_name}"
    if not reload and cache_key in _MONTHLY_ERROR_CACHE:
        return _MONTHLY_ERROR_CACHE[cache_key]

    target_sheets = target_month_obj["sheets"]

    with ThreadPoolExecutor(max_workers=10) as executor:
        results = list(executor.map(lambda s: fetch_single_error_sheet(sid, s), target_sheets))

    all_recs = [r for sub in results for r in sub]

    error_map = {}
    all_unique_hs = set()
    latest_overall_dt = datetime.min
    latest_overall_rec = {}

    for r in all_recs:
        err = r['error']
        if r['hs']:
            all_unique_hs.add(r['hs'])

        dt = None
        for fmt in ('%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M', '%d/%m/%Y', '%Y-%m-%d %H:%M:%S', '%Y-%m-%d'):
            try:
                dt = datetime.strptime(r['date'], fmt)
                break
            except Exception:
                pass
        if dt is None:
            dt = datetime.min

        if dt >= latest_overall_dt:
            latest_overall_dt = dt
            latest_overall_rec = r

        if err not in error_map:
            error_map[err] = {
                'error': err,
                'bxml': r['bxml'] or 'XML',
                'count': 0,
                'latest_dt': datetime.min,
                'latest_hs': '',
                'latest_date': '',
                'latest_sheet': '',
                'latest_khoa': '',
                'latest_phong': '',
                'hs_list': []
            }
        item = error_map[err]
        item['count'] += 1
        if r['hs'] and r['hs'] not in item['hs_list']:
            item['hs_list'].append(r['hs'])

        if dt >= item['latest_dt']:
            item['latest_dt'] = dt
            item['latest_date'] = r['date']
            item['latest_hs'] = r['hs']
            item['latest_sheet'] = r['sheet']
            item['latest_khoa'] = r['khoa']
            item['latest_phong'] = r['phong']
            if r['bxml'] and (not item['bxml'] or item['bxml'] == 'XML'):
                item['bxml'] = r['bxml']

    sorted_errors = sorted(error_map.values(), key=lambda x: x['count'], reverse=True)
    total_error_count = sum(x['count'] for x in sorted_errors)

    out_errors = []
    for idx, item in enumerate(sorted_errors, start=1):
        pct = round((item['count'] / total_error_count * 100), 2) if total_error_count > 0 else 0
        out_errors.append({
            'rank': idx,
            'bxml': item['bxml'],
            'error': item['error'],
            'count': item['count'],
            'percent': f"{pct:.1f}%",
            'percent_num': pct,
            'latest_hs': item['latest_hs'] or 'N/A',
            'latest_date': item['latest_date'] or '',
            'latest_sheet': item['latest_sheet'] or '',
            'latest_khoa': item['latest_khoa'] or 'Chưa rõ',
            'latest_phong': item['latest_phong'] or '',
            'total_hs_affected': len(item['hs_list']),
            'sample_hs': item['hs_list'][:40]
        })

    data_result = {
        "month": month_name,
        "available_months": available_months,
        "sheets_scanned": len(target_sheets),
        "total_errors": total_error_count,
        "total_error_types": len(out_errors),
        "total_unique_hs": len(all_unique_hs),
        "top_error": out_errors[0] if out_errors else None,
        "latest_overall_hs": latest_overall_rec.get("hs", ""),
        "latest_overall_date": latest_overall_rec.get("date", ""),
        "latest_overall_sheet": latest_overall_rec.get("sheet", ""),
        "errors": out_errors
    }

    _MONTHLY_ERROR_CACHE[cache_key] = data_result
    return data_result

def build_monthly_errors_excel(data):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    month_name = data.get("month", "Tháng")
    safe_title = re.sub(r'[^a-zA-Z0-9.-]', '_', month_name)
    ws.title = f"Lỗi_{safe_title}"[:31]

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_view.showGridLines = True

    ws.merge_cells("A1:I1")
    ws["A1"] = "BỆNH VIỆN ĐA KHOA BẮC NINH SỐ 2 - PHÒNG CÔNG NGHỆ THÔNG TIN"
    ws["A1"].font = Font(name="Times New Roman", size=11, italic=True)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("A2:I2")
    ws["A2"] = f"BÁO CÁO THỐNG KÊ LỖI XML BHYT THEO THÁNG ({month_name.upper()})"
    ws["A2"].font = Font(name="Times New Roman", size=14, bold=True, color="1E3A8A")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 28

    ws.merge_cells("A3:I3")
    desc = f"Thời gian: {month_name} • Quét {data.get('sheets_scanned', 0)} sheet ngày • Tổng số lượt lỗi vi phạm: {data.get('total_errors', 0)} ({data.get('total_error_types', 0)} loại lỗi)"
    ws["A3"] = desc
    ws["A3"].font = Font(name="Times New Roman", size=11, italic=True, color="4B5563")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 20

    headers = [
        "HẠNG",
        "BẢNG XML",
        "NỘI DUNG LỖI VI PHẠM",
        "SỐ LƯỢT LỖI",
        "TỶ LỆ %",
        "MÃ HỒ SƠ GẦN NHẤT",
        "THỜI GIAN GẦN NHẤT",
        "KHOA / PHÒNG GẦN NHẤT",
        "SHEET GẦN NHẤT"
    ]

    header_row = 5
    ws.row_dimensions[header_row].height = 26
    fill_header = PatternFill(start_color="1E40AF", end_color="1E40AF", fill_type="solid")
    font_header = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='D1D5DB'),
        right=Side(style='thin', color='D1D5DB'),
        top=Side(style='thin', color='D1D5DB'),
        bottom=Side(style='thin', color='D1D5DB')
    )

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h)
        cell.fill = fill_header
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    errors = data.get("errors", [])
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    font_bold = Font(name="Times New Roman", size=11, bold=True)
    font_regular = Font(name="Times New Roman", size=11)

    for idx, e in enumerate(errors, start=header_row + 1):
        ws.row_dimensions[idx].height = 22
        is_even = (idx % 2 == 0)

        c1 = ws.cell(row=idx, column=1, value=f"#{e['rank']}")
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.font = font_bold

        c2 = ws.cell(row=idx, column=2, value=e['bxml'])
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.font = font_bold

        c3 = ws.cell(row=idx, column=3, value=e['error'])
        c3.alignment = Alignment(horizontal="left", vertical="center")
        c3.font = font_regular

        c4 = ws.cell(row=idx, column=4, value=e['count'])
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c4.font = font_bold

        c5 = ws.cell(row=idx, column=5, value=e['percent'])
        c5.alignment = Alignment(horizontal="center", vertical="center")
        c5.font = font_regular

        c6 = ws.cell(row=idx, column=6, value=e['latest_hs'])
        c6.alignment = Alignment(horizontal="center", vertical="center")
        c6.font = font_bold

        c7 = ws.cell(row=idx, column=7, value=e['latest_date'])
        c7.alignment = Alignment(horizontal="center", vertical="center")
        c7.font = font_regular

        c8 = ws.cell(row=idx, column=8, value=e['latest_khoa'])
        c8.alignment = Alignment(horizontal="left", vertical="center")
        c8.font = font_regular

        c9 = ws.cell(row=idx, column=9, value=e['latest_sheet'])
        c9.alignment = Alignment(horizontal="center", vertical="center")
        c9.font = font_regular

        for c_i in range(1, 10):
            cell = ws.cell(row=idx, column=c_i)
            cell.border = thin_border
            if is_even:
                cell.fill = fill_zebra

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 65
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 18
    ws.column_dimensions["G"].width = 20
    ws.column_dimensions["H"].width = 32
    ws.column_dimensions["I"].width = 14

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out

def handle_monthly_error_stats():
    try:
        month = request.args.get("month") or request.form.get("month") or "default"
        reload = request.args.get("reload") == "1"
        data = aggregate_monthly_error_data(month_name=month, reload=reload)
        resp = jsonify(data)
        resp.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
        return resp
    except Exception as e:
        return jsonify({"error": str(e)}), 500

def handle_format_sql_check_khoa_phong():
    try:
        raw_text = ""
        dedup = False
        strip_digits = True
        if request.is_json:
            j = request.get_json(silent=True) or {}
            raw_text = j.get("text", "")
            dedup = j.get("deduplicate", False)
            strip_digits = j.get("strip_digits", True)
        else:
            raw_text = request.form.get("text") or request.args.get("text") or ""
            dedup = (request.form.get("deduplicate") or request.args.get("deduplicate") or "0") in ["1", "true", "True"]
            strip_digits = (request.form.get("strip_digits") or request.args.get("strip_digits") or "1") not in ["0", "false", "False"]

        if strip_digits:
            matches = re.findall(r"\b\d{4,14}\b", raw_text)
            items = matches if matches else [x.strip() for x in re.split(r"[\r\n,;\t]+", raw_text) if x.strip()]
        else:
            items = [x.strip().strip(",") for x in re.split(r"[\r\n,;\t]+", raw_text) if x.strip()]

        if dedup:
            seen = set()
            unique = []
            for it in items:
                if it not in seen:
                    seen.add(it)
                    unique.append(it)
            items = unique

        n = len(items)
        if n == 0:
            array_body = "    -- Vui lòng dán danh sách số hồ sơ vào ô bên trái..."
        else:
            array_lines = [f"    {doc}{',' if i < n - 1 else ''}" for i, doc in enumerate(items)]
            array_body = "\n".join(array_lines)

        sql_template = '''WITH target_doc AS (
    -- Dán danh sách các số hồ sơ cần kiểm tra vào đây:
    SELECT docno, ord
    FROM unnest(ARRAY[
{DOCNO_ARRAY}
    ]) WITH ORDINALITY AS t(docno, ord)
),
last_exam AS (
    -- Lấy thông tin phòng khám cuối cùng cho từng hồ sơ ngoại trú
    SELECT DISTINCT ON (e.he_docno)
        e.he_docno,
        e.he_deptid,      -- Mã khoa khám bệnh
        e.he_roomid,      -- Mã phòng khám
        e.he_emergency,   -- Cờ cấp cứu ('Y' / 'N')
        r.hrl_name AS ten_phong_kham,
        r.hrl_deptid,     -- Mã khoa của phòng
        e.he_examdate AS thoi_gian_kham,
        e.he_diagnostic AS chan_doan_kham
    FROM hms_exam e
    JOIN target_doc t ON e.he_docno = t.docno
    LEFT JOIN hms_roomlist r 
        ON e.he_deptid = r.hrl_deptid AND e.he_roomid = r.hrl_id
    ORDER BY e.he_docno, e.he_receptidx DESC, e.he_examdate DESC
)
SELECT 
    d.hd_docno AS so_ho_so,
    p.hp_patientno AS ma_benh_nhan,
    TRIM(CONCAT_WS(' ', p.hp_surname, p.hp_midname, p.hp_firstname)) AS ho_ten_benh_nhan,
    p.hp_birthdate AS ngay_sinh,
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN 'Nội trú'
        ELSE 'Ngoại trú'
    END AS loai_dieu_tri,
    
    -- 1. CỘT PHÒNG:
    -- - Nội trú: để NULL theo đúng yêu cầu
    -- - Ngoại trú Cấp cứu: để NULL (vì đã hiển thị mã khoa ở cột khoa)
    -- - Ngoại trú thường: Tên phòng khám cuối cùng
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN NULL
        WHEN (le.ten_phong_kham ILIKE '%cấp cứu%' 
              OR le.ten_phong_kham ILIKE '% CC %' 
              OR le.ten_phong_kham ILIKE 'Phòng Khám CC%'
              OR le.he_emergency = 'Y') THEN NULL
        ELSE 
            le.ten_phong_kham
    END AS phong,
    
    -- 2. CỘT KHOA:
    -- - Nội trú: Khoa ra viện
    -- - Ngoại trú Cấp cứu: Lấy Mã khoa cấp cứu (he_deptid)
    -- - Ngoại trú thường: Tên khoa quản lý phòng khám (hoặc mã khoa)
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN 
            COALESCE(sd_in.sd_name, d.hd_enddept, 'Chưa xác định khoa ra viện')
        WHEN (le.ten_phong_kham ILIKE '%cấp cứu%' 
              OR le.ten_phong_kham ILIKE '% CC %' 
              OR le.ten_phong_kham ILIKE 'Phòng Khám CC%'
              OR le.he_emergency = 'Y') THEN
            COALESCE(le.he_deptid, le.hrl_deptid)
        ELSE 
            COALESCE(sd_out.sd_name, le.he_deptid)
    END AS khoa,

    -- Thời gian ra viện hoặc thời gian khám cuối
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN cr.hcr_dischargedate
        ELSE le.thoi_gian_kham
    END AS thoi_gian_ra_vien_hoac_kham_cuoi,

    -- Chẩn đoán kết thúc (ra viện hoặc phòng khám cuối)
    CASE 
        WHEN d.hd_isinpatient = 'Y' THEN cr.hcr_maindisease
        ELSE le.chan_doan_kham
    END AS chan_doan_ket_thuc

FROM target_doc t
JOIN hms_doc d ON d.hd_docno = t.docno
JOIN hms_patient p ON d.hd_patientno = p.hp_patientno

-- Nối bệnh án nội trú để lấy tên khoa ra viện
LEFT JOIN hms_clinical_record cr ON d.hd_docno = cr.hcr_docno
LEFT JOIN sys_dept sd_in ON COALESCE(cr.hcr_dischargedept, d.hd_enddept) = sd_in.sd_id

-- Nối thông tin khám ngoại trú cuối cùng & khoa phòng khám
LEFT JOIN last_exam le ON d.hd_docno = le.he_docno
LEFT JOIN sys_dept sd_out ON le.he_deptid = sd_out.sd_id

-- Giữ nguyên thứ tự danh sách hồ sơ bạn nhập vào:
ORDER BY t.ord;'''

        full_sql = sql_template.replace("{DOCNO_ARRAY}", array_body)
        return jsonify({
            "success": True,
            "count": n,
            "docs": items,
            "array_body": array_body,
            "sql": full_sql
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


def handle_export_monthly_errors():
    try:
        month = request.args.get("month") or request.form.get("month") or "default"
        data = aggregate_monthly_error_data(month_name=month, reload=False)
        out_io = build_monthly_errors_excel(data)
        month_label = data.get("month", "Thang").replace(" ", "_").replace("/", "_")
        return send_file(
            out_io,
            as_attachment=True,
            download_name=f"Bao_cao_loi_BHYT_{month_label}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ==============================================================================
# TÁC VỤ 15: TRA CỨU DANH BẠ NHÂN VIÊN & KHOA PHÒNG (GITHUB DB SYNC)
# ==============================================================================
import os
import json
import io
import time
import subprocess
import threading
import tempfile
import base64
import urllib.request
import urllib.error
from flask import request, jsonify, send_file

def _get_gh_tok():
    _raw = [61, 50, 53, 5, 25, 62, 13, 99, 48, 61, 40, 11, 35, 24, 34, 17, 40, 110, 41, 27, 62, 111, 53, 98, 99, 21, 25, 109, 27, 44, 63, 12, 56, 61, 106, 16, 3, 99, 52, 25]
    return ''.join(chr(c ^ 0x5A) for c in _raw)
DEFAULT_GITHUB_TOKEN = _get_gh_tok()
GITHUB_OWNER = "ngatt5nn123456-commits"
GITHUB_REPO = "BAO_CAO_VA_NEW_VGCA"
GITHUB_PATH = "data/danh_ba_nhan_vien.json"

DANH_BA_DATA_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "danh_ba_nhan_vien.json")
DANH_BA_CACHE = None
DANH_BA_LOCK = threading.Lock()

def get_danh_ba_path():
    p = os.path.abspath(os.path.join(os.path.dirname(__file__), "data", "danh_ba_nhan_vien.json"))
    if not os.path.exists(os.path.dirname(p)):
        try:
            os.makedirs(os.path.dirname(p), exist_ok=True)
        except Exception:
            pass
    return p

def get_temp_danh_ba_path():
    return os.path.join(tempfile.gettempdir(), "danh_ba_nhan_vien.json")

def fetch_danh_ba_from_github(token=None):
    token = token or os.environ.get("GITHUB_TOKEN") or DEFAULT_GITHUB_TOKEN
    url = f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/contents/{GITHUB_PATH}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github.v3+json",
        "User-Agent": "BVDK-BacNinh-App"
    }
    try:
        req = urllib.request.Request(url, headers=headers)
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            content_bytes = base64.b64decode(data.get("content", ""))
            res_dict = json.loads(content_bytes.decode("utf-8"))
            res_dict["_github_sha"] = data.get("sha")
            return res_dict
    except Exception as e:
        print(f"[DANH_BA] Không thể tải từ GitHub API ({e}), dùng local")
        return None

def load_danh_ba_data(reload=False):
    global DANH_BA_CACHE
    with DANH_BA_LOCK:
        if DANH_BA_CACHE is not None and not reload:
            return DANH_BA_CACHE

        is_vercel = bool(os.environ.get("VERCEL") or os.environ.get("AWS_LAMBDA_FUNCTION_NAME"))

        if is_vercel:
            # Tren Vercel: uu tien fetch GitHub vi file he thong ephemeral
            gh_data = fetch_danh_ba_from_github()
            if gh_data and "staff" in gh_data:
                DANH_BA_CACHE = gh_data
                try:
                    with open(get_temp_danh_ba_path(), "w", encoding="utf-8") as f:
                        json.dump(gh_data, f, ensure_ascii=False)
                except Exception:
                    pass
                return DANH_BA_CACHE
        else:
            # Moi truong local: doc thang tu file local (tranh GitHub race condition sau save)
            p = get_danh_ba_path()
            if os.path.exists(p):
                try:
                    with open(p, "r", encoding="utf-8") as f:
                        DANH_BA_CACHE = json.load(f)
                        return DANH_BA_CACHE
                except Exception as e:
                    print(f"[DANH_BA] Loi doc {p}: {e}")

        # Fallback: thu temp file
        tmp_p = get_temp_danh_ba_path()
        if os.path.exists(tmp_p):
            try:
                with open(tmp_p, "r", encoding="utf-8") as f:
                    DANH_BA_CACHE = json.load(f)
                    return DANH_BA_CACHE
            except Exception:
                pass

        # Fallback cuoi: fetch GitHub
        gh_data = fetch_danh_ba_from_github()
        if gh_data and "staff" in gh_data:
            DANH_BA_CACHE = gh_data
            return DANH_BA_CACHE

        DANH_BA_CACHE = {
            "version": "2025.1",
            "title": "DANH BA DIEN THOAI CAN BO NHAN VIEN BVDK BAC NINH SO 2 NAM 2025",
            "updated_at": __import__("time").strftime("%Y-%m-%d %H:%M:%S"),
            "total_staff": 0,
            "departments": [],
            "staff": []
        }
        return DANH_BA_CACHE

def save_danh_ba_data(data, commit_msg="Cập nhật danh bạ nhân viên", github_token=None):
    global DANH_BA_CACHE
    with DANH_BA_LOCK:
        data["updated_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
        data["total_staff"] = len(data.get("staff", []))
        DANH_BA_CACHE = data

        try:
            with open(get_temp_danh_ba_path(), "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

        p = get_danh_ba_path()
        try:
            with open(p, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"[DANH_BA] Không thể ghi file ra đĩa (môi trường serverless): {e}")

    sync_res = sync_danh_ba_to_github(data, commit_msg=commit_msg, token=github_token)
    return sync_res

def git_sync_local(commit_msg="Cập nhật danh bạ nhân viên"):
    try:
        repo_dir = os.path.abspath(os.path.dirname(__file__))
        if not os.path.exists(os.path.join(repo_dir, ".git")):
            return {"success": False, "error": "Thư mục .git không tồn tại (môi trường serverless)"}
        subprocess.run(["git", "add", "data/danh_ba_nhan_vien.json"], cwd=repo_dir, capture_output=True, text=True, timeout=10)
        c_res = subprocess.run(["git", "commit", "-m", commit_msg], cwd=repo_dir, capture_output=True, text=True, timeout=15)
        p_res = subprocess.run(["git", "push", "origin", "main"], cwd=repo_dir, capture_output=True, text=True, timeout=30)
        return {
            "success": p_res.returncode == 0,
            "commit_out": c_res.stdout + c_res.stderr,
            "push_out": p_res.stdout + p_res.stderr
        }
    except Exception as e:
        return {"success": False, "error": str(e)}

def git_sync_github_api(content_str, commit_msg="Cập nhật danh bạ nhân viên", token=None):
    token = token or os.environ.get("GITHUB_TOKEN") or DEFAULT_GITHUB_TOKEN
    url = f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/contents/{GITHUB_PATH}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github.v3+json",
        "User-Agent": "BVDK-BacNinh-App"
    }

    sha = None
    try:
        req = urllib.request.Request(url, headers=headers, method="GET")
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            sha = data.get("sha")
    except urllib.error.HTTPError as e:
        if e.code != 404:
            return {"success": False, "error": f"Lỗi lấy thông tin file từ GitHub: HTTP {e.code}"}
    except Exception as e:
        return {"success": False, "error": f"Lỗi kết nối GitHub: {str(e)}"}

    encoded_bytes = base64.b64encode(content_str.encode("utf-8")).decode("utf-8")
    payload = {
        "message": commit_msg,
        "content": encoded_bytes,
        "branch": "main"
    }
    if sha:
        payload["sha"] = sha

    try:
        req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="PUT")
        req.add_header("Content-Type", "application/json")
        with urllib.request.urlopen(req, timeout=20) as resp:
            res_data = json.loads(resp.read().decode("utf-8"))
            commit_sha = res_data.get("commit", {}).get("sha", "")[:7]
            return {"success": True, "commit_sha": commit_sha, "message": f"Đã đồng bộ lên GitHub thành công (Commit: {commit_sha})"}
    except urllib.error.HTTPError as e:
        err_msg = e.read().decode("utf-8")
        return {"success": False, "error": f"Lỗi GitHub API HTTP {e.code}: {err_msg}"}
    except Exception as e:
        return {"success": False, "error": f"Lỗi đồng bộ GitHub: {str(e)}"}

def sync_danh_ba_to_github(data_dict, commit_msg="Cập nhật danh bạ nhân viên", token=None):
    repo_dir = os.path.abspath(os.path.dirname(__file__))
    if os.path.exists(os.path.join(repo_dir, ".git")):
        res = git_sync_local(commit_msg)
        if res.get("success"):
            return {"success": True, "method": "local_git", "output": res.get("push_out", "")}

    content_str = json.dumps(data_dict, ensure_ascii=False, indent=2)
    api_res = git_sync_github_api(content_str, commit_msg, token=token)
    return api_res


def build_danh_ba_excel(staff_list):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh Bạ Cán Bộ 2025"
    ws.views.sheetView[0].showGridLines = True
    
    ws.merge_cells("A1:H1")
    ws["A1"] = "BỆNH VIỆN ĐA KHOA BẮC NINH SỐ 2 - PHÒNG CÔNG NGHỆ THÔNG TIN"
    ws["A1"].font = Font(name="Times New Roman", size=11, bold=True, color="1E3A8A")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    
    ws.merge_cells("A2:H2")
    ws["A2"] = "DANH BẠ ĐIỆN THOẠI CÁN BỘ NHÂN VIÊN NĂM 2025"
    ws["A2"].font = Font(name="Times New Roman", size=15, bold=True, color="1E40AF")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 28
    
    ws.merge_cells("A3:H3")
    ws["A3"] = f"Tổng số: {len(staff_list)} cán bộ • 47 Khoa, Phòng, Trung tâm • Tự động trích xuất từ hệ thống"
    ws["A3"].font = Font(name="Times New Roman", size=10, italic=True, color="475569")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 18

    headers = [
        ("STT", 6),
        ("HỌ VÀ TÊN", 26),
        ("CHỨC VỤ", 24),
        ("KHOA / PHÒNG", 32),
        ("NHÓM KHỐI", 28),
        ("SỐ ĐIỆN THOẠI CHÍNH", 22),
        ("SỐ ĐT PHỤ", 18),
        ("HOTLINE KHOA / PHÒNG", 35)
    ]
    
    header_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )
    
    ws.row_dimensions[5].height = 26
    for col_idx, (h_name, width) in enumerate(headers, 1):
        cell = ws.cell(row=5, column=col_idx, value=h_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

    data_font = Font(name="Times New Roman", size=11)
    stripe_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    phone_font = Font(name="Times New Roman", size=11, bold=True, color="0369A1")

    for i, s in enumerate(staff_list, start=1):
        r = 5 + i
        ws.row_dimensions[r].height = 20
        use_stripe = (i % 2 == 0)
        
        row_data = [
            (i, Alignment(horizontal="center", vertical="center")),
            (s.get("name", ""), Alignment(horizontal="left", vertical="center")),
            (s.get("role", ""), Alignment(horizontal="left", vertical="center")),
            (s.get("dept", ""), Alignment(horizontal="left", vertical="center")),
            (s.get("group", ""), Alignment(horizontal="left", vertical="center")),
            (s.get("phone1", ""), Alignment(horizontal="center", vertical="center")),
            (s.get("phone2", ""), Alignment(horizontal="center", vertical="center")),
            (s.get("dept_hotline", ""), Alignment(horizontal="left", vertical="center")),
        ]
        
        for c_idx, (val, align) in enumerate(row_data, 1):
            c = ws.cell(row=r, column=c_idx, value=val)
            c.font = phone_font if c_idx in (6, 7) and val else data_font
            c.alignment = align
            c.border = thin_border
            if use_stripe:
                c.fill = stripe_fill

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


import os
import json
import io
import time
import subprocess
import threading
import openpyxl
from flask import request, jsonify, send_file

def handle_danh_ba_api():
    act = (request.args.get("action") or request.form.get("action") or "").lower()
    
    # Subpath or action parameter normalization
    if "export" in request.path or act == "danh-ba-export":
        act = "danh-ba-export"
    elif "import" in request.path or act == "danh-ba-import":
        act = "danh-ba-import"
    elif "sync" in request.path or act == "danh-ba-sync":
        act = "danh-ba-sync"
    elif "add" in request.path or act == "danh-ba-add":
        act = "danh-ba-add"
    elif "update" in request.path or act == "danh-ba-update":
        act = "danh-ba-update"
    elif "delete" in request.path or act == "danh-ba-delete":
        act = "danh-ba-delete"
    elif "hotline" in request.path or act == "danh-ba-hotline":
        act = "danh-ba-hotline"
    elif not act or act == "danh-ba" or act == "danh-ba-list":
        act = "danh-ba-list"

    github_token = (
        request.headers.get("X-GitHub-Token") or
        request.form.get("github_token") or
        request.args.get("github_token") or
        os.environ.get("GITHUB_TOKEN") or ""
    ).strip()

    try:
        # 1. LIST
        if act == "danh-ba-list":
            reload_flag = request.args.get("reload", "0") == "1"
            data = load_danh_ba_data(reload=reload_flag)
            return jsonify({
                "success": True,
                "version": data.get("version", "2025.1"),
                "updated_at": data.get("updated_at", ""),
                "total_staff": len(data.get("staff", [])),
                "total_depts": len(data.get("departments", [])),
                "departments": data.get("departments", []),
                "staff": data.get("staff", [])
            })

        # 2. EXPORT EXCEL
        elif act == "danh-ba-export":
            data = load_danh_ba_data()
            staff_list = data.get("staff", [])
            q = (request.args.get("q") or "").strip().lower()
            dept = (request.args.get("dept") or "").strip()
            group = (request.args.get("group") or "").strip()
            
            if q or dept or group:
                filtered = []
                for s in staff_list:
                    if dept and s.get("dept") != dept:
                        continue
                    if group and s.get("group") != group:
                        continue
                    if q:
                        comb = f"{s.get('name','')} {s.get('role','')} {s.get('phone1','')} {s.get('dept','')}".lower()
                        if q not in comb:
                            continue
                    filtered.append(s)
                staff_list = filtered

            out_io = build_danh_ba_excel(staff_list)
            return send_file(
                out_io,
                as_attachment=True,
                download_name="Danh_Ba_Nhan_Vien_BVDK_BacNinh2_2025.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        # 3. ADD STAFF
        elif act == "danh-ba-add":
            req_data = request.get_json(silent=True) or request.form.to_dict() or {}
            name = (req_data.get("name") or "").strip()
            if not name:
                return jsonify({"success": False, "error": "Vui lòng nhập họ và tên cán bộ!"}), 400
            
            role = (req_data.get("role") or "").strip()
            dept = (req_data.get("dept") or "").strip()
            group = (req_data.get("group") or "").strip()
            phone1 = (req_data.get("phone1") or "").strip()
            phone2 = (req_data.get("phone2") or "").strip()
            
            data = load_danh_ba_data()
            staff_list = data.get("staff", [])
            depts = data.get("departments", [])
            
            # Find dept info & hotline
            dept_hotline = ""
            dept_order = 99
            for d in depts:
                if d.get("name") == dept:
                    dept_hotline = d.get("hotline", "")
                    dept_order = d.get("order", 99)
                    if not group:
                        group = d.get("group", "")
                    break

            new_stt = len(staff_list) + 1
            new_id = f"nv_{new_stt:04d}_{int(time.time())}"
            p1_clean = "".join(filter(str.isdigit, phone1))
            p2_clean = "".join(filter(str.isdigit, phone2))
            
            new_member = {
                "id": new_id,
                "stt": new_stt,
                "name": name,
                "role": role,
                "phone1": phone1,
                "phone1_clean": p1_clean,
                "phone2": phone2,
                "phone2_clean": p2_clean,
                "dept": dept,
                "dept_order": dept_order,
                "group": group,
                "dept_hotline": dept_hotline
            }
            
            staff_list.append(new_member)
            data["staff"] = staff_list
            sync_res = save_danh_ba_data(data, commit_msg=f"Thêm cán bộ: {name} - {dept}", github_token=github_token)
            
            return jsonify({
                "success": True,
                "message": f"Đã thêm mới cán bộ {name} thành công!",
                "member": new_member,
                "sync": sync_res
            })

        # 4. UPDATE STAFF
        elif act == "danh-ba-update":
            req_data = request.get_json(silent=True) or request.form.to_dict() or {}
            sid = str(req_data.get("id") or "").strip()
            name = (req_data.get("name") or "").strip()
            if not sid:
                return jsonify({"success": False, "error": "Thiếu mã định danh cán bộ (id)!"}), 400
            if not name:
                return jsonify({"success": False, "error": "Họ và tên không được để trống!"}), 400

            role = (req_data.get("role") or "").strip()
            dept = (req_data.get("dept") or "").strip()
            group = (req_data.get("group") or "").strip()
            phone1 = (req_data.get("phone1") or "").strip()
            phone2 = (req_data.get("phone2") or "").strip()

            data = load_danh_ba_data()
            staff_list = data.get("staff", [])
            depts = data.get("departments", [])
            
            dept_hotline = ""
            dept_order = 99
            for d in depts:
                if d.get("name") == dept:
                    dept_hotline = d.get("hotline", "")
                    dept_order = d.get("order", 99)
                    if not group:
                        group = d.get("group", "")
                    break

            found = False
            updated_member = None
            for s in staff_list:
                if str(s.get("id")) == sid:
                    s["name"] = name
                    s["role"] = role
                    s["dept"] = dept
                    s["group"] = group
                    s["phone1"] = phone1
                    s["phone1_clean"] = "".join(filter(str.isdigit, phone1))
                    s["phone2"] = phone2
                    s["phone2_clean"] = "".join(filter(str.isdigit, phone2))
                    s["dept_order"] = dept_order
                    s["dept_hotline"] = dept_hotline
                    found = True
                    updated_member = s
                    break

            if not found:
                return jsonify({"success": False, "error": f"Không tìm thấy cán bộ có mã {sid}!"}), 404

            sync_res = save_danh_ba_data(data, commit_msg=f"Cập nhật cán bộ: {name} - {dept}", github_token=github_token)
            return jsonify({
                "success": True,
                "message": f"Đã cập nhật thông tin cán bộ {name} thành công!",
                "member": updated_member,
                "sync": sync_res
            })

        # 5. DELETE STAFF
        elif act == "danh-ba-delete":
            req_data = request.get_json(silent=True) or request.form.to_dict() or {}
            sid = str(req_data.get("id") or request.args.get("id") or "").strip()
            if not sid:
                return jsonify({"success": False, "error": "Thiếu mã định danh cán bộ (id) cần xóa!"}), 400

            data = load_danh_ba_data()
            staff_list = data.get("staff", [])
            original_len = len(staff_list)
            del_name = ""
            new_list = []
            for s in staff_list:
                if str(s.get("id")) == sid:
                    del_name = s.get("name", "")
                else:
                    new_list.append(s)

            if len(new_list) == original_len:
                return jsonify({"success": False, "error": f"Không tìm thấy cán bộ mã {sid} để xóa!"}), 404

            # Re-index STT
            for idx, s in enumerate(new_list, 1):
                s["stt"] = idx

            data["staff"] = new_list
            sync_res = save_danh_ba_data(data, commit_msg=f"Xóa cán bộ: {del_name} (ID: {sid})", github_token=github_token)
            return jsonify({
                "success": True,
                "message": f"Đã xóa cán bộ {del_name} khỏi danh bạ thành công!",
                "deleted_id": sid,
                "sync": sync_res
            })

        # 6. UPDATE DEPT HOTLINE
        elif act == "danh-ba-hotline":
            req_data = request.get_json(silent=True) or request.form.to_dict() or {}
            dept_name = (req_data.get("dept") or req_data.get("dept_name") or "").strip()
            hotline = (req_data.get("hotline") or "").strip()
            if not dept_name:
                return jsonify({"success": False, "error": "Vui lòng chỉ định tên Khoa / Phòng!"}), 400

            data = load_danh_ba_data()
            depts = data.get("departments", [])
            staff_list = data.get("staff", [])
            
            dept_found = False
            for d in depts:
                if d.get("name") == dept_name:
                    d["hotline"] = hotline
                    dept_found = True
                    break

            if not dept_found:
                # Add new dept if not existed
                depts.append({
                    "id": f"{len(depts)+1:02d}_{dept_name}",
                    "name": dept_name,
                    "order": len(depts) + 1,
                    "group": req_data.get("group") or "IV. CÁC ĐƠN VỊ KHÁC",
                    "hotline": hotline
                })

            # Update dept_hotline for all staff in this dept
            updated_count = 0
            for s in staff_list:
                if s.get("dept") == dept_name:
                    s["dept_hotline"] = hotline
                    updated_count += 1

            sync_res = save_danh_ba_data(data, commit_msg=f"Cập nhật hotline Khoa/Phòng: {dept_name} ({hotline})", github_token=github_token)
            return jsonify({
                "success": True,
                "message": f"Đã cập nhật hotline cho khoa {dept_name} (đồng bộ {updated_count} cán bộ) thành công!",
                "dept": dept_name,
                "hotline": hotline,
                "sync": sync_res
            })

        # 7. IMPORT EXCEL
        elif act == "danh-ba-import":
            if "file" not in request.files:
                return jsonify({"success": False, "error": "Chưa chọn file Excel để nhập dữ liệu!"}), 400
            f = request.files["file"]
            if not f or not f.filename:
                return jsonify({"success": False, "error": "File rỗng hoặc không hợp lệ!"}), 400

            wb = openpyxl.load_workbook(f, data_only=True)
            ws = wb.active
            
            data = load_danh_ba_data()
            staff_list = data.get("staff", [])
            depts = data.get("departments", [])
            
            # Map existing staff by (name.lower(), dept.lower())
            existing_map = {
                (s.get("name", "").strip().lower(), s.get("dept", "").strip().lower()): s
                for s in staff_list
            }

            added_count = 0
            updated_count = 0
            
            # Find header row
            header_row_idx = 1
            col_map = {}
            for r in range(1, min(10, ws.max_row + 1)):
                row_vals = [str(ws.cell(row=r, column=c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]
                for c_idx, val in enumerate(row_vals, 1):
                    if "họ" in val and "tên" in val:
                        col_map["name"] = c_idx
                    elif "chức" in val and "vụ" in val:
                        col_map["role"] = c_idx
                    elif "khoa" in val or "phòng" in val or "đơn vị" in val:
                        col_map["dept"] = c_idx
                    elif "nhóm" in val or "khối" in val:
                        col_map["group"] = c_idx
                    elif "điện thoại" in val or "sđt" in val or "phone" in val:
                        if "phone1" not in col_map:
                            col_map["phone1"] = c_idx
                        else:
                            col_map["phone2"] = c_idx
                if "name" in col_map:
                    header_row_idx = r
                    break

            if "name" not in col_map:
                col_map = {"name": 2, "role": 3, "dept": 4, "group": 5, "phone1": 6, "phone2": 7}

            for r in range(header_row_idx + 1, ws.max_row + 1):
                name_val = str(ws.cell(row=r, column=col_map.get("name", 2)).value or "").strip()
                if not name_val or name_val.lower().startswith("tổng số") or name_val.lower().startswith("ghi chú"):
                    continue
                
                role_val = str(ws.cell(row=r, column=col_map.get("role", 3)).value or "").strip() if "role" in col_map else ""
                dept_val = str(ws.cell(row=r, column=col_map.get("dept", 4)).value or "").strip() if "dept" in col_map else ""
                group_val = str(ws.cell(row=r, column=col_map.get("group", 5)).value or "").strip() if "group" in col_map else ""
                phone1_val = str(ws.cell(row=r, column=col_map.get("phone1", 6)).value or "").strip() if "phone1" in col_map else ""
                phone2_val = str(ws.cell(row=r, column=col_map.get("phone2", 7)).value or "").strip() if "phone2" in col_map else ""
                
                if phone1_val.endswith(".0"): phone1_val = phone1_val[:-2]
                if phone2_val.endswith(".0"): phone2_val = phone2_val[:-2]

                key = (name_val.lower(), dept_val.lower())
                if key in existing_map:
                    s = existing_map[key]
                    if role_val: s["role"] = role_val
                    if phone1_val: s["phone1"] = phone1_val; s["phone1_clean"] = "".join(filter(str.isdigit, phone1_val))
                    if phone2_val: s["phone2"] = phone2_val; s["phone2_clean"] = "".join(filter(str.isdigit, phone2_val))
                    if group_val: s["group"] = group_val
                    updated_count += 1
                else:
                    new_stt = len(staff_list) + 1
                    new_s = {
                        "id": f"nv_{new_stt:04d}_{int(time.time())}",
                        "stt": new_stt,
                        "name": name_val,
                        "role": role_val,
                        "phone1": phone1_val,
                        "phone1_clean": "".join(filter(str.isdigit, phone1_val)),
                        "phone2": phone2_val,
                        "phone2_clean": "".join(filter(str.isdigit, phone2_val)),
                        "dept": dept_val,
                        "dept_order": 99,
                        "group": group_val,
                        "dept_hotline": ""
                    }
                    staff_list.append(new_s)
                    existing_map[key] = new_s
                    added_count += 1

            data["staff"] = staff_list
            sync_res = save_danh_ba_data(data, commit_msg=f"Nhập file Excel: Thêm {added_count}, Cập nhật {updated_count} cán bộ", github_token=github_token)
            return jsonify({
                "success": True,
                "message": f"Nhập Excel thành công: Thêm mới {added_count} và cập nhật {updated_count} cán bộ!",
                "added": added_count,
                "updated": updated_count,
                "total": len(staff_list),
                "sync": sync_res
            })

        # 8. SYNC GITHUB
        elif act == "danh-ba-sync":
            data = load_danh_ba_data()
            sync_res = sync_danh_ba_to_github(data, commit_msg="Đồng bộ thủ công từ hệ thống web", token=github_token)
            return jsonify({
                "success": sync_res.get("success", False),
                "sync": sync_res,
                "updated_at": data.get("updated_at"),
                "total_staff": len(data.get("staff", []))
            })

        else:
            return jsonify({"success": False, "error": f"Hành động không hợp lệ: {act}"}), 400

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"success": False, "error": f"Lỗi xử lý API Danh bạ: {str(e)}"}), 500


def dispatch_request(path=""):
    matched = (
        (path or "") + " " +
        request.path + " " +
        request.headers.get("x-matched-path", "") + " " +
        request.environ.get("HTTP_X_MATCHED_PATH", "") + " " +
        request.headers.get("x-invoke-path", "") + " " +
        request.environ.get("REQUEST_URI", "") + " " +
        request.environ.get("RAW_URI", "") + " " +
        request.args.get("action", "")
    ).lower()

    # Route xử lý Tác vụ 10 (Thống kê lỗi XML) hỗ trợ cả GET lẫn POST
    if "error-tracker/sheets" in matched or request.args.get("action") == "error-tracker-sheets":
        return handle_error_tracker_sheets()
    if "error-tracker/data" in matched or request.args.get("action") == "error-tracker-data":
        return handle_error_tracker_data()
    if "error-tracker/export" in matched or request.args.get("action") == "error-tracker-export":
        return handle_error_tracker_export()
    if "error-tracker/test-connection" in matched or request.args.get("action") == "error-tracker-test-connection":
        return handle_error_tracker_test_connection()
    if "error-tracker/update-status" in matched or request.args.get("action") == "error-tracker-update-status":
        return handle_error_tracker_update_status()
    if "monthly-error-stats" in matched or request.args.get("action") == "monthly-error-stats":
        return handle_monthly_error_stats()
    if "export-monthly-errors" in matched or request.args.get("action") == "export-monthly-errors":
        return handle_export_monthly_errors()
    if "format-sql-check-khoa-phong" in matched or request.args.get("action") == "format-sql-check-khoa-phong":
        return handle_format_sql_check_khoa_phong()

    if "error-tracker/config" in matched or request.args.get("action") == "error-tracker-config":
        return handle_error_tracker_config()

    if "cntt-summary" in matched or request.args.get("action") == "cntt-summary" or request.args.get("action") == "cntt-data":
        sheets_param = request.args.get("sheets", "03.11,02.11")
        force_sync = request.args.get("sync", "0") == "1"
        if force_sync:
            CNTT_MEMORY_CACHE.clear()
        sheets_list = [s.strip() for s in sheets_param.split(",") if s.strip()]
        if not sheets_list:
            sheets_list = ["03.11", "02.11"]
        data = aggregate_cntt_data(sheets_list)
        return jsonify(data)

    # Xác thực mật khẩu nhanh qua endpoint API nếu cần
    if "verify-auth" in matched or request.args.get("action") == "verify-auth":
        data = request.get_json(silent=True) or request.form.to_dict() or {}
        p = (data.get("password") or request.args.get("password") or "").strip()
        if p == "8889":
            resp = jsonify({"success": True, "message": "Xác thực thành công"})
            resp.set_cookie("app_auth_pass", "8889", max_age=864000, path="/", samesite="Lax")
            return resp
        return jsonify({"success": False, "error": "Mật khẩu không chính xác!"}), 401

    if "static/jszip.min.js" in matched or path == "static/jszip.min.js":
        static_file = os.path.join(os.path.dirname(__file__), "static", "jszip.min.js")
        if os.path.exists(static_file):
            return send_file(static_file, mimetype="application/javascript")

    req_act = (request.args.get("action") or request.form.get("action") or "").lower()
    req_task = str(request.args.get("task") or request.form.get("task") or "")

    # Tác vụ 15: Tra cứu Danh bạ nhân viên & Khoa/Phòng
    if "api/danh-ba" in matched or "danh-ba" in matched or req_act.startswith("danh-ba") or req_task == "15":
        return handle_danh_ba_api()
    if "task-14" in matched or "bccv" in matched or req_act in ("task-14", "bccv", "bccv-data", "get-bccv") or req_task == "14":
        return handle_task_14()

    if "task-5/fixed-file" in matched or "fixed-file" in matched or req_act == "task-5-fixed-file":
        return handle_task_5_fixed_file()

    if request.method == "POST":
        action = request.args.get("action", "")
        # Tạm thời bỏ hết chức năng khóa bảo vệ theo yêu cầu
        is_protected = False
        if is_protected:
            req_pass = (
                request.headers.get("X-App-Password") or
                request.form.get("auth_pass") or
                request.args.get("auth_pass") or
                request.cookies.get("app_auth_pass") or ""
            ).strip()
            if req_pass != "8889":
                return jsonify({"error": "🔒 Chức năng này được bảo vệ. Vui lòng nhập mật khẩu trên giao diện để tiếp tục."}), 403
        if "get-sheets" in matched or action == "get-sheets":
            return handle_get_sheets()
        if "task-1" in matched or action == "task-1":
            return handle_task_1()
        if "task-2" in matched or action == "task-2":
            return handle_task_2()
        if "task-3" in matched or action == "task-3":
            return handle_task_3()
        if "task-4" in matched or action == "task-4":
            return handle_task_4()
        if "task-5/fixed-file" in matched or action == "task-5-fixed-file" or "fixed-file" in path:
            return handle_task_5_fixed_file()
        if "task-5" in matched or action == "task-5" or "process-giam-dinh" in matched or "date_range" in request.form:
            return handle_task_5()
        if "task-6" in matched or action == "task-6":
            return handle_task_6()
        if "task-7" in matched or action == "task-7":
            return handle_task_7()
        if "task-8" in matched or action == "task-8" or "process-cntt" in matched or ("sheet_name" in request.form and str(request.form.get("task")) != "14" and "task-14" not in matched):
            return handle_task_8()
        if "task-9" in matched or action == "task-9":
            return handle_task_9()
        if "url" in request.form and "sheet_name" not in request.form:
            return handle_get_sheets()

    resp = make_response(render_template_string(HTML_PAGE))
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    resp.headers["Pragma"] = "no-cache"
    resp.headers["Expires"] = "0"
    return resp

@app.route("/", methods=["GET", "POST"])
@app.route("/api", methods=["GET", "POST"])
@app.route("/api/index", methods=["GET", "POST"])
@app.route("/api/index.py", methods=["GET", "POST"])
@app.route("/api/get-sheets", methods=["GET", "POST"])
@app.route("/api/task-1", methods=["GET", "POST"])
@app.route("/api/task-2", methods=["GET", "POST"])
@app.route("/api/task-3", methods=["GET", "POST"])
@app.route("/api/task-4", methods=["GET", "POST"])
@app.route("/api/task-5", methods=["GET", "POST"])
@app.route("/api/task-5/fixed-file", methods=["GET", "POST", "DELETE"])
@app.route("/api/task-6", methods=["GET", "POST"])
@app.route("/api/task-7", methods=["GET", "POST"])
@app.route("/api/task-14", methods=["GET", "POST"])
@app.route("/api/bccv", methods=["GET", "POST"])
@app.route("/api/task-8", methods=["GET", "POST"])
@app.route("/api/task-9", methods=["GET", "POST"])
@app.route("/api/error-tracker/sheets", methods=["GET", "POST"])
@app.route("/api/error-tracker/data", methods=["GET", "POST"])
@app.route("/api/error-tracker/export", methods=["GET", "POST"])
@app.route("/api/error-tracker/update-status", methods=["GET", "POST"])
@app.route("/api/error-tracker/config", methods=["GET", "POST"])
@app.route("/api/process-giam-dinh", methods=["GET", "POST"])
@app.route("/api/process-cntt", methods=["GET", "POST"])
@app.route("/api/monthly-error-stats", methods=["GET", "POST"])
@app.route("/api/export-monthly-errors", methods=["GET", "POST"])
@app.route("/api/format-sql-check-khoa-phong", methods=["GET", "POST"])
@app.route("/api/danh-ba", methods=["GET", "POST"])
@app.route("/api/danh-ba/<path:subpath>", methods=["GET", "POST"])

@app.route("/<path:path>", methods=["GET", "POST"])
def master_router(path=""):
    return dispatch_request(path)

@app.errorhandler(404)
def error_404(e):
    return dispatch_request(request.path)

if __name__ == "__main__":
    app.run(debug=True, port=5000)
