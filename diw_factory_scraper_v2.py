#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
DIW Electronic Registration Scraper v2
- --prov 22    → ทำจังหวัดเดียว
- --prov all   → ทำทุกจังหวัดแบบ multi-thread + progress bar
- คงที่ในโค้ด: comm=y, ftype=%C1, wp=N (กัน double-encode แล้ว)
- บันทึกผลจังหวัดละ 2 ไฟล์: output/{จังหวัด}.xlsx และ output/{จังหวัด}.json
- รองรับ --override เพื่อเขียนทับไฟล์ที่มีอยู่
- รองรับ --log-illegal เพื่อ log แถวที่มีอักขระต้องห้ามของ Excel
- สรุปรายการที่ล้ม: output/failed_provinces.txt / .json

This v2 file is a lightly refactored copy of v1 that exposes constants as CLI parameters and
adds a VERSION marker.
"""

import argparse
import os
import re
import sys
import json
from typing import Dict, List, Optional, Tuple
from urllib.parse import urlencode
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from requests.adapters import HTTPAdapter, Retry
from bs4 import BeautifulSoup
from bs4.dammit import UnicodeDammit

# version
VERSION = "v2"

# progress bar (optional)
try:
    from tqdm import tqdm
except Exception:
    tqdm = None  # ไม่มี tqdm ก็ยังรันได้

# xlsx writer (required for output)
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
except Exception:
    Workbook = None  # ต้อง: pip install openpyxl

BASE_URL   = "http://iwmb2.diw.go.th/admin/inw4/fac_has_regis.asp"
OUTPUT_DIR = "output"

# ----- ค่าคงที่สำหรับพารามิเตอร์ -----
COMM_CONST  = "y"
FTYPE_CONST = "%C1"   # 'จ' (legacy Thai 0xC1 -> %C1)
WP_CONST    = "N"

# ----- จำนวนเธรดตอนโหมด all -----
MAX_WORKERS = 8  # ปรับได้ตามเครื่อง/เน็ต

# ----- mapping รหัสจังหวัด → ชื่อจังหวัด (77 จังหวัด) -----
PROVINCE_NAMES: Dict[str, str] = {
    "10": "กรุงเทพมหานคร", "11": "สมุทรปราการ", "12": "นนทบุรี", "13": "ปทุมธานี",
    "14": "พระนครศรีอยุธยา", "15": "อ่างทอง", "16": "ลพบุรี", "17": "สิงห์บุรี",
    "18": "ชัยนาท", "19": "สระบุรี", "20": "ชลบุรี", "21": "ระยอง", "22": "จันทบุรี",
    "23": "ตราด", "24": "ฉะเชิงเทรา", "25": "ปราจีนบุรี", "26": "นครนายก", "27": "สระแก้ว",
    "30": "นครราชสีมา", "31": "บุรีรัมย์", "32": "สุรินทร์", "33": "ศรีสะเกษ",
    "34": "อุบลราชธานี", "35": "ยโสธร", "36": "ชัยภูมิ", "37": "อำนาจเจริญ", "38": "บึงกาฬ",
    "39": "หนองบัวลำภู", "40": "ขอนแก่น", "41": "อุดรธานี", "42": "เลย", "43": "หนองคาย",
    "44": "มหาสารคาม", "45": "ร้อยเอ็ด", "46": "กาฬสินธุ์", "47": "สกลนคร", "48": "นครพนม",
    "49": "มุกดาหาร", "50": "เชียงใหม่", "51": "ลำพูน", "52": "ลำปาง", "53": "อุตรดิตถ์",
    "54": "แพร่", "55": "น่าน", "56": "พะเยา", "57": "เชียงราย", "58": "แม่ฮ่องสอน",
    "60": "นครสวรรค์", "61": "อุทัยธานี", "62": "กำแพงเพชร", "63": "ตาก", "64": "สุโขทัย",
    "65": "พิษณุโลก", "66": "พิจิตร", "67": "เพชรบูรณ์", "70": "ราชบุรี", "71": "กาญจนบุรี",
    "72": "สุพรรณบุรี", "73": "นครปฐม", "74": "สมุทรสาคร", "75": "สมุทรสงคราม",
    "76": "เพชรบุรี", "77": "ประจวบคีรีขันธ์", "80": "นครศรีธรรมราช", "81": "กระบี่",
    "82": "พังงา", "83": "ภูเก็ต", "84": "สุราษฎร์ธานี", "85": "ระนอง", "86": "ชุมพร",
    "90": "สงขลา", "91": "สตูล", "92": "ตรัง", "93": "พัทลุง", "94": "ปัตตานี",
    "95": "ยะลา", "96": "นราธิวาส",
}
PROVINCE_CODES = list(PROVINCE_NAMES.keys())

# ----- คอลัมน์ตามภาพ -----
DESIRED_HEADERS = [
    "ลำดับ", "เลขทะเบียน", "ชื่อโรงงาน", "ที่อยู่", "อำเภอ",
    "จังหวัด", "ไปรษณีย์", "โทรศัพท์", "ประเภท", "แรงม้า"
]

def _canon(h: str) -> str:
    if not h:
        return ""
    h = re.sub(r"\s+", "", h)
    h = h.replace("์", "")
    return h

_HEADER_ALIAS = {
    _canon("ลำดับ"): "ลำดับ",
    _canon("เลขทะเบียน"): "เลขทะเบียน",
    _canon("ชื่อโรงงาน"): "ชื่อโรงงาน",
    _canon("ที่อยู่"): "ที่อยู่",
    _canon("อำเภอ"): "อำเภอ",
    _canon("อำเภ"): "อำเภอ",
    _canon("จังหวัด"): "จังหวัด",
    _canon("ไปรษณีย์"): "ไปรษณีย์",
    _canon("รหัสไปรษณีย์"): "ไปรษณีย์",
    _canon("โทรศัพท์"): "โทรศัพท์",
    _canon("เบอร์โทรศัพท์"): "โทรศัพท์",
    _canon("ประเภท"): "ประเภท",
    _canon("ประเภท(กม.โรงงาน)"): "ประเภท",
    _canon("แรงม้า"): "แรงม้า",
    _canon("กำลังแรงม้า"): "แรงม้า",
}

# ---------- Illegal char sanitizer for Excel ----------
_ILLEGAL_XLSX = re.compile(r'[\x00-\x08\x0B-\x0C\x0E-\x1F]')

def _clean_excel_value(x):
    """แปลงเป็น str และล้างอักขระต้องห้ามของ Excel/openpyxl"""
    if x is None:
        return ""
    s = str(x)
    return _ILLEGAL_XLSX.sub("", s)

def _has_illegal(s: str) -> bool:
    return bool(_ILLEGAL_XLSX.search(s))

# ---------- Utils ----------
def build_session(timeout: int = 20) -> requests.Session:
    sess = requests.Session()
    retries = Retry(total=3, backoff_factor=0.5,
                    status_forcelist=(429, 500, 502, 503, 504))
    adapter = HTTPAdapter(max_retries=retries, pool_maxsize=32)
    sess.mount("http://", adapter)
    sess.headers.update({
        "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                       "AppleWebKit/537.36 (KHTML, like Gecko) "
                       "Chrome/120.0.0.0 Safari/537.36"),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "th,en-US;q=0.9,en;q=0.8",
        "Connection": "keep-alive",
        "Referer": BASE_URL,
    })
    original = sess.request
    def _request(method, url, **kwargs):
        if "timeout" not in kwargs:
            kwargs["timeout"] = timeout
        return original(method, url, **kwargs)
    sess.request = _request  # type: ignore
    return sess

def _decode_thai_html(resp: requests.Response) -> str:
    raw = resp.content
    m = re.search(rb'<meta[^>]+charset=["\']?([\w\-]+)', raw, flags=re.I)
    if m:
        enc = m.group(1).decode("ascii", "ignore").lower()
        try:
            return raw.decode(enc, errors="replace")
        except Exception:
            pass
    dammit = UnicodeDammit(raw, is_html=True)
    if dammit and dammit.unicode_markup:
        return dammit.unicode_markup
    for enc in ["windows-874", "tis-620", "iso-8859-11", "utf-8"]:
        try:
            return raw.decode(enc, errors="replace")
        except Exception:
            continue
    return raw.decode("utf-8", errors="replace")

def fetch_page(prov: int, session: Optional[requests.Session] = None) -> str:
    params = {"comm": COMM_CONST, "ftype": FTYPE_CONST, "wp": WP_CONST, "prov": str(prov)}
    sess = session or build_session()
    query = urlencode(params, doseq=True, safe="%")  # กัน % → %25
    url = f"{BASE_URL}?{query}"
    print(f"[INFO] Requesting URL → {url}")
    r = sess.get(url)
    r.raise_for_status()
    return _decode_thai_html(r)

# ---------- Parsing ----------
def parse_factory_data(html_data: str) -> Tuple[List[str], List[Dict]]:
    soup = BeautifulSoup(html_data, "html.parser")
    table = soup.find("table", border="1")
    if not table:
        print("No data table found.")
        return [], []
    rows = table.find_all("tr")
    if not rows:
        return [], []
    headers = [th.get_text(strip=True) for th in rows[0].find_all("th")]
    data: List[Dict] = []
    for tr in rows[1:]:
        tds = tr.find_all("td")
        if len(tds) == len(headers):
            entry = {headers[i]: tds[i].get_text(strip=True) for i in range(len(headers))}
            data.append(entry)
    return headers, data

def standardize_and_reorder(data: List[Dict]) -> Tuple[List[str], List[Dict]]:
    if not data:
        return DESIRED_HEADERS, data
    mapped = []
    for row in data:
        new = {}
        for k, v in row.items():
            std = _HEADER_ALIAS.get(_canon(k), k.strip())
            new[std] = v
        mapped.append(new)
    present = set().union(*(r.keys() for r in mapped)) if mapped else set()
    extras = [k for k in sorted(present) if k not in DESIRED_HEADERS]
    final_headers = DESIRED_HEADERS + extras
    normalized = [{h: r.get(h, "") for h in final_headers} for r in mapped]
    return final_headers, normalized

# ---------- Writers ----------
def save_xlsx_with_headers(headers: List[str], rows: List[Dict], path: str, log_illegal: bool = False) -> None:
    if Workbook is None:
        raise RuntimeError("openpyxl not installed. Install with: pip install openpyxl")

    # sanitize headers
    headers = [_clean_excel_value(h) or f"col_{i+1}" for i, h in enumerate(headers)]

    wb = Workbook()
    ws = wb.active
    ws.title = "DIW Factories"

    # header row
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True)

    # data rows (sanitize & optional warn)
    for i, r in enumerate(rows, start=1):
        row_values = [str(r.get(h, "") or "") for h in headers]
        if log_illegal:
            joined = "|".join(row_values)
            if _has_illegal(joined):
                print(f"[WARN] illegal char in row #{i}: {repr(joined)}")
        ws.append([_clean_excel_value(v) for v in row_values])

    # Freeze header
    ws.freeze_panes = "A2"

    # Auto width (sanitize while measuring)
    for idx, h in enumerate(headers, start=1):
        max_len = len(h)
        for rr in range(2, ws.max_row + 1):
            v = ws.cell(row=rr, column=idx).value
            if v is not None:
                s = _clean_excel_value(v)
                if s != v:
                    ws.cell(row=rr, column=idx).value = s
                max_len = max(max_len, len(s))
        ws.column_dimensions[get_column_letter(idx)].width = min(max_len + 2, 60)

    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb.save(path)

def save_json(rows: List[Dict], path: str) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False, indent=2)

def safe_name(name: str) -> str:
    name = name.strip()
    name = re.sub(r"[\\/:*?\"<>|]", "_", name)
    name = re.sub(r"\s+", "_", name)
    return name

# ---------- per-province ----------
def run_single(prov_code: str, override: bool = False, log_illegal: bool = False) -> bool:
    try:
        prov_name = PROVINCE_NAMES.get(prov_code, prov_code)
        base = safe_name(prov_name)
        xlsx_path = os.path.join(OUTPUT_DIR, f"{base}.xlsx")
        json_path = os.path.join(OUTPUT_DIR, f"{base}.json")

        # ถ้าไม่ override: ถ้าทั้งสองไฟล์มีอยู่แล้ว → ข้าม
        exists_xlsx = os.path.exists(xlsx_path)
        exists_json = os.path.exists(json_path)
        if not override and exists_xlsx and exists_json:
            print(f"[SKIP] {prov_code} ({prov_name}) already exists: {xlsx_path}, {json_path}")
            return True

        # ดึงหน้า + แปลงข้อมูล
        html = fetch_page(int(prov_code))
        _, raw = parse_factory_data(html)
        headers, data = standardize_and_reorder(raw)

        # เขียนไฟล์ตามเงื่อนไข override
        if override or not exists_xlsx:
            save_xlsx_with_headers(headers, data, xlsx_path, log_illegal=log_illegal)
        else:
            print(f"[KEEP] existing XLSX: {xlsx_path}")

        if override or not exists_json:
            save_json(data, json_path)
        else:
            print(f"[KEEP] existing JSON: {json_path}")

        print(f"[OK] Saved -> {xlsx_path} , {json_path}")
        return True
    except Exception as e:
        print(f"[FAIL] prov={prov_code} ({PROVINCE_NAMES.get(prov_code, 'ไม่ทราบชื่อ')}): {e}", file=sys.stderr)
        return False

# ---------- main ----------
def main():
    ap = argparse.ArgumentParser(description="DIW scraper → output/{จังหวัด}.xlsx & .json")
    ap.add_argument("--prov", required=True, help='รหัสจังหวัด เช่น "22" หรือ "all" เพื่อทำทุกจังหวัด')
    ap.add_argument("--override", action="store_true",
                    help="overwrite output files if they already exist")
    ap.add_argument("--log-illegal", action="store_true",
                    help="log rows that contain illegal Excel characters")

    # Expose constants as CLI params so users can override defaults
    ap.add_argument("--base-url", default=BASE_URL,
                    help=f"base URL for DIW (default: {BASE_URL})")
    ap.add_argument("--output-dir", default=OUTPUT_DIR,
                    help=f"directory to write outputs (default: {OUTPUT_DIR})")
    ap.add_argument("--comm", default=COMM_CONST,
                    help=f"comm parameter to request (default: {COMM_CONST})")
    ap.add_argument("--ftype", default=FTYPE_CONST,
                    help=f"ftype parameter to request (default: {FTYPE_CONST})")
    ap.add_argument("--wp", default=WP_CONST,
                    help=f"wp parameter to request (default: {WP_CONST})")
    ap.add_argument("--max-workers", type=int, default=MAX_WORKERS,
                    help=f"maximum concurrent workers when --prov all (default: {MAX_WORKERS})")

    args = ap.parse_args()

    # allow CLI to override module-level constants
    global BASE_URL, OUTPUT_DIR, COMM_CONST, FTYPE_CONST, WP_CONST, MAX_WORKERS
    BASE_URL = args.base_url
    OUTPUT_DIR = args.output_dir
    COMM_CONST = args.comm
    FTYPE_CONST = args.ftype
    WP_CONST = args.wp
    MAX_WORKERS = int(args.max_workers)

    # โหมดจังหวัดเดียว
    if args.prov.lower() != "all":
        ok = run_single(args.prov, override=args.override, log_illegal=args.log_illegal)
        sys.exit(0 if ok else 1)

    # โหมดหลายจังหวัด (multi-thread) + สรุปจังหวัดที่ล้ม
    print(f"[BATCH] Processing {len(PROVINCE_CODES)} provinces concurrently (max_workers={MAX_WORKERS})"
          f"{' with override' if args.override else ''}"
          f"{' and log-illegal' if args.log_illegal else ''}")

    success_codes: List[str] = []
    fail_codes: List[str] = []

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        futures = {ex.submit(run_single, code, args.override, args.log_illegal): code for code in PROVINCE_CODES}

        if tqdm is not None:
            with tqdm(total=len(futures), desc="Downloading", unit="prov") as bar:
                for fut in as_completed(futures):
                    code = futures[fut]
                    ok = fut.result()
                    (success_codes if ok else fail_codes).append(code)
                    bar.update(1)
        else:
            idx = 0
            for fut in as_completed(futures):
                idx += 1
                code = futures[fut]
                print(f"[{idx}/{len(futures)}] finished {code}")
                ok = fut.result()
                (success_codes if ok else fail_codes).append(code)

    # ----- สรุปผล -----
    print(f"[DONE] success={len(success_codes)}, failed={len(fail_codes)}")
    if fail_codes:
        failed_with_names = [f"{c} ({PROVINCE_NAMES.get(c, 'ไม่ทราบชื่อ')})" for c in fail_codes]
        print("[FAILED PROVINCES]")
        print(", ".join(failed_with_names))

        os.makedirs(OUTPUT_DIR, exist_ok=True)
        with open(os.path.join(OUTPUT_DIR, "failed_provinces.txt"), "w", encoding="utf-8") as f:
            f.write("\n".join(failed_with_names))
        with open(os.path.join(OUTPUT_DIR, "failed_provinces.json"), "w", encoding="utf-8") as f:
            json.dump({"failed": fail_codes, "failed_with_names": failed_with_names},
                      f, ensure_ascii=False, indent=2)

    sys.exit(0 if not fail_codes else 1)


if __name__ == "__main__":
    main()
