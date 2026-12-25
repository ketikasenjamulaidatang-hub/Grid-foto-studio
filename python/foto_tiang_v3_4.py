"""
Foto Tiang Studio v3.4 — Template Berumus Aman, Pas Sel & Mode 1 Foto / Kode Header
Upgraded dari Foto Tiang v2.0.0 (Mitra Starlite) via GridFoto Studio.

Fitur utama:
1. PERLINDUNGAN RUMUS EXCEL KETAT:
   - Membaca nilai hasil rumus (cached value) dari salinan read-only data_only=True
     khusus untuk pencocokan kode/ID/port.
   - Menyimpan HANYA workbook asli data_only=False sehingga SELURUH rumus (=VLOOKUP, =IF, =A1&B1, dll.)
     di file Excel TIDAK PERNAH terhapus atau berubah.
   - Tidak pernah menulis teks ke sel yang memiliki rumus (=...).
2. MODE 1 FOTO SESUAI KODE HEADER (ODC / ODP / PORT):
   - Cocok untuk template tabel (ID + kolom Port opsional -> 1 kolom Foto) maupun
     template blok/grid (kode header di atas kotak foto kosong/merge).
   - Pencocokan aman-batas: induk ODC tidak salah mengambil child -L1/-L2,
     dan port P1 tidak salah mengambil P10/P11.
3. MULTI-SHEET & PROFIL JSON KUSTOM:
   - Proses banyak sheet dalam 1 file .xlsx sekaligus (tanpa perlu memisah sheet).
   - Ubah pemetaan kolom/port/baris awal langsung lewat GUI tanpa edit kode.
   - Mendukung HEIC/HEIF (opsional pillow-heif), EXIF auto-rotate, dan audit CSV opsional.

Catatan: Mendukung deteksi otomatis multi-sheet, mode 1 foto sesuai kode header (Port/ODC/ODP), dan perlindungan rumus Excel
Instalasi dependensi: pip install openpyxl pillow pillow-heif
"""

import csv
import io
import json
import math
import re
import tempfile
import threading
import tkinter as tk
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image, ImageOps

try:
    from pillow_heif import register_heif_opener
    register_heif_opener()
except Exception:
    pass


# ============================================================
# KONFIGURASI PROFIL ASET (Dapat diubah dari JSON atau GUI)
# ============================================================

SUPPORTED_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif", ".jfif", ".bmp"}
DEFAULT_PAD_PX = 2

ASSET_PROFILES = {
    "TIANG 6m": {
        "default_sheet": "PHOTO TIANG 6m",
        "keywords": {
            "aksesoris": ["aksesoris", "acc", "asesoris"],
            "label": ["label", "label tiang", "label_tiang", "label-tiang"],
            "pondasi": ["pondasi", "fondasi"],
            "full": ["full", "keseluruhan", "full_keseluruhan", "full-keseluruhan"],
        },
        "default_cols": {
            "aksesoris": "B",
            "label": "C",
            "pondasi": "D",
            "full": "E",
        },
    },
    "TIANG 7m": {
        "default_sheet": "FOTO TIANG 7m",
        "keywords": {
            "aksesoris": ["aksesoris", "acc", "asesoris"],
            "label": ["label", "label tiang", "label_tiang", "label-tiang"],
            "pondasi": ["pondasi", "fondasi"],
            "full": ["full", "keseluruhan", "full_keseluruhan", "full-keseluruhan"],
        },
        "default_cols": {
            "aksesoris": "B",
            "label": "C",
            "pondasi": "D",
            "full": "E",
        },
    },
    "TIANG 8m": {
        "default_sheet": "FOTO TIANG 8m",
        "keywords": {
            "aksesoris": ["aksesoris", "acc", "asesoris"],
            "label": ["label", "label tiang", "label_tiang", "label-tiang"],
            "pondasi": ["pondasi", "fondasi"],
            "full": ["full", "keseluruhan", "full_keseluruhan", "full-keseluruhan"],
        },
        "default_cols": {
            "aksesoris": "B",
            "label": "C",
            "pondasi": "D",
            "full": "E",
        },
    },
    "TIANG 9m": {
        "default_sheet": "FOTO TIANG 9m",
        "keywords": {
            "aksesoris": ["aksesoris", "acc", "asesoris"],
            "label": ["label", "label tiang", "label_tiang", "label-tiang"],
            "pondasi": ["pondasi", "fondasi"],
            "full": ["full", "keseluruhan", "full_keseluruhan", "full-keseluruhan"],
        },
        "default_cols": {
            "aksesoris": "B",
            "label": "C",
            "pondasi": "D",
            "full": "E",
        },
    },
    "ODC": {
        "default_sheet": "OPM ODC",
        "keywords": {
            "foto1550": ["1550", "foto 1550", "photo 1550", "input", "port"],
            "input": ["input", "input odc", "odc input", "feeder", "incoming", "in"],
            "port1": ["port 1", "port1", "port_1", "port-1", "p1", "p01", "prt1"],
            "port2": ["port 2", "port2", "port_2", "port-2", "p2", "p02", "prt2"],
            "port3": ["port 3", "port3", "port_3", "port-3", "p3", "p03", "prt3"],
            "port4": ["port 4", "port4", "port_4", "port-4", "p4", "p04", "prt4"],
            "terbuka": ["terbuka", "buka", "open", "door open", "pintu buka", "odc terbuka", "dalam", "inner"],
            "tertutup": ["tertutup", "tutup", "close", "closed", "door close", "pintu tutup", "odc tertutup", "luar", "outer"],
            "label": ["label", "qr", "barcode", "id", "nama"],
            "full": ["full", "luar", "keseluruhan", "site", "lokasi", "tertutup", "tutup", "close", "closed"],
        },
        "default_cols": {
            "foto1550": "E",
        },
    },
    "ODP": {
        "default_sheet": "OPM ODP",
        "keywords": {
            "foto1550": ["1550", "foto 1550", "photo 1550", "input", "port"],
            "input": ["input", "input odp", "odp input", "distribusi", "incoming", "in"],
            "port1": ["port 1", "port1", "port_1", "port-1", "p1", "p01", "prt1"],
            "port2": ["port 2", "port2", "port_2", "port-2", "p2", "p02", "prt2"],
            "port3": ["port 3", "port3", "port_3", "port-3", "p3", "p03", "prt3"],
            "port4": ["port 4", "port4", "port_4", "port-4", "p4", "p04", "prt4"],
            "port5": ["port 5", "port5", "port_5", "port-5", "p5", "p05", "prt5"],
            "port6": ["port 6", "port6", "port_6", "port-6", "p6", "p06", "prt6"],
            "port7": ["port 7", "port7", "port_7", "port-7", "p7", "p07", "prt7"],
            "port8": ["port 8", "port8", "port_8", "port-8", "p8", "p08", "prt8"],
            "terbuka": ["terbuka", "buka", "open", "door open", "pintu buka", "odp terbuka", "dalam", "inner"],
            "tertutup": ["tertutup", "tutup", "close", "closed", "door close", "pintu tutup", "odp tertutup", "luar", "outer"],
            "label": ["label", "qr", "barcode", "id", "nama"],
            "full": ["full", "luar", "keseluruhan", "site", "lokasi", "tertutup", "tutup", "close", "closed"],
        },
        "default_cols": {
            "foto1550": "E",
        },
    },
}

# Preset opsional hasil inspeksi file Excel di GridFoto Studio
DETECTED_SHEET_PRESETS = {}

ID_HEADER_KEYS = {
    "idtiang", "kodetiang", "notiang", "nomortiang",
    "idpole", "poleid", "kodepole",
    "idodc", "kodeodc", "odcid", "namaodc", "noodc",
    "idodp", "kodeodp", "odpid", "namaodp", "noodp",
    "siteid", "idaset", "idasset", "kodeaset", "kodeasset",
    "id", "kode", "code",
}

PORT_HEADER_KEYS = {
    "port", "namaport", "portname", "noport", "nomorport", "kodeport",
    "ketport", "keteranganport", "portodc", "portodp",
    "portsplitter", "splitter", "core", "nocore", "channel", "slot",
}

CHILD_SUFFIX_RE = re.compile(r"^l\d+$", re.IGNORECASE)
NON_ALNUM_RE = re.compile(r"[^A-Za-z0-9]")
SEP_SPLIT_RE = re.compile(r"[\s,;]+")
UNSAFE_TOKEN_RE = re.compile(r"[^A-Za-z0-9_-]")
PREFERRED_CAT_ORDER = [
    "foto1550", "input", "port1", "port2", "port3", "port4", "port5", "port6", "port7", "port8",
    "aksesoris", "terbuka", "tertutup", "label", "pondasi", "full", "foto",
]


# ============================================================
# HELPER PERLINDUNGAN RUMUS, PENCOCOKAN KODE/PORT & SEL EXCEL
# ============================================================

def norm_id(text: str | None) -> str:
    return NON_ALNUM_RE.sub("", text or "").lower()


def is_formula_value(val) -> bool:
    return isinstance(val, str) and val.strip().startswith("=")


def extract_merge_maps_from_xlsx(xlsx_path: Path) -> dict[str, dict[tuple[int, int], tuple[int, int, int, int]]]:
    """Baca daftar merged cells langsung dari XML zip .xlsx dalam hitungan milidetik."""
    result: dict[str, dict[tuple[int, int], tuple[int, int, int, int]]] = {}
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            if "xl/workbook.xml" not in zf.namelist():
                return result
            wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
            rid_to_target: dict[str, str] = {}
            rels_path = "xl/_rels/workbook.xml.rels"
            if rels_path in zf.namelist():
                rels_xml = ET.fromstring(zf.read(rels_path))
                for rel in rels_xml:
                    rid = rel.attrib.get("Id")
                    target = rel.attrib.get("Target", "")
                    if rid and target:
                        clean = target.lstrip("/")
                        if not clean.startswith("xl/"):
                            clean = f"xl/{clean}"
                        rid_to_target[rid] = clean

            ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            for sheet_el in wb_xml.iter(f"{{{ns_main}}}sheet"):
                name = sheet_el.attrib.get("name")
                rid = sheet_el.attrib.get(f"{{{ns_rel}}}id")
                target = rid_to_target.get(rid or "")
                if not name or not target or target not in zf.namelist():
                    continue
                mmap: dict[tuple[int, int], tuple[int, int, int, int]] = {}
                try:
                    ws_bytes = zf.read(target)
                    for _, elem in ET.iterparse(io.BytesIO(ws_bytes), events=("end",)):
                        if elem.tag.endswith("mergeCell"):
                            ref = elem.attrib.get("ref")
                            if ref:
                                min_c, min_r, max_c, max_r = range_boundaries(ref)
                                span = (min_r, min_c, max_r, max_c)
                                # Simpan hanya area merge header/data wajar agar hemat memori
                                if (max_r - min_r + 1) * (max_c - min_c + 1) <= 2000:
                                    for rr in range(min_r, max_r + 1):
                                        for cc in range(min_c, max_c + 1):
                                            mmap[(rr, cc)] = span
                            elem.clear()
                        elif elem.tag.endswith("sheetData"):
                            # Hentikan parsing besar jika mergeCells sudah dilewati atau terlalu awal
                            elem.clear()
                except Exception:
                    pass
                result[name] = mmap
    except Exception:
        pass
    return result


def build_merge_map_from_ws(ws) -> dict[tuple[int, int], tuple[int, int, int, int]]:
    mmap: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for mr in ws.merged_cells.ranges:
        span = (mr.min_row, mr.min_col, mr.max_row, mr.max_col)
        if (mr.max_row - mr.min_row + 1) * (mr.max_col - mr.min_col + 1) <= 5000:
            for rr in range(mr.min_row, mr.max_row + 1):
                for cc in range(mr.min_col, mr.max_col + 1):
                    mmap[(rr, cc)] = span
    return mmap


def stream_value_cache(ws_values_ro, max_rows: int | None = None, max_cols: int | None = None) -> dict[tuple[int, int], str]:
    """Streaming satu kali untuk ws_values read_only=True — 1000x lebih cepat dari .cell(r, c)."""
    cache: dict[tuple[int, int], str] = {}
    if ws_values_ro is None:
        return cache
    kw = {"values_only": True}
    if max_rows is not None:
        kw["max_row"] = max_rows
    if max_cols is not None:
        kw["max_col"] = max_cols
    try:
        for r_idx, row in enumerate(ws_values_ro.iter_rows(**kw), start=1):
            if not row:
                continue
            for c_idx, val in enumerate(row, start=1):
                if val is not None:
                    s = str(val).strip()
                    if s:
                        cache[(r_idx, c_idx)] = s
    except Exception:
        pass
    return cache


class FastSheetCache:
    """Cache in-memory O(1) hasil streaming read_only=True untuk deteksi header cepat."""
    def __init__(self, display: dict[tuple[int, int], str], merge_map: dict[tuple[int, int], tuple[int, int, int, int]], formula_count: int, max_row: int, max_col: int, row_cols: dict[int, list[int]]):
        self.display = display
        self.merge_map = merge_map
        self.formula_count = formula_count
        self.max_row = max_row
        self.max_col = max_col
        self.row_cols = row_cols

    def display_val(self, row: int, col: int) -> str:
        return self.display.get((row, col), "")

    def find_merge(self, row: int, col: int):
        return self.merge_map.get((row, col))

    def resolve_val(self, row: int, col: int) -> str:
        m = self.merge_map.get((row, col))
        if m is not None:
            return self.display.get((m[0], m[1]), "")
        return self.display.get((row, col), "")


def build_fast_sheet_cache(ws_formula_ro, ws_values_ro, merge_map: dict, scan_max_rows: int = 250, scan_max_cols: int = 250) -> FastSheetCache:
    """Baca satu sheet sekali jalan dengan iter_rows(values_only=True) tanpa memuat DOM penuh."""
    val_map = stream_value_cache(ws_values_ro, max_rows=scan_max_rows, max_cols=scan_max_cols)
    display: dict[tuple[int, int], str] = {}
    row_cols: dict[int, list[int]] = {}
    formula_count = 0
    max_r = 0
    max_c = 0
    try:
        for r_idx, row in enumerate(ws_formula_ro.iter_rows(max_row=scan_max_rows, max_col=scan_max_cols, values_only=True), start=1):
            if not row:
                continue
            cols_hit = []
            for c_idx, raw in enumerate(row, start=1):
                if raw is None:
                    continue
                if is_formula_value(raw):
                    formula_count += 1
                    calc = val_map.get((r_idx, c_idx), "")
                    if calc:
                        display[(r_idx, c_idx)] = calc
                        cols_hit.append(c_idx)
                        if r_idx > max_r:
                            max_r = r_idx
                        if c_idx > max_c:
                            max_c = c_idx
                else:
                    s = str(raw).strip()
                    if s:
                        display[(r_idx, c_idx)] = s
                        cols_hit.append(c_idx)
                        if r_idx > max_r:
                            max_r = r_idx
                        if c_idx > max_c:
                            max_c = c_idx
            if cols_hit:
                row_cols[r_idx] = cols_hit
    except Exception:
        pass
    # Pastikan sel merge yang punya cached value tetap masuk
    for (r_idx, c_idx), s in val_map.items():
        if (r_idx, c_idx) not in display and not s.startswith("="):
            display[(r_idx, c_idx)] = s
            row_cols.setdefault(r_idx, []).append(c_idx)
    return FastSheetCache(display, merge_map, formula_count, max_r or 1, max_c or 1, row_cols)


def get_display_value_cached(ws_formula, val_cache: dict, row: int, col: int) -> str:
    """Ambil nilai hasil rumus dari val_cache O(1) tanpa re-parse XML read_only."""
    raw = ws_formula.cell(row, col).value
    if is_formula_value(raw):
        calc = val_cache.get((row, col))
        if calc:
            return calc
        return ""
    if raw is None:
        return ""
    s = str(raw).strip()
    return "" if s.startswith("=") else s


def resolve_merged_cached(ws_formula, val_cache: dict, merge_map: dict, row: int, col: int) -> str:
    m = merge_map.get((row, col))
    if m is not None:
        return get_display_value_cached(ws_formula, val_cache, m[0], m[1])
    return get_display_value_cached(ws_formula, val_cache, row, col)


def count_formula_cells(ws) -> int:
    total = 0
    for row in ws.iter_rows(values_only=True):
        for val in row:
            if is_formula_value(val):
                total += 1
    return total


def parse_manual_ids(raw: str) -> list[str]:
    result, seen = [], set()
    for part in SEP_SPLIT_RE.split((raw or "").strip()):
        val = part.strip()
        if val and val not in seen:
            seen.add(val)
            result.append(val)
    return result


def sanitize_token(raw: str) -> str:
    return UNSAFE_TOKEN_RE.sub("_", raw or "img")


def is_id_column_header(raw_value: str) -> bool:
    n = norm_id(raw_value)
    if not n:
        return False
    return (
        n in ID_HEADER_KEYS
        or n.startswith("idtiang")
        or n.startswith("idodc")
        or n.startswith("idodp")
        or n.startswith("kodeodc")
        or n.startswith("kodeodp")
        or n.startswith("kodetiang")
        or n.startswith("idpole")
        or n.startswith("kodeaset")
        or n.startswith("idaset")
    )


def is_port_column_header(raw_value: str) -> bool:
    n = norm_id(raw_value)
    if not n:
        return False
    return n in PORT_HEADER_KEYS or n.startswith(("namaport", "noport", "portodc", "portodp", "kodeport"))


def is_testcom_sheet_name(sheet_name: str) -> bool:
    raw = (sheet_name or "").lower()
    n = norm_id(sheet_name)
    if not n:
        return False
    return (
        "testcom" in n
        or "testcomm" in n
        or bool(re.search(r"\btest\s*[-_]?\s*com", raw))
        or bool(re.search(r"\btcom\b", raw))
    )


def get_opm_sheet_asset_type(sheet_name: str) -> str | None:
    if is_testcom_sheet_name(sheet_name):
        return None
    raw = (sheet_name or "").lower()
    n = norm_id(sheet_name)
    if not n:
        return None
    if "opmodc" in n or re.search(r"\bopm\b.*\bodc\b", raw):
        return "ODC"
    if "opmodp" in n or re.search(r"\bopm\b.*\bodp\b", raw):
        return "ODP"
    return None


def is_opm_asset_sheet_name(sheet_name: str) -> bool:
    return get_opm_sheet_asset_type(sheet_name) is not None


def is_foto_1550_header(raw_value: str) -> bool:
    raw = (raw_value or "").lower()
    n = norm_id(raw_value)
    if not n or "1550" not in n:
        return False
    if any(k in n for k in ("dbm", "redaman", "loss", "power", "nilai", "hasil", "ukur", "opmtest", "test")) or re.search(r"\bdb\b", raw):
        return False
    return (
        n in {"foto1550", "photo1550", "foto1550nm", "photo1550nm"}
        or "foto1550" in n
        or "photo1550" in n
        or any(k in n for k in ("foto", "photo", "gambar", "img", "eviden", "dokumentasi"))
    )


def is_asset_id_label_cell(raw_value: str) -> bool:
    return norm_id(raw_value) in {"odpid", "idodp", "kodeodp", "namaodp", "odcid", "idodc", "kodeodc", "namaodc"}


def is_generic_photo_header(raw_value: str) -> bool:
    if is_foto_1550_header(raw_value):
        return True
    n = norm_id(raw_value)
    return n in {"foto", "photo", "gambar", "image", "dokumentasi"} or n.startswith(("fotoodc", "fotoodp", "fotoport", "photoodc", "photoodp", "photoport"))


def strip_id_label_prefix(raw_value: str) -> str:
    v = (raw_value or "").strip()
    if not v:
        return ""
    v = re.sub(
        r"^(?:(?:id|kode|nama|no\.?)\s*(?:odc|odp|aset|asset)?|(?:odc|odp)\s*(?:id|kode|nama|no\.?))\s*[:=\-–—]\s*",
        "",
        v,
        flags=re.IGNORECASE,
    )
    m = re.match(r"^(?:id|kode|nama)\s+(.+)$", v, flags=re.IGNORECASE)
    if m and re.search(r"\d", m.group(1)):
        v = m.group(1)
    return v.strip()


def is_valid_header_asset_id(raw_value: str) -> bool:
    v = strip_id_label_prefix(raw_value)
    if not v or len(v) < 3 or len(v) > 64 or v.startswith("="):
        return False
    lower = v.lower()
    if not norm_id(v):
        return False
    if (
        is_id_column_header(raw_value)
        or is_port_column_header(raw_value)
        or is_foto_1550_header(raw_value)
        or is_generic_photo_header(raw_value)
        or is_testcom_sheet_name(raw_value)
    ):
        return False
    if any(k in lower for k in ("opm odc", "opm odp", "total port", "dokumentasi", "lampiran", "redaman", "dbm", "keterangan", "nama port", "rekap")):
        return False
    if re.match(r"^(?:1310|1490|1550)\s*(?:nm)?$", v, re.IGNORECASE):
        return False
    if re.match(r"^(?:input|incoming|in|feeder|distribusi)$", v, re.IGNORECASE):
        return False
    if re.match(r"^(?:port|prt|p)\s*[-_:#.]?\s*\d{1,3}$", v, re.IGNORECASE):
        return False
    if re.match(r"^\d+(?:[.,]\d+)?$", v):
        return False
    has_digit = bool(re.search(r"\d", v))
    has_prefix = bool(re.search(r"(?:^|[^a-z0-9])(?:odc|odp|otb|hh|wi)(?:$|[^a-z0-9])", v, re.IGNORECASE))
    return has_digit and (has_prefix or any(sep in v for sep in ("-", "_", ".", "/")))


def find_header_asset_id_above_column(cache: FastSheetCache, header_row: int, photo_col: int, block_start_col: int, block_end_col: int):
    min_r = max(1, header_row - 10)

    # Pass 0: Explicit "ODP ID" / "ODC ID" label cell (e.g. A7="ODP ID", B7="W1_BLA_CJ.KNM_001_L1")
    for r in range(header_row - 1, min_r - 1, -1):
        for c in range(block_start_col, block_end_col + 1):
            label = cache.resolve_val(r, c)
            if not label or not is_asset_id_label_cell(label):
                continue
            for vc in range(c + 1, block_end_col + 1):
                raw_val = cache.resolve_val(r, vc)
                if not raw_val or raw_val in (":", "="):
                    continue
                cleaned = strip_id_label_prefix(re.sub(r"^[:=\s]+", "", raw_val).strip())
                if cleaned and is_valid_header_asset_id(cleaned):
                    m = cache.find_merge(r, vc)
                    src_r = m[0] if m else r
                    src_c = m[1] if m else vc
                    return cleaned, f"{get_column_letter(src_c)}{src_r}"

    for r in range(header_row - 1, min_r - 1, -1):
        raw = cache.resolve_val(r, photo_col)
        if raw and is_valid_header_asset_id(raw):
            m = cache.find_merge(r, photo_col)
            src_r = m[0] if m else r
            src_c = m[1] if m else photo_col
            return strip_id_label_prefix(raw), f"{get_column_letter(src_c)}{src_r}"

    for r in range(header_row - 1, min_r - 1, -1):
        for c in range(block_end_col, block_start_col - 1, -1):
            if c == photo_col:
                continue
            raw = cache.resolve_val(r, c)
            if raw and is_valid_header_asset_id(raw):
                m = cache.find_merge(r, c)
                src_r = m[0] if m else r
                src_c = m[1] if m else c
                return strip_id_label_prefix(raw), f"{get_column_letter(src_c)}{src_r}"

    return None, None


def detect_opm_header_groups(cache: FastSheetCache) -> list[dict]:
    """Deteksi super cepat blok header OPM ODC/ODP dari FastSheetCache (O(1) lookup)."""
    max_col = min(cache.max_col, 250)
    sections = []
    # Scan hanya baris yang benar-benar memiliki isi
    for r in sorted(cache.row_cols.keys()):
        if r > 250:
            break
        foto_cols, port_cols, id_cols = [], [], []
        cols_in_row = sorted(set(cache.row_cols[r]))
        # Sertakan juga sel merged dari baris sebelumnya yang mungkin melintasi baris r
        prev_cols = cache.row_cols.get(r - 1, [])
        if prev_cols:
            cols_to_check = sorted(set(cols_in_row) | set(prev_cols))
        else:
            cols_to_check = cols_in_row
        for c in cols_to_check:
            if c > max_col:
                continue
            cur = cache.resolve_val(r, c)
            if not cur:
                continue
            prev = cache.resolve_val(r - 1, c) if r > 1 else ""
            combined = f"{prev} {cur}" if (prev and prev != cur) else cur
            if is_foto_1550_header(cur) or (prev and prev != cur and is_foto_1550_header(combined)):
                foto_cols.append(c)
            elif is_port_column_header(cur):
                port_cols.append(c)
            elif is_id_column_header(cur) and not is_asset_id_label_cell(cur) and norm_id(cur) != "no":
                id_cols.append(c)
        if foto_cols:
            sections.append({"hdr_row": r, "foto_cols": foto_cols, "port_cols": port_cols, "id_cols": id_cols})

    if not sections:
        return []

    groups = []
    for s_idx, sec in enumerate(sections):
        hdr_r = sec["hdr_row"]
        next_hdr_r = sections[s_idx + 1]["hdr_row"] if s_idx + 1 < len(sections) else None
        sec_start = hdr_r + 1
        sec_end = max(sec_start, next_hdr_r - 4) if next_hdr_r else None
        port_set = set(sec["port_cols"])
        id_set = set(sec["id_cols"])
        for adj_r in (hdr_r - 1, hdr_r + 1):
            for c in sorted(set(cache.row_cols.get(adj_r, []))):
                if c > max_col:
                    continue
                txt = cache.resolve_val(adj_r, c)
                if not txt:
                    continue
                if is_port_column_header(txt):
                    port_set.add(c)
                elif is_id_column_header(txt) and not is_asset_id_label_cell(txt) and norm_id(txt) != "no":
                    id_set.add(c)
        sorted_ports = sorted(port_set)
        sorted_ids = sorted(id_set)

        for idx, foto_col in enumerate(sec["foto_cols"]):
            prev_foto = sec["foto_cols"][idx - 1] if idx > 0 else 0
            local_ports = [c for c in sorted_ports if prev_foto < c < foto_col]
            local_port = local_ports[-1] if local_ports else (sorted_ports[0] if sorted_ports else None)
            local_ids = [c for c in sorted_ids if prev_foto < c < foto_col]
            local_id = local_ids[-1] if local_ids else None
            block_start = local_ports[0] if local_ports else (local_ids[0] if local_ids else prev_foto + 1)
            asset_id, asset_ref = find_header_asset_id_above_column(cache, hdr_r, foto_col, block_start, foto_col)
            groups.append({
                "id_col": get_column_letter(local_id or local_port or 1),
                "port_col": get_column_letter(local_port) if local_port else None,
                "header_asset_id": asset_id,
                "header_asset_id_ref": asset_ref,
                "start_row": sec_start,
                "end_row": sec_end,
                "columns": {"foto1550": get_column_letter(foto_col)},
            })
    return groups


def looks_like_asset_or_port_code(raw_value: str) -> bool:
    v = (raw_value or "").strip()
    if not v or len(v) < 2 or len(v) > 64 or v.startswith("="):
        return False
    lower = v.lower()
    if any(skip in lower for skip in ("dokumentasi foto", "lampiran foto", "rekap")):
        return False
    if lower in {"no", "no.", "id", "kode", "nama", "keterangan", "catatan", "status", "tanggal"}:
        return False
    has_digit = bool(re.search(r"\d", v))
    has_prefix = bool(re.search(r"\b(odc|odp|port|otb|hh|tiang|pole|splitter|core)\b", v, re.IGNORECASE))
    return has_digit and (has_prefix or any(sep in v for sep in ("-", "_", ".", "/")) or bool(re.match(r"^[a-z]{1,4}\d+$", v, re.IGNORECASE)))


def is_input_token(raw_value: str) -> bool:
    v = (raw_value or "").strip().lower()
    if not v:
        return False
    return bool(re.search(r"(?:^|[^a-z0-9])(?:input|incoming|feeder|distribusi|in)(?:$|[^a-z0-9])", v))


def matches_input_suffix(stem: str) -> bool:
    clean = (stem or "").strip().lower()
    if not clean:
        return False
    return bool(re.search(r"(?:^|[\s_\-.])(?:input|incoming|in)(?:[\s_\-.]*(?:odc|odp))?$", clean))


def extract_port_number(raw_value: str) -> str | None:
    v = (raw_value or "").strip().lower()
    if not v:
        return None
    m = re.search(r"(?:^|[^a-z0-9])(?:port|prt|p)\s*[-_:#.]?\s*0*(\d{1,3})(?:$|[^a-z0-9])", v)
    if m:
        return m.group(1)
    m2 = re.match(r"^0*(\d{1,3})$", v)
    return m2.group(1) if m2 else None


def matches_port_token(raw_text: str, port_num: str) -> bool:
    if not raw_text or not port_num:
        return False
    esc = re.escape(port_num)
    if re.search(rf"(?:^|[^a-z0-9])(?:port|prt|p)\s*[-_:#.]?\s*0*{esc}(?:$|[^a-z0-9])", raw_text, re.IGNORECASE):
        return True
    return bool(re.search(rf"(?:^|[-_\s/])0*{esc}(?:$|[-_\s/.])", raw_text, re.IGNORECASE))


def matches_port_suffix(stem: str, port_num: str) -> bool:
    clean = (stem or "").strip().lower()
    if not clean or not port_num:
        return False
    esc = re.escape(port_num)
    return bool(re.search(rf"(?:^|[\s_\-.])(?:port|prt|p)?\s*[-_:#.]?\s*0*{esc}$", clean, re.IGNORECASE))


def category_for_header(raw_value: str, custom_keywords: dict | None = None) -> str | None:
    value = (raw_value or "").strip().lower()
    if not value:
        return None
    if is_foto_1550_header(raw_value):
        return "foto1550"
    if is_port_column_header(raw_value):
        return None
    tokens = [t for t in re.split(r"[^a-z0-9]+", value) if t]
    m_port = re.search(r"(?:^|[^a-z0-9])(?:port|prt|p)\s*[-_:#.]?\s*0*([1-8])(?:$|[^a-z0-9])", value)
    if m_port:
        return f"port{m_port.group(1)}"
    if "input" in tokens or "in" in tokens or "incoming" in tokens or "input" in value:
        return "input"
    if any(k in value for k in ("terbuka", "pintu buka", "door open", "buka", "open")):
        return "terbuka"
    if any(k in value for k in ("tertutup", "pintu tutup", "door close", "tutup", "closed", "close")):
        return "tertutup"
    if any(k in value for k in ("aksesoris", "asesoris", "accessories", "splitter", "panel", "dalam")) or "acc" in tokens:
        return "aksesoris"
    if any(k in value for k in ("pondasi", "fondasi", "foundation", "pedestal", "klem", "mounting")):
        return "pondasi"
    if any(k in value for k in ("full", "keseluruhan", "overall", "luar", "lokasi")):
        return "full"
    if any(k in value for k in ("label", "qr", "barcode")):
        return "label"
    if custom_keywords:
        for cat, kws in custom_keywords.items():
            if cat in PREFERRED_CAT_ORDER:
                continue
            if cat.lower() in value or any(k.lower() in value for k in kws if k):
                return cat
    return None


def score_sheet_name_for_profile(sheet_name: str, profile_key: str) -> int:
    if is_testcom_sheet_name(sheet_name):
        return 0
    s_norm, p_norm = norm_id(sheet_name), norm_id(profile_key)
    if not s_norm or not p_norm:
        return 0
    opm_type = get_opm_sheet_asset_type(sheet_name)
    if opm_type and norm_id(opm_type) == p_norm:
        return 130 if s_norm in (f"opm{p_norm}", f"fotoopm{p_norm}", f"photoopm{p_norm}") else 125
    if s_norm in (f"opm{p_norm}", f"fotoopm{p_norm}", f"photoopm{p_norm}"):
        return 120
    if s_norm in (f"foto{p_norm}", f"photo{p_norm}"):
        return 100
    if s_norm == p_norm:
        return 90
    if p_norm in s_norm:
        return 75
    m = re.search(r"(\d+)m", p_norm)
    if m and re.search(rf"(?:^|[^0-9]){m.group(1)}m(?:$|[^a-z0-9])", sheet_name.lower()):
        return 65
    return 0


def detect_best_profile(sheet_name: str, profiles: dict) -> str:
    best_key, best_score = next(iter(profiles.keys())), -1
    for key, cfg in profiles.items():
        score = max(
            score_sheet_name_for_profile(sheet_name, key),
            110 if (not is_testcom_sheet_name(sheet_name) and norm_id(sheet_name) == norm_id(cfg.get("default_sheet", ""))) else 0,
        )
        if score > best_score:
            best_score, best_key = score, key
    return best_key


def ordered_category_map(raw: dict[str, str]) -> dict[str, str]:
    ordered = {cat: raw[cat] for cat in PREFERRED_CAT_ORDER if cat in raw}
    for cat, col in raw.items():
        ordered.setdefault(cat, col)
    return ordered


def detect_header_row_index(cache: FastSheetCache, custom_keywords: dict | None = None) -> int:
    last_header_row = 0
    upper = min(cache.max_row, 20)
    max_col = min(cache.max_col, 40)
    for r in range(1, upper + 1):
        hit = False
        for c in cache.row_cols.get(r, []):
            if c > max_col:
                continue
            s = cache.display_val(r, c)
            if s and (is_id_column_header(s) or is_port_column_header(s) or is_generic_photo_header(s) or category_for_header(s, custom_keywords)):
                hit = True
        if hit:
            last_header_row = r
    return last_header_row


def detect_column_groups(cache: FastSheetCache, start_row: int, fallback_cols: dict[str, str], custom_keywords: dict | None = None) -> list[dict]:
    max_row = cache.max_row
    max_col = min(cache.max_col, 40)
    search_rows = sorted(set(list(range(1, 11)) + list(range(max(1, start_row - 4), max(1, start_row)))))

    def collect_headers(rows: list[int]):
        out = []
        for r in rows:
            if r > max_row:
                continue
            for c in sorted(set(cache.row_cols.get(r, []))):
                if c > max_col:
                    continue
                val = cache.display_val(r, c)
                if val:
                    out.append((r, c, val.lower()))
        return out

    headers = collect_headers(search_rows)
    id_cols = sorted({c for (_, c, val) in headers if is_id_column_header(val)})
    if not id_cols:
        headers = collect_headers(list(range(1, min(max_row, max(15, start_row)) + 1)))
        id_cols = sorted({c for (_, c, val) in headers if is_id_column_header(val)})

    if not id_cols:
        cols = {}
        for (_, c, val) in headers:
            cat = category_for_header(val, custom_keywords)
            if cat and cat not in cols:
                cols[cat] = get_column_letter(c)
            elif is_generic_photo_header(val) and "foto" not in cols:
                cols["foto"] = get_column_letter(c)
        return [{"id_col": "A", "port_col": None, "columns": ordered_category_map(cols or dict(fallback_cols))}]

    groups = []
    for idx, id_col in enumerate(id_cols):
        end_col = id_cols[idx + 1] if idx + 1 < len(id_cols) else (max_col + 1)
        port_col = None
        best_by_cat: dict[str, tuple[int, int]] = {}
        foto1550_col = None
        generic_photo = None
        for (r, c, val) in headers:
            if c <= id_col or c >= end_col:
                continue
            if is_port_column_header(val) and port_col is None:
                port_col = get_column_letter(c)
                continue
            if is_foto_1550_header(val):
                if foto1550_col is None or r > foto1550_col[0]:
                    foto1550_col = (r, c)
                continue
            if is_generic_photo_header(val):
                if generic_photo is None or r > generic_photo[0]:
                    generic_photo = (r, c)
            cat = category_for_header(val, custom_keywords)
            if not cat:
                continue
            cur = best_by_cat.get(cat)
            if cur is None or r > cur[0]:
                best_by_cat[cat] = (r, c)
        if foto1550_col is not None:
            mapped = {"foto1550": get_column_letter(foto1550_col[1])}
        else:
            mapped = {cat: get_column_letter(c) for cat, (_, c) in best_by_cat.items()}
            if not mapped and generic_photo:
                mapped["foto"] = get_column_letter(generic_photo[1])
        if mapped or len(id_cols) == 1:
            groups.append({
                "id_col": get_column_letter(id_col),
                "port_col": port_col,
                "columns": ordered_category_map(mapped or dict(fallback_cols)),
            })

    return groups or [{"id_col": get_column_letter(id_cols[0]), "port_col": None, "columns": ordered_category_map(dict(fallback_cols))}]


def detect_header_code_slots(ws_formula, val_cache: dict, merge_map: dict, offset_rows: int = 1) -> list[dict]:
    """Deteksi template blok/grid dengan cache & merge_map O(1)."""
    slots = []
    max_row = min(ws_formula.max_row or 1, 500)
    max_col = min(ws_formula.max_column or 1, 60)
    default_row_h = float(ws_formula.sheet_format.defaultRowHeight or 15.0)
    seen_anchors = set()

    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            m_here = merge_map.get((r, c))
            if m_here and (m_here[0] != r or m_here[1] != c):
                continue
            code = get_display_value_cached(ws_formula, val_cache, r, c)
            if not looks_like_asset_or_port_code(code):
                continue
            target_r = (m_here[2] if m_here else r) + max(1, offset_rows)
            if target_r > max_row:
                continue
            m_target = merge_map.get((target_r, c))
            anc_r = m_target[0] if m_target else target_r
            anc_c = m_target[1] if m_target else c
            if (anc_r, anc_c) in seen_anchors:
                continue
            target_val = get_display_value_cached(ws_formula, val_cache, anc_r, anc_c)
            if target_val and target_val != code:
                continue
            r_end = m_target[2] if m_target else anc_r
            total_h = sum(
                float(ws_formula.row_dimensions[rr].height) if (rr in ws_formula.row_dimensions and ws_formula.row_dimensions[rr].height) else default_row_h
                for rr in range(anc_r, r_end + 1)
            )
            if not m_target and total_h < 28:
                continue
            seen_anchors.add((anc_r, anc_c))
            slots.append({
                "header_ref": f"{get_column_letter(c)}{r}",
                "code": code,
                "photo_row": anc_r,
                "photo_col_letter": get_column_letter(anc_c),
            })
    return slots


def matches_id_boundary(raw_text: str, target_norm: str) -> bool:
    if not raw_text or not target_norm:
        return False
    length, t_len, start = len(raw_text), len(target_norm), 0
    while start < length:
        ch = raw_text[start]
        if not ch.isalnum() or ch.lower() != target_norm[0]:
            start += 1
            continue
        if start > 0 and raw_text[start - 1].isalnum():
            start += 1
            continue
        j, k = start, 0
        while j < length and k < t_len:
            c = raw_text[j]
            if c.isalnum():
                if c.lower() != target_norm[k]:
                    break
                k += 1
                j += 1
            elif k > 0:
                j += 1
            else:
                break
        if k == t_len:
            if j >= length:
                return True
            if raw_text[j].isalnum():
                start += 1
                continue
            p = j
            while p < length and not raw_text[p].isalnum():
                p += 1
            if p >= length:
                return True
            end = p
            while end < length and raw_text[end].isalnum():
                end += 1
            if CHILD_SUFFIX_RE.match(raw_text[p:end]):
                start += 1
                continue
            return True
        start += 1
    return False


def keyword_matches_text(text_lower: str, kw: str) -> bool:
    if not kw:
        return False
    if kw in text_lower:
        return True
    if any(sep in kw for sep in (" ", "_", "-")):
        kw_compact = re.sub(r"[\s_\-]+", "", kw)
        text_compact = re.sub(r"[\s_\-]+", "", text_lower)
        if len(kw_compact) >= 4 and kw_compact in text_compact:
            return True
    return False


def score_keyword_match(stem_lower: str, parent_lower: str, keywords: list[str]) -> int:
    tokens = [t for t in re.split(r"[^a-z0-9]+", stem_lower) if t]
    best = 0
    stem_norm = re.sub(r"[_\-]+", " ", stem_lower).strip()
    for kw in keywords:
        kw_norm = re.sub(r"[_\-]+", " ", kw).strip()
        if stem_lower == kw or stem_norm == kw_norm:
            best = max(best, 4)
        elif kw_norm in tokens or kw in tokens:
            best = max(best, 3)
        elif keyword_matches_text(stem_lower, kw):
            best = max(best, 2)
        elif keyword_matches_text(parent_lower, kw):
            best = max(best, 1)
    return best


def index_photos_recursive(root: Path) -> list[dict]:
    photos = []
    if not root.is_dir():
        return photos
    for p in root.rglob("*"):
        if not p.is_file() or p.suffix.lower() not in SUPPORTED_EXTENSIONS:
            continue
        try:
            rel_parent = p.parent.relative_to(root).as_posix()
        except ValueError:
            rel_parent = p.parent.name
        if rel_parent == ".":
            rel_parent = root.name
        try:
            mtime = p.stat().st_mtime
        except OSError:
            mtime = 0.0
        photos.append({
            "path": p,
            "name": p.name,
            "stem": p.stem,
            "stem_lower": p.stem.lower(),
            "parent_rel": rel_parent,
            "parent_lower": rel_parent.lower(),
            "parent_segs_lower": rel_parent.lower().split("/"),
            "parent_segs_norm": [norm_id(s) for s in rel_parent.split("/")],
            "mtime": mtime,
        })
    return photos


def choose_best_indexed_photo(photo_index: list[dict], target_id: str, keywords: list[str], exclude_paths: set[str]) -> dict | None:
    target = norm_id(target_id)
    if not target:
        return None
    norm_kws = [k.strip().lower() for k in keywords if k.strip()]
    if not norm_kws:
        return None
    candidates = []
    for photo in photo_index:
        if str(photo["path"]) in exclude_paths:
            continue
        exact_seg = target in photo["parent_segs_norm"]
        if not (exact_seg or matches_id_boundary(photo["parent_rel"], target) or matches_id_boundary(photo["stem"], target)):
            continue
        matches_kw = any(
            keyword_matches_text(photo["stem_lower"], kw)
            or any(
                seg and seg_norm != target and keyword_matches_text(seg, kw)
                for seg, seg_norm in zip(photo["parent_segs_lower"], photo["parent_segs_norm"])
            )
            for kw in norm_kws
        )
        if matches_kw:
            id_score = 3 if exact_seg else (2 if matches_id_boundary(photo["parent_rel"], target) else 1)
            kw_score = score_keyword_match(photo["stem_lower"], photo["parent_lower"], norm_kws)
            candidates.append((id_score, kw_score, photo["mtime"], photo))
    if not candidates:
        return None
    candidates.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)
    return candidates[0][3]


def strip_matched_id_from_text(raw_text: str, target_norm: str) -> str:
    if not raw_text or not target_norm:
        return raw_text
    length, t_len, start = len(raw_text), len(target_norm), 0
    while start < length:
        ch = raw_text[start]
        if not ch.isalnum() or ch.lower() != target_norm[0]:
            start += 1
            continue
        if start > 0 and raw_text[start - 1].isalnum():
            start += 1
            continue
        j, k = start, 0
        while j < length and k < t_len:
            c = raw_text[j]
            if c.isalnum():
                if c.lower() != target_norm[k]:
                    break
                k += 1
                j += 1
            elif k > 0:
                j += 1
            else:
                break
        if k == t_len:
            if j < length and raw_text[j].isalnum():
                start += 1
                continue
            return f"{raw_text[:start]} {raw_text[j:]}".strip()
        start += 1
    return raw_text


def choose_best_photo_by_header_code(photo_index: list[dict], header_code: str, port_text: str | None, exclude_paths: set[str]) -> dict | None:
    clean_code = (header_code or "").strip()
    target = norm_id(clean_code)
    if not target:
        return None
    want_input = is_input_token(port_text) if port_text else is_input_token(clean_code)
    port_num = None if want_input else (extract_port_number(port_text) if port_text else extract_port_number(clean_code))
    base_wo_tag = re.sub(
        r"(?:[-_\s/]+)(?:(?:input|incoming|in)(?:\s*(?:odc|odp))?|(?:port|prt|p)\s*[-_:#.]?\s*\d{1,3})$",
        "", clean_code, flags=re.IGNORECASE,
    ).strip()
    base_norm = norm_id(base_wo_tag)
    candidates = []
    for photo in photo_index:
        if str(photo["path"]) in exclude_paths:
            continue
        full_path = f"{photo['parent_rel']}/{photo['stem']}"
        exact_stem = norm_id(photo["stem"]) == target
        exact_seg = target in photo["parent_segs_norm"]
        parent_match = matches_id_boundary(photo["parent_rel"], target)
        stem_match = matches_id_boundary(photo["stem"], target)
        id_matched = exact_stem or exact_seg or parent_match or stem_match
        id_score = 4 if exact_stem else (3 if exact_seg else (2 if stem_match else 1))
        matched_norm = target
        if not id_matched and base_norm and base_norm != target:
            base_seg = base_norm in photo["parent_segs_norm"]
            base_parent = matches_id_boundary(photo["parent_rel"], base_norm)
            base_stem = matches_id_boundary(photo["stem"], base_norm)
            if base_seg or base_parent or base_stem:
                id_matched = True
                matched_norm = base_norm
                id_score = 3 if base_seg else (2 if base_stem else 1)
        if not id_matched:
            continue

        stem_tail = strip_matched_id_from_text(photo["stem"], matched_norm).strip()
        path_tail = strip_matched_id_from_text(full_path, matched_norm).strip()

        tag_score = 1
        if want_input:
            if re.search(r"(?:^|[\s_\-.])(?:port|prt|p)\s*[-_:#.]?\s*\d{1,3}$", stem_tail, re.IGNORECASE):
                continue
            if not is_input_token(path_tail):
                continue
            tag_score = 5 if matches_input_suffix(stem_tail) else (4 if is_input_token(stem_tail) else 2)
        elif port_num:
            if not matches_port_token(stem_tail, port_num) and not matches_port_token(path_tail, port_num):
                continue
            tag_score = 5 if matches_port_suffix(stem_tail, port_num) else (4 if matches_port_token(stem_tail, port_num) else 2)
        elif exact_stem:
            tag_score = 4
        elif exact_seg:
            tag_score = 2
        candidates.append((id_score, tag_score, photo["mtime"], photo))

    if not candidates:
        return None
    candidates.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)
    return candidates[0][3]


def get_col_width_chars(ws, col_idx_1based: int, default_chars: float) -> float:
    letter = get_column_letter(col_idx_1based)
    dim = ws.column_dimensions.get(letter)
    if dim is not None and dim.width is not None and dim.width > 0:
        return float(dim.width)
    for dim_obj in ws.column_dimensions.values():
        if dim_obj.min and dim_obj.max and dim_obj.min <= col_idx_1based <= dim_obj.max:
            if dim_obj.width is not None and dim_obj.width > 0:
                return float(dim_obj.width)
    return default_chars


def excel_col_width_chars_to_px(width_chars: float) -> float:
    """Konversi lebar kolom Excel (karakter) ke piksel sesuai rumus OOXML (Calibri 11pt MDW=7px)."""
    w = max(0.0, float(width_chars or 0.0))
    if w <= 0:
        return 0.0
    if w < 1.0:
        return max(1.0, float(round(w * 12.0)))
    return max(1.0, float(math.trunc(((256.0 * w + math.trunc(128.0 / 7.0)) / 256.0) * 7.0)))


def px_offset_to_anchor(start_idx_1: int, end_idx_1: int, offset_px: float, sizes_px: list[float]) -> tuple[int, int]:
    """Konversi offset piksel dari awal blok sel ke pasangan (index 0-based, offset EMU)."""
    remaining = max(0.0, float(offset_px))
    for i, seg_px in enumerate(sizes_px):
        idx_1 = start_idx_1 + i
        seg = max(1.0, float(seg_px))
        if remaining < seg:
            return idx_1 - 1, int(pixels_to_EMU(round(remaining)))
        remaining -= seg
    return end_idx_1, 0


def get_merged_box_px(ws, row_1based: int, col_letter: str, pad_px: int = DEFAULT_PAD_PX, dpi_scale: float = 1.0) -> dict:
    col_idx = column_index_from_string(col_letter.upper())
    r_start = r_end = row_1based
    c_start = c_end = col_idx
    for mrange in ws.merged_cells.ranges:
        if mrange.min_row <= row_1based <= mrange.max_row and mrange.min_col <= col_idx <= mrange.max_col:
            r_start, r_end = mrange.min_row, mrange.max_row
            c_start, c_end = mrange.min_col, mrange.max_col
            break
    default_col = float(ws.sheet_format.defaultColWidth or 8.43)
    default_row = float(ws.sheet_format.defaultRowHeight or 15.0)
    col_widths_px = [
        max(1.0, excel_col_width_chars_to_px(get_col_width_chars(ws, c, default_col)))
        for c in range(c_start, c_end + 1)
    ]
    row_heights_px = [
        max(1.0, (float(ws.row_dimensions[r].height) if (r in ws.row_dimensions and ws.row_dimensions[r].height) else default_row) * (96.0 / 72.0))
        for r in range(r_start, r_end + 1)
    ]
    total_w = sum(col_widths_px)
    total_h = sum(row_heights_px)
    safe_pad = max(0, int(pad_px))
    scale = max(0.5, min(2.0, dpi_scale))
    return {
        "anchor_row_0": max(0, r_start - 1),
        "anchor_col_0": max(0, c_start - 1),
        "start_row_1": r_start,
        "end_row_1": r_end,
        "start_col_1": c_start,
        "end_col_1": c_end,
        "col_widths_px": col_widths_px,
        "row_heights_px": row_heights_px,
        "box_w": max(1, round(max(1.0, total_w - safe_pad * 2) * scale)),
        "box_h": max(1, round(max(1.0, total_h - safe_pad * 2) * scale)),
        "total_w": total_w,
        "total_h": total_h,
    }


def compute_centered_offset_px(box_total_px: float, display_size_px: int, pad_px: int = DEFAULT_PAD_PX) -> int:
    safe_pad = max(0, int(pad_px))
    centered = round((box_total_px - display_size_px) / 2.0)
    max_pad = max(0, round(box_total_px - display_size_px))
    return max(min(safe_pad, max_pad), centered)


def build_two_cell_anchor(box: dict, disp_w: int, disp_h: int, pad_px: int, dpi_scale: float, fit_mode: str) -> TwoCellAnchor:
    """Kunci foto langsung ke batas sel/kolom Excel menggunakan TwoCellAnchor."""
    safe_pad = max(0, int(pad_px))
    if fit_mode in ("STRETCH", "FILL") and safe_pad == 0:
        return TwoCellAnchor(
            _from=AnchorMarker(col=box["start_col_1"] - 1, colOff=0, row=box["start_row_1"] - 1, rowOff=0),
            to=AnchorMarker(col=box["end_col_1"], colOff=0, row=box["end_row_1"], rowOff=0),
            editAs="twoCell",
        )
    scale = max(0.5, min(2.0, dpi_scale))
    total_w = box["total_w"]
    total_h = box["total_h"]
    if fit_mode in ("STRETCH", "FILL"):
        left_px = min(safe_pad, max(0.0, (total_w - 2.0) / 2.0))
        right_px = max(left_px + 1.0, total_w - left_px)
        top_px = min(safe_pad, max(0.0, (total_h - 2.0) / 2.0))
        bottom_px = max(top_px + 1.0, total_h - top_px)
    else:
        draw_w = min(total_w, round(disp_w / scale))
        draw_h = min(total_h, round(disp_h / scale))
        left_px = float(compute_centered_offset_px(total_w, draw_w, safe_pad))
        right_px = min(total_w, left_px + draw_w)
        top_px = float(compute_centered_offset_px(total_h, draw_h, safe_pad))
        bottom_px = min(total_h, top_px + draw_h)

    tl_col, tl_col_off = px_offset_to_anchor(box["start_col_1"], box["end_col_1"], left_px, box["col_widths_px"])
    br_col, br_col_off = px_offset_to_anchor(box["start_col_1"], box["end_col_1"], right_px, box["col_widths_px"])
    tl_row, tl_row_off = px_offset_to_anchor(box["start_row_1"], box["end_row_1"], top_px, box["row_heights_px"])
    br_row, br_row_off = px_offset_to_anchor(box["start_row_1"], box["end_row_1"], bottom_px, box["row_heights_px"])
    return TwoCellAnchor(
        _from=AnchorMarker(col=tl_col, colOff=tl_col_off, row=tl_row, rowOff=tl_row_off),
        to=AnchorMarker(col=br_col, colOff=br_col_off, row=br_row, rowOff=br_row_off),
        editAs="twoCell",
    )


def process_image_to_jpeg(
    src_path: Path, box_w: int, box_h: int, fit_mode: str,
    quality: int, max_bytes: int, auto_rotate_exif: bool, out_path: Path,
) -> tuple[int, int, int]:
    with Image.open(src_path) as im:
        if auto_rotate_exif:
            im = ImageOps.exif_transpose(im)
        if im.mode != "RGB":
            im = im.convert("RGB")
        src_w, src_h = im.size
        safe_w, safe_h = max(1, box_w), max(1, box_h)
        if fit_mode == "STRETCH":
            working = im.resize((safe_w, safe_h), Image.Resampling.LANCZOS)
            display_w, display_h = safe_w, safe_h
        elif fit_mode == "FILL":
            working = ImageOps.fit(im, (safe_w, safe_h), method=Image.Resampling.LANCZOS)
            display_w, display_h = safe_w, safe_h
        else:
            # Mode FIT: selalu skala naik/turun proporsional agar menyentuh batas sel Excel
            ratio = min(safe_w / src_w, safe_h / src_h)
            display_w = max(1, round(src_w * ratio))
            display_h = max(1, round(src_h * ratio))
            working = im.resize((display_w, display_h), Image.Resampling.LANCZOS)

    start_q, min_q, target_max = max(40, min(95, quality)), 45, max(15_000, max_bytes)
    q = start_q
    while True:
        buf = io.BytesIO()
        working.save(buf, format="JPEG", quality=q, optimize=True)
        data = buf.getvalue()
        if len(data) <= target_max:
            break
        if q > min_q:
            q = max(min_q, q - 6)
            continue
        if working.width <= 12 and working.height <= 12:
            break
        scale = min(0.85, math.sqrt(target_max / len(data)) * 0.9)
        next_w, next_h = max(12, int(working.width * scale)), max(12, int(working.height * scale))
        if next_w == working.width and next_h == working.height:
            break
        working = working.resize((next_w, next_h), Image.Resampling.LANCZOS)
        q = start_q

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_bytes(data)
    return display_w, display_h, len(data)


# ============================================================
# APLIKASI GUI (TKINTER v3.1)
# ============================================================

class FotoTiangV3App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Foto Tiang Studio v3.4 — Template Berumus Aman, Pas Sel & Kode Header")
        self.geometry("1000x780")
        self.minsize(880, 660)

        self.profiles = json.loads(json.dumps(ASSET_PROFILES))
        self.sheet_configs: dict[str, dict] = {}
        self.excel_path = tk.StringVar()
        self.foto_dir = tk.StringVar()
        self.mode_var = tk.StringVar(value="BATCH")
        self.match_mode_var = tk.StringVar(value="HEADER_CODE")
        self.fit_mode_var = tk.StringVar(value="STRETCH")
        self.quality_var = tk.StringVar(value="72")
        self.max_kb_var = tk.StringVar(value="90")
        self.dpi_scale_var = tk.StringVar(value="1.0")
        self.pad_px_var = tk.StringVar(value=str(DEFAULT_PAD_PX))
        self.exif_var = tk.BooleanVar(value=True)
        self.export_csv_var = tk.BooleanVar(value=False)
        self.progress_var = tk.DoubleVar(value=0.0)
        self.status_var = tk.StringVar(value="Siap — hanya memasukkan foto, seluruh rumus Excel (=...) tetap utuh.")
        self.is_running = False

        self._build_ui()

    def _build_ui(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        main = ttk.Frame(self, padding=14)
        main.pack(fill="both", expand=True)

        hdr = ttk.Frame(main)
        hdr.pack(fill="x", pady=(0, 8))
        ttk.Label(hdr, text="Foto Tiang Studio v3.4", font=("Segoe UI", 14, "bold")).pack(anchor="w")
        ttk.Label(
            hdr,
            text="Mode 1 foto sesuai kode header (ODC/ODP/Port) • Template berumus aman (data_only=False) • Multi-sheet 1 file .xlsx",
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        io_frame = ttk.LabelFrame(main, text="1. File Template Berumus & Folder Foto", padding=10)
        io_frame.pack(fill="x", pady=4)
        io_frame.columnconfigure(1, weight=1)

        ttk.Label(io_frame, text="Template Excel (.xlsx):").grid(row=0, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(io_frame, textvariable=self.excel_path).grid(row=0, column=1, sticky="ew", pady=3)
        self.btn_pick_excel = ttk.Button(io_frame, text="Pilih Excel", command=self.pick_excel)
        self.btn_pick_excel.grid(row=0, column=2, padx=(6, 0), pady=3)
        ttk.Button(io_frame, text="Muat Profil JSON", command=self.load_profiles_json).grid(row=0, column=3, padx=(6, 0), pady=3)

        ttk.Label(io_frame, text="Folder Induk Foto:").grid(row=1, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(io_frame, textvariable=self.foto_dir).grid(row=1, column=1, sticky="ew", pady=3)
        ttk.Button(io_frame, text="Pilih Folder", command=self.pick_folder).grid(row=1, column=2, padx=(6, 0), pady=3)
        ttk.Button(io_frame, text="Simpan Profil JSON", command=self.save_profiles_json).grid(row=1, column=3, padx=(6, 0), pady=3)

        sh_frame = ttk.LabelFrame(main, text="2. Daftar Sheet & Pemetaan (Klik dua kali untuk ubah kolom ID / Port / Foto)", padding=8)
        sh_frame.pack(fill="x", pady=4)

        cols = ("aktif", "sheet", "rumus", "profil", "start_row", "mapping")
        self.sheet_tree = ttk.Treeview(sh_frame, columns=cols, show="headings", height=5)
        for key, title, width, anchor in [
            ("aktif", "Proses", 60, "center"),
            ("sheet", "Nama Sheet", 170, "w"),
            ("rumus", "Rumus", 65, "center"),
            ("profil", "Profil", 105, "center"),
            ("start_row", "Baris Awal", 75, "center"),
            ("mapping", "Pemetaan Kolom", 420, "w"),
        ]:
            self.sheet_tree.heading(key, text=title)
            self.sheet_tree.column(key, width=width, anchor=anchor)
        self.sheet_tree.pack(fill="x", expand=True)
        self.sheet_tree.bind("<Double-1>", lambda _e: self.edit_selected_sheet())

        sh_btns = ttk.Frame(sh_frame)
        sh_btns.pack(fill="x", pady=(6, 0))
        ttk.Button(sh_btns, text="Centang / Hapus Sheet", command=self.toggle_selected_sheet).pack(side="left")
        ttk.Button(sh_btns, text="Edit Pemetaan Sheet", command=self.edit_selected_sheet).pack(side="left", padx=6)
        ttk.Label(sh_btns, text="Seluruh rumus Excel (=...) dibaca secara aman dan tidak pernah diubah saat disimpan.").pack(side="left", padx=8)

        cfg_frame = ttk.LabelFrame(main, text="3. Mode Pencocokan & Kompresi", padding=8)
        cfg_frame.pack(fill="x", pady=4)

        r0 = ttk.Frame(cfg_frame)
        r0.pack(fill="x", pady=2)
        ttk.Label(r0, text="Pencocokan:").pack(side="left")
        ttk.Radiobutton(r0, text="1 Foto / Kode Header (ODC/ODP/Port)", variable=self.match_mode_var, value="HEADER_CODE").pack(side="left", padx=6)
        ttk.Radiobutton(r0, text="Multi-Kategori Kolom (Aksesoris/Label/dll.)", variable=self.match_mode_var, value="CATEGORY").pack(side="left", padx=6)

        r1 = ttk.Frame(cfg_frame)
        r1.pack(fill="x", pady=2)
        ttk.Label(r1, text="Mode ID:").pack(side="left")
        ttk.Radiobutton(r1, text="Batch (dari Excel)", variable=self.mode_var, value="BATCH").pack(side="left", padx=6)
        ttk.Radiobutton(r1, text="Manual ID", variable=self.mode_var, value="MANUAL").pack(side="left", padx=(0, 16))
        ttk.Label(r1, text="Fit:").pack(side="left")
        ttk.Radiobutton(r1, text="Pas Sel", variable=self.fit_mode_var, value="STRETCH").pack(side="left", padx=4)
        ttk.Radiobutton(r1, text="Fit Utuh", variable=self.fit_mode_var, value="FIT").pack(side="left", padx=4)
        ttk.Radiobutton(r1, text="Fill / Crop", variable=self.fit_mode_var, value="FILL").pack(side="left", padx=(4, 14))
        ttk.Checkbutton(r1, text="Auto-rotate EXIF", variable=self.exif_var).pack(side="left", padx=(0, 10))
        ttk.Checkbutton(r1, text="Audit CSV", variable=self.export_csv_var).pack(side="left")

        r2 = ttk.Frame(cfg_frame)
        r2.pack(fill="x", pady=2)
        ttk.Label(r2, text="Quality (%):").pack(side="left")
        ttk.Entry(r2, textvariable=self.quality_var, width=5).pack(side="left", padx=(4, 14))
        ttk.Label(r2, text="Max KB:").pack(side="left")
        ttk.Entry(r2, textvariable=self.max_kb_var, width=5).pack(side="left", padx=(4, 14))
        ttk.Label(r2, text="Padding px:").pack(side="left")
        ttk.Entry(r2, textvariable=self.pad_px_var, width=5).pack(side="left", padx=(4, 14))
        ttk.Label(r2, text="DPI Scale:").pack(side="left")
        ttk.Entry(r2, textvariable=self.dpi_scale_var, width=5).pack(side="left", padx=(4, 14))

        man_frame = ttk.LabelFrame(main, text="4. Daftar ID Manual (opsional, untuk mode Manual ID)", padding=6)
        man_frame.pack(fill="x", pady=4)
        self.manual_text = tk.Text(man_frame, height=2, font=("Consolas", 9))
        self.manual_text.pack(fill="x")

        act = ttk.Frame(main)
        act.pack(fill="x", pady=6)
        self.btn_run = ttk.Button(act, text="PROSES INPUT FOTO (RUMUS AMAN)", command=self.start_process)
        self.btn_run.pack(side="left")
        ttk.Button(act, text="Bersihkan Log", command=self.clear_log).pack(side="left", padx=8)
        ttk.Label(act, textvariable=self.status_var).pack(side="left", padx=10)

        ttk.Progressbar(main, variable=self.progress_var, maximum=100.0).pack(fill="x", pady=(0, 6))

        log_frame = ttk.LabelFrame(main, text="Log & Verifikasi Rumus", padding=6)
        log_frame.pack(fill="both", expand=True)
        self.log_box = scrolledtext.ScrolledText(
            log_frame, height=12, font=("Consolas", 9),
            bg="#0F172A", fg="#E2E8F0", insertbackground="#E2E8F0",
        )
        self.log_box.pack(fill="both", expand=True)
        self.log("Siap! Mode default: 1 Foto / Kode Header (ODC/ODP/Port). Seluruh rumus Excel tetap utuh.")

    def _refresh_sheet_tree(self):
        for item in self.sheet_tree.get_children():
            self.sheet_tree.delete(item)
        for name, cfg in self.sheet_configs.items():
            mapping_str = "; ".join(
                (f"Hdr {g['header_asset_id_ref']}:{g['header_asset_id']}" if g.get("header_asset_id") else f"ID {g['id_col']}")
                + (f" + Port {g['port_col']}" if g.get('port_col') else "")
                + " -> " + ", ".join(f"{k}:{v}" for k, v in g["columns"].items())
                for g in cfg["groups"]
            )
            status_txt = "SKIP (testcom)" if is_testcom_sheet_name(name) and not cfg["enabled"] else ("YA" if cfg["enabled"] else "TIDAK")
            self.sheet_tree.insert(
                "", "end", iid=name,
                values=(status_txt, name, cfg.get("formulas", 0), cfg["profile"], cfg["start_row"], mapping_str),
            )

    def pick_excel(self):
        if self.is_running:
            return
        path = filedialog.askopenfilename(title="Pilih Template Excel (.xlsx)", filetypes=[("Excel Workbook", "*.xlsx")])
        if not path:
            return
        self.excel_path.set(path)
        self.is_running = True
        self.btn_pick_excel.config(state="disabled")
        self.btn_run.config(state="disabled")
        self.set_progress(5.0, f"Membaca template {Path(path).name}…")
        self.log(f"[INFO] Memindai template (mode cepat read-only): {Path(path).name}...")
        threading.Thread(target=self._load_excel_worker, args=(Path(path),), daemon=True).start()

    def _load_excel_worker(self, xlsx_path: Path):
        wb_val = None
        wb_meta = None
        try:
            merge_maps = extract_merge_maps_from_xlsx(xlsx_path)
            wb_val = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
            wb_meta = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=True)
            sheetnames = list(wb_meta.sheetnames)
            total_sheets = max(1, len(sheetnames))
            has_any_opm = any(is_opm_asset_sheet_name(sn) for sn in sheetnames)
            new_configs: dict[str, dict] = {}
            total_formulas = 0

            for idx, sname in enumerate(sheetnames):
                pct = 10.0 + (idx / total_sheets) * 85.0
                self.set_progress(pct, f"Membaca sheet {idx + 1}/{total_sheets}: {sname}")
                is_tc = is_testcom_sheet_name(sname)
                is_opm = is_opm_asset_sheet_name(sname)
                auto_enabled = False if is_tc else (is_opm if has_any_opm else True)

                # Lewati pemindaian berat untuk sheet testcom agar loading instan!
                if is_tc and has_any_opm:
                    new_configs[sname] = {
                        "enabled": False,
                        "profile": detect_best_profile(sname, self.profiles),
                        "start_row": 2,
                        "header_offset": 1,
                        "formulas": 0,
                        "groups": [{"id_col": "A", "port_col": None, "columns": {"foto1550": "C"}}],
                    }
                    continue

                preset = DETECTED_SHEET_PRESETS.get(sname)
                if preset and preset["profile"] in self.profiles:
                    ws_f = wb_meta[sname]
                    f_count = count_formula_cells(ws_f)
                    total_formulas += f_count
                    new_configs[sname] = {
                        "enabled": False if is_tc else bool(preset.get("enabled", auto_enabled)),
                        "profile": preset["profile"],
                        "start_row": int(preset.get("start_row", 2)),
                        "header_offset": int(preset.get("header_offset", 1)),
                        "formulas": f_count,
                        "groups": json.loads(json.dumps(preset["groups"])),
                    }
                    continue

                ws_f = wb_meta[sname]
                ws_v = wb_val[sname] if sname in wb_val.sheetnames else None
                cache = build_fast_sheet_cache(ws_f, ws_v, merge_maps.get(sname, {}), scan_max_rows=200, scan_max_cols=250)
                total_formulas += cache.formula_count
                prof_key = detect_best_profile(sname, self.profiles)
                prof = self.profiles[prof_key]
                opm_groups = detect_opm_header_groups(cache)
                if opm_groups:
                    groups = opm_groups
                    start_row = int(opm_groups[0].get("start_row") or 2)
                else:
                    hdr_row = detect_header_row_index(cache, prof.get("keywords"))
                    start_row = max(2, hdr_row + 1) if hdr_row else 2
                    groups = detect_column_groups(cache, start_row, prof.get("default_cols", {}), prof.get("keywords"))
                new_configs[sname] = {
                    "enabled": auto_enabled,
                    "profile": prof_key,
                    "start_row": start_row,
                    "header_offset": 1,
                    "formulas": cache.formula_count,
                    "groups": groups,
                }

            wb_meta.close()
            wb_meta = None
            wb_val.close()
            wb_val = None

            def apply_ui():
                self.sheet_configs = new_configs
                self._refresh_sheet_tree()
                active_cnt = sum(1 for c in new_configs.values() if c["enabled"])
                tc_cnt = sum(1 for n in new_configs if is_testcom_sheet_name(n))
                tc_note = f" | {tc_cnt} sheet testcom dilewati" if tc_cnt else ""
                self.set_progress(100.0, f"Template siap ({active_cnt}/{len(new_configs)} sheet aktif)")
                self.log(f"[INFO] Template dimuat cepat: {xlsx_path.name} | {active_cnt}/{len(new_configs)} sheet aktif{tc_note} | {total_formulas} rumus terdeteksi")
                self._finish_ui()

            self.after(0, apply_ui)
        except Exception as exc:
            err_msg = str(exc)
            self.after(0, lambda: (
                self.set_progress(0.0, f"Gagal membaca Excel: {err_msg}"),
                self.log(f"[GAGAL] {err_msg}"),
                messagebox.showerror("Gagal Membaca Excel", err_msg),
                self._finish_ui(),
            ))
        finally:
            for obj in (wb_meta, wb_val):
                if obj is not None:
                    try:
                        obj.close()
                    except Exception:
                        pass

    def load_profiles_json(self):
        path = filedialog.askopenfilename(title="Muat Profil Aset JSON", filetypes=[("JSON File", "*.json")])
        if not path:
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            if isinstance(data, dict) and data:
                self.profiles = data
                self.log(f"[INFO] {len(self.profiles)} profil dimuat dari {Path(path).name}")
        except Exception as exc:
            messagebox.showerror("Gagal Memuat JSON", str(exc))

    def save_profiles_json(self):
        path = filedialog.asksaveasfilename(title="Simpan Profil Aset JSON", defaultextension=".json", initialfile="profil_aset.json", filetypes=[("JSON File", "*.json")])
        if not path:
            return
        try:
            Path(path).write_text(json.dumps(self.profiles, indent=2, ensure_ascii=False), encoding="utf-8")
            self.log(f"[INFO] Profil disimpan ke {Path(path).name}")
        except Exception as exc:
            messagebox.showerror("Gagal Menyimpan JSON", str(exc))

    def toggle_selected_sheet(self):
        sel = self.sheet_tree.selection()
        if sel and sel[0] in self.sheet_configs:
            self.sheet_configs[sel[0]]["enabled"] = not self.sheet_configs[sel[0]]["enabled"]
            self._refresh_sheet_tree()

    def edit_selected_sheet(self):
        sel = self.sheet_tree.selection()
        if not sel:
            messagebox.showinfo("Info", "Pilih salah satu sheet pada tabel terlebih dahulu.")
            return
        sname = sel[0]
        cfg = self.sheet_configs[sname]
        win = tk.Toplevel(self)
        win.title(f"Edit Pemetaan — {sname}")
        win.geometry("480x330")
        win.transient(self)
        win.grab_set()

        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)

        prof_var = tk.StringVar(value=cfg["profile"])
        row_var = tk.StringVar(value=str(cfg["start_row"]))
        id_col_var = tk.StringVar(value=cfg["groups"][0]["id_col"])
        port_col_var = tk.StringVar(value=cfg["groups"][0].get("port_col") or "")
        map_var = tk.StringVar(value=", ".join(f"{k}:{v}" for k, v in cfg["groups"][0]["columns"].items()))

        ttk.Label(frm, text="Profil Aset:").pack(anchor="w")
        ttk.Combobox(frm, textvariable=prof_var, values=list(self.profiles.keys()), state="readonly").pack(fill="x", pady=(2, 8))
        ttk.Label(frm, text="Baris Mulai Data:").pack(anchor="w")
        ttk.Entry(frm, textvariable=row_var).pack(fill="x", pady=(2, 8))
        ttk.Label(frm, text="Kolom ID / Kode (contoh: A):").pack(anchor="w")
        ttk.Entry(frm, textvariable=id_col_var).pack(fill="x", pady=(2, 8))
        ttk.Label(frm, text="Kolom Port Opsional (contoh: B, kosongkan jika tidak ada):").pack(anchor="w")
        ttk.Entry(frm, textvariable=port_col_var).pack(fill="x", pady=(2, 8))
        ttk.Label(frm, text="Mapping Kategori:Kolom (contoh: foto:D atau aksesoris:B, label:C):").pack(anchor="w")
        ttk.Entry(frm, textvariable=map_var).pack(fill="x", pady=(2, 12))

        def save():
            try:
                sr = max(1, int(row_var.get().strip()))
                id_col = id_col_var.get().strip().upper() or "A"
                port_col = port_col_var.get().strip().upper() or None
                parsed_cols = {}
                for part in map_var.get().split(","):
                    if ":" in part:
                        k, v = part.split(":", 1)
                        k, v = k.strip().lower(), v.strip().upper()
                        if k and v:
                            parsed_cols[k] = v
                if not parsed_cols:
                    raise ValueError("Minimal 1 pasangan kategori:kolom harus diisi.")
                cfg["profile"] = prof_var.get()
                cfg["start_row"] = sr
                cfg["groups"][0] = {"id_col": id_col, "port_col": port_col, "columns": ordered_category_map(parsed_cols)}
                self._refresh_sheet_tree()
                win.destroy()
            except Exception as exc:
                messagebox.showerror("Input Tidak Valid", str(exc), parent=win)

        ttk.Button(frm, text="Simpan Pemetaan", command=save).pack(anchor="e")

    def pick_folder(self):
        path = filedialog.askdirectory(title="Pilih Folder Induk Foto")
        if path:
            self.foto_dir.set(path)
            self.log(f"[INFO] Folder foto dipilih: {path}")

    def clear_log(self):
        self.log_box.delete("1.0", "end")

    def log(self, msg: str):
        self.after(0, lambda: (self.log_box.insert("end", msg + "\n"), self.log_box.see("end")))

    def set_progress(self, pct: float, status: str):
        self.after(0, lambda: (self.progress_var.set(pct), self.status_var.set(status)))

    def start_process(self):
        if self.is_running:
            return
        excel_str, foto_str = self.excel_path.get().strip(), self.foto_dir.get().strip()
        if not excel_str or not Path(excel_str).is_file():
            messagebox.showwarning("Perhatian", "Pilih file template Excel (.xlsx) terlebih dahulu.")
            return
        if not foto_str or not Path(foto_str).is_dir():
            messagebox.showwarning("Perhatian", "Pilih folder induk foto terlebih dahulu.")
            return
        enabled_sheets = [n for n, c in self.sheet_configs.items() if c["enabled"]]
        if not enabled_sheets:
            messagebox.showwarning("Perhatian", "Aktifkan minimal 1 sheet pada daftar sheet.")
            return
        try:
            quality = max(40, min(95, int(self.quality_var.get().strip())))
            max_kb = max(15, int(self.max_kb_var.get().strip()))
            pad_px = max(0, int(self.pad_px_var.get().strip()))
            dpi_scale = max(0.5, min(2.0, float(self.dpi_scale_var.get().strip())))
        except ValueError:
            messagebox.showwarning("Perhatian", "Quality, Max KB, Padding, dan DPI Scale harus berupa angka.")
            return

        manual_ids = parse_manual_ids(self.manual_text.get("1.0", "end"))
        if self.mode_var.get() == "MANUAL" and not manual_ids:
            messagebox.showwarning("Perhatian", "Masukkan minimal 1 ID untuk mode Manual.")
            return

        self.is_running = True
        self.btn_run.config(state="disabled")
        self.set_progress(2.0, "Mengindeks foto…")

        t = threading.Thread(
            target=self._run_worker,
            args=(
                Path(excel_str), Path(foto_str), enabled_sheets, self.mode_var.get(),
                self.match_mode_var.get(), manual_ids, self.fit_mode_var.get(),
                quality, max_kb * 1024, pad_px, dpi_scale,
                bool(self.exif_var.get()), bool(self.export_csv_var.get()),
            ),
            daemon=True,
        )
        t.start()

    def _run_worker(
        self, excel_path: Path, foto_root: Path, enabled_sheets: list[str],
        mode: str, match_mode: str, manual_ids: list[str], fit_mode: str,
        quality: int, max_bytes: int, pad_px: int, dpi_scale: float,
        auto_rotate_exif: bool, export_csv: bool,
    ):
        wb_values = None
        try:
            self.log(f"=== Mulai {match_mode} | {len(enabled_sheets)} sheet | {mode} | {fit_mode} ===")
            photo_index = index_photos_recursive(foto_root)
            self.log(f"[INFO] Total foto terindeks: {len(photo_index)} file")

            index_by_seg: dict[str, list[dict]] = {}
            for p in photo_index:
                for sn in set(p["parent_segs_norm"]):
                    if sn:
                        index_by_seg.setdefault(sn, []).append(p)

            # Streaming nilai hasil rumus SEKALI SAJA untuk sheet aktif, lalu langsung tutup wb_values!
            self.set_progress(4.0, "Membaca nilai rumus secara cepat (streaming)…")
            val_caches: dict[str, dict[tuple[int, int], str]] = {}
            wb_values = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
            for sname in enabled_sheets:
                if sname in wb_values.sheetnames:
                    val_caches[sname] = stream_value_cache(wb_values[sname])
            wb_values.close()
            wb_values = None

            # Buka workbook ASLI dengan data_only=False agar SELURUH RUMUS tetap utuh saat disimpan
            self.set_progress(7.0, "Membuka workbook asli (perlindungan rumus aktif)…")
            wb = openpyxl.load_workbook(excel_path, data_only=False)
            total_formulas = sum(count_formula_cells(wb[s]) for s in wb.sheetnames if not is_testcom_sheet_name(s))
            self.log(f"[INFO] Perlindungan rumus aktif: {total_formulas} sel rumus (=...) akan dijaga utuh.")

            total_inserted = 0
            total_missing = 0
            total_errors = 0
            audit_rows = []

            with tempfile.TemporaryDirectory(prefix="ftth_v31_") as tmp_str:
                tmp_dir = Path(tmp_str)

                for s_idx, sheet_name in enumerate(enabled_sheets):
                    if sheet_name not in wb.sheetnames:
                        continue
                    cfg = self.sheet_configs[sheet_name]
                    profile = self.profiles.get(cfg["profile"], next(iter(self.profiles.values())))
                    kw_map = profile.get("keywords", {})
                    ws = wb[sheet_name]
                    val_cache = val_caches.get(sheet_name, {})
                    merge_map = build_merge_map_from_ws(ws)
                    start_row = int(cfg["start_row"])
                    groups = cfg["groups"]
                    pending = []

                    has_opm_mapping = any(bool(g.get("port_col")) or "foto1550" in g.get("columns", {}) for g in groups)

                    # Mode Blok/Grid: hanya jika bukan tabel OPM (yang punya kolom FOTO 1550 / NAMA PORT)
                    header_slots = (
                        detect_header_code_slots(ws, val_cache, merge_map, int(cfg.get("header_offset", 1)))
                        if (match_mode == "HEADER_CODE" and mode == "BATCH" and not has_opm_mapping)
                        else []
                    )

                    if header_slots:
                        self.log(f"--- Sheet '{sheet_name}' (Mode Blok Kode Header: {len(header_slots)} slot) ---")
                        used_paths: set[str] = set()
                        for idx, slot in enumerate(header_slots):
                            pct = 10.0 + ((s_idx + idx / max(1, len(header_slots))) / len(enabled_sheets)) * 82.0
                            if idx == 0 or idx == len(header_slots) - 1 or idx % 5 == 0:
                                self.set_progress(pct, f"[{sheet_name}] {slot['code']} ({idx + 1}/{len(header_slots)})")
                            cand = choose_best_photo_by_header_code(photo_index, slot["code"], None, used_paths)
                            if cand is None:
                                total_missing += 1
                                audit_rows.append([sheet_name, slot["photo_row"], slot["code"], "header_code", slot["photo_col_letter"], "MISSING", ""])
                                continue
                            used_paths.add(str(cand["path"]))
                            box = get_merged_box_px(ws, slot["photo_row"], slot["photo_col_letter"], pad_px, dpi_scale)
                            tmp_jpg = tmp_dir / f"{sanitize_token(sheet_name)}_{sanitize_token(slot['code'])}_{len(pending)}.jpg"
                            try:
                                disp_w, disp_h, _ = process_image_to_jpeg(
                                    cand["path"], box["box_w"], box["box_h"], fit_mode,
                                    quality, max_bytes, auto_rotate_exif, tmp_jpg,
                                )
                            except Exception as exc:
                                total_errors += 1
                                audit_rows.append([sheet_name, slot["photo_row"], slot["code"], "header_code", slot["photo_col_letter"], "ERROR", str(exc)])
                                continue
                            pending.append({
                                "path": tmp_jpg, "row0": box["anchor_row_0"], "col0": box["anchor_col_0"],
                                "anchor": build_two_cell_anchor(box, disp_w, disp_h, pad_px, dpi_scale, fit_mode),
                            })
                            total_inserted += 1
                            audit_rows.append([sheet_name, slot["photo_row"], slot["code"], "header_code", slot["photo_col_letter"], "OK", f"{cand['parent_rel']}/{cand['name']}"])
                    else:
                        self.log(f"--- Sheet '{sheet_name}' (Mode Tabel {match_mode}, Start row: {start_row}) ---")
                        targets = []
                        by_norm: dict[str, list[dict]] = {}
                        for g in groups:
                            id_col_idx = column_index_from_string(g["id_col"].upper())
                            port_col_idx = column_index_from_string(g["port_col"].upper()) if g.get("port_col") else None
                            header_asset_id = g.get("header_asset_id")
                            r_start = int(g.get("start_row") or start_row)
                            r_end = min(ws.max_row or 1, int(g.get("end_row") or (ws.max_row or 1)))
                            last_seen_id = ""
                            for r in range(r_start, r_end + 1):
                                port_txt = get_display_value_cached(ws, val_cache, r, port_col_idx) if port_col_idx else None
                                if header_asset_id:
                                    if port_col_idx and (not port_txt or is_port_column_header(port_txt)):
                                        continue
                                    item = {"row": r, "pole_id": header_asset_id, "port_text": port_txt or None, "id_col": id_col_idx, "col_map": g["columns"]}
                                    by_norm.setdefault(norm_id(header_asset_id), []).append(item)
                                    targets.append(item)
                                    continue
                                txt = resolve_merged_cached(ws, val_cache, merge_map, r, id_col_idx)
                                if txt and not is_id_column_header(txt):
                                    last_seen_id = txt
                                elif not txt and port_txt and not is_port_column_header(port_txt) and last_seen_id:
                                    txt = last_seen_id
                                if not txt or is_id_column_header(txt):
                                    continue
                                if port_col_idx and (not port_txt or is_port_column_header(port_txt)):
                                    continue
                                item = {"row": r, "pole_id": txt, "port_text": port_txt or None, "id_col": id_col_idx, "col_map": g["columns"]}
                                by_norm.setdefault(norm_id(txt), []).append(item)
                                targets.append(item)

                        if mode == "MANUAL":
                            first_g = groups[0]
                            first_id_col = column_index_from_string(first_g["id_col"].upper())
                            next_row = max(start_row, (ws.max_row or 1) + 1)
                            active_targets = []
                            for mid in manual_ids:
                                existing = by_norm.get(norm_id(mid))
                                if existing:
                                    active_targets.append(existing[0])
                                else:
                                    # Jangan pernah menimpa sel rumus!
                                    if not is_formula_value(ws.cell(next_row, first_id_col).value):
                                        ws.cell(next_row, first_id_col, mid)
                                    if ws.row_dimensions[next_row].height is None:
                                        ws.row_dimensions[next_row].height = 120.0
                                    active_targets.append({"row": next_row, "pole_id": mid, "port_text": None, "id_col": first_id_col, "col_map": first_g["columns"]})
                                    next_row += 1
                        else:
                            active_targets = targets

                        for idx, target in enumerate(active_targets):
                            pct = 5.0 + ((s_idx + idx / max(1, len(active_targets))) / len(enabled_sheets)) * 85.0
                            if idx == 0 or idx == len(active_targets) - 1 or idx % 5 == 0:
                                self.set_progress(pct, f"[{sheet_name}] {target['pole_id']} ({idx + 1}/{len(active_targets)})")

                            bucket = index_by_seg.get(norm_id(target["pole_id"]))
                            used_paths = set()
                            for cat_key, col_letter in target["col_map"].items():
                                slot_tag = target["port_text"] or (
                                    "INPUT" if cat_key == "input"
                                    else (f"PORT {cat_key[4:]}" if re.match(r"^port[1-8]$", cat_key) else None)
                                )
                                if match_mode == "HEADER_CODE":
                                    cand = choose_best_photo_by_header_code(photo_index, target["pole_id"], slot_tag, used_paths)
                                    if cand is None and bucket:
                                        cand = choose_best_photo_by_header_code(bucket, target["pole_id"], slot_tag, used_paths)
                                else:
                                    kws = kw_map.get(cat_key, [cat_key])
                                    cand = choose_best_indexed_photo(bucket, target["pole_id"], kws, used_paths) if bucket else None
                                    if cand is None:
                                        cand = choose_best_indexed_photo(photo_index, target["pole_id"], kws, used_paths)

                                if cand is None:
                                    total_missing += 1
                                    audit_rows.append([sheet_name, target["row"], target["pole_id"], slot_tag or cat_key, col_letter, "MISSING", ""])
                                    continue

                                used_paths.add(str(cand["path"]))
                                box = get_merged_box_px(ws, target["row"], col_letter, pad_px, dpi_scale)
                                tmp_jpg = tmp_dir / f"{sanitize_token(sheet_name)}_{sanitize_token(target['pole_id'])}_{cat_key}_{len(pending)}.jpg"
                                try:
                                    disp_w, disp_h, _ = process_image_to_jpeg(
                                        cand["path"], box["box_w"], box["box_h"], fit_mode,
                                        quality, max_bytes, auto_rotate_exif, tmp_jpg,
                                    )
                                except Exception as exc:
                                    total_errors += 1
                                    audit_rows.append([sheet_name, target["row"], target["pole_id"], cat_key, col_letter, "ERROR", str(exc)])
                                    continue
                                pending.append({
                                    "path": tmp_jpg, "row0": box["anchor_row_0"], "col0": box["anchor_col_0"],
                                    "anchor": build_two_cell_anchor(box, disp_w, disp_h, pad_px, dpi_scale, fit_mode),
                                })
                                total_inserted += 1
                                audit_rows.append([sheet_name, target["row"], target["pole_id"], target["port_text"] or cat_key, col_letter, "OK", f"{cand['parent_rel']}/{cand['name']}"])

                    replacing = {(p["col0"], p["row0"]) for p in pending}
                    ws._images = [
                        im for im in getattr(ws, "_images", [])
                        if getattr(getattr(im, "anchor", None), "_from", None) is None
                        or (im.anchor._from.col, im.anchor._from.row) not in replacing
                    ]

                    for p in pending:
                        xl_img = XLImage(str(p["path"]))
                        xl_img.anchor = p["anchor"]
                        ws.add_image(xl_img)

                self.set_progress(94.0, f"Menyimpan Excel ({total_formulas} rumus tetap utuh)…")
                out_path = excel_path.with_name(f"{excel_path.stem}_output_v3.xlsx")
                wb.save(out_path)
                wb.close()

            if wb_values is not None:
                wb_values.close()
                wb_values = None

            csv_note = ""
            if export_csv:
                csv_path = excel_path.with_name(f"{excel_path.stem}_audit_v3.csv")
                with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
                    w = csv.writer(f)
                    w.writerow(["Sheet", "Row", "Kode/ID", "Port/Kategori", "Kolom", "Status", "Path Foto"])
                    w.writerows(audit_rows)
                csv_note = f"\nAudit CSV: {csv_path.name}"

            self.set_progress(100.0, f"Selesai! {total_inserted} masuk • {total_missing} missing • {total_formulas} rumus utuh")
            self.log(f"SELESAI -> {out_path.name} | Masuk: {total_inserted} | Missing: {total_missing} | Error: {total_errors} | Rumus utuh: {total_formulas}")
            self.after(0, lambda: messagebox.showinfo(
                "Selesai",
                f"Output tersimpan:\n{out_path}{csv_note}\n\nFoto masuk: {total_inserted}\nMissing: {total_missing}\nError: {total_errors}\nRumus Excel utuh: {total_formulas}",
            ))
        except Exception as exc:
            self.set_progress(0.0, f"Gagal: {exc}")
            self.log(f"[GAGAL] {exc}")
            self.after(0, lambda: messagebox.showerror("Proses Gagal", str(exc)))
        finally:
            if wb_values is not None:
                try:
                    wb_values.close()
                except Exception:
                    pass
            self.after(0, self._finish_ui)

    def _finish_ui(self):
        self.is_running = False
        self.btn_pick_excel.config(state="normal")
        self.btn_run.config(state="normal")


if __name__ == "__main__":
    app = FotoTiangV3App()
    app.mainloop()
