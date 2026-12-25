import io
import math
import re
import tempfile
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image, ImageOps

# Opsional: dukungan HEIC/HEIF jika pillow-heif terpasang
try:
    from pillow_heif import register_heif_opener

    register_heif_opener()
except Exception:
    pass


# ============================================================
# KONFIGURASI PROFIL ASET (FINAL RELEASE v2.0.0)
# Dibuat oleh: ewith revenge (untuk Mitra Starlite & pribadi)
# ============================================================

SUPPORTED_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif", ".jfif", ".bmp"}
DEFAULT_PAD_PX = 6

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
        "default_sheet": "FOTO ODC",
        "keywords": {
            "terbuka": [
                "terbuka", "buka", "open", "door open", "pintu buka",
                "odc terbuka", "dalam", "inner",
            ],
            "tertutup": [
                "tertutup", "tutup", "close", "closed", "door close",
                "pintu tutup", "odc tertutup", "luar", "outer",
            ],
            "aksesoris": [
                "dalam", "port", "splitter", "panel",
                "aksesoris", "asesoris", "acc", "terbuka", "buka", "open",
            ],
            "label": ["label", "qr", "barcode", "id", "nama"],
            "pondasi": ["pondasi", "fondasi", "pedestal", "bawah", "mounting"],
            "full": [
                "full", "luar", "keseluruhan", "site", "lokasi",
                "tertutup", "tutup", "close", "closed",
            ],
        },
        "default_cols": {
            "terbuka": "B",
            "tertutup": "C",
            "label": "D",
            "full": "E",
        },
    },
    "ODP": {
        "default_sheet": "FOTO ODP",
        "keywords": {
            "terbuka": [
                "terbuka", "buka", "open", "door open", "pintu buka",
                "odp terbuka", "dalam", "inner",
            ],
            "tertutup": [
                "tertutup", "tutup", "close", "closed", "door close",
                "pintu tutup", "odp tertutup", "luar", "outer",
            ],
            "aksesoris": [
                "dalam", "port", "adapter", "splitter",
                "aksesoris", "asesoris", "acc", "terbuka", "buka", "open",
            ],
            "label": ["label", "qr", "barcode", "id", "nama"],
            "pondasi": ["tiang", "klem", "mounting", "pondasi", "fondasi"],
            "full": [
                "full", "luar", "keseluruhan", "site", "lokasi",
                "tertutup", "tutup", "close", "closed",
            ],
        },
        "default_cols": {
            "terbuka": "B",
            "tertutup": "C",
            "label": "D",
            "full": "E",
        },
    },
}

ID_HEADER_KEYS = {
    "idtiang", "kodetiang", "notiang", "nomortiang",
    "idpole", "poleid", "kodepole",
    "idodc", "kodeodc", "odcid", "namaodc", "noodc",
    "idodp", "kodeodp", "odpid", "namaodp", "noodp",
    "siteid", "idaset", "idasset", "kodeaset", "kodeasset",
    "id",
}

CHILD_SUFFIX_RE = re.compile(r"^l\d+$", re.IGNORECASE)
NON_ALNUM_RE = re.compile(r"[^A-Za-z0-9]")
SEP_SPLIT_RE = re.compile(r"[\s,;]+")
UNSAFE_TOKEN_RE = re.compile(r"[^A-Za-z0-9_-]")
PREFERRED_CAT_ORDER = ["aksesoris", "terbuka", "tertutup", "label", "pondasi", "full"]


# ============================================================
# HELPER LOGIKA PENCOCOKAN & UKURAN SEL EXCEL
# ============================================================

def norm_id(text: str | None) -> str:
    return NON_ALNUM_RE.sub("", text or "").lower()


def parse_manual_ids(raw: str) -> list[str]:
    result = []
    seen = set()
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
    )


def category_for_header(raw_value: str) -> str | None:
    value = (raw_value or "").strip().lower()
    if not value:
        return None
    tokens = [t for t in re.split(r"[^a-z0-9]+", value) if t]
    if any(k in value for k in ("terbuka", "pintu buka", "door open", "buka", "open")):
        return "terbuka"
    if any(k in value for k in ("tertutup", "pintu tutup", "door close", "tutup", "closed", "close")):
        return "tertutup"
    if any(k in value for k in ("aksesoris", "asesoris", "accessories", "port", "splitter", "panel", "dalam")) or "acc" in tokens:
        return "aksesoris"
    if any(k in value for k in ("pondasi", "fondasi", "foundation", "pedestal", "klem", "mounting")):
        return "pondasi"
    if any(k in value for k in ("full", "keseluruhan", "overall", "luar", "lokasi")):
        return "full"
    if any(k in value for k in ("label", "qr", "barcode")):
        return "label"
    return None


def score_sheet_name_for_profile(sheet_name: str, profile_key: str) -> int:
    s_norm = norm_id(sheet_name)
    p_norm = norm_id(profile_key)
    if not s_norm or not p_norm:
        return 0
    if s_norm in (f"foto{p_norm}", f"photo{p_norm}"):
        return 100
    if s_norm == p_norm:
        return 90
    if p_norm in s_norm:
        return 75
    m = re.search(r"(\d+)m", p_norm)
    if m:
        digits = m.group(1)
        if re.search(rf"(?:^|[^0-9]){digits}m(?:$|[^a-z0-9])", sheet_name.lower()):
            return 65
    return 0


def find_best_sheet_name(sheet_names: list[str], preferred_sheet: str, profile_key: str) -> str:
    if not sheet_names:
        return preferred_sheet
    for s in sheet_names:
        if s == preferred_sheet:
            return s
    for s in sheet_names:
        if s.lower() == preferred_sheet.lower():
            return s
    key_hint = profile_key or re.sub(r"(?i)^(foto|photo)\s+", "", preferred_sheet).strip()
    scored = [(score_sheet_name_for_profile(s, key_hint), s) for s in sheet_names]
    scored = [item for item in scored if item[0] > 0]
    if scored:
        scored.sort(key=lambda x: x[0], reverse=True)
        return scored[0][1]
    return sheet_names[0]


def matches_id_boundary(raw_text: str, target_norm: str) -> bool:
    """
    Pencocokan ID aman-batas:
    - 'WI-RBG-CJ.KNM-001' cocok dengan 'WI-RBG-CJ.KNM-001', 'WI-RBG-CJ.KNM-001_terbuka.jpg'
    - MENOLAK 'WI-RBG-CJ.KNM-001-L1' s/d 'L4' saat mencari ODC induk '001'
    - MENOLAK akhiran huruf/angka yang menempel langsung seperti 'BLA-W1-0700012'
    """
    if not raw_text or not target_norm:
        return False
    length = len(raw_text)
    t_len = len(target_norm)
    start = 0
    while start < length:
        ch = raw_text[start]
        if not ch.isalnum() or ch.lower() != target_norm[0]:
            start += 1
            continue
        if start > 0 and raw_text[start - 1].isalnum():
            start += 1
            continue
        j = start
        k = 0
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
            next_token = raw_text[p:end]
            if CHILD_SUFFIX_RE.match(next_token):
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
    for kw in keywords:
        kw_norm = re.sub(r"[_\-]+", " ", kw).strip()
        stem_norm = re.sub(r"[_\-]+", " ", stem_lower).strip()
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
    """Mengindeks seluruh foto secara rekursif dengan path folder relatif penuh."""
    photos = []
    if not root.is_dir():
        return photos
    for p in root.rglob("*"):
        if not p.is_file():
            continue
        ext = p.suffix.lower()
        if ext not in SUPPORTED_EXTENSIONS:
            continue
        try:
            rel_parent = p.parent.relative_to(root).as_posix()
        except ValueError:
            rel_parent = p.parent.name
        if rel_parent == ".":
            rel_parent = root.name
        stem = p.stem
        try:
            mtime = p.stat().st_mtime
        except OSError:
            mtime = 0.0
        photos.append({
            "path": p,
            "name": p.name,
            "stem": stem,
            "stem_lower": stem.lower(),
            "parent_rel": rel_parent,
            "parent_lower": rel_parent.lower(),
            "parent_segs_lower": rel_parent.lower().split("/"),
            "parent_segs_norm": [norm_id(s) for s in rel_parent.split("/")],
            "mtime": mtime,
        })
    return photos


def choose_best_indexed_photo(
    photo_index: list[dict],
    id_tiang: str,
    keywords: list[str],
    exclude_paths: set[str],
) -> dict | None:
    target = norm_id(id_tiang)
    if not target:
        return None
    norm_kws = [k.strip().lower() for k in keywords if k.strip()]
    if not norm_kws:
        return None

    candidates = []
    for photo in photo_index:
        p_str = str(photo["path"])
        if p_str in exclude_paths:
            continue

        exact_seg = target in photo["parent_segs_norm"]
        matches_id = (
            exact_seg
            or matches_id_boundary(photo["parent_rel"], target)
            or matches_id_boundary(photo["stem"], target)
        )
        if not matches_id:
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
            if exact_seg:
                id_score = 3
            elif matches_id_boundary(photo["parent_rel"], target):
                id_score = 2
            else:
                id_score = 1
            kw_score = score_keyword_match(photo["stem_lower"], photo["parent_lower"], norm_kws)
            candidates.append((id_score, kw_score, photo["mtime"], photo))

    if not candidates:
        return None
    candidates.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)
    return candidates[0][3]


def ordered_category_map(raw: dict[str, str]) -> dict[str, str]:
    ordered = {}
    for cat in PREFERRED_CAT_ORDER:
        if cat in raw:
            ordered[cat] = raw[cat]
    for cat, col in raw.items():
        ordered.setdefault(cat, col)
    return ordered


def detect_header_row_index(ws) -> int:
    last_header_row = 0
    upper = min(ws.max_row or 1, 20)
    max_col = ws.max_column or 1
    for r in range(1, upper + 1):
        row_has_id = False
        row_has_cat = False
        for c in range(1, max_col + 1):
            val = ws.cell(r, c).value
            if val is None:
                continue
            s = str(val).strip()
            if not s:
                continue
            if is_id_column_header(s):
                row_has_id = True
            if category_for_header(s) is not None:
                row_has_cat = True
        if row_has_id or row_has_cat:
            last_header_row = r
    return last_header_row


def detect_column_groups(ws, start_row: int, fallback_cols: dict[str, str]) -> list[dict]:
    max_row = ws.max_row or 1
    max_col = ws.max_column or 1
    search_rows = sorted(set([6, 7, 8, 9, 10] + list(range(max(1, start_row - 4), max(1, start_row)))))

    def collect_headers(rows: list[int]) -> list[tuple[int, int, str]]:
        out = []
        for r in rows:
            if r > max_row:
                continue
            for c in range(1, max_col + 1):
                val = ws.cell(r, c).value
                if val is None:
                    continue
                s = str(val).strip().lower()
                if s:
                    out.append((r, c, s))
        return out

    headers = collect_headers(search_rows)
    id_cols = sorted({c for (_, c, val) in headers if is_id_column_header(val)})

    if not id_cols:
        expanded = list(range(1, min(max_row, max(15, start_row)) + 1))
        headers = collect_headers(expanded)
        id_cols = sorted({c for (_, c, val) in headers if is_id_column_header(val)})

    if not id_cols:
        cols = {}
        for (_, c, val) in headers:
            cat = category_for_header(val)
            if cat and cat not in cols:
                cols[cat] = get_column_letter(c)
        if not cols:
            cols = dict(fallback_cols)
        return [{"id_col": 1, "columns": ordered_category_map(cols)}]

    groups = []
    for idx, id_col in enumerate(id_cols):
        end_col = id_cols[idx + 1] if idx + 1 < len(id_cols) else (max_col + 1)
        best_by_cat: dict[str, tuple[int, int]] = {}
        for (r, c, val) in headers:
            if c <= id_col or c >= end_col:
                continue
            cat = category_for_header(val)
            if not cat:
                continue
            cur = best_by_cat.get(cat)
            if cur is None or r > cur[0]:
                best_by_cat[cat] = (r, c)
        mapped = {cat: get_column_letter(c) for cat, (_, c) in best_by_cat.items()}
        if mapped or len(id_cols) == 1:
            if not mapped:
                mapped = dict(fallback_cols)
            groups.append({"id_col": id_col, "columns": ordered_category_map(mapped)})

    if not groups:
        return [{"id_col": id_cols[0], "columns": ordered_category_map(dict(fallback_cols))}]
    return groups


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


def get_merged_box_px(
    ws,
    row_1based: int,
    col_letter: str,
    pad_px: int = DEFAULT_PAD_PX,
    dpi_scale: float = 1.0,
) -> dict:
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

    total_w = 0.0
    for c in range(c_start, c_end + 1):
        w_char = get_col_width_chars(ws, c, default_col)
        total_w += max(1.0, w_char * 7.0 + 5.0)

    total_h = 0.0
    for r in range(r_start, r_end + 1):
        rd = ws.row_dimensions.get(r)
        h_pt = float(rd.height) if (rd is not None and rd.height is not None and rd.height > 0) else default_row
        total_h += max(1.0, h_pt * (96.0 / 72.0))

    scale = max(0.5, min(2.0, dpi_scale))
    box_w = max(1, round((total_w - pad_px * 2) * scale))
    box_h = max(1, round((total_h - pad_px * 2) * scale))
    return {
        "anchor_row_0": max(0, r_start - 1),
        "anchor_col_0": max(0, c_start - 1),
        "anchor_cell": f"{get_column_letter(c_start)}{r_start}",
        "box_w": box_w,
        "box_h": box_h,
        "total_w": total_w,
        "total_h": total_h,
    }


def compute_centered_offset_px(box_total_px: float, display_size_px: int, pad_px: int = DEFAULT_PAD_PX) -> int:
    centered = round((box_total_px - display_size_px) / 2.0)
    max_pad = max(0, round(box_total_px - display_size_px))
    return max(min(pad_px, max_pad), centered)


def process_image_to_jpeg(
    src_path: Path,
    box_w: int,
    box_h: int,
    fit_mode: str,
    quality: int,
    max_bytes: int,
    auto_rotate_exif: bool,
    out_path: Path,
) -> tuple[int, int, int]:
    """Return (display_w, display_h, bytes_size)."""
    with Image.open(src_path) as im:
        if auto_rotate_exif:
            im = ImageOps.exif_transpose(im)
        if im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
        elif im.mode == "L":
            im = im.convert("RGB")

        src_w, src_h = im.size
        safe_w = max(1, box_w)
        safe_h = max(1, box_h)

        if fit_mode == "FILL":
            working = ImageOps.fit(im, (safe_w, safe_h), method=Image.Resampling.LANCZOS)
            display_w, display_h = safe_w, safe_h
        else:
            if src_w <= safe_w and src_h <= safe_h:
                working = im.copy()
                display_w, display_h = src_w, src_h
            else:
                ratio = min(safe_w / src_w, safe_h / src_h)
                display_w = max(1, int(src_w * ratio))
                display_h = max(1, int(src_h * ratio))
                working = im.resize((display_w, display_h), Image.Resampling.LANCZOS)

    start_q = max(40, min(95, quality))
    min_q = 45
    target_max = max(15_000, max_bytes)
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
        if working.width <= 1 and working.height <= 1:
            break
        scale = min(0.85, math.sqrt(target_max / len(data)) * 0.9)
        next_w = max(1, int(working.width * scale))
        next_h = max(1, int(working.height * scale))
        if next_w == working.width and next_h == working.height:
            next_w = max(1, working.width - 1)
            next_h = max(1, working.height - 1)
        working = working.resize((next_w, next_h), Image.Resampling.LANCZOS)
        q = start_q

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_bytes(data)
    return display_w, display_h, len(data)


# ============================================================
# APLIKASI GUI (TKINTER)
# ============================================================

class FotoTiangApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Foto Tiang v2.0.0 — Final Release (Mitra Starlite / Template 2026)")
        self.geometry("860x680")
        self.minsize(780, 600)

        self.excel_path = tk.StringVar()
        self.foto_dir = tk.StringVar()
        self.profile_var = tk.StringVar(value="TIANG 6m")
        self.sheet_var = tk.StringVar(value=ASSET_PROFILES["TIANG 6m"]["default_sheet"])
        self.start_row_var = tk.StringVar(value="10")
        self.mode_var = tk.StringVar(value="BATCH")
        self.fit_mode_var = tk.StringVar(value="FIT")
        self.quality_var = tk.StringVar(value="72")
        self.max_kb_var = tk.StringVar(value="90")
        self.dpi_scale_var = tk.StringVar(value="1.0")
        self.exif_var = tk.BooleanVar(value=True)
        self.progress_var = tk.DoubleVar(value=0.0)
        self.status_var = tk.StringVar(value="Siap — pisahkan tiap sheet menjadi file .xlsx sendiri (Template 2026).")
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

        # Header
        hdr = ttk.Frame(main)
        hdr.pack(fill="x", pady=(0, 8))
        ttk.Label(hdr, text="Foto Tiang v2.0.0 (Final Release)", font=("Segoe UI", 14, "bold")).pack(anchor="w")
        ttk.Label(
            hdr,
            text="Dibuat oleh ewith revenge • Untuk para Mitra Starlite • Template 2026 (1 sheet per file .xlsx) • Output 1 file .xlsx",
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        # File & Folder picker
        io_frame = ttk.LabelFrame(main, text="1. File Template & Folder Foto", padding=10)
        io_frame.pack(fill="x", pady=5)
        io_frame.columnconfigure(1, weight=1)

        ttk.Label(io_frame, text="Template Excel (.xlsx):").grid(row=0, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(io_frame, textvariable=self.excel_path).grid(row=0, column=1, sticky="ew", pady=3)
        ttk.Button(io_frame, text="Pilih Excel", command=self.pick_excel).grid(row=0, column=2, padx=(8, 0), pady=3)

        ttk.Label(io_frame, text="Folder Induk Foto:").grid(row=1, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(io_frame, textvariable=self.foto_dir).grid(row=1, column=1, sticky="ew", pady=3)
        ttk.Button(io_frame, text="Pilih Folder", command=self.pick_folder).grid(row=1, column=2, padx=(8, 0), pady=3)

        # Profile & Settings
        cfg_frame = ttk.LabelFrame(main, text="2. Profil Aset & Pengaturan", padding=10)
        cfg_frame.pack(fill="x", pady=5)

        row1 = ttk.Frame(cfg_frame)
        row1.pack(fill="x", pady=3)
        ttk.Label(row1, text="Profil:").pack(side="left")
        cb = ttk.Combobox(row1, textvariable=self.profile_var, values=list(ASSET_PROFILES.keys()), state="readonly", width=12)
        cb.pack(side="left", padx=(6, 16))
        cb.bind("<<ComboboxSelected>>", self.on_profile_changed)

        ttk.Label(row1, text="Sheet:").pack(side="left")
        ttk.Entry(row1, textvariable=self.sheet_var, width=22).pack(side="left", padx=(6, 16))

        ttk.Label(row1, text="Baris Awal:").pack(side="left")
        ttk.Entry(row1, textvariable=self.start_row_var, width=6).pack(side="left", padx=(6, 0))

        row2 = ttk.Frame(cfg_frame)
        row2.pack(fill="x", pady=5)
        ttk.Label(row2, text="Mode:").pack(side="left")
        ttk.Radiobutton(row2, text="Batch (dari Excel)", variable=self.mode_var, value="BATCH").pack(side="left", padx=6)
        ttk.Radiobutton(row2, text="Manual ID", variable=self.mode_var, value="MANUAL").pack(side="left", padx=(0, 16))

        ttk.Label(row2, text="Fit:").pack(side="left")
        ttk.Radiobutton(row2, text="Fit (Proporsional)", variable=self.fit_mode_var, value="FIT").pack(side="left", padx=6)
        ttk.Radiobutton(row2, text="Fill / Crop", variable=self.fit_mode_var, value="FILL").pack(side="left", padx=6)

        row3 = ttk.Frame(cfg_frame)
        row3.pack(fill="x", pady=3)
        ttk.Label(row3, text="Quality (%):").pack(side="left")
        ttk.Entry(row3, textvariable=self.quality_var, width=5).pack(side="left", padx=(4, 14))
        ttk.Label(row3, text="Max KB:").pack(side="left")
        ttk.Entry(row3, textvariable=self.max_kb_var, width=5).pack(side="left", padx=(4, 14))
        ttk.Label(row3, text="DPI Scale:").pack(side="left")
        ttk.Entry(row3, textvariable=self.dpi_scale_var, width=5).pack(side="left", padx=(4, 14))
        ttk.Checkbutton(row3, text="Auto-rotate EXIF", variable=self.exif_var).pack(side="left")

        # Manual IDs
        man_frame = ttk.LabelFrame(main, text="3. Daftar ID Manual (opsional, dipisah spasi/koma/baris baru)", padding=8)
        man_frame.pack(fill="x", pady=5)
        self.manual_text = tk.Text(man_frame, height=3, font=("Consolas", 9))
        self.manual_text.pack(fill="x")

        # Action bar + progress
        act = ttk.Frame(main)
        act.pack(fill="x", pady=6)
        self.btn_run = ttk.Button(act, text="PROSES INSERT FOTO", command=self.start_process)
        self.btn_run.pack(side="left")
        ttk.Button(act, text="Bersihkan Log", command=self.clear_log).pack(side="left", padx=8)
        ttk.Label(act, textvariable=self.status_var).pack(side="left", padx=10)

        ttk.Progressbar(main, variable=self.progress_var, maximum=100.0).pack(fill="x", pady=(0, 6))

        # Log console
        log_frame = ttk.LabelFrame(main, text="Log & Hasil Proses", padding=6)
        log_frame.pack(fill="both", expand=True)
        self.log_box = scrolledtext.ScrolledText(
            log_frame,
            height=14,
            font=("Consolas", 9),
            bg="#0F172A",
            fg="#E2E8F0",
            insertbackground="#E2E8F0",
        )
        self.log_box.pack(fill="both", expand=True)
        self.log("Siap! Pisahkan tiap sheet menjadi file .xlsx sendiri (Tiang 6m, 7m, 9m, ODC, ODP). Semoga bermanfaat!")

    def on_profile_changed(self, _event=None):
        prof = self.profile_var.get()
        if prof in ASSET_PROFILES:
            self.sheet_var.set(ASSET_PROFILES[prof]["default_sheet"])
            self.log(f"[INFO] Profil diubah ke {prof} (sheet default: {self.sheet_var.get()})")

    def pick_excel(self):
        path = filedialog.askopenfilename(
            title="Pilih Template Excel (.xlsx)",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        self.excel_path.set(path)
        try:
            wb = openpyxl.load_workbook(path, read_only=True)
            sheets = wb.sheetnames
            wb.close()
            prof = self.profile_var.get()
            best = find_best_sheet_name(sheets, ASSET_PROFILES[prof]["default_sheet"], prof)
            self.sheet_var.set(best)
            self.log(f"[INFO] Template dimuat: {Path(path).name} | Sheet: {', '.join(sheets)} -> dipilih '{best}'")
        except Exception as exc:
            messagebox.showerror("Gagal Membaca Excel", str(exc))

    def pick_folder(self):
        path = filedialog.askdirectory(title="Pilih Folder Induk Foto")
        if path:
            self.foto_dir.set(path)
            self.log(f"[INFO] Folder foto dipilih: {path}")

    def clear_log(self):
        self.log_box.delete("1.0", "end")

    def log(self, msg: str):
        def _append():
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
        self.after(0, _append)

    def set_progress(self, pct: float, status: str):
        def _update():
            self.progress_var.set(pct)
            self.status_var.set(status)
        self.after(0, _update)

    def start_process(self):
        if self.is_running:
            return
        excel_str = self.excel_path.get().strip()
        foto_str = self.foto_dir.get().strip()
        if not excel_str or not Path(excel_str).is_file():
            messagebox.showwarning("Perhatian", "Pilih file template Excel (.xlsx) terlebih dahulu.")
            return
        if not foto_str or not Path(foto_str).is_dir():
            messagebox.showwarning("Perhatian", "Pilih folder induk foto terlebih dahulu.")
            return

        try:
            start_row = max(1, int(self.start_row_var.get().strip()))
            quality = max(40, min(95, int(self.quality_var.get().strip())))
            max_kb = max(15, int(self.max_kb_var.get().strip()))
            dpi_scale = max(0.5, min(2.0, float(self.dpi_scale_var.get().strip())))
        except ValueError:
            messagebox.showwarning("Perhatian", "Pastikan Baris Awal, Quality, Max KB, dan DPI Scale berupa angka.")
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
                Path(excel_str),
                Path(foto_str),
                self.profile_var.get(),
                self.sheet_var.get().strip(),
                start_row,
                self.mode_var.get(),
                manual_ids,
                self.fit_mode_var.get(),
                quality,
                max_kb * 1024,
                dpi_scale,
                bool(self.exif_var.get()),
            ),
            daemon=True,
        )
        t.start()

    def _run_worker(
        self,
        excel_path: Path,
        foto_root: Path,
        profile_key: str,
        requested_sheet: str,
        start_row: int,
        mode: str,
        manual_ids: list[str],
        fit_mode: str,
        quality: int,
        max_bytes: int,
        dpi_scale: float,
        auto_rotate_exif: bool,
    ):
        try:
            profile = ASSET_PROFILES[profile_key]
            self.log(f"=== Mulai {profile_key} ({mode}) | {fit_mode} | Q{quality} | Max {max_bytes // 1024}KB ===")

            photo_index = index_photos_recursive(foto_root)
            self.log(f"[INFO] Total foto terindeks: {len(photo_index)} file")
            if photo_index:
                samples = [f"{p['parent_rel']}/{p['name']}" for p in photo_index[:3]]
                self.log(f"[INFO] Contoh path: {' | '.join(samples)}")

            # Indeks cepat per segmen folder (O(1) untuk 1.500+ ID)
            index_by_seg: dict[str, list[dict]] = {}
            for p in photo_index:
                seen_segs = set()
                for sn in p["parent_segs_norm"]:
                    if sn and sn not in seen_segs:
                        seen_segs.add(sn)
                        index_by_seg.setdefault(sn, []).append(p)

            wb = openpyxl.load_workbook(excel_path)
            sheet_name = find_best_sheet_name(wb.sheetnames, requested_sheet or profile["default_sheet"], profile_key)
            ws = wb[sheet_name]

            groups = detect_column_groups(ws, start_row, profile["default_cols"])
            summary_groups = "; ".join(
                f"ID {get_column_letter(g['id_col'])} -> " + ", ".join(f"{k}:{v}" for k, v in g["columns"].items())
                for g in groups
            )
            self.log(f"[INFO] Sheet: '{sheet_name}' | Mapping: {summary_groups}")

            def collect_targets(min_row: int) -> dict[str, list[dict]]:
                by_norm: dict[str, list[dict]] = {}
                for g in groups:
                    id_col = g["id_col"]
                    for r in range(min_row, (ws.max_row or 1) + 1):
                        val = ws.cell(r, id_col).value
                        if val is None:
                            continue
                        txt = str(val).strip()
                        if not txt or is_id_column_header(txt):
                            continue
                        key = norm_id(txt)
                        if key:
                            by_norm.setdefault(key, []).append({
                                "row": r,
                                "pole_id": txt,
                                "id_col": id_col,
                                "col_map": g["columns"],
                            })
                return by_norm

            by_norm = collect_targets(start_row)
            if not by_norm and mode == "BATCH" and (ws.max_row or 1) >= 2:
                hdr_row = detect_header_row_index(ws)
                fallback_min = max(2, hdr_row + 1)
                by_norm = collect_targets(fallback_min)
                if by_norm:
                    self.log(f"[INFO] Baris awal otomatis disesuaikan ke baris {fallback_min} ({len(by_norm)} ID)")

            if mode == "MANUAL":
                first_g = groups[0]
                next_row = max(start_row, (ws.max_row or 1) + 1)
                targets = []
                for mid in manual_ids:
                    existing = by_norm.get(norm_id(mid))
                    if existing:
                        targets.append(existing[0])
                    else:
                        ws.cell(next_row, first_g["id_col"], mid)
                        if ws.row_dimensions[next_row].height is None:
                            ws.row_dimensions[next_row].height = 120.0
                        targets.append({
                            "row": next_row,
                            "pole_id": mid,
                            "id_col": first_g["id_col"],
                            "col_map": first_g["columns"],
                        })
                        next_row += 1
            else:
                targets = [item for lst in by_norm.values() for item in lst]

            if not targets:
                raise RuntimeError(f"Tidak ada ID ditemukan di sheet '{sheet_name}'.")

            kw_map = profile["keywords"]
            inserted = 0
            missing = 0
            err_count = 0
            miss_logged = 0
            err_logged = 0
            pending_placements = []

            with tempfile.TemporaryDirectory(prefix="ftth_tmp_") as tmp_str:
                tmp_dir = Path(tmp_str)
                total = len(targets)

                for idx, target in enumerate(targets):
                    pct = 5.0 + (idx / max(1, total)) * 83.0
                    if idx == 0 or idx == total - 1 or idx % 5 == 0:
                        self.set_progress(pct, f"Memproses {target['pole_id']} ({idx + 1}/{total})")

                    t_norm = norm_id(target["pole_id"])
                    bucket = index_by_seg.get(t_norm)
                    used_paths: set[str] = set()

                    for cat_key, col_letter in target["col_map"].items():
                        kws = kw_map.get(cat_key, [cat_key])
                        cand = None
                        if bucket:
                            cand = choose_best_indexed_photo(bucket, target["pole_id"], kws, used_paths)
                        if cand is None:
                            cand = choose_best_indexed_photo(photo_index, target["pole_id"], kws, used_paths)

                        if cand is None:
                            missing += 1
                            if miss_logged < 25:
                                miss_logged += 1
                                reason = "keyword tidak cocok" if bucket else "foto tidak ditemukan"
                                self.log(f"[MISS] {target['pole_id']} ({cat_key}/{col_letter}): {reason}")
                            continue

                        used_paths.add(str(cand["path"]))
                        box = get_merged_box_px(ws, target["row"], col_letter, DEFAULT_PAD_PX, dpi_scale)
                        safe_name = sanitize_token(f"{target['pole_id']}_{cat_key}_{target['row']}")
                        tmp_jpg = tmp_dir / f"{safe_name}_{len(pending_placements)}.jpg"

                        try:
                            disp_w, disp_h, _sz = process_image_to_jpeg(
                                src_path=cand["path"],
                                box_w=box["box_w"],
                                box_h=box["box_h"],
                                fit_mode=fit_mode,
                                quality=quality,
                                max_bytes=max_bytes,
                                auto_rotate_exif=auto_rotate_exif,
                                out_path=tmp_jpg,
                            )
                        except Exception as exc:
                            missing += 1
                            err_count += 1
                            if err_logged < 25:
                                err_logged += 1
                                self.log(f"[ERR] {target['pole_id']} ({cat_key}/{col_letter}): {cand['name']} -> {exc}")
                            continue

                        col_off = compute_centered_offset_px(box["total_w"], disp_w, DEFAULT_PAD_PX)
                        row_off = compute_centered_offset_px(box["total_h"], disp_h, DEFAULT_PAD_PX)

                        pending_placements.append({
                            "path": tmp_jpg,
                            "row0": box["anchor_row_0"],
                            "col0": box["anchor_col_0"],
                            "w": disp_w,
                            "h": disp_h,
                            "col_off": col_off,
                            "row_off": row_off,
                        })
                        inserted += 1

                # Hapus gambar lama di anchor yang sama agar tidak menumpuk saat proses ulang
                replacing_cells = {(p["col0"], p["row0"]) for p in pending_placements}
                kept_images = []
                for im in getattr(ws, "_images", []):
                    anc = getattr(im, "anchor", None)
                    fr = getattr(anc, "_from", None)
                    if fr is not None and (fr.col, fr.row) in replacing_cells:
                        continue
                    kept_images.append(im)
                ws._images = kept_images

                self.set_progress(92.0, "Menyimpan 1 file output Excel…")
                for p in pending_placements:
                    xl_img = XLImage(str(p["path"]))
                    xl_img.width = p["w"]
                    xl_img.height = p["h"]
                    marker = AnchorMarker(
                        col=p["col0"],
                        colOff=pixels_to_EMU(p["col_off"]),
                        row=p["row0"],
                        rowOff=pixels_to_EMU(p["row_off"]),
                    )
                    size = XDRPositiveSize2D(pixels_to_EMU(p["w"]), pixels_to_EMU(p["h"]))
                    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
                    ws.add_image(xl_img)

                out_path = excel_path.with_name(f"{excel_path.stem}_output.xlsx")
                wb.save(out_path)
                wb.close()

            if err_count > 25:
                self.log(f"[ERR] ... dan {err_count - 25} error decode lainnya.")
            if (missing - err_count) > 25:
                self.log(f"[MISS] ... dan {missing - err_count - 25} foto missing lainnya.")

            self.set_progress(100.0, f"Selesai! {inserted} foto masuk • {missing} missing")
            self.log(f"SELESAI -> {out_path.name} | Foto masuk: {inserted} | Missing: {missing} (tanpa file log tambahan)")
            self.after(
                0,
                lambda: messagebox.showinfo(
                    "Selesai",
                    f"Output tersimpan:\n{out_path}\n\nFoto masuk: {inserted}\nMissing: {missing}",
                ),
            )
        except Exception as exc:
            self.set_progress(0.0, f"Gagal: {exc}")
            self.log(f"[GAGAL] {exc}")
            self.after(0, lambda: messagebox.showerror("Proses Gagal", str(exc)))
        finally:
            self.after(0, self._finish_ui)

    def _finish_ui(self):
        self.is_running = False
        self.btn_run.config(state="normal")


if __name__ == "__main__":
    app = FotoTiangApp()
    app.mainloop()
