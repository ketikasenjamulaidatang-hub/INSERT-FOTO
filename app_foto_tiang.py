import csv
import re
import shutil
import subprocess
import tempfile
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

from PIL import Image, ImageOps
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import column_index_from_string, get_column_letter

ASSET_PROFILES = {
    "TIANG 6m": {
        "default_sheet": "PHOTO TIANG 6m",
        "keywords": {
            "aksesoris": ["aksesoris", "acc", "asesoris"],
            "label": ["label", "label tiang", "label_tiang", "label-tiang"],
            "pondasi": ["pondasi", "fondasi"],
            "full": ["full", "keseluruhan", "full_keseluruhan", "full-keseluruhan"],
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
    },
    "TIANG 8m": {
        "default_sheet": "FOTO TIANG 8m",
        "keywords": {
            "aksesoris": ["aksesoris", "acc", "asesoris"],
            "label": ["label", "label tiang", "label_tiang", "label-tiang"],
            "pondasi": ["pondasi", "fondasi"],
            "full": ["full", "keseluruhan", "full_keseluruhan", "full-keseluruhan"],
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
    },
    "ODC": {
        "default_sheet": "FOTO ODC",
        "keywords": {
            "aksesoris": ["dalam", "port", "splitter", "panel", "aksesoris"],
            "label": ["label", "qr", "id", "nama"],
            "pondasi": ["pondasi", "pedestal", "bawah", "mounting"],
            "full": ["full", "luar", "keseluruhan", "site", "lokasi"],
        },
    },
    "ODP": {
        "default_sheet": "FOTO ODP",
        "keywords": {
            "aksesoris": ["dalam", "port", "adapter", "splitter", "aksesoris"],
            "label": ["label", "qr", "id", "nama"],
            "pondasi": ["tiang", "klem", "mounting", "pondasi"],
            "full": ["full", "luar", "keseluruhan", "site", "lokasi"],
        },
    },
}


def norm_id(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]", "", text or "").lower()


def open_workbook_safe(excel_path: Path, work_dir: Path):
    try:
        return openpyxl.load_workbook(excel_path), excel_path
    except Exception:
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if soffice:
            converted_dir = work_dir / "converted"
            converted_dir.mkdir(parents=True, exist_ok=True)
            subprocess.run(
                [soffice, "--headless", "--convert-to", "xlsx", str(excel_path), "--outdir", str(converted_dir)],
                check=False,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            candidate = converted_dir / f"{excel_path.stem}.xlsx"
            if candidate.exists():
                return openpyxl.load_workbook(candidate), candidate
        raise


def detect_column_groups(ws, header_search_rows=(6, 7, 8, 9, 10)):
    headers = []
    for r in header_search_rows:
        if r > ws.max_row:
            continue
        for c in range(1, ws.max_column + 1):
            value = str(ws.cell(r, c).value or "").strip().lower()
            if value:
                headers.append((r, c, value))

    def category_for(value):
        if any(k in value for k in ("aksesoris", "asesoris", "port", "splitter", "panel", "dalam")):
            return "aksesoris"
        if any(k in value for k in ("pondasi", "fondasi", "pedestal", "klem", "mounting")):
            return "pondasi"
        if any(k in value for k in ("full", "keseluruhan", "luar", "lokasi")):
            return "full"
        if any(k in value for k in ("label", "qr")):
            return "label"
        return None

    id_cols = sorted({
        c for _, c, value in headers
        if re.sub(r"[^a-z0-9]", "", value) == "idtiang"
    })
    if not id_cols:
        columns = {}
        for _, col, value in headers:
            category = category_for(value)
            if category:
                columns.setdefault(category, get_column_letter(col))
        for category, col in {
            "aksesoris": "B", "label": "C", "pondasi": "D", "full": "E",
        }.items():
            columns.setdefault(category, col)
        return [{"id_col": 1, "columns": columns}]

    groups = []
    for index, id_col in enumerate(id_cols):
        end_col = id_cols[index + 1] if index + 1 < len(id_cols) else ws.max_column + 1
        category_headers = {}
        for row, col, value in headers:
            category = category_for(value)
            if id_col < col < end_col and category:
                current = category_headers.get(category)
                if current is None or row > current[0]:
                    category_headers[category] = (row, col)
        groups.append({
            "id_col": id_col,
            "columns": {
                category: get_column_letter(col)
                for category, (_, col) in category_headers.items()
            },
        })
    return groups


def image_anchor_cell(image):
    anchor = image.anchor
    if isinstance(anchor, str):
        return anchor
    marker = getattr(anchor, "_from", None)
    if marker is None:
        return None
    return f"{get_column_letter(marker.col + 1)}{marker.row + 1}"


def get_merged_box_px(ws, row: int, col_letter: str, pad_px: int = 6, dpi_scale: float = 1.0):
    col_idx = column_index_from_string(col_letter)
    r_start = r_end = row
    c_start = c_end = col_idx

    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col_idx <= rng.max_col:
            r_start, r_end = rng.min_row, rng.max_row
            c_start, c_end = rng.min_col, rng.max_col
            break

    total_w_px = 0.0
    for c in range(c_start, c_end + 1):
        w_char = ws.column_dimensions[get_column_letter(c)].width
        if not w_char:
            w_char = ws.sheet_format.defaultColWidth or 8.43
        total_w_px += max(1.0, float(w_char) * 7.0 + 5.0)

    total_h_px = 0.0
    for r in range(r_start, r_end + 1):
        h_pt = ws.row_dimensions[r].height
        if not h_pt:
            h_pt = ws.sheet_format.defaultRowHeight or 15
        total_h_px += float(h_pt) * (96.0 / 72.0)

    box_w = max(1, int((total_w_px - pad_px * 2) * dpi_scale))
    box_h = max(1, int((total_h_px - pad_px * 2) * dpi_scale))
    anchor_cell = f"{get_column_letter(c_start)}{r_start}"
    return anchor_cell, box_w, box_h


def index_photos(root: Path):
    exts = {".jpg", ".jpeg", ".png", ".webp"}
    files = []
    for p in root.rglob("*"):
        if p.is_file() and p.suffix.lower() in exts:
            files.append((p, norm_id(p.parent.name), norm_id(p.stem), p.stem.lower(), p.stat().st_mtime))
    return files


def pilih_foto_terbaik(photo_index, id_tiang: str, keywords: list[str]) -> Path | None:
    target = norm_id(id_tiang)
    if not target:
        return None
    matches = []
    for p, parent_norm, stem_norm, stem_low, mtime in photo_index:
        if target not in parent_norm and target not in stem_norm:
            continue
        if any(kw in stem_low for kw in keywords):
            matches.append((mtime, p))
    if not matches:
        return None
    matches.sort(key=lambda x: x[0], reverse=True)
    return matches[0][1]


def compress_and_fit(
    src: Path,
    dst: Path,
    box_w: int,
    box_h: int,
    mode: str,
    quality: int,
    max_bytes: int,
):
    with Image.open(src) as im:
        im = ImageOps.exif_transpose(im).convert("RGB")
        if mode == "fill_crop":
            im = ImageOps.fit(im, (box_w, box_h), method=Image.Resampling.LANCZOS, centering=(0.5, 0.5))
            display_w, display_h = box_w, box_h
        else:
            ratio = min(1.0, box_w / im.width, box_h / im.height)
            display_w = max(1, int(im.width * ratio))
            display_h = max(1, int(im.height * ratio))
            if (display_w, display_h) != im.size:
                im = im.resize((display_w, display_h), Image.Resampling.LANCZOS)

        q = max(40, min(95, quality))
        min_quality = 45
        while True:
            im.save(dst, "JPEG", quality=q, optimize=True, progressive=True, subsampling=2)
            if dst.stat().st_size <= max_bytes:
                break
            if q > min_quality:
                q = max(min_quality, q - 6)
                continue

            if im.width == 1 and im.height == 1:
                break
            scale = min(0.85, (max_bytes / dst.stat().st_size) ** 0.5 * 0.9)
            new_size = (max(1, int(im.width * scale)), max(1, int(im.height * scale)))
            if new_size == im.size:
                new_size = (max(1, im.width - 1), max(1, im.height - 1))
            im = im.resize(new_size, Image.Resampling.LANCZOS)
            q = max(min(quality, 95), 40)

        return display_w, display_h


def parse_manual_ids(raw: str) -> list[str]:
    parts = re.split(r"[\s,;]+", (raw or "").strip())
    out = []
    for p in parts:
        val = p.strip()
        if val and val not in out:
            out.append(val)
    return out


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Insert Foto Aset FTTH + Auto-Compress - v5")
        self.geometry("830x660")

        self.excel_path = tk.StringVar()
        self.foto_dir = tk.StringVar()
        self.asset_type = tk.StringVar(value="TIANG 6m")
        self.sheet_name = tk.StringVar(value="PHOTO TIANG 6m")
        self.start_row = tk.StringVar(value="10")
        self.chunk_size = tk.StringVar(value="250")
        self.fit_mode = tk.StringVar(value="fit")
        self.mode = tk.StringVar(value="batch")
        self.jpeg_quality = tk.StringVar(value="72")
        self.max_kb = tk.StringVar(value="90")
        self.dpi_scale = tk.StringVar(value="1.0")

        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 6, "pady": 4}
        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, padx=10, pady=10)

        ttk.Label(frm, text="Template Excel (.xlsx):").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.excel_path, width=66).grid(row=0, column=1, **pad)
        ttk.Button(frm, text="Pilih", command=self.pick_excel).grid(row=0, column=2, **pad)

        ttk.Label(frm, text="Folder Induk Foto:").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.foto_dir, width=66).grid(row=1, column=1, **pad)
        ttk.Button(frm, text="Pilih", command=self.pick_folder).grid(row=1, column=2, **pad)

        row2 = ttk.Frame(frm)
        row2.grid(row=2, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(row2, text="Aset:").pack(side="left")
        cmb_asset = ttk.Combobox(row2, textvariable=self.asset_type, width=12, values=list(ASSET_PROFILES.keys()), state="readonly")
        cmb_asset.pack(side="left", padx=(4, 10))
        cmb_asset.bind("<<ComboboxSelected>>", self.on_asset_change)

        ttk.Label(row2, text="Sheet:").pack(side="left")
        self.cmb_sheet = ttk.Combobox(row2, textvariable=self.sheet_name, width=22)
        self.cmb_sheet.pack(side="left", padx=(4, 10))

        ttk.Label(row2, text="Baris Awal:").pack(side="left")
        ttk.Entry(row2, textvariable=self.start_row, width=6).pack(side="left", padx=(4, 10))

        ttk.Label(row2, text="Batch/File:").pack(side="left")
        ttk.Entry(row2, textvariable=self.chunk_size, width=6).pack(side="left", padx=4)

        row3 = ttk.Frame(frm)
        row3.grid(row=3, column=0, columnspan=3, sticky="w", **pad)
        ttk.Radiobutton(row3, text="Batch Semua ID", variable=self.mode, value="batch").pack(side="left", padx=(0, 10))
        ttk.Radiobutton(row3, text="ID Manual", variable=self.mode, value="manual").pack(side="left", padx=(0, 18))
        ttk.Radiobutton(row3, text="Fit", variable=self.fit_mode, value="fit").pack(side="left", padx=(0, 6))
        ttk.Radiobutton(row3, text="Fill/Crop", variable=self.fit_mode, value="fill_crop").pack(side="left", padx=(0, 16))

        ttk.Label(row3, text="Quality:").pack(side="left")
        ttk.Entry(row3, textvariable=self.jpeg_quality, width=5).pack(side="left", padx=(2, 8))
        ttk.Label(row3, text="Max KB:").pack(side="left")
        ttk.Entry(row3, textvariable=self.max_kb, width=6).pack(side="left", padx=(2, 8))
        ttk.Label(row3, text="Scale:").pack(side="left")
        ttk.Entry(row3, textvariable=self.dpi_scale, width=5).pack(side="left", padx=2)

        ttk.Label(frm, text="Input ID Manual (pisah enter / koma / spasi):").grid(row=4, column=0, columnspan=3, sticky="w", **pad)
        self.txt_manual = scrolledtext.ScrolledText(frm, height=4, width=94)
        self.txt_manual.grid(row=5, column=0, columnspan=3, sticky="ew", **pad)

        ttk.Button(frm, text="Jalankan (Auto-Compress + Batch)", command=self.start_worker).grid(row=6, column=0, columnspan=3, pady=6)

        ttk.Label(frm, text="Log Proses / Missing:").grid(row=7, column=0, columnspan=3, sticky="w", **pad)
        self.txt_log = scrolledtext.ScrolledText(frm, height=13, width=94, state="disabled")
        self.txt_log.grid(row=8, column=0, columnspan=3, sticky="nsew", **pad)

        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(8, weight=1)

    def on_asset_change(self, _event=None):
        prof = ASSET_PROFILES.get(self.asset_type.get())
        if prof and self.sheet_name.get() not in self.cmb_sheet["values"]:
            self.sheet_name.set(prof["default_sheet"])

    def pick_excel(self):
        p = filedialog.askopenfilename(filetypes=[("Excel Workbook", "*.xlsx *.xlsm")])
        if not p:
            return
        self.excel_path.set(p)
        try:
            wb = openpyxl.load_workbook(p, read_only=True)
            sheets = wb.sheetnames
            wb.close()
            if sheets:
                self.cmb_sheet["values"] = sheets
                default_s = ASSET_PROFILES[self.asset_type.get()]["default_sheet"]
                if default_s in sheets:
                    self.sheet_name.set(default_s)
                elif self.sheet_name.get() not in sheets:
                    self.sheet_name.set(sheets[0])
                self.log(f"Sheet terdeteksi: {', '.join(sheets)}")
        except Exception as e:
            self.log(f"[WARN] Baca sheet awal gagal: {e}")

    def pick_folder(self):
        p = filedialog.askdirectory()
        if p:
            self.foto_dir.set(p)

    def log(self, msg: str):
        self.after(0, lambda: self._append_log(msg))

    def _append_log(self, msg: str):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def start_worker(self):
        threading.Thread(target=self.run_process, daemon=True).start()

    def run_process(self):
        excel_file = Path(self.excel_path.get().strip())
        foto_root = Path(self.foto_dir.get().strip())
        sheet = self.sheet_name.get().strip()
        asset_key = self.asset_type.get()
        profile = ASSET_PROFILES[asset_key]

        try:
            start_row = int(self.start_row.get().strip())
            chunk_size = max(1, int(self.chunk_size.get().strip()))
            quality = int(self.jpeg_quality.get().strip())
            max_bytes = max(15_000, int(float(self.max_kb.get().strip()) * 1024))
            dpi_scale = max(0.5, min(2.0, float(self.dpi_scale.get().strip())))
        except ValueError:
            self.after(0, lambda: messagebox.showerror("Error", "Periksa input angka (Baris, Batch, Quality, Max KB, Scale)."))
            return

        if not excel_file.exists() or not foto_root.is_dir():
            self.after(0, lambda: messagebox.showerror("Error", "Pilih file Excel dan folder foto yang valid."))
            return

        tmp_root = Path(tempfile.mkdtemp(prefix="ftth_v5_"))
        missing_rows = []
        output_files = []
        total_inserted = 0

        try:
            self.log("Mengindeks foto...")
            photo_index = index_photos(foto_root)
            self.log(f"Total foto terindeks: {len(photo_index)}")

            wb_probe, effective_excel = open_workbook_safe(excel_file, tmp_root)
            wb_probe.close()

            wb_base = openpyxl.load_workbook(effective_excel)
            if sheet not in wb_base.sheetnames:
                avail = ", ".join(wb_base.sheetnames)
                wb_base.close()
                self.after(0, lambda: messagebox.showerror("Error", f"Sheet '{sheet}' tidak ada.\nTersedia: {avail}"))
                return

            ws_base = wb_base[sheet]
            column_groups = detect_column_groups(ws_base)
            self.log(
                f"Mapping kolom ({sheet}): "
                + "; ".join(
                    f"ID {get_column_letter(group['id_col'])} -> {group['columns']}"
                    for group in column_groups
                )
            )

            row_by_norm = {}
            for group in column_groups:
                id_col = group["id_col"]
                for r in range(start_row, ws_base.max_row + 1):
                    val = str(ws_base.cell(r, id_col).value or "").strip()
                    if val:
                        row_by_norm.setdefault(norm_id(val), []).append(
                            (r, val, id_col, group["columns"])
                        )

            if self.mode.get() == "manual":
                manual_ids = parse_manual_ids(self.txt_manual.get("1.0", "end"))
                if not manual_ids:
                    wb_base.close()
                    self.after(0, lambda: messagebox.showerror("Error", "Masukkan minimal 1 ID manual."))
                    return
                targets = []
                first_group = column_groups[0]
                id_col = first_group["id_col"]
                next_row = max(start_row, ws_base.max_row + 1)
                for mid in manual_ids:
                    key = norm_id(mid)
                    if key in row_by_norm:
                        targets.append(row_by_norm[key][0])
                    else:
                        ws_base.cell(next_row, id_col, mid)
                        targets.append((next_row, mid, id_col, first_group["columns"]))
                        next_row += 1
            else:
                targets = [
                    target
                    for group_targets in row_by_norm.values()
                    for target in group_targets
                ]
            wb_base.close()

            chunks = [targets[i:i + chunk_size] for i in range(0, len(targets), chunk_size)]
            for part_idx, chunk in enumerate(chunks, start=1):
                wb = openpyxl.load_workbook(effective_excel)
                ws = wb[sheet]
                for r, val, id_col, col_map in chunk:
                    ws.cell(r, id_col, val)
                    for cat_key, col_letter in col_map.items():
                        src = pilih_foto_terbaik(photo_index, val, profile["keywords"][cat_key])
                        if not src:
                            missing_rows.append((asset_key, val, cat_key, col_letter, "foto tidak ditemukan"))
                            continue

                        anchor_cell, box_w, box_h = get_merged_box_px(ws, r, col_letter, pad_px=6, dpi_scale=dpi_scale)
                        safe = re.sub(r"[^A-Za-z0-9_-]", "_", f"{val}_{cat_key}_{r}")
                        dst = tmp_root / f"{safe}.jpg"
                        new_w, new_h = compress_and_fit(src, dst, box_w, box_h, self.fit_mode.get(), quality, max_bytes)

                        xl_img = XLImage(str(dst))
                        xl_img.width = new_w
                        xl_img.height = new_h
                        ws._images = [
                            image for image in ws._images
                            if image_anchor_cell(image) != anchor_cell
                        ]
                        ws.add_image(xl_img, anchor_cell)
                        total_inserted += 1

                suffix = f"_part{part_idx}" if len(chunks) > 1 else "_output"
                out_path = excel_file.with_name(f"{excel_file.stem}{suffix}.xlsx")
                wb.save(out_path)
                wb.close()
                output_files.append(out_path)
                self.log(f"Batch {part_idx}/{len(chunks)} tersimpan -> {out_path.name}")

            csv_path = excel_file.with_name(f"{excel_file.stem}_missing_log.csv")
            with open(csv_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(["aset", "id", "kategori", "kolom", "keterangan"])
                writer.writerows(missing_rows)

            self.log(f"SELESAI | Foto masuk: {total_inserted} | Missing: {len(missing_rows)} | Log: {csv_path.name}")
            self.after(
                0,
                lambda: messagebox.showinfo(
                    "Selesai",
                    f"File dibuat: {len(output_files)}\nFoto masuk: {total_inserted}\nMissing: {len(missing_rows)}\nLog: {csv_path.name}",
                ),
            )
        finally:
            shutil.rmtree(tmp_root, ignore_errors=True)


if __name__ == "__main__":
    App().mainloop()
