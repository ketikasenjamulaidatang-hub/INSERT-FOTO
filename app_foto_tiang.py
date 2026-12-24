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
from openpyxl.utils import get_column_letter

APP_VERSION = "v2"

DEFAULT_KEYWORDS = {
    "aksesoris": ["aksesoris", "acc", "asesoris"],
    "label": ["label", "label tiang", "label_tiang", "label-tiang"],
    "pondasi": ["pondasi", "fondasi"],
    "full": ["full", "keseluruhan", "full_keseluruhan", "full-keseluruhan"],
}

PX_TO_PT = 0.75


def norm_id(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]", "", text or "").lower()


def open_workbook_safe(excel_path: Path, work_dir: Path):
    try:
        return openpyxl.load_workbook(excel_path), excel_path
    except Exception:
        # Coba konversi via LibreOffice jika tersedia (opsional)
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


def detect_columns(ws, header_search_rows=(7, 8, 9, 10)):
    col_map = {}
    for r in header_search_rows:
        if r > ws.max_row:
            continue
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip().lower()
            if not val:
                continue
            letter = get_column_letter(c)
            if "aksesoris" in val or "asesoris" in val:
                col_map.setdefault("aksesoris", letter)
            elif "label" in val:
                col_map.setdefault("label", letter)
            elif "pondasi" in val or "fondasi" in val:
                col_map.setdefault("pondasi", letter)
            elif "full" in val or "keseluruhan" in val:
                col_map.setdefault("full", letter)

    # Fallback default B, C, D, E
    col_map.setdefault("aksesoris", "B")
    col_map.setdefault("label", "C")
    col_map.setdefault("pondasi", "D")
    col_map.setdefault("full", "E")
    return col_map


def cari_folder_id(root: Path, id_tiang: str) -> Path | None:
    target_norm = norm_id(id_tiang)
    if not target_norm:
        return None
    exact = root / id_tiang
    if exact.is_dir():
        return exact
    for p in root.iterdir():
        if p.is_dir() and target_norm in norm_id(p.name):
            return p
    return None


def pilih_foto_terbaik(root: Path, folder_id: Path | None, id_tiang: str, cat_key: str) -> Path | None:
    exts = {".jpg", ".jpeg", ".png", ".webp"}
    target_norm = norm_id(id_tiang)
    keywords = DEFAULT_KEYWORDS[cat_key]

    search_roots = [folder_id] if folder_id else [root]
    candidates = []

    for sr in search_roots:
        for p in sr.rglob("*"):
            if not p.is_file() or p.suffix.lower() not in exts:
                continue
            name_low = p.stem.lower()
            name_norm = norm_id(p.stem)

            if folder_id is None and target_norm not in name_norm:
                continue
            if any(kw in name_low for kw in keywords):
                candidates.append(p)

    if not candidates:
        return None
    candidates.sort(key=lambda f: f.stat().st_mtime, reverse=True)
    return candidates[0]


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
        self.title(f"Insert Foto Tiang (Batch & Manual ID) - {APP_VERSION}")
        self.geometry("760x580")

        self.excel_path = tk.StringVar()
        self.foto_dir = tk.StringVar()
        self.sheet_name = tk.StringVar(value="PHOTO TIANG 6m")
        self.start_row = tk.StringVar(value="10")
        self.mode = tk.StringVar(value="batch")

        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}
        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, padx=10, pady=10)

        ttk.Label(frm, text="Template Excel (.xlsx):").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.excel_path, width=58).grid(row=0, column=1, **pad)
        ttk.Button(frm, text="Pilih", command=self.pick_excel).grid(row=0, column=2, **pad)

        ttk.Label(frm, text="Folder Induk Foto:").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.foto_dir, width=58).grid(row=1, column=1, **pad)
        ttk.Button(frm, text="Pilih", command=self.pick_folder).grid(row=1, column=2, **pad)

        row2 = ttk.Frame(frm)
        row2.grid(row=2, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(row2, text="Nama Sheet:").pack(side="left")
        self.cmb_sheet = ttk.Combobox(row2, textvariable=self.sheet_name, width=28, values=["PHOTO TIANG 6m", "FOTO TIANG 7m", "FOTO TIANG 9m"])
        self.cmb_sheet.pack(side="left", padx=(4, 16))
        ttk.Label(row2, text="Baris Awal ID:").pack(side="left")
        ttk.Entry(row2, textvariable=self.start_row, width=8).pack(side="left", padx=4)

        row3 = ttk.Frame(frm)
        row3.grid(row=3, column=0, columnspan=3, sticky="w", **pad)
        ttk.Radiobutton(row3, text="Proses Semua ID di Sheet (Batch)", variable=self.mode, value="batch").pack(side="left", padx=(0, 16))
        ttk.Radiobutton(row3, text="Input ID Manual Saja", variable=self.mode, value="manual").pack(side="left")

        ttk.Label(frm, text="Input ID Manual (pisah enter / koma / spasi):").grid(row=4, column=0, columnspan=3, sticky="w", **pad)
        self.txt_manual = scrolledtext.ScrolledText(frm, height=5, width=84)
        self.txt_manual.grid(row=5, column=0, columnspan=3, sticky="ew", **pad)

        ttk.Button(frm, text="Jalankan & Simpan Output", command=self.start_worker).grid(row=6, column=0, columnspan=3, pady=8)

        ttk.Label(frm, text="Log Proses / Missing:").grid(row=7, column=0, columnspan=3, sticky="w", **pad)
        self.txt_log = scrolledtext.ScrolledText(frm, height=12, width=84, state="disabled")
        self.txt_log.grid(row=8, column=0, columnspan=3, sticky="nsew", **pad)

        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(8, weight=1)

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
                if self.sheet_name.get() not in sheets:
                    self.sheet_name.set(sheets[0])
                self.log(f"Sheet terdeteksi: {', '.join(sheets)}")
        except Exception as e:
            self.log(f"[WARN] Gagal baca daftar sheet langsung: {e}")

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

        try:
            start_row = int(self.start_row.get().strip())
        except ValueError:
            self.after(0, lambda: messagebox.showerror("Error", "Baris awal harus angka."))
            return

        if not excel_file.exists() or not foto_root.is_dir():
            self.after(0, lambda: messagebox.showerror("Error", "Pilih file Excel dan folder foto yang valid."))
            return

        tmp_root = Path(tempfile.mkdtemp(prefix="foto_tiang_"))
        try:
            wb, effective_excel = open_workbook_safe(excel_file, tmp_root)
        except Exception as e:
            self.after(
                0,
                lambda: messagebox.showerror(
                    "Error Buka Excel",
                    f"File Excel tidak bisa dibuka langsung oleh openpyxl.\n"
                    f"Buka dulu di Excel lalu Save As -> Excel Workbook (*.xlsx).\n\nDetail: {e}",
                ),
            )
            return

        if sheet not in wb.sheetnames:
            available = ", ".join(wb.sheetnames)
            self.after(0, lambda: messagebox.showerror("Error", f"Sheet '{sheet}' tidak ditemukan.\nSheet tersedia: {available}"))
            return

        ws = wb[sheet]
        col_map = detect_columns(ws)
        self.log(f"Mapping kolom ({sheet}): {col_map}")

        row_by_norm_id = {}
        for r in range(start_row, ws.max_row + 1):
            val = str(ws.cell(r, 1).value or "").strip()
            if val:
                row_by_norm_id[norm_id(val)] = (r, val)

        if self.mode.get() == "manual":
            manual_ids = parse_manual_ids(self.txt_manual.get("1.0", "end"))
            if not manual_ids:
                self.after(0, lambda: messagebox.showerror("Error", "Masukkan minimal 1 ID manual."))
                return
            targets = []
            next_row = ws.max_row + 1
            for mid in manual_ids:
                key = norm_id(mid)
                if key in row_by_norm_id:
                    targets.append((row_by_norm_id[key][0], row_by_norm_id[key][1]))
                else:
                    ws.cell(next_row, 1, mid)
                    targets.append((next_row, mid))
                    next_row += 1
        else:
            targets = [(r, val) for r, val in row_by_norm_id.values()]

        inserted = 0
        missing = 0

        for r, id_tiang in targets:
            folder_id = cari_folder_id(foto_root, id_tiang)
            row_h_pt = ws.row_dimensions[r].height or 120
            max_h_px = max(40, (row_h_pt - 8) / PX_TO_PT)

            for cat_key, col_letter in col_map.items():
                src = pilih_foto_terbaik(foto_root, folder_id, id_tiang, cat_key)
                if not src:
                    self.log(f"[MISS] {id_tiang} ({cat_key} -> {col_letter}): foto tidak cocok")
                    missing += 1
                    continue

                col_idx = openpyxl.utils.column_index_from_string(col_letter)
                col_w_chars = ws.column_dimensions[col_letter].width or 28
                max_w_px = max(40, col_w_chars * 7.2)

                safe = re.sub(r"[^A-Za-z0-9_-]", "_", f"{id_tiang}_{cat_key}_{r}")
                dst = tmp_root / f"{safe}.jpg"

                with Image.open(src) as im:
                    im = ImageOps.exif_transpose(im).convert("RGB")
                    im.thumbnail((int(max_w_px), int(max_h_px)))
                    im.save(dst, "JPEG", quality=80, optimize=True)

                ws.add_image(XLImage(str(dst)), f"{col_letter}{r}")
                inserted += 1

        out_path = effective_excel.with_name(f"{excel_file.stem}_output.xlsx")
        wb.save(out_path)
        self.log(f"SELESAI -> {out_path} | Foto masuk: {inserted} | Missing: {missing}")
        self.after(0, lambda: messagebox.showinfo("Selesai", f"Output tersimpan:\n{out_path}"))


if __name__ == "__main__":
    App().mainloop()
