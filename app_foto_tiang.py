import re
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

from PIL import Image
import openpyxl
from openpyxl.drawing.image import Image as XLImage

KOLOM_MAP = {
    "B": ["aksesoris", "acc"],
    "C": ["label", "label tiang", "id tiang"],
    "D": ["pondasi", "fondasi"],
    "E": ["full", "keseluruhan", "full keseluruhan"],
}

PX_TO_PT = 0.75


def cari_folder_id(root: Path, id_tiang: str) -> Path | None:
    exact = root / id_tiang
    if exact.is_dir():
        return exact
    target = id_tiang.lower()
    for p in root.iterdir():
        if p.is_dir() and target in p.name.lower():
            return p
    return None


def pilih_foto_terbaik(folder: Path, keywords: list[str]) -> Path | None:
    exts = {".jpg", ".jpeg", ".png", ".webp"}
    candidates = []
    for p in folder.rglob("*"):
        if not p.is_file() or p.suffix.lower() not in exts:
            continue
        name = p.stem.lower()
        if any(kw in name for kw in keywords):
            candidates.append(p)
    if not candidates:
        return None
    candidates.sort(key=lambda f: f.stat().st_mtime, reverse=True)
    return candidates[0]


def parse_manual_ids(raw: str) -> list[str]:
    parts = re.split(r"[\s,;]+", raw.strip())
    result = []
    for item in parts:
        val = item.strip()
        if val and val not in result:
            result.append(val)
    return result


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Insert Foto Tiang (Batch & Manual ID)")
        self.geometry("720x540")

        self.excel_path = tk.StringVar()
        self.foto_dir = tk.StringVar()
        self.sheet_name = tk.StringVar(value="FOTO TIANG 7m")
        self.start_row = tk.StringVar(value="10")
        self.mode = tk.StringVar(value="batch")

        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, padx=10, pady=10)

        # File Excel
        ttk.Label(frm, text="Template Excel (.xlsx):").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.excel_path, width=56).grid(row=0, column=1, **pad)
        ttk.Button(frm, text="Pilih", command=self.pick_excel).grid(row=0, column=2, **pad)

        # Folder Foto
        ttk.Label(frm, text="Folder Induk Foto:").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.foto_dir, width=56).grid(row=1, column=1, **pad)
        ttk.Button(frm, text="Pilih", command=self.pick_folder).grid(row=1, column=2, **pad)

        # Sheet & Start Row
        row2 = ttk.Frame(frm)
        row2.grid(row=2, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(row2, text="Nama Sheet:").pack(side="left")
        ttk.Entry(row2, textvariable=self.sheet_name, width=24).pack(side="left", padx=(4, 16))
        ttk.Label(row2, text="Baris Awal ID:").pack(side="left")
        ttk.Entry(row2, textvariable=self.start_row, width=8).pack(side="left", padx=4)

        # Mode
        row3 = ttk.Frame(frm)
        row3.grid(row=3, column=0, columnspan=3, sticky="w", **pad)
        ttk.Radiobutton(row3, text="Proses Semua ID di Sheet (Batch)", variable=self.mode, value="batch").pack(side="left", padx=(0, 16))
        ttk.Radiobutton(row3, text="Input ID Manual Saja", variable=self.mode, value="manual").pack(side="left")

        # Manual IDs
        ttk.Label(frm, text="Input ID Manual (pisah enter / koma / spasi):").grid(row=4, column=0, columnspan=3, sticky="w", **pad)
        self.txt_manual = scrolledtext.ScrolledText(frm, height=5, width=80)
        self.txt_manual.grid(row=5, column=0, columnspan=3, sticky="ew", **pad)

        # Tombol Jalankan
        ttk.Button(frm, text="Jalankan & Simpan Output", command=self.start_worker).grid(row=6, column=0, columnspan=3, pady=8)

        # Log
        ttk.Label(frm, text="Log Proses / Missing:").grid(row=7, column=0, columnspan=3, sticky="w", **pad)
        self.txt_log = scrolledtext.ScrolledText(frm, height=11, width=80, state="disabled")
        self.txt_log.grid(row=8, column=0, columnspan=3, sticky="nsew", **pad)

        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(8, weight=1)

    def pick_excel(self):
        p = filedialog.askopenfilename(filetypes=[("Excel Workbook", "*.xlsx")])
        if p:
            self.excel_path.set(p)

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

        wb = openpyxl.load_workbook(excel_file)
        if sheet not in wb.sheetnames:
            self.after(0, lambda: messagebox.showerror("Error", f"Sheet '{sheet}' tidak ditemukan."))
            return
        ws = wb[sheet]

        # Peta ID -> baris yang sudah ada di sheet
        row_by_id = {}
        for r in range(start_row, ws.max_row + 1):
            val = str(ws.cell(r, 1).value or "").strip()
            if val:
                row_by_id[val] = r

        if self.mode.get() == "manual":
            manual_ids = parse_manual_ids(self.txt_manual.get("1.0", "end"))
            if not manual_ids:
                self.after(0, lambda: messagebox.showerror("Error", "Masukkan minimal 1 ID manual."))
                return
            targets = []
            next_row = ws.max_row + 1
            for mid in manual_ids:
                if mid in row_by_id:
                    targets.append((row_by_id[mid], mid))
                else:
                    # Jika belum ada di sheet, tambahkan di baris kosong berikutnya
                    ws.cell(next_row, 1, mid)
                    targets.append((next_row, mid))
                    next_row += 1
        else:
            targets = [(r, mid) for mid, r in row_by_id.items()]

        tmp_dir = excel_file.parent / "_resized_tmp"
        tmp_dir.mkdir(exist_ok=True)

        inserted = 0
        missing = 0

        for r, id_tiang in targets:
            folder_id = cari_folder_id(foto_root, id_tiang)
            if not folder_id:
                self.log(f"[MISS] {id_tiang}: folder tidak ditemukan")
                missing += 1
                continue

            row_h_pt = ws.row_dimensions[r].height or 120
            max_h_px = max(40, (row_h_pt - 8) / PX_TO_PT)

            for col_letter, keywords in KOLOM_MAP.items():
                src = pilih_foto_terbaik(folder_id, keywords)
                if not src:
                    self.log(f"[MISS] {id_tiang} ({col_letter}): foto tidak cocok")
                    missing += 1
                    continue

                col_w_chars = ws.column_dimensions[col_letter].width or 28
                max_w_px = max(40, col_w_chars * 7.2)

                safe = re.sub(r"[^A-Za-z0-9_-]", "_", f"{id_tiang}_{col_letter}")
                dst = tmp_dir / f"{safe}.jpg"

                with Image.open(src) as im:
                    im = im.convert("RGB")
                    im.thumbnail((int(max_w_px), int(max_h_px)))
                    im.save(dst, "JPEG", quality=80, optimize=True)

                ws.add_image(XLImage(str(dst)), f"{col_letter}{r}")
                inserted += 1

        out_path = excel_file.with_name(f"{excel_file.stem}_output.xlsx")
        wb.save(out_path)
        self.log(f"SELESAI -> {out_path} | Foto masuk: {inserted} | Missing: {missing}")
        self.after(0, lambda: messagebox.showinfo("Selesai", f"Output tersimpan:\n{out_path}"))


if __name__ == "__main__":
    App().mainloop()
