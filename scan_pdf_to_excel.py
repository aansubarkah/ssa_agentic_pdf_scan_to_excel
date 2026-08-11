"""Convert scanned PDF pages to Excel using the OpenCode Go vision API."""
import base64
import json
import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import requests
import openpyxl

API_URL = "https://opencode.ai/zen/go/v1/chat/completions"
MODEL = "mimo-v2.5"
BATCH_SIZE = 5
DPI = 150
CONFIG_FILE = os.path.join(str(Path.home()), ".opencode_go_key")


def load_api_key():
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return f.read().strip()
    except FileNotFoundError:
        return ""


def save_api_key(key):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        f.write(key.strip())


def ensure_pymupdf():
    try:
        import pymupdf
    except ImportError:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "pymupdf"]
        )


def render_pdf_to_jpegs(pdf_path, tmp_dir, dpi=DPI):
    ensure_pymupdf()
    import pymupdf
    os.makedirs(tmp_dir, exist_ok=True)
    doc = pymupdf.open(pdf_path)
    results = []
    for i, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=dpi)
        out = os.path.join(tmp_dir, f"page_{i:04d}.jpg")
        pix.save(out)
        results.append((i, out))
    doc.close()
    return results


def make_batches(items, size=BATCH_SIZE):
    return [items[i:i + size] for i in range(0, len(items), size)]


def parse_llm_response(content):
    text = content.strip()
    if text.startswith("```"):
        first_nl = text.find("\n")
        if first_nl != -1:
            text = text[first_nl + 1:]
        if text.rstrip().endswith("```"):
            text = text.rstrip()[:-3]
    data = json.loads(text)
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        if "records" in data and isinstance(data["records"], list):
            return data["records"]
        for v in data.values():
            if isinstance(v, list):
                return v
        return [data]
    raise ValueError("Unexpected JSON structure")


def normalize_records(records, page_numbers):
    out = []
    for idx, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        page = rec.get("Page")
        if page is None:
            page = page_numbers[idx] if idx < len(page_numbers) else page_numbers[0]
            rec["Page"] = page
        out.append(rec)
    return out


def image_to_data_url(path):
    with open(path, "rb") as f:
        return "data:image/jpeg;base64," + base64.b64encode(f.read()).decode("ascii")


def build_payload(batch, columns):
    page_map = ", ".join(
        f"Gambar index-{i} = Halaman {page}" for i, (page, _) in enumerate(batch)
    )
    instruction = (
        "Baca setiap gambar halaman PDF di bawah. Ekstrak data menjadi JSON "
        "dengan format {\"records\": [{...}]}. Tiap record HARUS memiliki key "
        "\"Page\" (angka) berisi nomor halaman asal record. "
        f"Label halaman: {page_map}. "
        f"Kolom yang diminta: {', '.join(columns)}. "
        "Gunakan nilai kosong (\"\") bila tidak ditemukan. "
        "Kembalikan HANYA JSON murni tanpa markdown."
    )
    content = [{"type": "text", "text": instruction}]
    for _, path in batch:
        content.append({"type": "image_url", "image_url": {"url": image_to_data_url(path)}})
    return {
        "model": MODEL,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": "You extract tabular data from images as JSON."},
            {"role": "user", "content": content},
        ],
    }


def call_api(api_key, batch, columns):
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "HTTP-Referer": "https://opencode.ai/",
        "X-Title": "opencode",
    }
    page_numbers = [page for page, _ in batch]
    for attempt in range(2):
        payload = build_payload(batch, columns)
        if attempt == 1:
            payload["messages"][0]["content"] += " Output wajib HANYA JSON murni (tanpa markdown/code fence)."
        resp = requests.post(API_URL, headers=headers, json=payload, timeout=180)
        if resp.status_code >= 400:
            raise RuntimeError(f"API error {resp.status_code}: {resp.text[:300]}")
        content = resp.json()["choices"][0]["message"]["content"]
        try:
            records = parse_llm_response(content)
            return normalize_records(records, page_numbers)
        except ValueError:
            if attempt == 1:
                raise
    raise ValueError("LLM response was not valid JSON")


def write_excel(records, columns, output_path):
    extra = []
    for rec in records:
        for key in rec:
            if key not in columns and key != "Page" and key not in extra:
                extra.append(key)
    headers = ["Page"] + [c for c in columns if c != "Page"] + extra
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Output"
    ws.append(headers)
    for rec in records:
        row = [rec.get(h, "") for h in headers]
        ws.append(row)
    wb.save(output_path)


def run_pipeline(api_key, pdf_path, columns, tmp_dir, on_progress=None):
    if not api_key.strip():
        raise ValueError("API key kosong. Masukkan API key OpenCode Go terlebih dahulu.")
    if not columns:
        raise ValueError("Daftar kolom kosong. Tulis minimal satu kolom.")
    pdf_dir = os.path.dirname(os.path.abspath(pdf_path))
    stem = os.path.splitext(os.path.basename(pdf_path))[0]
    output_path = os.path.join(pdf_dir, f"{stem}_output.xlsx")

    pages = render_pdf_to_jpegs(pdf_path, tmp_dir)
    total = len(pages)
    if on_progress:
        on_progress(f"PDF berisi {total} halaman. Memulai proses...", 0.05)

    batches = make_batches(pages, BATCH_SIZE)
    all_records = []
    errors = []
    for i, batch in enumerate(batches, start=1):
        start_page = batch[0][0]
        end_page = batch[-1][0]
        try:
            records = call_api(api_key, batch, columns)
            all_records.extend(records)
        except Exception as exc:
            errors.append(f"Halaman {start_page}-{end_page}: {exc}")
        if on_progress:
            frac = 0.1 + (0.85 * (i / len(batches)))
            on_progress(f"Mengirim halaman {start_page}-{end_page} / {total} (batch {i}/{len(batches)})...", frac)

    write_excel(all_records, columns, output_path)
    if on_progress:
        on_progress("File Excel selesai dibuat.", 1.0)
    return {
        "output_path": output_path,
        "row_count": len(all_records),
        "errors": errors,
        "batch_count": len(batches),
    }


def create_desktop_shortcut(script_path, desktop_dir=None):
    if desktop_dir is None:
        desktop_dir = os.path.join(str(Path.home()), "Desktop")
    os.makedirs(desktop_dir, exist_ok=True)
    pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    bat_path = os.path.join(desktop_dir, "scan_pdf_to_excel.bat")
    with open(bat_path, "w", encoding="utf-8") as f:
        f.write(f'@echo off\r\nstart "" "{pythonw}" "{os.path.abspath(script_path)}"\r\n')
    lnk_path = os.path.join(desktop_dir, "scan_pdf_to_excel.lnk")
    try:
        ps = (
            f"$ws = New-Object -ComObject WScript.Shell; "
            f"$s = $ws.CreateShortcut('{lnk_path}'); "
            f"$s.TargetPath = '{pythonw}'; "
            f"$s.Arguments = '\"{os.path.abspath(script_path)}\"'; "
            f"$s.WorkingDirectory = '{os.path.dirname(os.path.abspath(script_path))}'; "
            f"$s.IconLocation = '{pythonw},0'; "
            f"$s.Save()"
        )
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True, capture_output=True)
        return lnk_path
    except Exception:
        return bat_path


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF Scan ke Excel (OpenCode Go)")
        self.geometry("640x360")
        self.resizable(False, False)
        self.pdf_path = None

        try:
            create_desktop_shortcut(os.path.abspath(__file__))
        except Exception:
            pass

        pad = {"padx": 10, "pady": 4}

        tk.Label(self, text="API Key OpenCode Go:").grid(row=0, column=0, sticky="w", **pad)
        self.api_var = tk.StringVar(value=load_api_key())
        ttk.Entry(self, textvariable=self.api_var, width=50).grid(row=0, column=1, **pad)
        ttk.Button(self, text="Simpan Key", command=self.save_key).grid(row=0, column=2, **pad)

        ttk.Button(self, text="Pilih PDF Scan...", command=self.choose_pdf).grid(row=1, column=0, sticky="w", **pad)
        self.pdf_label = tk.Label(self, text="Belum ada PDF dipilih", wraplength=460)
        self.pdf_label.grid(row=1, column=1, columnspan=2, sticky="w", **pad)

        tk.Label(self, text="Kolom (pisah koma):").grid(row=2, column=0, sticky="w", **pad)
        self.col_var = tk.StringVar(value="Tanggal, Deskripsi, Jumlah, Total")
        ttk.Entry(self, textvariable=self.col_var, width=50).grid(row=2, column=1, columnspan=2, sticky="w", **pad)

        self.process_btn = ttk.Button(self, text="Proses", command=self.process)
        self.process_btn.grid(row=3, column=1, sticky="w", **pad)

        self.progress = ttk.Progressbar(self, length=500, maximum=100)
        self.progress.grid(row=4, column=0, columnspan=3, **pad)
        self.status_var = tk.StringVar(value="Siap.")
        tk.Label(self, textvariable=self.status_var).grid(row=5, column=0, columnspan=3, sticky="w", **pad)

    def save_key(self):
        key = self.api_var.get().strip()
        if key:
            save_api_key(key)
            messagebox.showinfo("Tersimpan", "API key disimpan. Tidak perlu diisi ulang.")
        else:
            messagebox.showwarning("Kosong", "API key kosong.")

    def choose_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
        if path:
            self.pdf_path = path
            self.pdf_label.config(text=path)

    def process(self):
        api_key = self.api_var.get().strip()
        if not api_key:
            messagebox.showwarning("API Key", "Masukkan API key terlebih dahulu.")
            return
        if not self.pdf_path:
            messagebox.showwarning("PDF", "Pilih file PDF terlebih dahulu.")
            return
        columns = [c.strip() for c in self.col_var.get().split(",") if c.strip()]
        if not columns:
            messagebox.showwarning("Kolom", "Tulis daftar kolom terlebih dahulu.")
            return
        self.process_btn.config(state="disabled")
        self.progress["value"] = 0
        t = threading.Thread(target=self._worker, args=(api_key, self.pdf_path, columns), daemon=True)
        t.start()

    def _worker(self, api_key, pdf_path, columns):
        tmp_dir = os.path.join(os.path.dirname(os.path.abspath(pdf_path)), "_scan_tmp")
        try:
            result = run_pipeline(
                api_key, pdf_path, columns, tmp_dir,
                on_progress=self._progress,
            )
        except Exception as exc:
            self.after(0, lambda: self._finish_error(str(exc)))
            return
        self.after(0, lambda: self._finish(result))

    def _progress(self, message, fraction):
        self.after(0, lambda: self._set_progress(message, fraction))

    def _set_progress(self, message, fraction):
        self.status_var.set(message)
        self.progress["value"] = fraction * 100

    def _finish(self, result):
        self.process_btn.config(state="normal")
        msg = f"Selesai. {result['row_count']} baris → {result['output_path']}"
        if result["errors"]:
            msg += "\n\nError:\n" + "\n".join(result["errors"])
        messagebox.showinfo("Selesai", msg)

    def _finish_error(self, error):
        self.process_btn.config(state="normal")
        messagebox.showerror("Gagal", error)


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
