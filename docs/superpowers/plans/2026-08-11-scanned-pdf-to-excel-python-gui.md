# Scanned PDF -> Excel via OpenCode Go (Python GUI) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Satu file `scan_pdf_to_excel.py` (tkinter GUI) yang mengubah PDF hasil scan menjadi Excel: render tiap halaman ke JPEG, kirim batch gambar ke model `mimo-v2.5` di OpenCode Go API, gabungkan JSON menjadi `.xlsx` di folder PDF, lengkap dengan progress bar dan shortcut desktop.

**Architecture:** Single-file Python. Semua logika inti berupa fungsi murni modul-level yang dapat diuji (config/key, render PDF, batching, parse JSON, API call, Excel, shortcut); lapisan GUI tkinter memanggil `run_pipeline()` di thread terpisah. Program auto-install `pymupdf` saat pertama jalan.

**Tech Stack:** Python 3.11, tkinter (GUI), PyMuPDF (`fitz`), `requests`, `openpyxl`, `Pillow` (opsional), `pytest` (testing).

## Global Constraints

- Satu file deliverable: `scan_pdf_to_excel.py` (modul boleh di-import oleh test tanpa menjalankan GUI).
- API: `POST https://opencode.ai/zen/go/v1/chat/completions`, model `mimo-v2.5`, `Authorization: Bearer <key>`, `response_format: { "type": "json_object" }`.
- Output Excel: `<nama_pdf>_output.xlsx` di folder yang SAMA dengan PDF. Sheet `Output`. Header = `Page` (kolom wajib, posisi pertama) + kolom user (urutan input) + kolom ekstra.
- API key disimpan di `C:\Users\<user>\.opencode_go_key` (file teks, module constant `CONFIG_FILE`).
- Batch: 5 halaman per request, sequential.
- Tiap record JSON WAJIB memiliki key `Page` (nomor halaman 1-based).
- Shortcut: `.bat` + `.lnk` di Desktop user, dibuat otomatis bila belum ada.
- Tanpa comment dalam kode (kecuali docstring singkat).
- Dependensi: `requests`, `openpyxl`, `pillow` sudah terpasang; `pymupdf` dan `pytest` perlu diinstall.

---

### Task 1: Setup & scaffolding — config, API key storage, `ensure_pymupdf`

**Files:**
- Create: `scan_pdf_to_excel.py`
- Create: `tests/test_scan_pdf_to_excel.py`
- Create: `.gitignore` (sudah ada — tambahkan `.xlsx` dan temp jika perlu)

**Interfaces:**
- Produces:
  - `CONFIG_FILE: str`
  - `API_URL = "https://opencode.ai/zen/go/v1/chat/completions"`
  - `MODEL = "mimo-v2.5"`
  - `BATCH_SIZE = 5`
  - `DPI = 150`
  - `load_api_key() -> str` (kembalikan `""` jika file tak ada)
  - `save_api_key(key: str) -> None`
  - `ensure_pymupdf() -> None` (import `fitz`; jika `ImportError`, jalankan `pip install pymupdf` via `subprocess` dengan `sys.executable`)

- [ ] **Step 1: Install dev dependencies**

Run:
```bash
python -m pip install pytest pymupdf
```

- [ ] **Step 2: Write failing tests**

```python
# tests/test_scan_pdf_to_excel.py
import os
import pytest

import scan_pdf_to_excel as m


def test_module_constants():
    assert m.API_URL == "https://opencode.ai/zen/go/v1/chat/completions"
    assert m.MODEL == "mimo-v2.5"
    assert m.BATCH_SIZE == 5
    assert m.DPI == 150
    assert m.CONFIG_FILE.endswith(".opencode_go_key")


def test_save_and_load_api_key(tmp_path, monkeypatch):
    monkeypatch.setattr(m, "CONFIG_FILE", str(tmp_path / "key"))
    m.save_api_key("sk-abc123")
    assert m.load_api_key() == "sk-abc123"
    assert (tmp_path / "key").read_text(encoding="utf-8") == "sk-abc123"


def test_load_api_key_missing(tmp_path, monkeypatch):
    monkeypatch.setattr(m, "CONFIG_FILE", str(tmp_path / "does_not_exist"))
    assert m.load_api_key() == ""


def test_ensure_pymupdf_installed():
    m.ensure_pymupdf()
    import fitz
    assert hasattr(fitz, "open")
```

- [ ] **Step 3: Run tests to verify they fail**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'scan_pdf_to_excel'`

- [ ] **Step 4: Write minimal implementation**

```python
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
        import fitz
    except ImportError:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "pymupdf"]
        )
```

- [ ] **Step 5: Run tests to verify they pass**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -v`
Expected: PASS (4 passed)

- [ ] **Step 6: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: scaffold module with API key storage and pymupdf check"
```

---

### Task 2: Render PDF pages to JPEG with page numbers

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Consumes: `ensure_pymupdf()`
- Produces: `render_pdf_to_jpegs(pdf_path: str, tmp_dir: str, dpi: int = DPI) -> list[tuple[int, str]]` — list of `(page_number, jpeg_file_path)`; page_number 1-based; JPEG disimpan di `tmp_dir` sebagai `page_0001.jpg` dst. Memanggil `ensure_pymupdf()` dulu.

- [ ] **Step 1: Write failing test**

```python
def test_render_pdf_to_jpegs(tmp_path, monkeypatch):
    monkeypatch.setattr(m, "ensure_pymupdf", lambda: None)
    import fitz
    pdf_path = tmp_path / "sample.pdf"
    doc = fitz.open()
    for i in range(3):
        page = doc.new_page()
        page.insert_text((72, 72), f"Page {i+1}")
    doc.save(str(pdf_path))
    doc.close()

    jpegs = m.render_pdf_to_jpegs(str(pdf_path), str(tmp_path / "img"))
    assert len(jpegs) == 3
    assert [p for p, _ in jpegs] == [1, 2, 3]
    for _, path in jpegs:
        assert os.path.exists(path)
        assert path.endswith(".jpg")
    # page files ordered
    assert os.path.basename(jpegs[0][1]) == "page_0001.jpg"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_render_pdf_to_jpegs -v`
Expected: FAIL — `AttributeError: module 'scan_pdf_to_excel' has no attribute 'render_pdf_to_jpegs'`

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py`:

```python
def render_pdf_to_jpegs(pdf_path, tmp_dir, dpi=DPI):
    import fitz
    os.makedirs(tmp_dir, exist_ok=True)
    doc = fitz.open(pdf_path)
    results = []
    for i, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=dpi)
        out = os.path.join(tmp_dir, f"page_{i:04d}.jpg")
        pix.save(out)
        results.append((i, out))
    doc.close()
    return results
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_render_pdf_to_jpegs -v`
Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: render PDF pages to JPEG with page numbers"
```

---

### Task 3: Batch splitting

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Produces: `make_batches(items: list, size: int = BATCH_SIZE) -> list[list]`

- [ ] **Step 1: Write failing test**

```python
def test_make_batches():
    pages = [(1, "a"), (2, "b"), (3, "c"), (4, "d"), (5, "e"), (6, "f"), (7, "g")]
    batches = m.make_batches(pages)
    assert len(batches) == 2
    assert len(batches[0]) == 5
    assert len(batches[1]) == 2
    assert batches[1][0] == (6, "f")


def test_make_batches_custom_size():
    pages = list(range(1, 12))
    batches = m.make_batches(pages, size=4)
    assert [len(b) for b in batches] == [4, 4, 3]
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k make_batches -v`
Expected: FAIL — no attribute `make_batches`

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py`:

```python
def make_batches(items, size=BATCH_SIZE):
    return [items[i:i + size] for i in range(0, len(items), size)]
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k make_batches -v`
Expected: PASS (2 passed)

- [ ] **Step 5: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: add batch splitting helper"
```

---

### Task 4: LLM response parsing & record normalization

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Produces:
  - `parse_llm_response(content: str) -> list[dict]` — strip code fence jika ada, `json.loads`, ambil `records` (list of dict). Jika `records` tidak ada tapi ada dict top-level dengan list, coba ambil list pertama; jika bukan list, bungkus `[dict]`. Jika JSON rusak → raise `ValueError`.
  - `normalize_records(records: list[dict], page_numbers: list[int]) -> list[dict]` — pastikan tiap record punya key `"Page"`; jika tidak ada, isi dari `page_numbers[record_index]` bila dalam range, else `page_numbers[0]`.

- [ ] **Step 1: Write failing tests**

```python
def test_parse_llm_response_fenced_json():
    content = '```json\n{"records": [{"Page": 1, "A": "x"}]}\n```'
    assert m.parse_llm_response(content) == [{"Page": 1, "A": "x"}]


def test_parse_llm_response_plain():
    content = '{"records": [{"Page": 1}, {"Page": 2}]}'
    assert len(m.parse_llm_response(content)) == 2


def test_parse_llm_response_no_records_key():
    content = '{"rows": [{"Page": 1, "B": "y"}]}'
    assert m.parse_llm_response(content) == [{"Page": 1, "B": "y"}]


def test_parse_llm_response_invalid_raises():
    with pytest.raises(ValueError):
        m.parse_llm_response("not json at all")


def test_normalize_records_fills_page():
    records = [{"A": "1"}, {"A": "2", "Page": 9}]
    norm = m.normalize_records(records, [3, 4])
    assert norm[0]["Page"] == 3
    assert norm[1]["Page"] == 9


def test_normalize_records_out_of_range():
    records = [{"A": "1"}, {"A": "2"}, {"A": "3"}]
    norm = m.normalize_records(records, [7])
    assert all(r["Page"] == 7 for r in norm)
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k "parse_llm or normalize_records" -v`
Expected: FAIL — no such attributes

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py`:

```python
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
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k "parse_llm or normalize_records" -v`
Expected: PASS (6 passed)

- [ ] **Step 5: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: parse and normalize LLM JSON records"
```

---

### Task 5: API call (multi-image payload + request + retry)

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Consumes: `parse_llm_response`, `normalize_records`, `BATCH_SIZE`
- Produces:
  - `image_to_data_url(path: str) -> str`
  - `build_payload(batch: list[tuple[int, str]], columns: list[str]) -> dict`
  - `call_api(api_key: str, batch: list[tuple[int, str]], columns: list[str], session: requests.Session | None = None) -> list[dict]`
    - Satu request per batch; `response_format` json_object; multi-image via `messages[1].content` list dengan `image_url`.
    - Page label dikirim dalam teks instruksi: "Gambar index-0 = Halaman N, ...".
    - HTTP status >= 400 → raise `RuntimeError(f"API error {status}: {body[:300]}")`.
    - JSON rusak → retry 1x dengan prompt penekanan JSON murni (kirim ulang, `strict=True` di prompt). Jika masih rusak → raise `ValueError`.
    - Return: `normalize_records(parse_llm_response(content), page_numbers)`.

- [ ] **Step 1: Write failing tests**

```python
def test_image_to_data_url(tmp_path):
    img = tmp_path / "x.jpg"
    img.write_bytes(b"\xff\xd8\xff\xe0jpegdata")
    url = m.image_to_data_url(str(img))
    assert url.startswith("data:image/jpeg;base64,")
    assert base64.b64decode(url.split(",", 1)[1]) == b"\xff\xd8\xff\xe0jpegdata"


def test_build_payload_contains_images_and_columns():
    batch = [(1, "f1.jpg"), (2, "f2.jpg")]
    payload = m.build_payload(batch, ["Tanggal", "Jumlah"])
    assert payload["model"] == m.MODEL
    assert payload["response_format"] == {"type": "json_object"}
    assert len(payload["messages"]) == 2
    user_content = payload["messages"][1]["content"]
    texts = [c for c in user_content if c["type"] == "text"]
    images = [c for c in user_content if c["type"] == "image_url"]
    assert len(images) == 2
    assert "Tanggal" in texts[0]["text"]
    assert "Halaman 1" in texts[0]["text"]
    assert "Halaman 2" in texts[0]["text"]


def test_call_api_success(monkeypatch, tmp_path):
    batch = [(1, str(tmp_path / "a.jpg")), (2, str(tmp_path / "b.jpg"))]
    for p, f in batch:
        with open(f, "wb") as fh:
            fh.write(b"\xff\xd8\xff\xe0data")

    class FakeResp:
        status_code = 200
        def json(self):
            return {"choices": [{"message": {"content": '{"records":[{"Page":1,"Jumlah":"10"},{"Page":2,"Jumlah":"20"}]}'}}]}

    def fake_post(url, headers=None, json=None, timeout=None):
        assert url == m.API_URL
        assert headers["Authorization"] == "Bearer sk-123"
        assert json["model"] == m.MODEL
        return FakeResp()

    monkeypatch.setattr(m.requests, "post", fake_post)
    records = m.call_api("sk-123", batch, ["Jumlah"])
    assert records == [{"Page": 1, "Jumlah": "10"}, {"Page": 2, "Jumlah": "20"}]


def test_call_api_http_error(monkeypatch, tmp_path):
    class FakeResp:
        status_code = 401
        text = "unauthorized"
    monkeypatch.setattr(m.requests, "post", lambda *a, **k: FakeResp())
    with pytest.raises(RuntimeError):
        m.call_api("bad", [(1, str(tmp_path / "a.jpg"))], ["X"])


def test_call_api_retry_on_bad_json(monkeypatch, tmp_path):
    img = tmp_path / "a.jpg"
    img.write_bytes(b"\xff\xd8\xff\xe0data")
    calls = []

    class FakeResp:
        status_code = 200
        def __init__(self, content):
            self._content = content
        def json(self):
            return {"choices": [{"message": {"content": self._content}}]}

    def fake_post(url, headers=None, json=None, timeout=None):
        calls.append(json)
        if len(calls) == 1:
            return FakeResp("not json")
        return FakeResp('{"records":[{"Page":1,"X":"ok"}]}')

    monkeypatch.setattr(m.requests, "post", fake_post)
    records = m.call_api("sk", [(1, str(img))], ["X"])
    assert len(calls) == 2
    assert records == [{"Page": 1, "X": "ok"}]
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k "image_to_data_url or build_payload or call_api" -v`
Expected: FAIL — missing attributes/functions

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py`:

```python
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
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k "image_to_data_url or build_payload or call_api" -v`
Expected: PASS (5 passed)

- [ ] **Step 5: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: multi-image API call with JSON retry"
```

---

### Task 6: Excel output

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Consumes: `normalize_records`
- Produces: `write_excel(records: list[dict], columns: list[str], output_path: str) -> None`
  - Header order: `Page` pertama, lalu kolom user (urutan input), lalu kolom ekstra (muncul dari records, diurutkan, tanpa duplikat).
  - Tiap record → 1 baris; cell kosong untuk key yang tak ada.

- [ ] **Step 1: Write failing test**

```python
def test_write_excel_headers_and_rows(tmp_path):
    records = [
        {"Page": 1, "Tanggal": "01/04", "Jumlah": "100", "Bonus": "5"},
        {"Page": 1, "Tanggal": "02/04", "Jumlah": "200"},
    ]
    out = str(tmp_path / "out.xlsx")
    m.write_excel(records, ["Tanggal", "Jumlah"], out)
    wb = openpyxl.load_workbook(out)
    ws = wb["Output"]
    headers = [c.value for c in ws[1]]
    assert headers == ["Page", "Tanggal", "Jumlah", "Bonus"]
    assert ws.max_row == 3
    assert ws.cell(row=2, column=1).value == 1
    assert ws.cell(row=2, column=3).value == "100"
    assert ws.cell(row=3, column=2).value == "02/04"
    assert ws.cell(row=3, column=4).value is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_write_excel_headers_and_rows -v`
Expected: FAIL — no attribute `write_excel`

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py`:

```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_write_excel_headers_and_rows -v`
Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: write combined records to Excel"
```

---

### Task 7: Pipeline orchestration `run_pipeline`

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Consumes: `render_pdf_to_jpegs`, `make_batches`, `call_api`, `write_excel`, `normalize_records`
- Produces:
  - `run_pipeline(api_key: str, pdf_path: str, columns: list[str], tmp_dir: str, on_progress: callable | None = None) -> dict`
    - `on_progress(message: str, fraction: float)` dipanggil: render selesai (0.05), tiap batch (dari 0.1 → 0.95), excel selesai (1.0).
    - Return: `{"output_path": str, "row_count": int, "errors": list[str], "batch_count": int}`.
    - Output path = `<pdf_dir>/<pdf_stem>_output.xlsx`.
    - Batch error ditangkap, dicatat di `errors`, lanjut batch berikutnya.

- [ ] **Step 1: Write failing test**

```python
def test_run_pipeline(tmp_path, monkeypatch):
    import fitz
    pdf_path = tmp_path / "scan.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "hello")
    doc.save(str(pdf_path))
    doc.close()

    fake_records = [{"Page": 1, "Jumlah": "99"}]
    monkeypatch.setattr(m, "render_pdf_to_jpegs", lambda *a, **k: [(1, "x.jpg")])
    monkeypatch.setattr(m, "make_batches", lambda items, size=5: [items])
    monkeypatch.setattr(m, "call_api", lambda *a, **k: fake_records)
    events = []
    result = m.run_pipeline(
        "sk", str(pdf_path), ["Jumlah"], str(tmp_path / "tmp"),
        on_progress=lambda msg, f: events.append((msg, f)),
    )
    assert result["row_count"] == 1
    assert result["errors"] == []
    assert os.path.exists(result["output_path"])
    assert result["output_path"] == str(tmp_path / "scan_output.xlsx")
    assert events and events[-1][1] == 1.0


def test_run_pipeline_continues_on_batch_error(tmp_path, monkeypatch):
    def boom(*a, **k):
        raise RuntimeError("batch failed")
    monkeypatch.setattr(m, "call_api", boom)
    monkeypatch.setattr(m, "render_pdf_to_jpegs", lambda *a, **k: [(1, "a"), (2, "b")])
    result = m.run_pipeline("sk", "x.pdf", ["A"], str(tmp_path / "tmp"))
    assert len(result["errors"]) == 1
    assert "batch failed" in result["errors"][0]
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k run_pipeline -v`
Expected: FAIL — no attribute `run_pipeline`

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py`:

```python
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
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py -k run_pipeline -v`
Expected: PASS (2 passed)

- [ ] **Step 5: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: orchestrate full pipeline with progress callbacks"
```

---

### Task 8: Desktop shortcut creation

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Produces: `create_desktop_shortcut(script_path: str, desktop_dir: str | None = None) -> str`
  - `desktop_dir` default = `os.path.join(Path.home(), "Desktop")` (test meng-override).
  - Buat `<desktop_dir>/scan_pdf_to_excel.bat` berisi perintah menjalankan `pythonw <script_path>`.
  - Buat `<desktop_dir>/scan_pdf_to_excel.lnk` via PowerShell COM (best effort; jika gagal, tetap kembalikan path `.bat`).
  - Return path `.lnk` (atau `.bat` bila lnk gagal).
  - Lokasi `pythonw` = `os.path.join(os.path.dirname(sys.executable), "pythonw.exe")`.

- [ ] **Step 1: Write failing test**

```python
def test_create_desktop_shortcut_bat(tmp_path, monkeypatch):
    script = str(tmp_path / "scan_pdf_to_excel.py")
    Path(script).write_text("", encoding="utf-8")
    desktop = tmp_path / "Desktop"
    desktop.mkdir()
    result = m.create_desktop_shortcut(script, str(desktop))
    bat = desktop / "scan_pdf_to_excel.bat"
    assert bat.exists()
    content = bat.read_text(encoding="utf-8")
    assert "pythonw" in content
    assert script in content
    assert result == str(desktop / "scan_pdf_to_excel.lnk") or result == str(bat)
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_create_desktop_shortcut_bat -v`
Expected: FAIL — no attribute `create_desktop_shortcut`

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py`:

```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_create_desktop_shortcut_bat -v`
Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: create desktop shortcut on first run"
```

---

### Task 9: GUI (tkinter) wiring

**Files:**
- Modify: `scan_pdf_to_excel.py`
- Modify: `tests/test_scan_pdf_to_excel.py`

**Interfaces:**
- Consumes: `load_api_key`, `save_api_key`, `run_pipeline`, `create_desktop_shortcut`
- Produces:
  - `class App(tk.Tk)`:
    - Widget: field API key (`ttk.Entry`), tombol "Simpan Key", tombol "Pilih PDF", label path PDF, input kolom (`ttk.Entry`), tombol "Proses", `ttk.Progressbar`, label status.
    - API key pre-filled dari `load_api_key()`; menyimpan via `save_api_key`.
    - `process()`: validasi, jalankan `run_pipeline` di `threading.Thread`, update progress via `self.after`/queue, tampilkan `messagebox.showinfo` saat selesai (dengan jumlah baris & errors) dan buka Excel jika diminta.
    - Shortcut dibuat di `App.__init__` (best effort, satu kali).
  - `main()` → membuat `App`, `app.mainloop()`.

- [ ] **Step 1: Write test that module imports and GUI class exists**

```python
def test_app_class_exists():
    assert hasattr(m, "App")
    assert hasattr(m, "main")
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_app_class_exists -v`
Expected: FAIL — no attribute `App`

- [ ] **Step 3: Write implementation**

Add to `scan_pdf_to_excel.py` (setelah semua fungsi di atas):

```python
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
```

- [ ] **Step 4: Run test to verify it passes**

Run: `python -m pytest tests/test_scan_pdf_to_excel.py::test_app_class_exists -v`
Expected: PASS

- [ ] **Step 5: Smoke-test GUI opens**

Run: `python -c "import scan_pdf_to_excel as m; print(m.API_URL, m.MODEL)"`
Expected: prints URL and model. (Jangan buka window di sesi ini.)

- [ ] **Step 6: Commit**

```bash
git add scan_pdf_to_excel.py tests/test_scan_pdf_to_excel.py
git commit -m "feat: add tkinter GUI wiring"
```

---

### Task 10: Full test run + manual verification

**Files:**
- Modify: `tests/test_scan_pdf_to_excel.py` (tambahan end-to-end dengan fake API)

**Interfaces:**
- Consumes: semua fungsi

- [ ] **Step 1: Add end-to-end test with fake API + real Excel check**

```python
def test_end_to_end_with_fake_api(tmp_path, monkeypatch):
    import fitz
    pdf_path = tmp_path / "invoice.pdf"
    doc = fitz.open()
    for i in range(6):
        p = doc.new_page()
        p.insert_text((72, 72), f"row {i}")
    doc.save(str(pdf_path))
    doc.close()

    calls = {"n": 0}
    original = m.render_pdf_to_jpegs

    def fake_call(api_key, batch, columns):
        calls["n"] += 1
        return [{"Page": p, "Tanggal": f"2024-01-{p:02d}", "Jumlah": str(p * 10)} for p, _ in batch]

    monkeypatch.setattr(m, "call_api", fake_call)
    result = m.run_pipeline("sk", str(pdf_path), ["Tanggal", "Jumlah"], str(tmp_path / "tmp"))
    assert calls["n"] == 2  # 6 pages / batch 5 -> 2 requests
    assert result["row_count"] == 6
    assert result["errors"] == []
    wb = openpyxl.load_workbook(result["output_path"])
    ws = wb["Output"]
    assert [c.value for c in ws[1]] == ["Page", "Tanggal", "Jumlah"]
    assert ws.max_row == 7
```

- [ ] **Step 2: Run all tests**

Run: `python -m pytest tests/ -v`
Expected: ALL PASS (17 passed)

- [ ] **Step 3: Commit**

```bash
git add tests/test_scan_pdf_to_excel.py
git commit -m "test: add end-to-end pipeline test"
```

- [ ] **Step 4: Manual verification by user**

Jalankan: `python scan_pdf_to_excel.py`
Verify di GUI:
1. API key terisi otomatis dari `~/.opencode_go_key` (atau isi & klik Simpan)
2. Pilih salah satu PDF scan di folder (mis. `564206265-eStatement.pdf`)
3. Klik Proses — progress bar berjalan per batch
4. Muncul popup selesai; file `<pdf>_output.xlsx` muncul di folder yang sama
5. Shortcut `scan_pdf_to_excel.lnk` ada di Desktop; jalankan untuk membuka program

---

## Self-Review Notes

- **Spec coverage:** semua 11 poin desain tercakup: API key persist (Task 1), pilih PDF (GUI, Task 9), input kolom (GUI), PDF→JPEG + nomor halaman (Task 2), multi-image API (Task 5), key `Page` wajib (Task 4), gabung JSON→Excel (Task 6), Excel di folder PDF (Task 7), progress bar (Task 7 + GUI), shortcut desktop (Task 8).
- **Type consistency:** `render_pdf_to_jpegs` mengembalikan `list[tuple[int, str]]`; `make_batches`, `call_api`, `run_pipeline` konsisten menggunakannya. `on_progress(message: str, fraction: float)` dipakai sama di Task 7 dan GUI.
