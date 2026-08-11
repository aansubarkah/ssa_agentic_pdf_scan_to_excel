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
