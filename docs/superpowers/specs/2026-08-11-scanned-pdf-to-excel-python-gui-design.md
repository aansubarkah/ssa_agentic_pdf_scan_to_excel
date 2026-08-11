# Scanned PDF -> Excel via OpenCode Go (Python GUI) — Design Spec

**Date:** 2026-08-11
**Status:** Approved by user (design)

## Goal

Satu file `scan_pdf_to_excel.py` (Python + tkinter GUI) yang memungkinkan user:

1. Input API Key OpenCode Go dan menyimpannya agar tidak perlu input ulang
2. Pilih PDF hasil scan (via file dialog)
3. Menulis daftar kolom yang diinginkan
4. Tiap halaman PDF di-convert jadi JPEG
5. Tiap JPEG dikirim ke `https://opencode.ai/zen/go/v1` model `mimo-v2.5`
   untuk dibaca dan dikembalikan sebagai JSON. Multi-image: beberapa JPEG
   dikirim sekaligus dalam SATU request.
6. Tiap JPEG diberi nomor halaman sesuai urutan halaman PDF
7. Info nomor halaman dikirim ke AI agar dikembalikan sebagai key `Page`
   (value: nomor halaman) dalam JSON, menjadi kolom wajib dalam Excel
8. JSON digabungkan menjadi 1 file Excel
9. File Excel otomatis dibuat di folder yang sama dengan PDF
10. Progress bar
11. Shortcut di desktop agar program mudah dipanggil

## Stack & Dependensi

- Python 3.11 (terpasang di mesin)
- tkinter (GUI, bawaan Python)
- PyMuPDF (`fitz`) — render PDF -> JPEG (~150 DPI). **Belum terpasang**, auto-install saat pertama kali program dijalankan.
- `requests` — panggil API (terpasang)
- `openpyxl` — bangun `.xlsx` (terpasang)
- `Pillow` — konversi/penanganan gambar (terpasang, digunakan opsional)

## Komponen UI (tkinter)

- Field **API Key** + tombol **Simpan Key**
  - Key dibaca dari `C:\Users\<user>\.opencode_go_key` bila ada (pre-filled)
  - Tombol Simpan menulis key ke file tersebut
- Tombol **Pilih PDF** -> `filedialog.askopenfilename` (filter `*.pdf`)
- Input **Kolom** (satu baris, pisah koma, mis. `Tanggal, Deskripsi, Jumlah, Total`)
- Tombol **Proses** — menjalankan pipeline di thread terpisah (UI tidak freeze)
- **Progress bar** (`ttk.Progressbar`) + label status:
  - `Menyiapkan halaman...` (render PDF -> JPEG)
  - `Mengirim halaman X-Y / N...` (per batch)
  - Ringkasan akhir: jumlah baris, error per batch

## API Contract

- Endpoint: `POST https://opencode.ai/zen/go/v1/chat/completions`
- Model: `mimo-v2.5`
- Auth: `Authorization: Bearer <API Key>`
- Header best effort: `HTTP-Referer: https://opencode.ai/`, `X-Title: opencode`
- Payload:
  - `model: "mimo-v2.5"`
  - `response_format: { "type": "json_object" }`
  - `messages`: system + user
    - system: instruksi ekstraksi (tabel/data dari gambar), output JSON murni,
      tiap record WAJIB punya key `Page` (nomor halaman gambar asal),
      kolom mengikuti daftar user; nilai kosong -> string kosong
    - user: daftar kolom yang diinginkan + array `image_url` (data URL JPEG)
      dengan keterangan urutan & nomor halaman tiap gambar
  - Output: `choices[0].message.content` -> JSON string:
    `{ "records": [ { "Page": 1, ...kolom... }, ... ] }`

## Data Flow

1. User isi API key (opsional, ter-save), pilih PDF, tulis kolom, klik **Proses**
2. Program cek `pymupdf` terpasang; bila tidak, jalankan `pip install pymupdf`
3. PyMuPDF render tiap halaman -> JPEG (RGB, ~150 DPI) di folder temp,
   diberi label nomor halaman (1-based, urutan dokumen)
4. Halaman dipecah menjadi **batch 5 halaman**
5. Tiap batch -> **1 request** API (multi-image, sequential antar batch)
6. Parse respons JSON (strip code fence bila ada)
   - `records` -> list of dict; tiap dict = 1 baris Excel
   - Pastikan key `Page` ada (set dari nomor halaman jika AI lupa)
7. Gabung semua records -> 1 worksheet:
   - Header = kolom user (urutan input) + `Page` di posisi pertama
   - Kolom ekstra dari JSON dipertahankan sebagai kolom tambahan (di akhir)
8. Simpan `<nama_pdf>_output.xlsx` di folder yang sama dengan PDF
   (folder PDF, bukan folder script)

## Batch Size

- Default **5 halaman per batch** (1 request per batch), sequential.
- Menjaga konteks antar halaman, aman untuk token limit, dan tetap hemat
  dibanding 1 halaman per request.

## Error Handling

- Per-request: simpan pesan error, lanjut ke batch berikutnya
- JSON malformed: retry 1x dengan prompt penekanan JSON murni
- Network/HTTP error (termasuk CORS/status >= 400): tampilkan pesan jelas
- Ringkasan akhir menampilkan daftar batch yang gagal
- API key kosong -> error sebelum proses dimulai

## Output Excel

- Nama file: `<nama_pdf>_output.xlsx` (di folder yang sama dengan PDF)
- Sheet pertama: `Output`
- Header row: `Page` (kolom wajib, posisi pertama) + kolom user (urutan input)
  + kolom ekstra (bila ada)

## Shortcut Desktop

- Saat program dijalankan pertama kali (atau tombol buat shortcut),
  script membuat `scan_pdf_to_excel.bat` + `.lnk` di Desktop user:
  - `.bat` berisi perintah menjalankan `pythonw <abs path script>`
  - `.lnk` dibuat via PowerShell COM (`WScript.Shell`)
- Shortcut dibuat otomatis bila belum ada

## Non-Goals

- Tidak ada autentikasi tambahan
- Tanpa test suite otomatis (single-file GUI tool)
- Tidak mendukung PDF digital (yang sudah punya text layer) secara khusus —
  vision model membaca gambar halaman apa pun
