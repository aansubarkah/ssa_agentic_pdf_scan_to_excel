# Scanned PDF -> Excel via OpenCode Go (Single HTML File) — Design Spec

**Date:** 2026-08-11
**Status:** Approved by user

## Goal

Satu file `index.html` (HTML + JS inline) yang memungkinkan user:

1. Input API key OpenCode Go
2. Upload PDF hasil scan
3. Menulis daftar kolom yang diinginkan
4. Tiap halaman PDF di-convert jadi JPEG
5. Tiap JPEG dikirim ke `https://opencode.ai/zen/go/v1` model `mimo-v2.5`
   untuk dibaca dan dikembalikan sebagai JSON
6. JSON digabungkan menjadi 1 file Excel
7. Tombol download Excel
8. Progress bar

## Stack

- Single file HTML, semua dependensi via CDN:
  - `pdf.js` (Mozilla) — render PDF -> canvas -> JPEG (data URL)
  - `SheetJS (xlsx)` CDN — bangun & unduh `.xlsx`
- Tidak ada server / backend requirement (pure client-side).
- Berlari dari `file://` maupun server statis.

## API Contract

- Endpoint: `POST https://opencode.ai/zen/go/v1/chat/completions`
- Model: `mimo-v2.5`
- Auth: `Authorization: Bearer <API Key>`
- Header tambahan (best effort): `HTTP-Referer: https://opencode.ai/`, `X-Title: opencode`
- Payload:
  - `model: "mimo-v2.5"`
  - `response_format: { type: "json_object" }`
  - `messages`: system + user; user berisi `image_url` (data URL JPEG) + instruksi
  - Kolom hasil: dari daftar user + `Page` (nomor halaman, ditambahkan otomatis)
- Response: `choices[0].message.content` — JSON string berbentuk:
  `{ "records": [ { ...kolom... } ] }`

## Data Flow

1. User isi API key, pilih file PDF, tulis kolom (pisah koma).
2. Klik tombol **Proses**.
3. pdf.js render tiap halaman -> canvas -> JPEG data URL (~150 DPI).
4. Kirim sequential tiap halaman ke API.
5. Parse response JSON (strip code fence jika ada). Tiap objek record = 1 baris,
   tambahkan kolom `Page`.
6. Gabung semua records -> worksheet tunggal (kolom mengikuti daftar user + `Page`);
   kolom ekstra dari JSON dipertahankan sebagai kolom tambahan.
7. Progress bar per halaman (persentase + label "Halaman x/y").
8. Errors per halaman dicatat, proses lanjut ke halaman berikutnya.
9. Tombol **Download Excel** aktif setelah selesai (SheetJS `writeFile`).

## Error Handling

- Per-halaman: simpan pesan error, lanjut ke halaman berikutnya.
- CORS/network error: tampilkan pesan jelas.
- JSON malformed: retry satu kali dengan prompt yang menekankan JSON murni.

## Output Excel

- Nama file: `<nama_pdf>_output.xlsx`
- Sheet pertama: `Output`
- Header row = daftar kolom user (urutan sesuai input) + `Page`

## Non-Goals

- Tidak menyimpan data user (API key disimpan di in-memory / localStorage optional, default tidak).
- Tidak ada autentikasi tambahan.
- Tanpa test suite otomatis (single-file HTML tool).