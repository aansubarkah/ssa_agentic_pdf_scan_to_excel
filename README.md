# SSA Agentic PDF Scan → Excel

> **Workshop:** Online workshop • [Lynk.id/basangdata](https://lynk.id/basangdata)
> **Tema:** Convert **PDF hasil scan** menjadi Excel dengan bantuan **LLM (Gemini / MiMo V2.5)** + **agentic code (OpenCode Desktop)**

![Status](https://img.shields.io/badge/status-Workshop-Ready-blue) ![LLM](https://img.shields.io/badge/LLM-Gemini%20%7C%20MiMo%20V2.5-4285F4) ![Tools](https://img.shields.io/badge/tools-OpenCode%20Desktop-6f42c1) ![License](https://img.shields.io/badge/license-Proprietary-lightgrey)

---

## Tentang Repo Ini

Repo ini berisi **materi dan kode** untuk **workshop online**: mengubah **PDF hasil scan** — dokumen yang
**tidak punya text layer** (mis. hasil scan CamScanner, e-statement bank, nota/invoice) — menjadi
file **Excel (`.xlsx`) yang rapi dan siap pakai**.

Beda dengan PDF digital biasa, PDF scan hanyalah kumpulan gambar halaman:

- teksnya **tidak bisa di-copy**,
- **Ctrl+F tidak menemukan apa pun**,
- dan mengubahnya ke Excel secara manual = kerja berulang yang lambat & rawan salah.

Solusinya **agentic**: LLM vision membaca halaman scan, lalu kode agentic menyusun hasilnya jadi
tabel Excel. Sekali dibangun, dipakai berulang untuk dokumen lain — tanpa kerja manual lagi.

---

## Masalah yang Dipecahkan

| Masalah | Efek |
|---------|------|
| PDF scan tanpa text layer | Tidak bisa copy-paste, tidak bisa Ctrl+F |
| Layout kompleks (tabel, kolom, tanda tangan) | OCR biasa tidak cukup — butuh pemahaman visual |
| Convert manual berulang-ulang | Lambat, rawan salah ketik/salah kolom |
| Banyak file (bank statement, invoice, nota) | Harus dikerjakan satu-satu setiap periode |

---

## Solusi: Agentic Pipeline

1. **Render** halaman PDF scan → gambar (mis. `PyMuPDF`)
2. **LLM vision (Gemini / MiMo V2.5)** membaca gambar & mengekstrak data terstruktur
   (tanggal, nama mitra, no. referensi, jumlah, total, dsb.)
3. **Agentic code (OpenCode Desktop)** menjalankan & menulis ulang script ekstraksi sesuai dokumen
4. **Output:** Excel (`.xlsx`) + CSV rapi, siap audit / rekap

```
PDF scan ──▶ render halaman ──▶ LLM vision (Gemini / MiMo V2.5)
                                     │
                                     ▼
                              data terstruktur
                                     │
                OpenCode Desktop (agentic code) ──▶ script ekstraksi
                                     │
                                     ▼
                              Excel (.xlsx) + CSV
```

---

## Isi Repo

| File / Folder | Keterangan |
|---------------|------------|
| `scan_pdf_to_excel.py` | **Script utama (satu file, siap pakai)** — GUI Python yang mengubah PDF scan → Excel via OpenCode Go API (model `mimo-v2.5`) |
| `tests/test_scan_pdf_to_excel.py` | Test suite (pytest) untuk script utama |
| `index.html` | Versi alternatif single-file HTML (client-side, pakai pdf.js + SheetJS) |
| `README.md` | Dokumentasi workshop ini |
| `.gitignore` | Exclude file sensitif — `*.pdf`, `*.jpg`, `*.jpeg`, `*.png`, `*.pptx`, `*.xlsx`, folder `invoices/` |
| `docs/superpowers/specs/` | Design spec (HTML & Python GUI) |
| `docs/superpowers/plans/` | Implementation plan script Python |

> **Catatan:** dokumen contoh di folder ini (e-statement bank, scan CamScanner, foto invoice)
> berisi **data pribadi/keuangan** dan **tidak di-commit** ke GitHub. Git-ignore menjaga
> semuanya tetap lokal di mesin peserta workshop.

---

## Cara Pakai — Script Python (disarankan)

Script yang Anda perlukan: **`scan_pdf_to_excel.py`** (satu file, tanpa server).

1. **Persiapkan API key OpenCode Go** (https://opencode.ai)
2. Install Python 3.x, lalu:
   ```bash
   pip install requests openpyxl pymupdf
   ```
   > `pymupdf` otomatis di-install oleh script saat pertama kali dijalankan bila belum ada.
3. Jalankan:
   ```bash
   python scan_pdf_to_excel.py
   ```
4. Di jendela GUI:
   - isi **API Key** (klik **Simpan Key** agar tidak perlu isi ulang di lain waktu),
   - klik **Pilih PDF Scan...** dan pilih file PDF hasil scan,
   - tulis **daftar kolom** yang diinginkan (pisah koma, mis. `Tanggal, Deskripsi, Jumlah, Total`),
   - klik **Proses** — progress bar berjalan per batch halaman.
5. Hasil: file `<nama_pdf>_output.xlsx` dibuat otomatis **di folder yang sama dengan PDF**.
6. Shortcut `scan_pdf_to_excel` dibuat otomatis di **Desktop** saat program pertama kali dijalankan.

### Cara kerja script

- Tiap halaman PDF di-render jadi JPEG (~150 DPI) dan diberi **nomor halaman**.
- Halaman dikirim ber**batch 5** sekaligus (multi-image dalam 1 request) ke
  `https://opencode.ai/zen/go/v1/chat/completions`, model `mimo-v2.5`.
- AI diminta mengembalikan JSON dengan key **`Page`** (nomor halaman) di tiap record —
  menjadi **kolom wajib** pertama di Excel.
- Semua JSON digabung menjadi 1 sheet `Output`; kolom ekstra dari AI ikut disertakan.

### Menjalankan test

```bash
pip install pytest
python -m pytest tests/ -v
```

---

## Dependensi

- [OpenCode](https://opencode.ai) — agentic coding tool (Desktop) & penyedia API Go
- LLM vision: **MiMo V2.5** (`https://opencode.ai/zen/go/v1`, model `mimo-v2.5`) atau **Gemini**
- Python 3.x — `PyMuPDF` (render PDF scan → gambar), `requests`, `openpyxl` (Excel), `pytest` (test)

```bash
pip install pymupdf requests openpyxl pytest
```

---

## Kontak

- **Workshop & materi:** [lynk.id/basangdata](https://lynk.id/basangdata)
- **GitHub:** [github.com/aansubarkah/ssa_agentic_pdf_scan_to_excel](https://github.com/aansubarkah/ssa_agentic_pdf_scan_to_excel)
