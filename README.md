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
| `README.md` | Dokumentasi workshop ini |
| `.gitignore` | Exclude file sensitif — `*.pdf`, `*.jpg`, `*.png`, `*.pptx` |
| *(ke depan)* | Script ekstraksi, prompt, dan materi workshop ditambahkan per sesi |

> **Catatan:** dokumen contoh di folder ini (e-statement bank, scan CamScanner, foto invoice)
> berisi **data pribadi/keuangan** dan **tidak di-commit** ke GitHub. Git-ignore (`*.pdf`,
> `*.jpg`, `*.png`, `*.pptx`) menjaga semuanya tetap lokal di mesin peserta workshop.

---

## Cara Pakai

> Kode & prompt lengkap akan menyusul mengikuti alur workshop (per sesi).

- Mempersiapkan: install **OpenCode Desktop** dan siapkan akses API **Gemini** / **MiMo V2.5**
- Input: taruh PDF scan / gambar invoice di folder proyek
- Jalankan pipeline → dapat `output.xlsx` di folder yang sama

---

## Dependensi

- [OpenCode](https://opencode.ai) — agentic coding tool (Desktop)
- LLM vision: **Gemini** (Google AI Studio / Vertex) atau **MiMo V2.5**
- Python 3.x — `PyMuPDF` (render PDF scan → gambar), `pandas`, `openpyxl` (Excel)

```bash
pip install pymupdf pandas openpyxl
```

---

## Kontak

- **Workshop & materi:** [lynk.id/basangdata](https://lynk.id/basangdata)
- **GitHub:** [github.com/aansubarkah/ssa_agentic_pdf_scan_to_excel](https://github.com/aansubarkah/ssa_agentic_pdf_scan_to_excel)
