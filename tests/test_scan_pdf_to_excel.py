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
    import pymupdf
    assert hasattr(pymupdf, "open")


def test_render_pdf_to_jpegs(tmp_path, monkeypatch):
    monkeypatch.setattr(m, "ensure_pymupdf", lambda: None)
    import pymupdf
    pdf_path = tmp_path / "sample.pdf"
    doc = pymupdf.open()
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
    assert os.path.basename(jpegs[0][1]) == "page_0001.jpg"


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
