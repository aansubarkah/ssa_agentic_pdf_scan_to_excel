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
