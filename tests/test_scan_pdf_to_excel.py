import os
import base64
from pathlib import Path

import pytest

import openpyxl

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


def test_image_to_data_url(tmp_path):
    img = tmp_path / "x.jpg"
    img.write_bytes(b"\xff\xd8\xff\xe0jpegdata")
    url = m.image_to_data_url(str(img))
    assert url.startswith("data:image/jpeg;base64,")
    assert base64.b64decode(url.split(",", 1)[1]) == b"\xff\xd8\xff\xe0jpegdata"


def test_build_payload_contains_images_and_columns(tmp_path):
    img1 = tmp_path / "f1.jpg"
    img2 = tmp_path / "f2.jpg"
    img1.write_bytes(b"\xff\xd8\xff\xe0data")
    img2.write_bytes(b"\xff\xd8\xff\xe0data")
    batch = [(1, str(img1)), (2, str(img2))]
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
    img = tmp_path / "a.jpg"
    img.write_bytes(b"\xff\xd8\xff\xe0data")

    class FakeResp:
        status_code = 401
        text = "unauthorized"

    monkeypatch.setattr(m.requests, "post", lambda *a, **k: FakeResp())
    with pytest.raises(RuntimeError):
        m.call_api("bad", [(1, str(img))], ["X"])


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


def test_run_pipeline(tmp_path, monkeypatch):
    import pymupdf
    pdf_path = tmp_path / "scan.pdf"
    doc = pymupdf.open()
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
    result = m.run_pipeline("sk", str(tmp_path / "x.pdf"), ["A"], str(tmp_path / "tmp"))
    assert len(result["errors"]) == 1
    assert "batch failed" in result["errors"][0]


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


def test_app_class_exists():
    assert hasattr(m, "App")
    assert hasattr(m, "main")


def test_end_to_end_with_fake_api(tmp_path, monkeypatch):
    import pymupdf
    pdf_path = tmp_path / "invoice.pdf"
    doc = pymupdf.open()
    for i in range(6):
        p = doc.new_page()
        p.insert_text((72, 72), f"row {i}")
    doc.save(str(pdf_path))
    doc.close()

    calls = {"n": 0}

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
