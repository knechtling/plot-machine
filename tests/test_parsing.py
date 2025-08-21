import base64
import pytest

from app import (
    _split_data_url,
    _get_ext,
    _safe_decode_base64,
    _sheet_names_from_bytes,
)


def test_split_data_url_basic():
    header, b64 = _split_data_url("data:application/octet-stream;base64,QUJD")
    assert header.startswith("data:")
    assert b64 == "QUJD"


def test_split_data_url_no_comma():
    header, b64 = _split_data_url("QUJD")
    assert header == ""
    assert b64 == "QUJD"


def test_get_ext_various():
    assert _get_ext("file.xlsx") == ".xlsx"
    assert _get_ext("file.XLS") == ".xls"  # lowercased
    assert _get_ext("noext") == ""
    assert _get_ext("") == ""


def test_safe_decode_base64_success():
    data = _safe_decode_base64(base64.b64encode(b"hello").decode("ascii"))
    assert data == b"hello"


def test_safe_decode_base64_invalid():
    with pytest.raises(ValueError):
        _safe_decode_base64("not_base64!!")


def test_sheet_names_requires_openpyxl(monkeypatch):
    # Simulate missing openpyxl for .xlsx path
    import app as app_module

    monkeypatch.setattr(app_module, "openpyxl", None)
    with pytest.raises(RuntimeError):
        _sheet_names_from_bytes(b"bytes", ".xlsx")


def test_sheet_names_requires_xlrd(monkeypatch):
    # Simulate missing xlrd for .xls path
    import app as app_module

    monkeypatch.setattr(app_module, "xlrd", None)
    with pytest.raises(RuntimeError):
        _sheet_names_from_bytes(b"bytes", ".xls")

