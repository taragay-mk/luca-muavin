"""Sentetik Luca Full Muavin fixture ile uçtan uca testler."""

from __future__ import annotations

import re
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest

from luca_muavin.cli import main
from luca_muavin.excel import export_kdv_workbook
from luca_muavin.kdv import analyze_kdv
from luca_muavin.models import tr_lower
from luca_muavin.parser import _to_float, parse_muavin


def _create_synthetic_muavin(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "-"

    ws.append(["MUAVİN DEFTER"])
    ws.append(["Örnek A.Ş."])
    ws.append(["Dönem :", "01/01/2026-31/12/2026"])
    ws.append(["Tarih Aralığı :", "01/11/2026-30/11/2026"])

    def add_account(
        header: str, nakli: tuple[float, float] | None, entries: list[list[object]]
    ) -> None:
        ws.append([header, None, None, None, "TL"])
        ws.append(["TARİH", "TİP", "FİŞ NO", "AÇIKLAMA", "BORÇ", "ALACAK", "BAKİYE", "B/A"])
        if nakli:
            ws.append([None, None, "", "Nakli Yekün:", nakli[0], nakli[1], 0.0, 0.0])
        for e in entries:
            ws.append(e)
        ws.append(["Nakli Yekün Hariç :", None, None, None, 0.0, 0.0, 0.0, 0.0])
        ws.append(["Genel Toplam :", None, None, None, 0.0, 0.0, 0.0, 0.0])
        ws.append([None])

    add_account("190.01.0001 Devreden KDV", (5000.0, 0.0), [])
    add_account(
        "191.108.20 %20 İndirilecek KDV",
        (10000.0, 10000.0),
        [
            [datetime(2026, 11, 10), "Mahsup", "00101", "Alış Faturası", 2000.0, None],
            [datetime(2026, 11, 30), "Mahsup", "00999", "KDV Tahakkuk", None, 2000.0],
        ],
    )
    add_account(
        "191.109.20 %20 İndirilecek KDV (Sorumlu Sıfatıyla)",
        None,
        [[datetime(2026, 11, 15), "Mahsup", "00201", "Tevkifatlı Hizmet", 1800.0, None]],
    )
    add_account(
        "360.01.0001 Ödenecek KDV",
        None,
        [[datetime(2026, 11, 30), "Mahsup", "00999", "KDV-1 Tahakkuk", None, 2400.0]],
    )
    add_account(
        "360.02.0003 Sorumlu Sıfatıyla Ödenen KDV",
        None,
        [[datetime(2026, 11, 15), "Mahsup", "00201", "Tevkifatlı Hizmet", None, 1800.0]],
    )
    add_account(
        "391.01.20 %20 Hesaplanan KDV",
        None,
        [
            [datetime(2026, 11, 12), "Mahsup", "00150", "Satış Faturası", None, 4000.0],
            [datetime(2026, 11, 20), "Mahsup", "00250", "KDV'li Kur Farkı Faturası", None, 400.0],
            [datetime(2026, 11, 30), "Mahsup", "00999", "KDV Tahakkuk", 2000.0, None],
        ],
    )
    add_account(
        "600.01.0001 Yurtiçi Satışlar",
        None,
        [[datetime(2026, 11, 12), "Mahsup", "00150", "Satış Faturası", None, 20000.0]],
    )
    add_account(
        "646.01.0002 KDV'li Kur Farkı Gelirleri",
        None,
        [[datetime(2026, 11, 20), "Mahsup", "00250", "KDV'li Kur Farkı Faturası", None, 2000.0]],
    )
    add_account(
        "646.01.0001 Kambiyo Karları",
        None,
        [[datetime(2026, 11, 30), "Mahsup", "00300", "Banka Kur Değerleme", None, 1500.0]],
    )
    add_account(
        "649.01.KDV KDV'Lİ DİĞER GELİR",
        None,
        [[datetime(2026, 11, 25), "Mahsup", "00305", "Eksik 391 Kontrolü", None, 500.0]],
    )
    add_account(
        "632.01.0001 Genel Yönetim Giderleri",
        None,
        [[datetime(2026, 11, 30), "Mahsup", "00310", "Aylık Yansıtma", 8000.0, None]],
    )

    wb.save(path)
    return path


def test_turkish_lower_and_decimal_parsing() -> None:
    assert tr_lower("KDV'Lİ") == "kdv'li"
    assert tr_lower("İNDİRİLECEK") == "indirilecek"
    assert _to_float("1.234,56") == 1234.56
    assert _to_float("1234.56") == 1234.56
    assert _to_float("1,234.56") == 1234.56
    assert _to_float("500 TL") == 500.0
    assert _to_float("-") == 0.0


def test_parse_and_analyze_synthetic(tmp_path: Path) -> None:
    src = _create_synthetic_muavin(tmp_path / "muavin.xlsx")
    doc = parse_muavin(src)
    assert doc.company == "Örnek A.Ş."
    assert doc.available_months == ["2026-11"]

    analysis = analyze_kdv(doc)
    assert analysis.selected_month == "2026-11"
    assert ("2026-11-30", "00999") in analysis.tahakkuk_vouchers
    # 360.01 KDV-1 payable must NOT pollute KDV-2 matching
    assert analysis.kdv2_191_borc == 1800.0
    assert analysis.kdv2_360_alacak == 1800.0

    # 6xx iki blok ayrımı: 600 + KDV'li 646 + KONTROL 649 üstte; banka kur 646 + 632 altta
    kdv_6xx_codes = [x.row.code for x in analysis.rows_6xx_kdv]
    other_6xx_codes = [x.row.code for x in analysis.rows_6xx_other]
    assert kdv_6xx_codes == ["600.01.0001", "646.01.0002", "649.01.KDV"]
    assert "KONTROL" in analysis.rows_6xx_kdv[-1].reason
    assert other_6xx_codes == ["632.01.0001", "646.01.0001"]

    out = export_kdv_workbook(analysis, tmp_path / "nested" / "out.xlsx")
    assert out.exists()
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["KDV_Kontrol", "6xx_Gelir_Gider"]


def test_xls_rejected_with_clear_error(tmp_path: Path) -> None:
    fake_xls = tmp_path / "old.xls"
    fake_xls.write_bytes(b"fake")
    with pytest.raises(ValueError, match=r"\.xlsx"):
        parse_muavin(fake_xls)


def test_kdv2_191_ignores_tahakkuk_closing(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["MUAVİN"])
    ws.append(["Test Ltd."])
    ws.append(["191.109.20 Sorumlu Sıfatıyla KDV"])
    ws.append([datetime(2026, 11, 15), "Mahsup", "001", "Tevkifat", 900.0, 0.0])
    ws.append([datetime(2026, 11, 30), "Mahsup", "099", "Tahakkuk", 0.0, 900.0])
    ws.append(["391.01.20 Hesaplanan KDV"])
    ws.append([datetime(2026, 11, 30), "Mahsup", "099", "Tahakkuk", 900.0, 0.0])
    ws.append(["360.02.0001 Sorumlu Sıfatıyla KDV-2"])
    ws.append([datetime(2026, 11, 15), "Mahsup", "001", "Tevkifat", 0.0, 900.0])
    p = tmp_path / "m.xlsx"
    wb.save(p)

    analysis = analyze_kdv(parse_muavin(p))
    assert analysis.kdv2_191_borc == 900.0
    assert analysis.kdv2_360_alacak == 900.0


def test_truncated_sheet_dimension_reads_all_rows(tmp_path: Path) -> None:
    """Luca exports sometimes declare <dimension ref='A1:A1'/>; parser must still read all rows."""
    raw = _create_synthetic_muavin(tmp_path / "raw.xlsx")
    broken = tmp_path / "broken_dim.xlsx"
    with zipfile.ZipFile(raw, "r") as zin, zipfile.ZipFile(broken, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb'<dimension ref="[^"]*"\s*/>', b'<dimension ref="A1:A1"/>', data)
            zout.writestr(info, data)

    doc = parse_muavin(broken)
    assert len(doc.rows) > 0
    assert doc.available_months == ["2026-11"]


def test_cli_end_to_end(tmp_path: Path) -> None:
    src = _create_synthetic_muavin(tmp_path / "muavin.xlsx")
    out = tmp_path / "cli_out.xlsx"
    rc = main([str(src), "-o", str(out)])
    assert rc == 0
    assert out.exists()
