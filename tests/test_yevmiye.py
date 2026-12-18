"""Faz 2b testleri: Luca Yevmiye Defteri, belge türü ayrımı ve otomatik algılama."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import openpyxl
import pytest

from luca_muavin import (
    analyze_kdv,
    build_vouchers,
    parse_ledger,
    parse_mizan,
    parse_yevmiye,
)
from luca_muavin.cli import main
from luca_muavin.excel import export_kdv_workbook


def _create_synthetic_yevmiye(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "YEVMİYE DEFTERİ"

    ws.append(["YEVMİYE DEFTERİ"])
    ws.append(["Örnek A.Ş."])
    ws.append(["Dönem :", "01/01/2026-31/12/2026"])
    ws.append(["Tarih Aralığı :", "01/11/2026-30/11/2026"])

    # Fiş 1: EF, EA, PS (UTTS), MF, ÜB örnekleri
    ws.append(["00001-----00101-----MAHSUP-----10/11/2026", None, None, "TL"])
    ws.append(["HESAP KODU", "HESAP ADI", "AÇIKLAMA", "DETAY", "BORÇ", "ALACAK"])
    ws.append(["191", "İNDİRİLECEK KDV", "   ", "", 500.0, None])
    ws.append(["191.108", "İnd KDV", "   ", 500.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "EF ABC2026000000001 Alış", 200.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "EA ARS2026000000002 E-Arşiv", 100.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "PS UTTS-9988 Akaryakıt", 80.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "MF 123456 Banka", 70.0, "", ""])
    ws.append(["   191.108.20", "%20 İnd KDV", "ÜB UBL-77 Ücret Bordro", 50.0, "", ""])
    ws.append(["320", "SATICILAR", "   ", "", None, 500.0])
    ws.append(["320.01", "Satıcılar", "   ", 500.0, "", ""])
    ws.append(["   320.01.0001", "Tedarikçi A.Ş.", "Açıklamasız Satır", 500.0, "", ""])
    ws.append(["FİŞ AÇIKLAMA : ", "Karma Belge Fişi", None, None, None, None])
    ws.append(["TOPLAM :", None, None, "", 500.0, 500.0])
    ws.append([None])

    # Fiş 2: Satış + 391
    ws.append(["00002-----00102-----MAHSUP-----12/11/2026", None, None, "TL"])
    ws.append(["HESAP KODU", "HESAP ADI", "AÇIKLAMA", "DETAY", "BORÇ", "ALACAK"])
    ws.append(["120", "ALICILAR", "   ", "", 1200.0, None])
    ws.append(["   120.01.0001", "Müşteri Ltd.", "EF SAT2026000000001 Satış", 1200.0, "", ""])
    ws.append(["600", "YURTİÇİ SATIŞLAR", "   ", "", None, 1000.0])
    ws.append(["   600.01.0001", "Satışlar", "EF SAT2026000000001 Satış", 1000.0, "", ""])
    ws.append(["391", "HESAPLANAN KDV", "   ", "", None, 200.0])
    ws.append(["   391.01.20", "%20 Hes KDV", "EF SAT2026000000001 Satış", 200.0, "", ""])
    ws.append(["FİŞ AÇIKLAMA : ", "Satış Fişi", None, None, None, None])
    ws.append(["TOPLAM :", None, None, "", 1200.0, 1200.0])

    wb.save(path)
    return path


def _create_synthetic_mizan(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "MİZAN"
    ws.append(["MİZAN"])
    ws.append(["Örnek A.Ş."])
    ws.append(["Dönem :", "01/01/2026-31/12/2026"])
    ws.append(["Tarih Aralığı :", "01/01/2026-30/11/2026"])
    ws.append([None])
    ws.append(["HESAP KODU", "HESAP ADI", "", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"])
    ws.append(["190.01.0001", "Devreden KDV", "TL", 1000.0, 0.0, 1000.0, 0.0])
    wb.save(path)
    return path


def test_parse_yevmiye_doc_types_and_strict_totals(tmp_path: Path) -> None:
    ypath = _create_synthetic_yevmiye(tmp_path / "yevmiye.xlsx")
    doc = parse_yevmiye(ypath, strict_totals=True)
    assert doc.company == "Örnek A.Ş."
    assert doc.donem == "01/01/2026-31/12/2026"
    assert doc.tarih_araligi == "01/11/2026-30/11/2026"
    assert doc.nakli_map == {}
    assert len(doc.rows) == 9

    doc_types = [(r.doc_type, r.doc_no) for r in doc.rows[:6]]
    assert doc_types == [
        ("EF", "ABC2026000000001"),
        ("EA", "ARS2026000000002"),
        ("PS", "UTTS-9988"),
        ("MF", "123456"),
        ("ÜB", "UBL-77"),
        ("", ""),
    ]
    assert doc.rows[0].madde_no == "00001"
    assert doc.rows[0].fis_no == "00101"
    assert doc.rows[0].borc == 200.0
    assert doc.rows[5].alacak == 500.0

    vouchers = build_vouchers(doc.rows)
    assert len(vouchers) == 2
    assert all(v.is_balanced for v in vouchers)


def test_yevmiye_truncated_dimension_reads_all_rows(tmp_path: Path) -> None:
    raw = _create_synthetic_yevmiye(tmp_path / "raw_yd.xlsx")
    broken = tmp_path / "broken_yd.xlsx"
    with zipfile.ZipFile(raw, "r") as zin, zipfile.ZipFile(broken, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb'<dimension ref="[^"]*"\s*/>', b'<dimension ref="A1:A1"/>', data)
            zout.writestr(info, data)

    doc = parse_ledger(broken)
    assert len(doc.rows) == 9
    assert doc.rows[0].doc_type == "EF"


def test_yevmiye_strict_totals_raises_on_mismatch(tmp_path: Path) -> None:
    ypath = _create_synthetic_yevmiye(tmp_path / "bad_yd.xlsx")
    wb = openpyxl.load_workbook(ypath)
    ws = wb.active
    assert ws is not None
    # Fiş 1 TOPLAM satırını boz
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == "TOPLAM :":
            ws.cell(r, 5, 999.0)
            break
    wb.save(ypath)
    with pytest.raises(ValueError, match="Fiş toplam uyumsuzluğu"):
        parse_yevmiye(ypath, strict_totals=True)


def test_yevmiye_k6_bilgi_and_excel_doc_type_column(tmp_path: Path) -> None:
    ypath = _create_synthetic_yevmiye(tmp_path / "yd.xlsx")
    mpath = _create_synthetic_mizan(tmp_path / "miz.xlsx")
    doc = parse_ledger(ypath)
    mizan = parse_mizan(mpath)
    analysis = analyze_kdv(doc, mizan=mizan)

    assert analysis.devir_190 == 1000.0
    assert analysis.k6_status == "BİLGİ"
    assert analysis.k6_detail == (
        "Kaynak: Yevmiye Defteri (nakli yekün yok; kümülatif mizan karşılaştırması atlandı)"
    )

    out = export_kdv_workbook(analysis, tmp_path / "yd_out.xlsx")
    wb = openpyxl.load_workbook(out)
    ws = wb["KDV_Kontrol"]
    # K6 row 19 BİLGİ; Blok C row 21; Blok D headers shifted with Belge Türü at G
    assert ws["A19"].value == "K6"
    assert ws["D19"].value == "BİLGİ"
    # Blok A live formulas reference shifted I/J/L columns
    assert "=SUMIFS(I" in str(ws["B6"].value)
    assert "=SUMIFS(J" in str(ws["C6"].value)
    assert ",L" in str(ws["B7"].value)

    # Locate Blok D header row and verify Belge Türü column G
    hdr_row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Grup" and r > 25)
    assert ws.cell(hdr_row, 6).value == "Fiş No"
    assert ws.cell(hdr_row, 7).value == "Belge Türü"
    assert ws.cell(hdr_row, 9).value == "Borç"
    assert ws.cell(hdr_row, 10).value == "Alacak"
    assert ws.cell(hdr_row, 12).value == "Bayrak / Not"

    seen_doc_types = {
        ws.cell(r, 7).value for r in range(hdr_row + 1, ws.max_row + 1) if ws.cell(r, 7).value
    }
    assert seen_doc_types == {"EF", "EA", "PS", "MF", "ÜB"}

    # CLI auto-detect smoke test
    cli_out = tmp_path / "cli_yd.xlsx"
    assert main([str(ypath), "--mizan", str(mpath), "-o", str(cli_out)]) == 0
    assert cli_out.exists()
