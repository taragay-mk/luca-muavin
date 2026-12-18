"""Faz 2 (v0.2.0) testleri: Mizan, 190 önceliği, K6 mutabakatı ve Voucher motoru."""

from __future__ import annotations

import re
import zipfile
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest

from luca_muavin import (
    MizanDocument,
    MizanRow,
    Voucher,
    analyze_kdv,
    build_vouchers,
    parse_mizan,
    parse_muavin,
)
from luca_muavin.cli import main
from luca_muavin.excel import export_kdv_workbook
from luca_muavin.models import LedgerRow


def _create_synthetic_mizan(
    path: Path,
    *,
    tarih_araligi: str = "01/01/2026-30/11/2026",
    rows: list[list[object]] | None = None,
) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "MİZAN"

    ws.append(["MİZAN"])
    ws.append(["Örnek A.Ş."])
    ws.append(["Dönem :", "01/01/2026-31/12/2026"])
    ws.append(["Tarih Aralığı :", tarih_araligi])
    ws.append([None])
    ws.append(["HESAP KODU", "HESAP ADI", "", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"])
    default_rows: list[list[object]] = [
        ["190", "DEVREDEN KDV", None, 20000.0, 12000.0, 8000.0, 0.0],
        ["190.01", "Devreden KDV", None, 20000.0, 12000.0, 8000.0, 0.0],
        ["190.01.0001", "Devreden Katma Değer Vergisi", "TL", 20000.0, 12000.0, 8000.0, 0.0],
        ["191.108.20", "%20 İndirilecek KDV", "TL", 12000.0, 12000.0, 0.0, 0.0],
        ["191.109.20", "%20 İndirilecek KDV (KDV-2)", "TL", 1800.0, 0.0, 1800.0, 0.0],
        ["360.02.0003", "Sorumlu Sıfatıyla KDV", "TL", 0.0, 1800.0, 0.0, 1800.0],
        ["391.01.20", "%20 Hesaplanan KDV", "TL", 2000.0, 4400.0, 0.0, 2400.0],
        ["GENEL TOPLAM :", None, None, 35800.0, 30200.0, 9800.0, 4200.0],
    ]
    for r in default_rows if rows is None else rows:
        ws.append(r)

    wb.save(path)
    return path


def _create_synthetic_muavin(
    path: Path,
    *,
    include_190: bool = True,
    nov_190_borc: float = 0.0,
) -> Path:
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

    if include_190:
        entries_190: list[list[object]] = []
        if nov_190_borc:
            entries_190.append(
                [datetime(2026, 11, 30), "Mahsup", "00999", "Devir Ekleme", nov_190_borc, None]
            )
        add_account("190.01.0001 Devreden KDV", (5000.0, 0.0), entries_190)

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
        "360.02.0003 Sorumlu Sıfatıyla Ödenen KDV",
        None,
        [[datetime(2026, 11, 15), "Mahsup", "00201", "Tevkifatlı Hizmet", None, 1800.0]],
    )
    add_account(
        "391.01.20 %20 Hesaplanan KDV",
        None,
        [
            [datetime(2026, 11, 12), "Mahsup", "00150", "Satış Faturası", None, 4400.0],
            [datetime(2026, 11, 30), "Mahsup", "00999", "KDV Tahakkuk", 2000.0, None],
        ],
    )
    add_account(
        "600.01.0001 Yurtiçi Satışlar",
        None,
        [[datetime(2026, 11, 12), "Mahsup", "00150", "Satış Faturası", None, 22000.0]],
    )

    wb.save(path)
    return path


def test_public_exports() -> None:
    assert all(
        obj is not None for obj in (MizanDocument, MizanRow, Voucher, parse_mizan, build_vouchers)
    )


def test_parse_mizan_synthetic_and_leaves(tmp_path: Path) -> None:
    mpath = _create_synthetic_mizan(tmp_path / "mizan.xlsx")
    mizan = parse_mizan(mpath)
    assert mizan.company == "Örnek A.Ş."
    assert mizan.donem == "01/01/2026-31/12/2026"
    assert mizan.tarih_araligi == "01/01/2026-30/11/2026"
    assert mizan.end_ym == "2026-11"
    # GENEL TOPLAM skipped
    assert all("GENEL TOPLAM" not in r.code for r in mizan.rows)
    assert len(mizan.rows) == 7
    leaves = mizan.leaf_map()
    assert set(leaves) == {
        "190.01.0001",
        "191.108.20",
        "191.109.20",
        "360.02.0003",
        "391.01.20",
    }
    assert leaves["190.01.0001"].is_leaf is True
    assert next(r for r in mizan.rows if r.code == "190").is_leaf is False


def test_mizan_truncated_dimension_reads_all_rows(tmp_path: Path) -> None:
    raw = _create_synthetic_mizan(tmp_path / "raw_mizan.xlsx")
    broken = tmp_path / "broken_mizan.xlsx"
    with zipfile.ZipFile(raw, "r") as zin, zipfile.ZipFile(broken, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb'<dimension ref="[^"]*"\s*/>', b'<dimension ref="A1:A1"/>', data)
            zout.writestr(info, data)

    mizan = parse_mizan(broken)
    assert len(mizan.rows) == 7
    assert "190.01.0001" in mizan.leaf_map()


def test_mizan_xls_rejected(tmp_path: Path) -> None:
    fake_xls = tmp_path / "old_mizan.xls"
    fake_xls.write_bytes(b"fake")
    with pytest.raises(ValueError, match=r"\.xlsx"):
        parse_mizan(fake_xls)


def test_devir_190_priority_and_k5_messages(tmp_path: Path) -> None:
    # 1) Muavinde 190 yok, mizan yok -> UYARI
    doc_no190 = parse_muavin(_create_synthetic_muavin(tmp_path / "no190.xlsx", include_190=False))
    a_none = analyze_kdv(doc_no190)
    assert a_none.devir_190 == 0.0
    assert a_none.k5_status == "UYARI"
    assert a_none.k5_detail == (
        "190 muavinde yok (hareketsiz olabilir) — --mizan veya --devir-190 ile doğrulayın"
    )
    assert a_none.k6_status == ""

    # 2) Mizan verildi ama 190 mizanda yok -> BİLGİ
    mizan_no190 = parse_mizan(
        _create_synthetic_mizan(
            tmp_path / "mizan_no190.xlsx",
            rows=[["191.108.20", "%20 İndirilecek KDV", "TL", 12000.0, 12000.0, 0.0, 0.0]],
        )
    )
    a_mizan_empty = analyze_kdv(doc_no190, mizan=mizan_no190)
    assert a_mizan_empty.devir_190 == 0.0
    assert a_mizan_empty.k5_status == "BİLGİ"
    assert a_mizan_empty.k5_detail == (
        "Mizan verildi; 190 mizanda yok (bakiye 0,00 TL kabul edildi)"
    )

    # 3) Mizan aynı ayı kapsıyorsa ay içi 190 hareketi düşülür (8000 - 1500 = 6500)
    doc_nov190 = parse_muavin(
        _create_synthetic_muavin(tmp_path / "nov190.xlsx", include_190=True, nov_190_borc=1500.0)
    )
    mizan_nov = parse_mizan(_create_synthetic_mizan(tmp_path / "mizan_nov.xlsx"))
    a_sub = analyze_kdv(doc_nov190, mizan=mizan_nov)
    assert a_sub.devir_190 == 6500.0
    assert a_sub.devir_190_source == "Mizan"
    assert a_sub.k5_status == "OK"

    # 4) Mizan önceki ayda bitiyorsa (2026-10) ay içi 190 düşülmez (8000)
    mizan_oct = parse_mizan(
        _create_synthetic_mizan(
            tmp_path / "mizan_oct.xlsx",
            tarih_araligi="01/01/2026-31/10/2026",
        )
    )
    a_oct = analyze_kdv(doc_nov190, mizan=mizan_oct)
    assert a_oct.devir_190 == 8000.0
    assert a_oct.devir_190_source == "Mizan"

    # 5) CLI --devir-190 en yüksek öncelik
    a_ov = analyze_kdv(doc_nov190, mizan=mizan_nov, devir_190_override=12345.67)
    assert a_ov.devir_190 == 12345.67
    assert a_ov.devir_190_source == "CLI --devir-190"
    assert a_ov.k5_status == "OK"
    assert any(r.code == "190.01.0001" and r.borc == 12345.67 for r in a_ov.kdv_rows)


def test_k6_reconciliation_ok_and_dynamic_layout(tmp_path: Path) -> None:
    doc = parse_muavin(_create_synthetic_muavin(tmp_path / "m.xlsx", include_190=False))
    mizan = parse_mizan(_create_synthetic_mizan(tmp_path / "miz.xlsx"))

    analysis = analyze_kdv(doc, mizan=mizan)
    assert analysis.k6_status == "OK"
    assert analysis.k6_max_diff == 0.0
    assert analysis.k6_diffs == []

    out = export_kdv_workbook(analysis, tmp_path / "out_k6.xlsx")
    wb = openpyxl.load_workbook(out)
    ws = wb["KDV_Kontrol"]
    # K6 satır 19'da olmalı; Blok C dinamik olarak satır 21'den başlamalı
    assert ws["A19"].value == "K6"
    assert ws["D19"].value == "OK"
    assert ws["A21"].value == "3. ALT HESAP KIRILIM ÖZETİ (Canlı SUMIFS)"
    assert ws["A22"].value == "Grup"
    assert ws["B23"].value == "190.01.0001"
    assert str(ws["E23"].value).startswith("=SUMIFS(")
    assert str(ws["D23"].value).startswith("=COUNTIF(")
    # K4 formülü hala E17'ye bakmalı
    assert ws["A17"].value == "K4"
    assert "E17" in str(ws["D17"].value)


def test_k6_reconciliation_mismatch(tmp_path: Path) -> None:
    doc = parse_muavin(_create_synthetic_muavin(tmp_path / "m.xlsx", include_190=False))
    mizan_diff = parse_mizan(
        _create_synthetic_mizan(
            tmp_path / "miz_diff.xlsx",
            rows=[
                ["190.01.0001", "Devreden KDV", "TL", 8000.0, 0.0, 8000.0, 0.0],
                ["191.108.20", "%20 İndirilecek KDV", "TL", 12500.0, 12000.0, 500.0, 0.0],
                ["191.109.20", "%20 İndirilecek KDV (KDV-2)", "TL", 1800.0, 0.0, 1800.0, 0.0],
                ["360.02.0003", "Sorumlu Sıfatıyla KDV", "TL", 0.0, 1800.0, 0.0, 1800.0],
                ["391.01.20", "%20 Hesaplanan KDV", "TL", 2000.0, 4400.0, 0.0, 2400.0],
            ],
        )
    )
    analysis = analyze_kdv(doc, mizan=mizan_diff)
    assert analysis.k6_status == "KONTROL"
    assert analysis.k6_max_diff == 500.0
    assert any("191.108.20" in d for d in analysis.k6_diffs)


def test_build_vouchers_and_properties() -> None:
    rows = [
        # Normal satış (KDV var, dengeli)
        LedgerRow("600.01.0001", "Satış", date(2026, 11, 5), "Mahsup", "001", "S1", 0.0, 1000.0),
        LedgerRow("391.01.20", "Hes KDV", date(2026, 11, 5), "Mahsup", "001", "S1", 0.0, 200.0),
        LedgerRow("120.01.0001", "Alıcı", date(2026, 11, 5), "Mahsup", "001", "S1", 1200.0, 0.0),
        # KDV-2
        LedgerRow("191.109.20", "İnd KDV-2", date(2026, 11, 10), "Mahsup", "002", "T", 180.0, 0.0),
        LedgerRow(
            "360.02.0003", "Sorumlu KDV", date(2026, 11, 10), "Mahsup", "002", "T", 0.0, 180.0
        ),
        # Sabit kıymet satışı
        LedgerRow(
            "254.01.0001", "Taşıtlar", date(2026, 11, 12), "Mahsup", "003", "Araç", 0.0, 500.0
        ),
        LedgerRow("391.01.20", "Hes KDV", date(2026, 11, 12), "Mahsup", "003", "Araç", 0.0, 100.0),
        LedgerRow("120.01.0001", "Alıcı", date(2026, 11, 12), "Mahsup", "003", "Araç", 600.0, 0.0),
        # KKEG
        LedgerRow("770.01.0001", "Gider", date(2026, 11, 15), "Mahsup", "004", "KKEG", 300.0, 0.0),
        LedgerRow("689.01.0001", "KKEG", date(2026, 11, 15), "Mahsup", "004", "KKEG", 0.0, 300.0),
        # Tahakkuk (dengesiz örnek)
        LedgerRow("391.01.20", "Hes KDV", date(2026, 11, 30), "Mahsup", "099", "Tah", 200.0, 0.0),
        LedgerRow("191.108.20", "İnd KDV", date(2026, 11, 30), "Mahsup", "099", "Tah", 0.0, 150.0),
        # Önceki ay (month filtresi için)
        LedgerRow("600.01.0001", "Satış", date(2026, 10, 20), "Mahsup", "001", "Ekim", 0.0, 500.0),
    ]

    vouchers = build_vouchers(rows, month="2026-11")
    assert len(vouchers) == 5
    by_no = {v.fis_no: v for v in vouchers}

    v1 = by_no["001"]
    assert v1.total_borc == 1200.0
    assert v1.total_alacak == 1200.0
    assert v1.is_balanced is True
    assert v1.account_groups == {"120", "391", "600"}
    assert v1.has_kdv is True
    assert v1.is_tahakkuk is False
    assert v1.is_kdv2 is False
    assert v1.has_fixed_asset_sale is False
    assert v1.has_kkeg is False

    assert by_no["002"].is_kdv2 is True
    assert by_no["003"].has_fixed_asset_sale is True
    assert by_no["004"].has_kkeg is True
    assert by_no["004"].has_kdv is False
    v99 = by_no["099"]
    assert v99.is_tahakkuk is True
    assert v99.is_balanced is False


def test_cli_with_mizan_and_devir_override(tmp_path: Path) -> None:
    muavin = _create_synthetic_muavin(tmp_path / "m.xlsx", include_190=False)
    mizan = _create_synthetic_mizan(tmp_path / "miz.xlsx")
    out1 = tmp_path / "out_mizan.xlsx"
    out2 = tmp_path / "out_ov.xlsx"

    assert main([str(muavin), "--mizan", str(mizan), "-o", str(out1)]) == 0
    assert out1.exists()
    assert main([str(muavin), "--devir-190", "999.5", "-o", str(out2)]) == 0
    assert out2.exists()
