"""KDV_Kontrol ve iki bloklu 6xx_Gelir_Gider Excel (.xlsx) üreticisi."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from luca_muavin.kdv import Classified6xxRow, KdvAnalysis

_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
_FONT_SEC = Font(name="Calibri", size=11, bold=True, color="1F4E78")
_FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_FONT_BOLD = Font(name="Calibri", size=10, bold=True)
_FONT_REG = Font(name="Calibri", size=10)
_FONT_OK = Font(name="Calibri", size=10, bold=True, color="006100")
_FONT_WARN = Font(name="Calibri", size=10, bold=True, color="9C6500")
_FONT_ERR = Font(name="Calibri", size=10, bold=True, color="9C0006")

_FILL_NAVY = PatternFill("solid", fgColor="1F4E78")
_FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
_FILL_TBLHDR = PatternFill("solid", fgColor="2F5597")
_FILL_ZEBRA = PatternFill("solid", fgColor="F9FAFC")
_FILL_TOTAL = PatternFill("solid", fgColor="E9EDF4")
_FILL_OK = PatternFill("solid", fgColor="C6EFCE")
_FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
_FILL_ERR = PatternFill("solid", fgColor="FFC7CE")

_THIN = Side(style="thin", color="D9D9D9")
_MED = Side(style="medium", color="1F4E78")
_BORDER_CELL = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_BORDER_TOTAL = Border(top=_THIN, bottom=_MED, left=_THIN, right=_THIN)

_ALIGN_CENTER = Alignment(horizontal="center")
_ALIGN_CENTER_MID = Alignment(horizontal="center", vertical="center")
_ALIGN_RIGHT = Alignment(horizontal="right")
_ALIGN_TITLE = Alignment(horizontal="left", vertical="center", indent=1)

_NUM_FMT = "#,##0.00"
_PCT_FMT = "0.00%"
_DATE_FMT = "DD.MM.YYYY"

_HEADERS_6XX = [
    "Grup",
    "Hesap Kodu",
    "Hesap Adı",
    "Tarih",
    "Fiş Türü",
    "Fiş No",
    "Açıklama",
    "Borç",
    "Alacak",
    "Net (A-B)",
    "Sınıflandırma",
]


def _write_6xx_block(
    ws: Worksheet,
    *,
    title_row: int,
    title: str,
    total_label: str,
    total_func: str,
    items: list[Classified6xxRow],
    enable_filter: bool = False,
    highlight_kontrol: bool = False,
) -> tuple[int, int]:
    """Tek bir 6xx bloğunu yazar ve (subtotal_satır, son_veri_satır) döndürür."""
    sub_row = title_row + 1
    hdr_row = sub_row + 1
    data_start = hdr_row + 1
    data_end = max(data_start, data_start + len(items) - 1)

    ws.merge_cells(f"A{title_row}:K{title_row}")
    ws[f"A{title_row}"] = title
    ws[f"A{title_row}"].font = _FONT_SEC
    ws[f"A{title_row}"].fill = _FILL_SUBHDR

    ws.merge_cells(f"A{sub_row}:G{sub_row}")
    ws.cell(sub_row, 1, total_label).alignment = _ALIGN_RIGHT
    for ci, cl in [(8, "H"), (9, "I"), (10, "J")]:
        formula = f"={total_func}{cl}{data_start}:{cl}{data_end})" if items else 0.0
        ws.cell(sub_row, ci, formula).number_format = _NUM_FMT
    for c in range(1, 12):
        cell = ws.cell(sub_row, c)
        cell.font = _FONT_BOLD
        cell.fill = _FILL_TOTAL
        cell.border = _BORDER_TOTAL

    for ci, h in enumerate(_HEADERS_6XX, 1):
        cell = ws.cell(hdr_row, ci, h)
        cell.font = _FONT_HDR
        cell.fill = _FILL_TBLHDR
        cell.alignment = _ALIGN_CENTER_MID
    ws.row_dimensions[hdr_row].height = 22

    for idx, item in enumerate(items):
        rr = data_start + idx
        r = item.row
        vals = [
            r.grup,
            r.code,
            r.name,
            r.date,
            r.tip,
            r.fis_no,
            r.desc,
            r.borc,
            r.alacak,
            f"=I{rr}-H{rr}",
            item.reason,
        ]
        for ci, v in enumerate(vals, 1):
            cell = ws.cell(rr, ci, v)
            cell.font = _FONT_REG
            cell.border = _BORDER_CELL
            if idx % 2 == 1:
                cell.fill = _FILL_ZEBRA
            if ci == 4:
                cell.number_format = _DATE_FMT
                cell.alignment = _ALIGN_CENTER
            elif ci in (8, 9, 10):
                cell.number_format = _NUM_FMT
            elif ci in (1, 5, 6):
                cell.alignment = _ALIGN_CENTER
        if highlight_kontrol and "KONTROL" in item.reason:
            ws.cell(rr, 11).fill = _FILL_WARN
            ws.cell(rr, 11).font = _FONT_WARN

    if enable_filter and items:
        ws.auto_filter.ref = f"A{hdr_row}:K{data_end}"

    return sub_row, data_end


def _autofit_workbook(wb, min_width: int = 10, max_width: int = 55) -> None:
    from openpyxl.utils import get_column_letter

    for ws in wb.worksheets:
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, values_only=True):
                val = row[0]
                if val is None:
                    continue
                s = str(val)
                if s.startswith("="):
                    continue
                line_len = max((len(part) for part in s.splitlines()), default=0)
                if line_len > max_len:
                    max_len = line_len
            if max_len > 0:
                ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 3, max_width))


def export_kdv_workbook(analysis: KdvAnalysis, output_path: str | Path) -> Path:
    """KdvAnalysis sonucunu iki sekmeli canlı formüllü Excel çalışma kitabına yazar."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws_kdv = wb.active
    assert ws_kdv is not None
    ws_kdv.title = "KDV_Kontrol"
    ws_6xx = wb.create_sheet("6xx_Gelir_Gider")

    # =========================================================================
    # SEKME 2: 6xx_Gelir_Gider (İki Ayrı Blok: Üstte KDV İlgili, Altta KDV İlgisiz)
    # =========================================================================
    ws_6xx.views.sheetView[0].showGridLines = True
    ws_6xx.merge_cells("A1:K1")
    ws_6xx["A1"] = f"{analysis.company} — 6xx Gelir & Gider Hareketleri ({analysis.selected_month})"
    ws_6xx["A1"].font = _FONT_TITLE
    ws_6xx["A1"].fill = _FILL_NAVY
    ws_6xx["A1"].alignment = _ALIGN_TITLE
    ws_6xx.row_dimensions[1].height = 26

    b1_sub_row, b1_end = _write_6xx_block(
        ws_6xx,
        title_row=3,
        title="1. KDV İLGİLİ 6xx (Satış Matrahları + KDV'li Kur Farkı / Diğer Gelirler)",
        total_label="KDV İLGİLİ FİLTRELİ TOPLAM (SUBTOTAL)",
        total_func="SUBTOTAL(9,",
        items=analysis.rows_6xx_kdv,
        enable_filter=True,
        highlight_kontrol=True,
    )
    _write_6xx_block(
        ws_6xx,
        title_row=b1_end + 2,
        title="2. KDV İLGİSİZ 6xx (Yansıtmalar, Kur Değerleme, KDV'siz Kayıtlar)",
        total_label="KDV İLGİSİZ TOPLAM",
        total_func="SUM(",
        items=analysis.rows_6xx_other,
    )

    for i, w in enumerate([8, 15, 36, 12, 10, 10, 48, 15, 15, 15, 28], 1):
        ws_6xx.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # SEKME 1: KDV_Kontrol
    # =========================================================================
    ws_kdv.views.sheetView[0].showGridLines = True
    ws_kdv.merge_cells("A1:K1")
    ws_kdv["A1"] = f"{analysis.company} — KDV KONTROL ÇALIŞMA KAĞIDI ({analysis.selected_month})"
    ws_kdv["A1"].font = _FONT_TITLE
    ws_kdv["A1"].fill = _FILL_NAVY
    ws_kdv["A1"].alignment = _ALIGN_TITLE
    ws_kdv.row_dimensions[1].height = 28

    ws_kdv["A2"], ws_kdv["B2"] = "Dönem:", analysis.donem
    ws_kdv["A2"].font = _FONT_BOLD
    ws_kdv["D2"], ws_kdv["E2"] = "Dosya Tarih Aralığı:", analysis.tarih_araligi
    ws_kdv["D2"].font = _FONT_BOLD
    ws_kdv["G2"], ws_kdv["H2"] = "Seçilen Ay:", analysis.selected_month
    ws_kdv["G2"].font = _FONT_BOLD
    ws_kdv["H2"].font = _FONT_BOLD

    sub_accounts = analysis.sub_accounts
    extra_check_rows = 1 if analysis.k6_status else 0
    blok_c_start = 20 + extra_check_rows
    blok_c_hdr = blok_c_start + 1
    blok_c_data_start = blok_c_hdr + 1
    blok_c_data_end = max(blok_c_data_start, blok_c_data_start + len(sub_accounts) - 1)
    blok_c_total = blok_c_data_end + 1

    blok_d_title = blok_c_total + 2
    blok_d_subtotal = blok_d_title + 1
    blok_d_hdr = blok_d_subtotal + 1
    blok_d_start = blok_d_hdr + 1
    blok_d_end = max(blok_d_start, blok_d_start + len(analysis.kdv_rows) - 1)
    d_grp = f"A{blok_d_start}:A{blok_d_end}"
    d_code = f"B{blok_d_start}:B{blok_d_end}"
    d_dr = f"I{blok_d_start}:I{blok_d_end}"
    d_cr = f"J{blok_d_start}:J{blok_d_end}"
    d_flg = f"L{blok_d_start}:L{blok_d_end}"

    # --- BLOK A: KDV Ön Hesaplama ---
    ws_kdv.merge_cells("A4:F4")
    ws_kdv["A4"] = "1. KDV ÖN HESAPLAMA ÖZETİ (Tahakkuk / Mahsup Fişi Hariç Canlı Formül)"
    ws_kdv["A4"].font = _FONT_SEC
    ws_kdv["A4"].fill = _FILL_SUBHDR

    ws_kdv.merge_cells("E5:F5")
    for ci, h in enumerate(["Kalem", "Borç", "Alacak", "Net Tutar", "Açıklama / Kural"], 1):
        c = ws_kdv.cell(5, ci, h)
        c.font = _FONT_HDR
        c.fill = _FILL_TBLHDR
        c.alignment = _ALIGN_CENTER
    ws_kdv.cell(5, 6).fill = _FILL_TBLHDR

    ws_kdv["A6"] = "190 — Önceki Dönemden Devreden KDV"
    ws_kdv["B6"] = f'=SUMIFS({d_dr},{d_grp},"190")'
    ws_kdv["C6"] = f'=SUMIFS({d_cr},{d_grp},"190")'
    ws_kdv["D6"] = "=B6-C6"
    ws_kdv.merge_cells("E6:F6")
    ws_kdv["E6"] = "Nakli yekün + dönem içi 190"

    ws_kdv["A7"] = "191 — Bu Dönem İndirilecek KDV (Tahakkuk Hariç)"
    ws_kdv["B7"] = f'=SUMIFS({d_dr},{d_grp},"191",{d_flg},"<>TAHAKKUK/MAHSUP")'
    ws_kdv["C7"] = f'=SUMIFS({d_cr},{d_grp},"191",{d_flg},"<>TAHAKKUK/MAHSUP")'
    ws_kdv["D7"] = "=B7-C7"
    ws_kdv.merge_cells("E7:F7")
    ws_kdv["E7"] = "Dönem içi 191 net indirilecek"

    ws_kdv["A8"] = "391 — Bu Dönem Hesaplanan KDV (Tahakkuk Hariç)"
    ws_kdv["B8"] = f'=SUMIFS({d_dr},{d_grp},"391",{d_flg},"<>TAHAKKUK/MAHSUP")'
    ws_kdv["C8"] = f'=SUMIFS({d_cr},{d_grp},"391",{d_flg},"<>TAHAKKUK/MAHSUP")'
    ws_kdv["D8"] = "=C8-B8"
    ws_kdv.merge_cells("E8:F8")
    ws_kdv["E8"] = "Dönem içi 391 net hesaplanan"

    ws_kdv["A9"] = "Toplam İndirimler (190 + 191)"
    ws_kdv["D9"] = "=D6+D7"
    ws_kdv.merge_cells("E9:F9")
    ws_kdv["E9"] = "Devreden + İndirilecek toplamı"

    ws_kdv["A10"] = '=IF(D8>D9,"ÖDENECEK KDV","SONRAKİ DÖNEME DEVREDEN KDV")'
    ws_kdv["D10"] = "=ABS(D8-D9)"
    ws_kdv.merge_cells("E10:F10")
    ws_kdv["E10"] = (
        '=IF(D8>D9,"Hesaplanan > İndirimler (360 Ödenecek)","İndirimler >= Hesaplanan (190 Devir)")'
    )

    for rr in range(6, 11):
        for cc in range(1, 7):
            cell = ws_kdv.cell(rr, cc)
            cell.font = _FONT_BOLD if rr in (9, 10) else _FONT_REG
            cell.border = _BORDER_TOTAL if rr == 10 else _BORDER_CELL
            if rr == 10:
                cell.fill = _FILL_TOTAL
            if cc in (2, 3, 4):
                cell.number_format = _NUM_FMT

    # --- BLOK B: Otomatik Kontrol Matrisi ---
    ws_kdv.merge_cells("A12:K12")
    ws_kdv["A12"] = "2. OTOMATİK KDV KONTROL MATRİSİ"
    ws_kdv["A12"].font = _FONT_SEC
    ws_kdv["A12"].fill = _FILL_SUBHDR

    ws_kdv.merge_cells("B13:C13")
    ws_kdv.merge_cells("E13:G13")
    ws_kdv.merge_cells("H13:K13")
    hdr_b = [
        (1, "Kod"),
        (2, "Kontrol Adı"),
        (4, "Durum"),
        (5, "Değer / Fark"),
        (8, "Detay / Bulgular"),
    ]
    for ci, h in hdr_b:
        c = ws_kdv.cell(13, ci, h)
        c.font = _FONT_HDR
        c.alignment = _ALIGN_CENTER
    for c in range(1, 12):
        ws_kdv.cell(13, c).fill = _FILL_TBLHDR

    k1_cnt = len(analysis.tahakkuk_vouchers)
    k1_status = "UYARI" if k1_cnt > 0 else "OK"
    k1_detail = (
        f"{k1_cnt} adet tahakkuk/mahsup fişi tespit edildi; ön hesaplamadan hariç tutuldu."
        if k1_cnt > 0
        else "Dönem içinde KDV tahakkuk/mahsup fişi tespit edilmedi."
    )

    k2_cnt = sum(1 for r in analysis.kdv_rows if "TERS_KAYIT" in r.flag)
    k2_status = "UYARI" if k2_cnt > 0 else "OK"
    k2_detail = (
        f"{k2_cnt} adet ters kayıt bulundu."
        if k2_cnt > 0
        else "Tahakkuk harici ters kayıt bulunmadı."
    )

    k3_diff = abs(analysis.kdv2_191_borc - analysis.kdv2_360_alacak)
    k3_status = "OK" if k3_diff < 0.01 else "KONTROL"
    k3_detail = (
        f"191 KDV-2: {analysis.kdv2_191_borc:,.2f} TL | "
        f"360 KDV-2: {analysis.kdv2_360_alacak:,.2f} TL"
    )

    has_190 = any(r.grup == "190" for r in analysis.kdv_rows)
    k5_status = analysis.k5_status or ("OK" if has_190 else "BİLGİ")
    k5_detail = analysis.k5_detail or (
        "190 Devreden KDV mevcut." if has_190 else "Muavinde 190 hesabı yok (devir 0,00 TL)."
    )

    checks: list[tuple[str, str, str, object, str, str]] = [
        (
            "K1",
            "KDV Tahakkuk / Mahsup Fişi",
            k1_status,
            f'=COUNTIF({d_flg},"TAHAKKUK/MAHSUP")',
            k1_detail,
            "0",
        ),
        (
            "K2",
            "Ters Kayıt (191 A / 391 B)",
            k2_status,
            f'=COUNTIF({d_flg},"*TERS_KAYIT*")',
            k2_detail,
            "0",
        ),
        ("K3", "KDV-2 Eşleşmesi (191 ↔ 360)", k3_status, k3_diff, k3_detail, _NUM_FMT),
        (
            "K4",
            "391 / KDV İlgili 6xx Etkin Oran",
            '=IF(AND(E17>=0,E17<=0.205),"OK","KONTROL")',
            f"=IFERROR(D8/'6xx_Gelir_Gider'!J{b1_sub_row},0)",
            "391 Net Hesaplanan KDV / 6xx KDV İlgili Üst Tablo Toplamı",
            _PCT_FMT,
        ),
        ("K5", "190 Devir Sürekliliği", k5_status, "=D6", k5_detail, _NUM_FMT),
    ]
    if analysis.k6_status:
        checks.append(
            (
                "K6",
                "Mizan ↔ Muavin Mutabakatı",
                analysis.k6_status,
                analysis.k6_max_diff,
                analysis.k6_detail,
                _NUM_FMT,
            )
        )

    for idx, (kod, ad, durum, val, detay, vfmt) in enumerate(checks):
        rr = 14 + idx
        ws_kdv.merge_cells(f"B{rr}:C{rr}")
        ws_kdv.merge_cells(f"E{rr}:G{rr}")
        ws_kdv.merge_cells(f"H{rr}:K{rr}")
        ws_kdv.cell(rr, 1, kod).alignment = _ALIGN_CENTER
        ws_kdv.cell(rr, 2, ad)
        c_st = ws_kdv.cell(rr, 4, durum)
        c_st.alignment = _ALIGN_CENTER
        c_val = ws_kdv.cell(rr, 5, val)
        c_val.number_format = vfmt
        c_val.alignment = _ALIGN_RIGHT
        ws_kdv.cell(rr, 8, detay)

        for c in range(1, 12):
            ws_kdv.cell(rr, c).font = _FONT_REG
            ws_kdv.cell(rr, c).border = _BORDER_CELL

        if durum == "OK" or (isinstance(durum, str) and durum.startswith("=IF")):
            c_st.fill, c_st.font = _FILL_OK, _FONT_OK
        elif durum == "UYARI":
            c_st.fill, c_st.font = _FILL_WARN, _FONT_WARN
        elif durum == "KONTROL":
            c_st.fill, c_st.font = _FILL_ERR, _FONT_ERR
        else:
            c_st.fill, c_st.font = _FILL_SUBHDR, _FONT_BOLD

    # --- BLOK C: Alt Hesap Kırılım Özeti ---
    ws_kdv.merge_cells(f"A{blok_c_start}:G{blok_c_start}")
    ws_kdv[f"A{blok_c_start}"] = "3. ALT HESAP KIRILIM ÖZETİ (Canlı SUMIFS)"
    ws_kdv[f"A{blok_c_start}"].font = _FONT_SEC
    ws_kdv[f"A{blok_c_start}"].fill = _FILL_SUBHDR

    c_headers = [
        "Grup",
        "Hesap Kodu",
        "Hesap Adı",
        "Satır",
        "Borç Toplamı",
        "Alacak Toplamı",
        "Net Bakiye (B-A)",
    ]
    for ci, h in enumerate(c_headers, 1):
        c = ws_kdv.cell(blok_c_hdr, ci, h)
        c.font = _FONT_HDR
        c.fill = _FILL_TBLHDR
        c.alignment = _ALIGN_CENTER

    for idx, (grp, code, name) in enumerate(sub_accounts):
        rr = blok_c_data_start + idx
        ws_kdv.cell(rr, 1, grp).alignment = _ALIGN_CENTER
        ws_kdv.cell(rr, 2, code)
        ws_kdv.cell(rr, 3, name)
        ws_kdv.cell(rr, 4, f"=COUNTIF({d_code},B{rr})").alignment = _ALIGN_CENTER
        ws_kdv.cell(rr, 5, f"=SUMIFS({d_dr},{d_code},B{rr})").number_format = _NUM_FMT
        ws_kdv.cell(rr, 6, f"=SUMIFS({d_cr},{d_code},B{rr})").number_format = _NUM_FMT
        ws_kdv.cell(rr, 7, f"=E{rr}-F{rr}").number_format = _NUM_FMT
        for c in range(1, 8):
            ws_kdv.cell(rr, c).font = _FONT_REG
            ws_kdv.cell(rr, c).border = _BORDER_CELL
            if idx % 2 == 1:
                ws_kdv.cell(rr, c).fill = _FILL_ZEBRA

    ws_kdv.cell(blok_c_total, 1, "TOPLAM")
    ws_kdv.merge_cells(f"A{blok_c_total}:C{blok_c_total}")
    c_cnt_formula = f"=SUM(D{blok_c_data_start}:D{blok_c_data_end})" if sub_accounts else 0
    ws_kdv.cell(blok_c_total, 4, c_cnt_formula).alignment = _ALIGN_CENTER
    for ci, cl in [(5, "E"), (6, "F"), (7, "G")]:
        sum_f = f"=SUM({cl}{blok_c_data_start}:{cl}{blok_c_data_end})" if sub_accounts else 0.0
        ws_kdv.cell(blok_c_total, ci, sum_f).number_format = _NUM_FMT
    for c in range(1, 8):
        ws_kdv.cell(blok_c_total, c).font = _FONT_BOLD
        ws_kdv.cell(blok_c_total, c).fill = _FILL_TOTAL
        ws_kdv.cell(blok_c_total, c).border = _BORDER_TOTAL

    # --- BLOK D: 190 -> 191 -> 391 Alt Alta Birleşik Tablo ---
    ws_kdv.merge_cells(f"A{blok_d_title}:L{blok_d_title}")
    ws_kdv[f"A{blok_d_title}"] = "4. KDV HAREKETLERİ (190 → 191 → 391 Alt Alta, Tek Filtreli)"
    ws_kdv[f"A{blok_d_title}"].font = _FONT_SEC
    ws_kdv[f"A{blok_d_title}"].fill = _FILL_SUBHDR

    ws_kdv.merge_cells(f"A{blok_d_subtotal}:H{blok_d_subtotal}")
    ws_kdv.cell(blok_d_subtotal, 1, "FİLTRELİ TOPLAM (SUBTOTAL)").alignment = _ALIGN_RIGHT
    for ci, cl in [(9, "I"), (10, "J"), (11, "K")]:
        sub_f = f"=SUBTOTAL(9,{cl}{blok_d_start}:{cl}{blok_d_end})" if analysis.kdv_rows else 0.0
        ws_kdv.cell(blok_d_subtotal, ci, sub_f).number_format = _NUM_FMT
    for c in range(1, 13):
        ws_kdv.cell(blok_d_subtotal, c).font = _FONT_BOLD
        ws_kdv.cell(blok_d_subtotal, c).fill = _FILL_TOTAL
        ws_kdv.cell(blok_d_subtotal, c).border = _BORDER_TOTAL

    d_headers = [
        "Grup",
        "Hesap Kodu",
        "Hesap Adı",
        "Tarih",
        "Fiş Türü",
        "Fiş No",
        "Belge Türü",
        "Açıklama",
        "Borç",
        "Alacak",
        "Net (B-A)",
        "Bayrak / Not",
    ]
    for ci, h in enumerate(d_headers, 1):
        c = ws_kdv.cell(blok_d_hdr, ci, h)
        c.font = _FONT_HDR
        c.fill = _FILL_TBLHDR
        c.alignment = _ALIGN_CENTER
    ws_kdv.row_dimensions[blok_d_hdr].height = 22

    for idx, r in enumerate(analysis.kdv_rows):
        rr = blok_d_start + idx
        vals = [
            r.grup,
            r.code,
            r.name,
            r.date,
            r.tip,
            r.fis_no,
            r.doc_type,
            r.desc,
            r.borc,
            r.alacak,
            f"=I{rr}-J{rr}",
            r.flag,
        ]
        for ci, v in enumerate(vals, 1):
            cell = ws_kdv.cell(rr, ci, v)
            cell.font = _FONT_REG
            cell.border = _BORDER_CELL
            if idx % 2 == 1:
                cell.fill = _FILL_ZEBRA
            if ci == 4 and v is not None:
                cell.number_format = _DATE_FMT
                cell.alignment = _ALIGN_CENTER
            elif ci in (9, 10, 11):
                cell.number_format = _NUM_FMT
            elif ci in (1, 5, 6, 7, 12):
                cell.alignment = _ALIGN_CENTER
        if r.flag != "NORMAL":
            c_fl = ws_kdv.cell(rr, 12)
            is_warn = "TAHAKKUK" in r.flag or "TERS" in r.flag
            c_fl.fill = _FILL_WARN if is_warn else _FILL_SUBHDR
            c_fl.font = _FONT_WARN if is_warn else _FONT_BOLD

    if analysis.kdv_rows:
        ws_kdv.auto_filter.ref = f"A{blok_d_hdr}:L{blok_d_end}"

    for i, w in enumerate([8, 15, 36, 12, 10, 10, 12, 48, 15, 15, 15, 18], 1):
        ws_kdv.column_dimensions[get_column_letter(i)].width = w

    _autofit_workbook(wb)
    wb.save(out)
    return out
