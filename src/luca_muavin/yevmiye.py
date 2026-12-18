"""Luca Yevmiye Defteri (.xlsx) okuyucu."""

from __future__ import annotations

import re
import warnings
from pathlib import Path

import openpyxl

from luca_muavin.models import LedgerRow, MuavinDocument, tr_lower
from luca_muavin.parser import _parse_date, _to_float

_VOUCHER_HDR_RE = re.compile(r"^(\S+)-----(\S+)-----(.+?)-----(\d{2}/\d{2}/\d{4})$")
_KEBIR_RE = re.compile(r"^\d{3}$")
_DOC_RE = re.compile(r"^(EF|EA|PS|MF|ÜB)\s+(\S+)")


def parse_yevmiye(filepath: str | Path, *, strict_totals: bool = False) -> MuavinDocument:
    """Luca Yevmiye Defteri Excel (.xlsx) dosyasını okur ve MuavinDocument döndürür."""
    path = Path(filepath)
    if not path.exists():
        raise FileNotFoundError(f"Dosya bulunamadı: {path}")
    if path.suffix.lower() == ".xls":
        raise ValueError(
            f"Eski .xls formatı desteklenmiyor: {path.name}. "
            "Lütfen Excel/LibreOffice ile .xlsx olarak kaydedip tekrar deneyin."
        )

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        # Luca exports can omit/truncate <dimension ref="A1:A1"/>; read_only=True drops rows.
        wb = openpyxl.load_workbook(path, data_only=True)

    try:
        ws = wb["YEVMİYE DEFTERİ"] if "YEVMİYE DEFTERİ" in wb.sheetnames else wb.active
        if ws is None:
            raise ValueError(f"Excel dosyasında aktif çalışma sayfası bulunamadı: {path.name}")

        company = ""
        donem = ""
        tarih_araligi = ""
        rows: list[LedgerRow] = []

        cur_madde = ""
        cur_fis = ""
        cur_tip = ""
        cur_date = None
        cur_side = ""
        cur_borc = 0.0
        cur_alacak = 0.0
        cur_desc_note = ""

        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row:
                continue
            c0 = row[0] if len(row) > 0 else None
            c1 = row[1] if len(row) > 1 else None
            c2 = row[2] if len(row) > 2 else None
            c3 = row[3] if len(row) > 3 else None
            c4 = row[4] if len(row) > 4 else None
            c5 = row[5] if len(row) > 5 else None

            if r_idx <= 5 and isinstance(c0, str):
                c0_s = c0.strip()
                c0_norm = tr_lower(c0_s)
                if r_idx == 2 and c0_s:
                    company = c0_s
                    continue
                if "dönem" in c0_norm:
                    donem = str(c1 or "").strip()
                    continue
                if "tarih aralığı" in c0_norm:
                    tarih_araligi = str(c1 or "").strip()
                    continue

            if isinstance(c0, str):
                c0_s = c0.strip()
                m_hdr = _VOUCHER_HDR_RE.match(c0_s)
                if m_hdr:
                    cur_madde, cur_fis, cur_tip, dt_str = (g.strip() for g in m_hdr.groups())
                    cur_date = _parse_date(dt_str)
                    cur_side = ""
                    cur_borc = 0.0
                    cur_alacak = 0.0
                    cur_desc_note = ""
                    continue

                if c0_s == "HESAP KODU":
                    continue

                if c0_s.startswith("FİŞ AÇIKLAMA"):
                    cur_desc_note = str(c1 or "").strip()
                    continue

                if c0_s.startswith("TOPLAM"):
                    if strict_totals and cur_date is not None:
                        exp_b = _to_float(c4)
                        exp_a = _to_float(c5)
                        if abs(cur_borc - exp_b) >= 0.01 or abs(cur_alacak - exp_a) >= 0.01:
                            raise ValueError(
                                f"Fiş toplam uyumsuzluğu ({cur_fis} / {cur_date}): "
                                f"okunan ({cur_borc:,.2f}, {cur_alacak:,.2f}) != "
                                f"beklenen ({exp_b:,.2f}, {exp_a:,.2f})"
                            )
                    cur_date = None
                    cur_side = ""
                    continue

                if _KEBIR_RE.match(c0_s):
                    b_val = _to_float(c4)
                    a_val = _to_float(c5)
                    if b_val != 0.0:
                        cur_side = "B"
                    elif a_val != 0.0:
                        cur_side = "A"
                    continue

                # Leaf (muavin) row: indented with at least 3 leading spaces and non-null amount
                if cur_date is not None and c0.startswith("   ") and c3 not in (None, ""):
                    amt = _to_float(c3)
                    desc = str(c2 or "").strip()
                    m_doc = _DOC_RE.match(desc)
                    doc_type = m_doc.group(1) if m_doc else ""
                    doc_no = m_doc.group(2) if m_doc else ""
                    borc = amt if cur_side == "B" else 0.0
                    alacak = amt if cur_side == "A" else 0.0
                    cur_borc += borc
                    cur_alacak += alacak
                    rows.append(
                        LedgerRow(
                            code=c0_s,
                            name=str(c1 or "").strip(),
                            date=cur_date,
                            tip=cur_tip,
                            fis_no=cur_fis,
                            desc=desc or cur_desc_note,
                            borc=borc,
                            alacak=alacak,
                            madde_no=cur_madde,
                            doc_type=doc_type,
                            doc_no=doc_no,
                        )
                    )
                    continue

                # Intermediate group rows (no leading spaces and containing '.') are skipped.
                if "." in c0_s:
                    continue
    finally:
        wb.close()

    return MuavinDocument(
        company=company,
        donem=donem,
        tarih_araligi=tarih_araligi,
        rows=rows,
        nakli_map={},
    )
