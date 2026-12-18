"""Luca Full Muavin (.xlsx) okuyucu."""

from __future__ import annotations

import re
import warnings
from datetime import date, datetime
from pathlib import Path

import openpyxl

from luca_muavin.models import LedgerRow, MuavinDocument, NakliYekun, tr_lower

_ACCT_RE = re.compile(r"^(\d{3}(?:[.\-/][A-Za-z0-9]+)*)\s+(.*)$")


def _parse_date(val: object) -> date | None:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        text = val.strip()
        for fmt in ("%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                continue
    return None


def _to_float(val: object) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    text = str(val).strip().replace("TL", "").replace("₺", "").replace(" ", "")
    if not text or text in ("-", "—"):
        return 0.0
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return 0.0


def parse_muavin(filepath: str | Path) -> MuavinDocument:
    """Luca Full Muavin Excel (.xlsx) dosyasını okur ve yapılandırılmış belgeye dönüştürür."""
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
        ws = wb.active
        if ws is None:
            raise ValueError(f"Excel dosyasında aktif çalışma sayfası bulunamadı: {path.name}")

        company = ""
        donem = ""
        tarih_araligi = ""
        rows: list[LedgerRow] = []
        nakli_map: dict[str, NakliYekun] = {}

        current_code: str | None = None
        current_name = ""

        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row:
                continue
            c0 = row[0] if len(row) > 0 else None
            c1 = row[1] if len(row) > 1 else None
            c2 = row[2] if len(row) > 2 else None
            c3 = row[3] if len(row) > 3 else None
            c4 = row[4] if len(row) > 4 else None
            c5 = row[5] if len(row) > 5 else None

            if r_idx <= 10 and isinstance(c0, str):
                c0_norm = tr_lower(c0.strip())
                if r_idx == 2 and c0.strip():
                    company = c0.strip()
                elif "dönem" in c0_norm:
                    donem = str(c1 or "").strip()
                elif "tarih aralığı" in c0_norm:
                    tarih_araligi = str(c1 or "").strip()

            if isinstance(c0, str):
                m = _ACCT_RE.match(c0.strip())
                if m:
                    current_code = m.group(1)
                    current_name = m.group(2).strip()
                    continue

            if current_code is None:
                continue

            if isinstance(c3, str):
                c3_norm = tr_lower(c3)
                if "nakli yekün" in c3_norm or "nakli yekun" in c3_norm:
                    nakli_map[current_code] = NakliYekun(
                        code=current_code,
                        name=current_name,
                        borc=_to_float(c4),
                        alacak=_to_float(c5),
                    )
                    continue

            dt = _parse_date(c0)
            if dt is not None:
                rows.append(
                    LedgerRow(
                        code=current_code,
                        name=current_name,
                        date=dt,
                        tip=str(c1 or "").strip(),
                        fis_no=str(c2 or "").strip(),
                        desc=str(c3 or "").strip(),
                        borc=_to_float(c4),
                        alacak=_to_float(c5),
                    )
                )
    finally:
        wb.close()

    return MuavinDocument(
        company=company,
        donem=donem,
        tarih_araligi=tarih_araligi,
        rows=rows,
        nakli_map=nakli_map,
    )


def parse_ledger(filepath: str | Path) -> MuavinDocument:
    """Dosyanın Yevmiye Defteri mi Full Muavin mi olduğunu otomatik algılayıp okur."""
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
        ws = wb.active
        title = (ws.title or "").upper() if ws is not None else ""
        a1 = ""
        if ws is not None:
            first_val = ws["A1"].value
            a1 = str(first_val or "").upper()
        is_yevmiye = "YEVMİYE" in title or "YEVMIYE" in title or "YEVMİYE" in a1 or "YEVMIYE" in a1
    finally:
        wb.close()

    if is_yevmiye:
        from luca_muavin.yevmiye import parse_yevmiye

        return parse_yevmiye(path)
    return parse_muavin(path)
