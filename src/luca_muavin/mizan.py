"""Luca Kümülatif Mizan (.xlsx) okuyucu ve veri modelleri."""

from __future__ import annotations

import re
import warnings
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

from luca_muavin.models import tr_lower
from luca_muavin.parser import _parse_date, _to_float

_DATE_RANGE_END_RE = re.compile(r"-\s*(\d{2}[./]\d{2}[./]\d{4})\s*$")


@dataclass(slots=True)
class MizanRow:
    """Tek bir Luca mizan hesap satırı."""

    code: str
    name: str
    currency: str
    borc: float
    alacak: float
    borc_bakiye: float
    alacak_bakiye: float
    is_leaf: bool

    @property
    def net_bakiye(self) -> float:
        return self.borc - self.alacak


@dataclass(slots=True)
class MizanDocument:
    """Ayrıştırılmış Luca Kümülatif Mizan belgesi."""

    company: str
    donem: str
    tarih_araligi: str
    rows: list[MizanRow] = field(default_factory=list)

    @property
    def end_ym(self) -> str | None:
        """Tarih aralığının bitiş ayını 'YYYY-MM' biçiminde döndürür."""
        m = _DATE_RANGE_END_RE.search(self.tarih_araligi.strip())
        if not m:
            return None
        dt = _parse_date(m.group(1))
        return dt.strftime("%Y-%m") if dt else None

    def leaf_map(self) -> dict[str, MizanRow]:
        """Yaprak hesapları hesap koduna göre indeksler."""
        return {r.code: r for r in self.rows if r.is_leaf}


def parse_mizan(filepath: str | Path) -> MizanDocument:
    """Luca Kümülatif Mizan Excel (.xlsx) dosyasını okur."""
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
        ws = wb["MİZAN"] if "MİZAN" in wb.sheetnames else wb.active
        if ws is None:
            raise ValueError(f"Excel dosyasında aktif çalışma sayfası bulunamadı: {path.name}")

        company = ""
        donem = ""
        tarih_araligi = ""
        rows: list[MizanRow] = []

        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if not row:
                continue
            c0 = row[0] if len(row) > 0 else None
            c1 = row[1] if len(row) > 1 else None
            c2 = row[2] if len(row) > 2 else None
            c3 = row[3] if len(row) > 3 else None
            c4 = row[4] if len(row) > 4 else None
            c5 = row[5] if len(row) > 5 else None
            c6 = row[6] if len(row) > 6 else None

            if r_idx <= 6:
                if r_idx == 2 and isinstance(c0, str) and c0.strip():
                    company = c0.strip()
                elif isinstance(c0, str) and "dönem" in tr_lower(c0):
                    donem = str(c1 or "").strip()
                elif isinstance(c0, str) and "tarih aralığı" in tr_lower(c0):
                    tarih_araligi = str(c1 or "").strip()
                continue

            if c0 is None:
                continue
            code = str(c0).strip()
            if not code or tr_lower(code).startswith("genel toplam"):
                continue

            currency = str(c2 or "").strip()
            rows.append(
                MizanRow(
                    code=code,
                    name=str(c1 or "").strip(),
                    currency=currency,
                    borc=_to_float(c3),
                    alacak=_to_float(c4),
                    borc_bakiye=_to_float(c5),
                    alacak_bakiye=_to_float(c6),
                    is_leaf=bool(currency),
                )
            )
    finally:
        wb.close()

    return MizanDocument(
        company=company,
        donem=donem,
        tarih_araligi=tarih_araligi,
        rows=rows,
    )
