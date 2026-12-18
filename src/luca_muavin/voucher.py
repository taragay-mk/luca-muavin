"""kdv-taslak entegrasyonu için fiş (Voucher) rekonstrüksiyon motoru."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date

from luca_muavin.models import LedgerRow, tr_lower


def _is_kdv2_line(row: LedgerRow) -> bool:
    name_l = tr_lower(row.name)
    if row.code.startswith("191"):
        return "sorumlu" in name_l or ".109." in row.code or row.code.endswith(".109")
    if row.code.startswith("360"):
        return (
            "sorumlu" in name_l
            or "kdv-2" in name_l
            or "kdv2" in name_l
            or "kdv 2" in name_l
            or "tevkif" in name_l
        )
    return False


@dataclass(slots=True)
class Voucher:
    """Aynı (tarih, fiş_no) anahtarındaki muavin satırlarından yeniden kurulan fiş."""

    date: date
    fis_no: str
    tip: str
    rows: list[LedgerRow] = field(default_factory=list)

    @property
    def total_borc(self) -> float:
        return sum(r.borc for r in self.rows)

    @property
    def total_alacak(self) -> float:
        return sum(r.alacak for r in self.rows)

    @property
    def is_balanced(self) -> bool:
        return abs(self.total_borc - self.total_alacak) < 0.01

    @property
    def account_groups(self) -> set[str]:
        return {r.grup for r in self.rows}

    @property
    def has_kdv(self) -> bool:
        return any(r.grup in ("191", "391") for r in self.rows)

    @property
    def is_tahakkuk(self) -> bool:
        has_191_cr = any(r.code.startswith("191") and r.alacak > 0 for r in self.rows)
        has_391_dr = any(r.code.startswith("391") and r.borc > 0 for r in self.rows)
        return has_191_cr and has_391_dr

    @property
    def is_kdv2(self) -> bool:
        return any(_is_kdv2_line(r) for r in self.rows)

    @property
    def has_fixed_asset_sale(self) -> bool:
        groups = self.account_groups
        return "391" in groups and bool(groups & {"253", "254", "255"})

    @property
    def has_kkeg(self) -> bool:
        groups = self.account_groups
        return "770" in groups and bool(groups & {"689", "950"})


def build_vouchers(rows: list[LedgerRow], month: str | None = None) -> list[Voucher]:
    """Muavin satırlarını tarih ve fiş no'ya göre gruplayıp Voucher listesi üretir."""
    filtered = [r for r in rows if month is None or r.ym == month]
    grouped: dict[tuple[date, str], list[LedgerRow]] = defaultdict(list)
    for r in filtered:
        grouped[(r.date, r.fis_no)].append(r)

    return [
        Voucher(date=dt, fis_no=fno, tip=vrows[0].tip, rows=vrows)
        for (dt, fno), vrows in sorted(grouped.items(), key=lambda kv: kv[0])
    ]
