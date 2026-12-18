"""Ortak veri modelleri (kdv-taslak entegrasyonuna hazır)."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date


def tr_lower(text: str) -> str:
    """Türkçe büyük/küçük harf dönüşümü (İ -> i, I -> ı) ve combining dot temizliği."""
    return text.replace("İ", "i").replace("I", "ı").lower().replace("\u0307", "")


@dataclass(slots=True)
class NakliYekun:
    """Hesap bazında dönem başı nakli yekün (devir) kaydı."""

    code: str
    name: str
    borc: float
    alacak: float

    @property
    def net_bakiye(self) -> float:
        return self.borc - self.alacak


@dataclass(slots=True)
class LedgerRow:
    """Tek bir muavin hareket satırı."""

    code: str
    name: str
    date: date
    tip: str
    fis_no: str
    desc: str
    borc: float
    alacak: float
    madde_no: str = ""
    doc_type: str = ""
    doc_no: str = ""

    @property
    def ym(self) -> str:
        return self.date.strftime("%Y-%m")

    @property
    def grup(self) -> str:
        return self.code[:3]

    @property
    def voucher_key(self) -> tuple[str, str]:
        return (self.date.isoformat(), self.fis_no)


@dataclass(slots=True)
class MuavinDocument:
    """Ayrıştırılmış Luca Full Muavin belgesi."""

    company: str
    donem: str
    tarih_araligi: str
    rows: list[LedgerRow] = field(default_factory=list)
    nakli_map: dict[str, NakliYekun] = field(default_factory=dict)

    @property
    def available_months(self) -> list[str]:
        return sorted({r.ym for r in self.rows})
