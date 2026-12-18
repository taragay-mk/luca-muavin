"""Fiş bazlı KDV analiz, sınıflandırma ve kontrol motoru."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date

from luca_muavin.mizan import MizanDocument
from luca_muavin.models import LedgerRow, MuavinDocument, tr_lower
from luca_muavin.voucher import _is_kdv2_line

_ALWAYS_KDV_6XX = ("600", "601", "602", "610", "611", "612")
_NEVER_KDV_6XX = ("620", "621", "622", "623", "630", "631", "632", "660", "661")


@dataclass(slots=True)
class FlaggedKdvRow:
    grup: str
    code: str
    name: str
    date: date | None
    tip: str
    fis_no: str
    desc: str
    borc: float
    alacak: float
    flag: str
    doc_type: str = ""
    doc_no: str = ""


@dataclass(slots=True)
class Classified6xxRow:
    row: LedgerRow
    kdv_ilgili: bool
    reason: str


@dataclass(slots=True)
class KdvAnalysis:
    company: str
    donem: str
    tarih_araligi: str
    selected_month: str
    available_months: list[str]
    kdv_rows: list[FlaggedKdvRow] = field(default_factory=list)
    rows_6xx_kdv: list[Classified6xxRow] = field(default_factory=list)
    rows_6xx_other: list[Classified6xxRow] = field(default_factory=list)
    tahakkuk_vouchers: set[tuple[str, str]] = field(default_factory=set)
    kdv2_vouchers: set[tuple[str, str]] = field(default_factory=set)
    kdv2_191_borc: float = 0.0
    kdv2_360_alacak: float = 0.0
    devir_190: float = 0.0
    devir_190_source: str = ""
    k5_status: str = ""
    k5_detail: str = ""
    k6_status: str = ""
    k6_max_diff: float = 0.0
    k6_detail: str = ""
    k6_diffs: list[str] = field(default_factory=list)

    @property
    def sub_accounts(self) -> list[tuple[str, str, str]]:
        seen: set[str] = set()
        result: list[tuple[str, str, str]] = []
        for r in self.kdv_rows:
            if r.code not in seen:
                seen.add(r.code)
                result.append((r.grup, r.code, r.name))
        return result


def _is_kdv2_191(row: LedgerRow) -> bool:
    return row.code.startswith("191") and _is_kdv2_line(row)


def _is_kdv2_360(row: LedgerRow) -> bool:
    return row.code.startswith("360") and _is_kdv2_line(row)


def _resolve_devir_190(
    doc: MuavinDocument,
    prior_rows: list[LedgerRow],
    month_rows: list[LedgerRow],
    selected: str,
    mizan: MizanDocument | None,
    devir_190_override: float | None,
) -> tuple[list[FlaggedKdvRow], float, str, str, str]:
    """190 devir satırlarını öncelik sırasıyla üretir: override > mizan > muavin."""
    out: list[FlaggedKdvRow] = []

    if devir_190_override is not None:
        amt = float(devir_190_override)
        if abs(amt) > 0.005:
            out.append(
                FlaggedKdvRow(
                    grup="190",
                    code="190.01.0001",
                    name="Devreden Katma Değer Vergisi",
                    date=None,
                    tip="DEVİR",
                    fis_no="",
                    desc="Önceki Dönemden Devreden KDV (CLI --devir-190)",
                    borc=amt if amt >= 0 else 0.0,
                    alacak=abs(amt) if amt < 0 else 0.0,
                    flag="DEVİR",
                )
            )
        return (
            out,
            amt,
            "CLI --devir-190",
            "OK",
            f"CLI --devir-190 ile verildi: {amt:,.2f} TL",
        )

    if mizan is not None:
        leaf_190 = [r for r in mizan.rows if r.is_leaf and r.code.startswith("190")]
        if not leaf_190:
            return (
                out,
                0.0,
                "Mizan (yok)",
                "BİLGİ",
                "Mizan verildi; 190 mizanda yok (bakiye 0,00 TL kabul edildi)",
            )
        mizan_end = mizan.end_ym
        mizan_includes_selected = mizan_end is None or mizan_end >= selected
        month_190_net: dict[str, float] = defaultdict(float)
        if mizan_includes_selected:
            for r in month_rows:
                if r.code.startswith("190"):
                    month_190_net[r.code] += r.borc - r.alacak

        total_devir = 0.0
        for mr in sorted(leaf_190, key=lambda x: x.code):
            devir_net = round(mr.net_bakiye - month_190_net.get(mr.code, 0.0), 2)
            total_devir += devir_net
            if abs(devir_net) > 0.005:
                out.append(
                    FlaggedKdvRow(
                        grup="190",
                        code=mr.code,
                        name=mr.name,
                        date=None,
                        tip="DEVİR",
                        fis_no="",
                        desc="Önceki Dönemden Devreden KDV (Mizan)",
                        borc=devir_net if devir_net >= 0 else 0.0,
                        alacak=abs(devir_net) if devir_net < 0 else 0.0,
                        flag="DEVİR",
                    )
                )
        end_lbl = mizan.tarih_araligi or "kümülatif"
        return (
            out,
            round(total_devir, 2),
            "Mizan",
            "OK",
            f"Mizandan ({end_lbl}) devir alındı: {total_devir:,.2f} TL",
        )

    # Fallback: muavin Nakli Yekün + önceki ay hareketleri
    devir_map: dict[str, list[float | str]] = {}
    for code, ny in doc.nakli_map.items():
        if code.startswith("190"):
            devir_map[code] = [ny.name, ny.borc, ny.alacak]
    for r in prior_rows:
        if r.code.startswith("190"):
            if r.code not in devir_map:
                devir_map[r.code] = [r.name, 0.0, 0.0]
            devir_map[r.code][1] = float(devir_map[r.code][1]) + r.borc
            devir_map[r.code][2] = float(devir_map[r.code][2]) + r.alacak

    total_devir = 0.0
    for code, (name, nb, na) in sorted(devir_map.items()):
        net = round(float(nb) - float(na), 2)
        total_devir += net
        if abs(net) > 0.005:
            out.append(
                FlaggedKdvRow(
                    grup="190",
                    code=code,
                    name=str(name),
                    date=None,
                    tip="DEVİR",
                    fis_no="",
                    desc="Önceki Dönemden Devreden KDV",
                    borc=float(nb),
                    alacak=float(na),
                    flag="DEVİR",
                )
            )
    if out:
        return out, round(total_devir, 2), "Muavin", "OK", "190 Devreden KDV muavinden alındı."
    return (
        out,
        0.0,
        "Yok",
        "UYARI",
        "190 muavinde yok (hareketsiz olabilir) — --mizan veya --devir-190 ile doğrulayın",
    )


def _compute_k6_reconciliation(
    doc: MuavinDocument,
    month_rows: list[LedgerRow],
    selected: str,
    mizan: MizanDocument,
) -> tuple[str, float, str, list[str]]:
    """Mizan ↔ Muavin (191/391/360.02) kümülatif borç/alacak mutabakatı."""
    if not doc.nakli_map:
        return (
            "BİLGİ",
            0.0,
            "Kaynak: Yevmiye Defteri (nakli yekün yok; kümülatif mizan karşılaştırması atlandı)",
            [],
        )
    leaves = mizan.leaf_map()
    mizan_end = mizan.end_ym
    includes_selected = mizan_end is None or mizan_end >= selected

    active_codes = sorted(
        {r.code for r in month_rows if r.code.startswith(("191.", "391.", "360.02."))}
    )
    month_totals: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])
    if includes_selected:
        for r in month_rows:
            if r.code in active_codes:
                month_totals[r.code][0] += r.borc
                month_totals[r.code][1] += r.alacak

    max_diff = 0.0
    diffs: list[str] = []
    for code in active_codes:
        ny = doc.nakli_map.get(code)
        muavin_b = (ny.borc if ny else 0.0) + month_totals[code][0]
        muavin_a = (ny.alacak if ny else 0.0) + month_totals[code][1]
        mr = leaves.get(code)
        mizan_b = mr.borc if mr else 0.0
        mizan_a = mr.alacak if mr else 0.0
        diff_b = abs(muavin_b - mizan_b)
        diff_a = abs(muavin_a - mizan_a)
        acct_max = max(diff_b, diff_a)
        if acct_max > max_diff:
            max_diff = acct_max
        if acct_max >= 0.01:
            diffs.append(f"{code} (B fark: {diff_b:,.2f}, A fark: {diff_a:,.2f})")

    scope = "Nakli+Ay İçi" if includes_selected else f"Nakli ↔ Mizan ({mizan_end})"
    if max_diff < 0.01:
        return (
            "OK",
            round(max_diff, 2),
            f"{len(active_codes)} hesap uyumlu ({scope}, maks fark: {max_diff:,.2f} TL)",
            [],
        )
    detail = f"{len(diffs)} hesapta fark ({scope}): " + "; ".join(diffs[:4])
    if len(diffs) > 4:
        detail += f" (+{len(diffs) - 4})"
    return "KONTROL", round(max_diff, 2), detail, diffs


def analyze_kdv(
    doc: MuavinDocument,
    month: str | None = None,
    mizan: MizanDocument | None = None,
    devir_190_override: float | None = None,
) -> KdvAnalysis:
    """Muavin belgesini seçili ay için KDV-1/KDV-2 ve 6xx sınıflandırmasına tabi tutar."""
    months = doc.available_months
    if not months:
        raise ValueError("Muavin dosyasında geçerli hareket satırı bulunamadı.")

    selected = month if month else months[-1]
    if selected not in months:
        raise ValueError(f"Seçilen ay ({selected}) dosyada yok. Mevcut aylar: {', '.join(months)}")

    month_rows = [r for r in doc.rows if r.ym == selected]
    prior_rows = [r for r in doc.rows if r.ym < selected]

    vouchers: dict[tuple[str, str], list[LedgerRow]] = defaultdict(list)
    for r in month_rows:
        vouchers[r.voucher_key].append(r)

    tahakkuk_vouchers: set[tuple[str, str]] = set()
    kdv2_vouchers: set[tuple[str, str]] = set()
    vouchers_with_kdv: set[tuple[str, str]] = set()

    for vk, vrows in vouchers.items():
        has_191_cr = any(x.code.startswith("191") and x.alacak > 0 for x in vrows)
        has_391_dr = any(x.code.startswith("391") and x.borc > 0 for x in vrows)
        if has_191_cr and has_391_dr:
            tahakkuk_vouchers.add(vk)

        if any(_is_kdv2_191(x) or _is_kdv2_360(x) for x in vrows):
            kdv2_vouchers.add(vk)

        if any(x.code.startswith(("191", "391")) for x in vrows):
            vouchers_with_kdv.add(vk)

    kdv_rows, devir_190_val, devir_src, k5_status, k5_detail = _resolve_devir_190(
        doc, prior_rows, month_rows, selected, mizan, devir_190_override
    )

    for r in month_rows:
        if r.code.startswith(("190", "191", "391")):
            flags: list[str] = []
            if r.voucher_key in tahakkuk_vouchers:
                flags.append("TAHAKKUK/MAHSUP")
            elif (r.grup == "191" and r.alacak > 0) or (r.grup == "391" and r.borc > 0):
                flags.append("TERS_KAYIT")
            if _is_kdv2_191(r):
                flags.append("KDV2")
            kdv_rows.append(
                FlaggedKdvRow(
                    grup=r.grup,
                    code=r.code,
                    name=r.name,
                    date=r.date,
                    tip=r.tip,
                    fis_no=r.fis_no,
                    desc=r.desc,
                    borc=r.borc,
                    alacak=r.alacak,
                    flag=", ".join(flags) if flags else "NORMAL",
                    doc_type=r.doc_type,
                    doc_no=r.doc_no,
                )
            )

    kdv_rows.sort(key=lambda x: (x.grup, x.code, x.date or date(1900, 1, 1), x.fis_no))

    # 6xx İki Bölümlü Sınıflandırma
    rows_6xx_kdv: list[Classified6xxRow] = []
    rows_6xx_other: list[Classified6xxRow] = []

    sorted_6xx = sorted(
        (x for x in month_rows if x.code.startswith("6")),
        key=lambda x: (x.code, x.date, x.fis_no),
    )
    for r in sorted_6xx:
        name_l = tr_lower(r.name)
        has_kdv_in_voucher = r.voucher_key in vouchers_with_kdv
        name_implies_kdv = (
            "kdv'li" in name_l
            or "kdvli" in name_l
            or ("kdv" in name_l and "kdv siz" not in name_l and "kdvsiz" not in name_l)
        )

        if r.grup in _ALWAYS_KDV_6XX:
            rows_6xx_kdv.append(
                Classified6xxRow(row=r, kdv_ilgili=True, reason="Satış / İndirim Matrahı")
            )
        elif r.grup in _NEVER_KDV_6XX:
            rows_6xx_other.append(
                Classified6xxRow(row=r, kdv_ilgili=False, reason="Yansıtma / Finansman")
            )
        elif has_kdv_in_voucher:
            rows_6xx_kdv.append(
                Classified6xxRow(row=r, kdv_ilgili=True, reason="KDV'li Fiş (391/191 Var)")
            )
        elif name_implies_kdv:
            rows_6xx_kdv.append(
                Classified6xxRow(
                    row=r, kdv_ilgili=True, reason="KONTROL: KDV'li Hesap Ama 391/191 Yok"
                )
            )
        else:
            reason = (
                "Kur Değerleme (KDV'siz)"
                if r.grup in ("646", "656")
                else "KDV'siz Diğer Gelir/Gider"
            )
            rows_6xx_other.append(Classified6xxRow(row=r, kdv_ilgili=False, reason=reason))

    kdv2_360_alacak = sum(
        r.alacak - r.borc
        for r in month_rows
        if _is_kdv2_360(r) and r.voucher_key not in tahakkuk_vouchers
    )
    kdv2_191_borc = sum(
        r.borc - r.alacak
        for r in kdv_rows
        if r.grup == "191" and "KDV2" in r.flag and "TAHAKKUK/MAHSUP" not in r.flag
    )

    k6_status, k6_max_diff, k6_detail, k6_diffs = "", 0.0, "", []
    if mizan is not None:
        k6_status, k6_max_diff, k6_detail, k6_diffs = _compute_k6_reconciliation(
            doc, month_rows, selected, mizan
        )

    return KdvAnalysis(
        company=doc.company,
        donem=doc.donem,
        tarih_araligi=doc.tarih_araligi,
        selected_month=selected,
        available_months=months,
        kdv_rows=kdv_rows,
        rows_6xx_kdv=rows_6xx_kdv,
        rows_6xx_other=rows_6xx_other,
        tahakkuk_vouchers=tahakkuk_vouchers,
        kdv2_vouchers=kdv2_vouchers,
        kdv2_191_borc=kdv2_191_borc,
        kdv2_360_alacak=kdv2_360_alacak,
        devir_190=devir_190_val,
        devir_190_source=devir_src,
        k5_status=k5_status,
        k5_detail=k5_detail,
        k6_status=k6_status,
        k6_max_diff=k6_max_diff,
        k6_detail=k6_detail,
        k6_diffs=k6_diffs,
    )
