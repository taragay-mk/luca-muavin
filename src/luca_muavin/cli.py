"""luca-muavin komut satırı arayüzü."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from rich.console import Console
from rich.table import Table

from luca_muavin import __version__
from luca_muavin.excel import export_kdv_workbook
from luca_muavin.kdv import analyze_kdv
from luca_muavin.mizan import parse_mizan
from luca_muavin.parser import parse_ledger

console = Console()


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="luca-muavin",
        description=(
            "Luca Full Muavin (.xlsx) dosyasından KDV Kontrol ve 6xx çalışma kağıdı üretir."
        ),
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    p.add_argument("input", type=Path, help="Luca Full Muavin Excel dosyası (.xlsx)")
    p.add_argument("-o", "--output", type=Path, default=None, help="Çıktı .xlsx dosya yolu")
    p.add_argument(
        "-m",
        "--month",
        type=str,
        default=None,
        help="İşlenecek ay (YYYY-MM). Varsayılan: otomatik son ay",
    )
    p.add_argument(
        "--mizan",
        type=Path,
        default=None,
        help="Opsiyonel Luca Kümülatif Mizan (.xlsx) — 190 devir ve K6 mutabakatı için",
    )
    p.add_argument(
        "--devir-190",
        type=float,
        default=None,
        help="Opsiyonel önceki dönemden devreden 190 KDV tutarı (en yüksek öncelik)",
    )
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        doc = parse_ledger(args.input)
        mizan = parse_mizan(args.mizan) if args.mizan is not None else None
        analysis = analyze_kdv(
            doc,
            month=args.month,
            mizan=mizan,
            devir_190_override=args.devir_190,
        )
    except Exception as exc:
        console.print(f"[bold red]Hata:[/bold red] {exc}")
        return 1

    out_path = args.output
    if out_path is None:
        ym_slug = analysis.selected_month.replace("-", "_")
        out_path = args.input.with_name(f"{args.input.stem}_kdv_{ym_slug}.xlsx")

    export_kdv_workbook(analysis, out_path)

    tbl = Table(title=f"Luca Muavin KDV Özeti — {analysis.company} ({analysis.selected_month})")
    tbl.add_column("Metrik", style="cyan")
    tbl.add_column("Değer", justify="right", style="bold")
    tbl.add_row("Toplam Okunan Satır", str(len(doc.rows)))
    tbl.add_row("Mevcut Aylar", ", ".join(analysis.available_months))
    tbl.add_row("190 Devir", f"{analysis.devir_190:,.2f} TL ({analysis.devir_190_source})")
    tbl.add_row("KDV Hareket Satırı (190/191/391)", str(len(analysis.kdv_rows)))
    tbl.add_row("6xx KDV İlgili (Üst Blok)", str(len(analysis.rows_6xx_kdv)))
    tbl.add_row("6xx KDV İlgisiz (Alt Blok)", str(len(analysis.rows_6xx_other)))
    tbl.add_row("Tahakkuk/Mahsup Fişi", str(len(analysis.tahakkuk_vouchers)))
    kdv2_diff = abs(analysis.kdv2_191_borc - analysis.kdv2_360_alacak)
    tbl.add_row("KDV-2 (191 ↔ 360) Fark", f"{kdv2_diff:,.2f} TL")
    if analysis.k6_status:
        tbl.add_row(
            "K6 Mizan ↔ Muavin", f"{analysis.k6_status} (maks {analysis.k6_max_diff:,.2f} TL)"
        )
    console.print(tbl)
    console.print(f"[bold green]Çıktı oluşturuldu:[/bold green] {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
