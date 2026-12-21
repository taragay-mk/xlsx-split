"""Command-line interface for xlsx-split."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from rich.console import Console
from rich.table import Table

from . import __version__
from .splitter import SplitOptions, SplitResult, split_workbook


def _parse_sheet_args(values: list[str] | None) -> list[str] | None:
    if not values:
        return None
    items: list[str] = []
    for raw in values:
        for part in raw.split(","):
            name = part.strip()
            if name:
                items.append(name)
    return items or None


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlsx-split",
        description=(
            "Çok sekmeli Excel (.xlsx) dosyalarını stil, birleştirilmiş hücre, "
            "sütun genişliği ve yazdırma ayarlarını koruyarak ayrı dosyalara böler."
        ),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument("input", type=Path, help="Bölünecek kaynak Excel dosyası (.xlsx)")
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        default=None,
        help="Çıktı klasörü (varsayılan: kaynak dosyanın klasörü)",
    )
    parser.add_argument(
        "--sheets",
        action="append",
        default=None,
        help="Sadece belirtilen sekmeleri dışa aktar (virgülle veya tekrarlı)",
    )
    parser.add_argument(
        "--exclude",
        action="append",
        default=None,
        help="Hariç tutulacak sekmeler (virgülle veya tekrarlı)",
    )
    parser.add_argument(
        "--include-hidden",
        action="store_true",
        help="Gizli (hidden / veryHidden) sekmeleri görünür olarak dışa aktar",
    )
    parser.add_argument(
        "--values-only",
        action="store_true",
        help="Formüller yerine önbelleğe alınmış hesaplanmış değerleri yaz (data_only=True)",
    )
    parser.add_argument(
        "--prefix",
        default="",
        help="Çıktı dosya adlarının başına eklenecek önek (ör. '2026_11_')",
    )
    return parser


def _render_summary(console: Console, results: list[SplitResult]) -> None:
    table = Table(title="xlsx-split Özet", show_header=True, header_style="bold cyan")
    table.add_column("Sekme", style="bold")
    table.add_column("Çıktı Dosyası", style="green")
    table.add_column("Uyarı", style="yellow")

    for item in results:
        warning_text = "; ".join(item.warnings) if item.warnings else "-"
        table.add_row(item.sheet_name, item.output_path.name, warning_text)

    console.print(table)
    out_dir = results[0].output_path.parent
    console.print(f"[bold green]✓ {len(results)} sekme dışa aktarıldı:[/bold green] {out_dir}")


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    console = Console()
    options = SplitOptions(
        output_dir=args.output_dir,
        sheets=_parse_sheet_args(args.sheets),
        exclude=_parse_sheet_args(args.exclude),
        include_hidden=args.include_hidden,
        values_only=args.values_only,
        prefix=args.prefix,
    )

    try:
        results = split_workbook(args.input, options)
    except Exception as exc:
        console.print(f"[bold red]Hata:[/bold red] {exc}")
        return 1

    _render_summary(console, results)
    return 0


if __name__ == "__main__":
    sys.exit(main())
