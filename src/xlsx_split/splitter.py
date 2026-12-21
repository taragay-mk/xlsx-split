"""Core workbook splitting logic built on openpyxl and in-memory BytesIO copies."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from .sanitize import resolve_unique_path, sanitize_filename

_STRING_LITERAL_RE = re.compile(r'"(?:""|[^"])*"')
_SHEET_REF_RE = re.compile(
    r"(?:'((?:''|[^'])+)'|([A-Za-z0-9_.\u00C0-\u024F\u011E\u011F\u0130\u0131\u015E\u015F]+))!"
)


@dataclass(slots=True)
class SplitOptions:
    """Options controlling which sheets are exported and how files are written."""

    output_dir: Path | None = None
    sheets: list[str] | None = None
    exclude: list[str] | None = None
    include_hidden: bool = False
    values_only: bool = False
    prefix: str = ""


@dataclass(slots=True)
class SplitResult:
    """Outcome for a single exported worksheet."""

    sheet_name: str
    output_path: Path
    warnings: list[str] = field(default_factory=list)


def _extract_formula_text(value: object) -> str | None:
    if isinstance(value, str) and value.startswith("="):
        return value
    if isinstance(value, ArrayFormula) and isinstance(value.text, str):
        return value.text if value.text.startswith("=") else f"={value.text}"
    return None


def find_cross_sheet_references(ws: Worksheet) -> list[str]:
    """Detect formulas in ``ws`` that reference other worksheets."""
    current = ws.title.casefold()
    found_sheets: list[str] = []
    seen_sheets: set[str] = set()
    formula_count = 0

    for row in ws.iter_rows():
        for cell in row:
            formula = _extract_formula_text(cell.value)
            if formula is None:
                continue
            stripped = _STRING_LITERAL_RE.sub("", formula)
            matched_other = False
            for quoted, unquoted in _SHEET_REF_RE.findall(stripped):
                ref_name = (quoted.replace("''", "'") if quoted else unquoted).strip()
                if not ref_name or ref_name.casefold() == current:
                    continue
                matched_other = True
                key = ref_name.casefold()
                if key not in seen_sheets:
                    seen_sheets.add(key)
                    found_sheets.append(ref_name)
            if matched_other:
                formula_count += 1

    if not found_sheets:
        return []
    refs_label = ", ".join(found_sheets)
    return [f"Sekmeler arası formül: {refs_label} ({formula_count} hücre)"]


def _select_sheet_names(
    wb: openpyxl.Workbook,
    options: SplitOptions,
) -> list[str]:
    all_names = list(wb.sheetnames)
    include_filter = set(options.sheets) if options.sheets else None
    exclude_filter = set(options.exclude) if options.exclude else set()

    if include_filter is not None:
        missing = [name for name in options.sheets or [] if name not in all_names]
        if missing:
            raise ValueError(
                f"Belirtilen sekme bulunamadı: {', '.join(missing)}. Mevcut: {', '.join(all_names)}"
            )

    selected: list[str] = []
    for name in all_names:
        ws = wb[name]
        if not options.include_hidden and ws.sheet_state != "visible":
            continue
        if include_filter is not None and name not in include_filter:
            continue
        if name in exclude_filter:
            continue
        selected.append(name)

    if not selected:
        raise ValueError("Filtrelere uyan dışa aktarılacak sekme bulunamadı.")
    return selected


def split_workbook(source_path: Path, options: SplitOptions | None = None) -> list[SplitResult]:
    """Split ``source_path`` into one standalone ``.xlsx`` file per selected sheet."""
    opts = options or SplitOptions()
    source = Path(source_path)
    if not source.is_file():
        raise FileNotFoundError(f"Dosya bulunamadı: {source}")

    raw_bytes = source.read_bytes()
    output_dir = Path(opts.output_dir) if opts.output_dir is not None else source.parent
    output_dir.mkdir(parents=True, exist_ok=True)

    probe_wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=False, data_only=False)
    try:
        target_names = _select_sheet_names(probe_wb, opts)
    finally:
        probe_wb.close()

    results: list[SplitResult] = []
    used_paths: set[Path] = set()

    for sheet_name in target_names:
        wb = openpyxl.load_workbook(
            io.BytesIO(raw_bytes),
            read_only=False,
            data_only=opts.values_only,
        )
        try:
            for other in list(wb.sheetnames):
                if other != sheet_name:
                    wb.remove(wb[other])

            ws = wb[sheet_name]
            ws.sheet_state = "visible"
            wb.active = 0

            warnings = [] if opts.values_only else find_cross_sheet_references(ws)
            raw_stem = f"{opts.prefix}{sheet_name}" if opts.prefix else sheet_name
            stem = sanitize_filename(raw_stem)
            out_path = resolve_unique_path(output_dir, stem, suffix=".xlsx", used_paths=used_paths)
            wb.save(out_path)
        finally:
            wb.close()

        results.append(SplitResult(sheet_name=sheet_name, output_path=out_path, warnings=warnings))

    return results
