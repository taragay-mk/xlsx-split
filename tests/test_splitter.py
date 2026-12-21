from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from xlsx_split.cli import main
from xlsx_split.splitter import SplitOptions, split_workbook


def test_preserves_styles_merges_widths_formats_and_print_settings(
    sample_workbook: Path,
    tmp_path: Path,
) -> None:
    out_dir = tmp_path / "out"
    results = split_workbook(sample_workbook, SplitOptions(output_dir=out_dir))
    assert [r.sheet_name for r in results] == ["KDV 2026", "Rapor Özet"]

    wb = openpyxl.load_workbook(out_dir / "KDV 2026.xlsx")
    try:
        assert wb.sheetnames == ["KDV 2026"]
        ws = wb["KDV 2026"]
        assert str(ws.merged_cells) == "A1:B1"
        assert ws["A1"].font.bold is True
        assert ws["A1"].font.size == 14
        assert ws["A1"].fill.fgColor.rgb.endswith("1F4E78")
        assert ws["B2"].number_format == "#,##0.00"
        assert ws.column_dimensions["A"].width == pytest.approx(22.0)
        assert ws.column_dimensions["B"].width == pytest.approx(18.0)
        assert ws.page_setup.orientation == ws.ORIENTATION_LANDSCAPE
        assert "$A$1:$B$2" in (ws.print_area or "")
    finally:
        wb.close()


def test_cross_sheet_formula_warning_and_no_false_positives(
    sample_workbook: Path,
    tmp_path: Path,
) -> None:
    results = split_workbook(sample_workbook, SplitOptions(output_dir=tmp_path / "out"))
    by_name = {r.sheet_name: r for r in results}

    assert by_name["KDV 2026"].warnings == []
    warnings = by_name["Rapor Özet"].warnings
    assert len(warnings) == 1
    assert "KDV 2026" in warnings[0]
    assert "Sayfa1" not in warnings[0]
    assert "1 hücre" in warnings[0]


def test_values_only_writes_cached_values_without_formula_warnings(
    sample_workbook: Path,
    tmp_path: Path,
) -> None:
    out_dir = tmp_path / "vals"
    results = split_workbook(
        sample_workbook,
        SplitOptions(output_dir=out_dir, sheets=["Rapor Özet"], values_only=True),
    )
    assert len(results) == 1
    assert results[0].warnings == []

    wb = openpyxl.load_workbook(results[0].output_path, data_only=False)
    try:
        ws = wb["Rapor Özet"]
        assert ws["B1"].value == pytest.approx(1500.5)
        assert ws["B2"].value == 3001
    finally:
        wb.close()


def test_sheets_exclude_and_prefix_filters(sample_workbook: Path, tmp_path: Path) -> None:
    out_dir = tmp_path / "filtered"
    results = split_workbook(
        sample_workbook,
        SplitOptions(
            output_dir=out_dir,
            sheets=["KDV 2026", "Rapor Özet"],
            exclude=["Rapor Özet"],
            prefix="2026_11_",
        ),
    )
    assert len(results) == 1
    assert results[0].output_path.name == "2026_11_KDV 2026.xlsx"


def test_hidden_sheet_skipped_by_default_and_made_visible_when_included(
    sample_workbook: Path,
    tmp_path: Path,
) -> None:
    default_results = split_workbook(sample_workbook, SplitOptions(output_dir=tmp_path / "def"))
    assert "Gizli Sekme" not in [r.sheet_name for r in default_results]

    inc_results = split_workbook(
        sample_workbook,
        SplitOptions(output_dir=tmp_path / "inc", include_hidden=True),
    )
    assert "Gizli Sekme" in [r.sheet_name for r in inc_results]
    hidden_out = next(r.output_path for r in inc_results if r.sheet_name == "Gizli Sekme")
    wb = openpyxl.load_workbook(hidden_out)
    try:
        assert wb["Gizli Sekme"].sheet_state == "visible"
    finally:
        wb.close()


def test_single_sheet_workbook_and_cli_exit_code(
    single_sheet_workbook: Path,
    tmp_path: Path,
) -> None:
    out_dir = tmp_path / "single"
    rc = main([str(single_sheet_workbook), "-o", str(out_dir)])
    assert rc == 0
    assert (out_dir / "TekSekme.xlsx").exists()


def test_unquoted_cross_sheet_formula_detection(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Sayfa1"
    ws1["A1"] = 42
    ws2 = wb.create_sheet("Hedef")
    ws2["A1"] = "=Sayfa1!A1"
    src = tmp_path / "unquoted.xlsx"
    wb.save(src)
    wb.close()

    results = split_workbook(src, SplitOptions(output_dir=tmp_path / "out", sheets=["Hedef"]))
    assert len(results) == 1
    assert any("Sayfa1" in w for w in results[0].warnings)


def test_missing_sheet_filter_raises_value_error(sample_workbook: Path, tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="Olmayan"):
        split_workbook(
            sample_workbook,
            SplitOptions(output_dir=tmp_path / "err", sheets=["Olmayan"]),
        )
