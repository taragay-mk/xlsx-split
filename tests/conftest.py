"""Dynamic openpyxl fixtures so no binary .xlsx files are committed to git."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
import pytest
from openpyxl.styles import Alignment, Font, PatternFill

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", _MAIN_NS)


def _inject_cached_value(xlsx_path: Path, sheet_xml: str, cell_ref: str, value: str) -> None:
    """Write a cached formula value <v> into a worksheet XML inside an .xlsx archive."""
    buf = io.BytesIO()
    with (
        zipfile.ZipFile(xlsx_path, "r") as zin,
        zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == sheet_xml:
                root = ET.fromstring(data)
                cell = root.find(f".//{{{_MAIN_NS}}}c[@r='{cell_ref}']")
                if cell is not None:
                    v_el = cell.find(f"{{{_MAIN_NS}}}v")
                    if v_el is None:
                        v_el = ET.SubElement(cell, f"{{{_MAIN_NS}}}v")
                    v_el.text = value
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(info, data)
    xlsx_path.write_bytes(buf.getvalue())


@pytest.fixture
def sample_workbook(tmp_path: Path) -> Path:
    """Create a styled multi-sheet workbook with formulas, merges, and a hidden sheet."""
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "KDV 2026"
    ws1["A1"] = "Dönem Özeti"
    ws1.merge_cells("A1:B1")
    ws1["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws1["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws1["A1"].alignment = Alignment(horizontal="center")
    ws1["A2"] = "Matrah"
    ws1["B2"] = 1500.5
    ws1["B2"].number_format = "#,##0.00"
    ws1.column_dimensions["A"].width = 22
    ws1.column_dimensions["B"].width = 18
    ws1.page_setup.orientation = ws1.ORIENTATION_LANDSCAPE
    ws1.print_area = "A1:B2"

    ws2 = wb.create_sheet("Rapor Özet")
    ws2["A1"] = "Bağlantılı Tutar"
    ws2["B1"] = "='KDV 2026'!B2"
    ws2["B1"].number_format = "#,##0.00"
    ws2["B2"] = "=B1*2"
    ws2["B3"] = '=IF(B1>0,"Sayfa1!A1","Yok")'
    ws2["B4"] = "='Rapor Özet'!B2"  # Self-reference should not warn as cross-sheet

    ws3 = wb.create_sheet("Gizli Sekme")
    ws3["A1"] = "Arşiv verisi"
    ws3.sheet_state = "hidden"

    out = tmp_path / "kaynak.xlsx"
    wb.save(out)
    wb.close()

    _inject_cached_value(out, "xl/worksheets/sheet2.xml", "B1", "1500.5")
    _inject_cached_value(out, "xl/worksheets/sheet2.xml", "B2", "3001")
    return out


@pytest.fixture
def single_sheet_workbook(tmp_path: Path) -> Path:
    """Create a workbook with a single visible worksheet."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TekSekme"
    ws["A1"] = "Merhaba"
    out = tmp_path / "tek.xlsx"
    wb.save(out)
    wb.close()
    return out
