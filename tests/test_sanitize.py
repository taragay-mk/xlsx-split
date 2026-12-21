from __future__ import annotations

from pathlib import Path

from xlsx_split.sanitize import resolve_unique_path, sanitize_filename


def test_sanitize_removes_forbidden_chars_and_collapses_whitespace() -> None:
    assert sanitize_filename('KDV: 2026 / Özet * "Final"?') == "KDV 2026 Özet Final"
    assert sanitize_filename("  Şirket\tİçi   Rapor  ") == "Şirket İçi Rapor"
    assert sanitize_filename("Çalışma | Ğüşİöç \\ Test") == "Çalışma Ğüşİöç Test"
    assert sanitize_filename("rapor.2026..") == "rapor.2026"


def test_sanitize_empty_and_reserved_fallback() -> None:
    assert sanitize_filename("") == "sheet"
    assert sanitize_filename("   / : * ? <> |  ") == "sheet"
    assert sanitize_filename("...") == "sheet"
    assert sanitize_filename("CON") == "CON_sheet"
    assert sanitize_filename("nul") == "nul_sheet"


def test_resolve_unique_path_appends_suffix_without_overwriting(tmp_path: Path) -> None:
    first = resolve_unique_path(tmp_path, "Rapor", ".xlsx")
    assert first == tmp_path / "Rapor.xlsx"
    first.write_bytes(b"existing")

    second = resolve_unique_path(tmp_path, "Rapor", ".xlsx")
    assert second == tmp_path / "Rapor_2.xlsx"
    second.write_bytes(b"existing")

    third = resolve_unique_path(tmp_path, "Rapor", ".xlsx")
    assert third == tmp_path / "Rapor_3.xlsx"


def test_resolve_unique_path_respects_used_set(tmp_path: Path) -> None:
    used: set[Path] = set()
    p1 = resolve_unique_path(tmp_path, "Ozet", ".xlsx", used_paths=used)
    p2 = resolve_unique_path(tmp_path, "Ozet", ".xlsx", used_paths=used)
    assert p1 == tmp_path / "Ozet.xlsx"
    assert p2 == tmp_path / "Ozet_2.xlsx"
