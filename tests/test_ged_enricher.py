"""
tests/test_ged_enricher.py — Unit tests for processing/ged_enricher.py (Step 9)
"""

import os
import tempfile
from datetime import date
from pathlib import Path

import openpyxl
import pytest

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

GED_SHEET = "Vue détaillée des documents 1"

# Minimum row width to cover col index 30 (0-based) = 31 columns
ROW_WIDTH = 31


def _make_ged_row(
    numero=None,
    indice=None,
    mission=None,
    date_limite=None,
    reponse_date=None,
    ecart=None,
    reponse=None,
) -> list:
    """Build a GED data row (31 cells, 0-based indices)."""
    row = [None] * ROW_WIDTH
    row[8]  = "LOT_TEST"      # col 8 LOT
    row[12] = numero           # col 12 NUMERO
    row[13] = indice           # col 13 INDICE
    row[25] = mission          # col 25 Mission
    row[27] = date_limite      # col 27 Date limite
    row[28] = reponse_date     # col 28 Réponse donnée le
    row[29] = ecart            # col 29 Écart
    row[30] = reponse          # col 30 Réponse
    return row


def _write_ged_workbook(rows: list[list]) -> str:
    """Write a GED workbook to a temp file and return its path."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = GED_SHEET

    # Row 1: dummy top row
    ws.append([None] * ROW_WIDTH)
    # Row 2: headers
    ws.append([None] * ROW_WIDTH)
    # Data rows from Row 3
    for row in rows:
        ws.append(row)

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
        path = f.name
    wb.save(path)
    return path


def _write_gf_workbook(rapport_rows: dict[str, list[list]]) -> str:
    """
    Write a GrandFichier workbook with RAPPORT_* sheets to a temp file.

    rapport_rows: { sheet_name: [ [SOURCE, RAPPORT_ID, DATE_FICHE, NUMERO, INDICE, REF_DOC, STATUT_NORM], ... ] }
    """
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    for sheet_name, rows in rapport_rows.items():
        ws = wb.create_sheet(title=sheet_name)
        # Row 1: header
        ws.append(["SOURCE", "RAPPORT_ID", "DATE_FICHE", "NUMERO", "INDICE", "REF_DOC", "STATUT_NORM"])
        for row in rows:
            ws.append(row)

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
        path = f.name
    wb.save(path)
    return path


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------

def test_enrich_skips_filled_rows():
    """Une ligne avec Réponse donnée le non vide → skipped, cellule intacte."""
    from processing.ged_enricher import enrich_ged_dump

    ged_path = _write_ged_workbook([
        _make_ged_row(
            numero="001234",
            indice="A",
            mission="0-AMO HQE",
            date_limite=date(2024, 1, 10),
            reponse_date=date(2024, 1, 15),  # already filled
            reponse="Validé sans observation",
        )
    ])

    gf_path = _write_gf_workbook({
        "RAPPORT_LE_SOMMER": [
            ["SRC", "R001", date(2024, 2, 1), "001234", "A", "REF_001", "VSO"],
        ]
    })

    with tempfile.TemporaryDirectory() as out_dir:
        stats = enrich_ged_dump(ged_path, gf_path, out_dir, "20240101_120000")

    assert stats["skipped"] == 1
    assert stats["enriched"] == 0
    assert stats["no_match"] == 0

    # Verify the cell was NOT overwritten
    wb = openpyxl.load_workbook(ged_path)
    ws = wb[GED_SHEET]
    row = list(ws.iter_rows(min_row=3, max_row=3, values_only=True))[0]
    # col[28] should still be date(2024,1,15)
    assert row[28] == date(2024, 1, 15)
    wb.close()

    os.unlink(ged_path)
    os.unlink(gf_path)


def test_enrich_fills_matching_row():
    """Une ligne vide, NUMERO+INDICE+Mission match → enrichissement complet."""
    from processing.ged_enricher import enrich_ged_dump

    ged_path = _write_ged_workbook([
        _make_ged_row(
            numero="001234",
            indice="B",
            mission="0-BET Acoustique",
            date_limite=date(2024, 1, 10),
            reponse_date=None,  # empty — to be filled
        )
    ])

    gf_path = _write_gf_workbook({
        "RAPPORT_AVLS": [
            ["SRC", "R001", date(2024, 2, 1), "001234", "B", "REF_001", "VAO"],
        ]
    })

    with tempfile.TemporaryDirectory() as out_dir:
        stats = enrich_ged_dump(ged_path, gf_path, out_dir, "20240101_120000")

        assert stats["enriched"] == 1
        assert stats["skipped"] == 0
        assert stats["no_match"] == 0

        # Verify output file was created
        out_file = Path(out_dir) / "GED_dump_updated_20240101_120000.xlsx"
        assert out_file.exists()

    # Also verify the original GED wb was updated in memory (saved to output)
    # Re-read original (unchanged on disk — we write to output_dir)
    os.unlink(ged_path)
    os.unlink(gf_path)


def test_ecart_positive():
    """date_limite=2024-01-10, date_fiche=2024-02-01 → écart = '+ 22'."""
    from processing.ged_enricher import enrich_ged_dump

    ged_path = _write_ged_workbook([
        _make_ged_row(
            numero="000001",
            indice="A",
            mission="0-AMO HQE",
            date_limite=date(2024, 1, 10),
            reponse_date=None,
        )
    ])

    gf_path = _write_gf_workbook({
        "RAPPORT_LE_SOMMER": [
            ["SRC", "R001", date(2024, 2, 1), "000001", "A", "REF", "VSO"],
        ]
    })

    with tempfile.TemporaryDirectory() as out_dir:
        stats = enrich_ged_dump(ged_path, gf_path, out_dir, "20240201_000000")

    # Verify écart in the saved output
    out_file = None
    # Since original ged was modified in-memory and saved to output_dir, we need
    # to check the output GED
    # We re-open the original (which was NOT saved — FUSE writes to output_dir)
    # Instead, open the saved copy
    with tempfile.TemporaryDirectory() as out_dir2:
        stats = enrich_ged_dump(ged_path, gf_path, out_dir2, "TS")
        out_file = Path(out_dir2) / "GED_dump_updated_TS.xlsx"
        wb = openpyxl.load_workbook(str(out_file))
        ws = wb[GED_SHEET]
        row = list(ws.iter_rows(min_row=3, max_row=3, values_only=True))[0]
        assert row[29] == "+ 22", f"Expected '+ 22', got {row[29]!r}"
        wb.close()

    os.unlink(ged_path)
    os.unlink(gf_path)


def test_ecart_negative():
    """date_limite=2024-01-10, date_fiche=2024-01-05 → écart = -5."""
    from processing.ged_enricher import enrich_ged_dump

    ged_path = _write_ged_workbook([
        _make_ged_row(
            numero="000002",
            indice="A",
            mission="0-AMO HQE",
            date_limite=date(2024, 1, 10),
            reponse_date=None,
        )
    ])

    gf_path = _write_gf_workbook({
        "RAPPORT_LE_SOMMER": [
            ["SRC", "R001", date(2024, 1, 5), "000002", "A", "REF", "VSO"],
        ]
    })

    with tempfile.TemporaryDirectory() as out_dir:
        stats = enrich_ged_dump(ged_path, gf_path, out_dir, "TS")
        out_file = Path(out_dir) / "GED_dump_updated_TS.xlsx"
        wb = openpyxl.load_workbook(str(out_file))
        ws = wb[GED_SHEET]
        row = list(ws.iter_rows(min_row=3, max_row=3, values_only=True))[0]
        assert row[29] == -5, f"Expected -5, got {row[29]!r}"
        wb.close()

    os.unlink(ged_path)
    os.unlink(gf_path)


def test_no_match_mission_unmapped():
    """Mission '0-BIM Manager' → no_match, ligne intacte."""
    from processing.ged_enricher import enrich_ged_dump

    ged_path = _write_ged_workbook([
        _make_ged_row(
            numero="000003",
            indice="A",
            mission="0-BIM Manager",   # not in MISSION_TO_RAPPORT
            date_limite=None,
            reponse_date=None,
        )
    ])

    gf_path = _write_gf_workbook({
        "RAPPORT_LE_SOMMER": [
            ["SRC", "R001", date(2024, 1, 5), "000003", "A", "REF", "VSO"],
        ]
    })

    with tempfile.TemporaryDirectory() as out_dir:
        stats = enrich_ged_dump(ged_path, gf_path, out_dir, "TS")

    assert stats["no_match"] == 1
    assert stats["enriched"] == 0
    assert stats["skipped"] == 0

    os.unlink(ged_path)
    os.unlink(gf_path)
