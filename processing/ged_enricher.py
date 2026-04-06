"""
processing/ged_enricher.py — Step 9 : GED dump enrichment

Enrichit le dump GED avec les dates et statuts extraits des rapports PDF BET
(via les feuilles RAPPORT_* du GrandFichier mis à jour).

Règle absolue : ONLY FILL EMPTY ROWS.
Une ligne GED dont `Réponse donnée le` (col index 28, 0-based) est déjà remplie
n'est jamais touchée.
"""

from __future__ import annotations

import shutil
import tempfile
from datetime import date, datetime
from pathlib import Path

import openpyxl

# ── Mission GED (col 25) → feuille RAPPORT_* dans le GF mis à jour ──────────
MISSION_TO_RAPPORT: dict[str, str] = {
    "0-AMO HQE":            "RAPPORT_LE_SOMMER",
    "A-AMO HQE":            "RAPPORT_LE_SOMMER",
    "B-AMO HQE":            "RAPPORT_LE_SOMMER",
    "H-AMO HQE":            "RAPPORT_LE_SOMMER",
    "0-BET Acoustique":     "RAPPORT_AVLS",
    "A-BET Acoustique":     "RAPPORT_AVLS",
    "B-BET Acoustique":     "RAPPORT_AVLS",
    "H-BET Acoustique":     "RAPPORT_AVLS",
    "0-BET Structure":      "RAPPORT_TERRELL",
    "A-BET Structure":      "RAPPORT_TERRELL",
    "B-BET Structure":      "RAPPORT_TERRELL",
    "H-BET Structure":      "RAPPORT_TERRELL",
    "0-Bureau de Contrôle": "RAPPORT_SOCOTEC",
}

# ── Statut normalisé pipeline → libellé Réponse GED (col 30) ─────────────────
STATUT_TO_GED_REPONSE: dict[str, str] = {
    "VSO": "Validé sans observation",
    "VAO": "Validé avec observation",
    "REF": "Refusé",
    "HM":  "Hors Mission",
    "DEF": "Défavorable",
    "SUS": "Suspendu",
    "FAV": "Favorable",
    "ANN": "Refusé",
}

# ── GED sheet name ─────────────────────────────────────────────────────────────
GED_SHEET_NAME = "Vue détaillée des documents 1"

# ── Column indices (0-based) in the GED sheet ─────────────────────────────────
COL_LOT       = 8
COL_NUMERO    = 12
COL_INDICE    = 13
COL_MISSION   = 25
COL_DATE_LIM  = 27
COL_DATE_REP  = 28   # Réponse donnée le — clé de décision
COL_ECART     = 29   # Écart avec la date de réponse prévue
COL_REPONSE   = 30   # Réponse


def _to_date(value) -> date | None:
    """Convert an openpyxl cell value to a date object, or return None."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        v = value.strip()
        if not v:
            return None
        # Try YYYY-MM-DD
        try:
            return datetime.strptime(v, "%Y-%m-%d").date()
        except ValueError:
            pass
        # Try DD/MM/YYYY
        try:
            return datetime.strptime(v, "%d/%m/%Y").date()
        except ValueError:
            pass
    return None


def _build_rapport_index(gf_updated_path: str) -> dict[str, dict[tuple, dict]]:
    """
    Lit les 4 feuilles RAPPORT_* du GrandFichier mis à jour.

    Retourne :
        {
          'RAPPORT_LE_SOMMER': { (numero_norm, indice_norm): {'statut': str, 'date': date|None} },
          'RAPPORT_AVLS':      { ... },
          'RAPPORT_TERRELL':   { ... },
          'RAPPORT_SOCOTEC':   { ... },
        }

    Clé de matching :
        numero_norm = str(col4_value).strip().zfill(6)
        indice_norm = str(col5_value).strip().upper()

    Si une feuille RAPPORT_* est absente du GF → retourner dict vide pour elle.
    Si STATUT_NORM est vide ou None → ne pas indexer cette ligne.

    DATE_FICHE (col 3) peut être :
        - un objet datetime/date openpyxl  → convertir en date
        - une chaîne 'YYYY-MM-DD'          → parser
        - une chaîne 'DD/MM/YYYY'          → parser
        - None                             → stocker None

    En cas de clé dupliquée (même NUMERO+INDICE dans le même RAPPORT_*) :
        garder la première occurrence (la plus ancienne insérée).
    """
    RAPPORT_SHEETS = [
        "RAPPORT_LE_SOMMER",
        "RAPPORT_AVLS",
        "RAPPORT_TERRELL",
        "RAPPORT_SOCOTEC",
    ]

    result: dict[str, dict[tuple, dict]] = {s: {} for s in RAPPORT_SHEETS}

    wb = openpyxl.load_workbook(gf_updated_path, read_only=True, data_only=True)
    try:
        for sheet_name in RAPPORT_SHEETS:
            if sheet_name not in wb.sheetnames:
                continue  # leave empty dict

            ws = wb[sheet_name]
            index: dict[tuple, dict] = {}

            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if row_idx == 1:
                    continue  # skip header

                # RAPPORT_* columns are 1-based in openpyxl, but iter_rows gives 0-based tuples
                # col 1=SOURCE, col 2=RAPPORT_ID, col 3=DATE_FICHE, col 4=NUMERO,
                # col 5=INDICE, col 6=REF_DOC, col 7=STATUT_NORM
                # → tuple index = col - 1
                if len(row) < 7:
                    continue

                date_fiche_raw = row[2]   # col 3 (0-based: 2)
                numero_raw     = row[3]   # col 4
                indice_raw     = row[4]   # col 5
                statut_norm    = row[6]   # col 7

                if not statut_norm or str(statut_norm).strip() == "":
                    continue

                numero_norm = str(numero_raw).strip().zfill(6) if numero_raw is not None else ""
                indice_norm = str(indice_raw).strip().upper()  if indice_raw is not None else ""

                lookup_key = (numero_norm, indice_norm)

                # Keep first occurrence (no overwrite)
                if lookup_key in index:
                    continue

                index[lookup_key] = {
                    "statut": str(statut_norm).strip(),
                    "date":   _to_date(date_fiche_raw),
                }

            result[sheet_name] = index
    finally:
        wb.close()

    return result


def enrich_ged_dump(
    ged_path: str,
    gf_updated_path: str,
    output_dir: str,
    run_timestamp: str,
) -> dict:
    """
    Enrichit le dump GED avec les données des rapports PDF (via RAPPORT_* du GF).

    Sauvegarde le résultat dans :
        {output_dir}/GED_dump_updated_{run_timestamp}.xlsx

    Retourne :
        {
            'enriched': int,   # lignes enrichies
            'skipped':  int,   # lignes déjà remplies (intactes)
            'no_match': int,   # lignes vides sans correspondance RAPPORT_*
        }
    """
    stats = {"enriched": 0, "skipped": 0, "no_match": 0}

    # Build lookup index from RAPPORT_* sheets
    index = _build_rapport_index(gf_updated_path)

    # Open the GED workbook for writing
    wb = openpyxl.load_workbook(ged_path)

    if GED_SHEET_NAME not in wb.sheetnames:
        # Nothing to do
        wb.close()
        return stats

    ws = wb[GED_SHEET_NAME]

    # Data starts at Row 3 (index 2), Row 2 (index 1) = headers
    for row in ws.iter_rows(min_row=3):
        # col[28] = 0-based → openpyxl cell is at column index+1
        reponse_date_cell = row[COL_DATE_REP]
        reponse_date_val  = reponse_date_cell.value

        # Rule: ONLY FILL EMPTY ROWS
        if reponse_date_val is not None and str(reponse_date_val).strip() != "":
            stats["skipped"] += 1
            continue

        # Get mission
        mission_cell = row[COL_MISSION]
        mission      = mission_cell.value
        mission_str  = str(mission).strip() if mission is not None else ""

        if mission_str not in MISSION_TO_RAPPORT:
            stats["no_match"] += 1
            continue

        rapport_sheet = MISSION_TO_RAPPORT[mission_str]
        rapport_index = index[rapport_sheet]

        # Build lookup key
        numero_raw = row[COL_NUMERO].value
        indice_raw = row[COL_INDICE].value
        numero_norm = str(numero_raw).strip().zfill(6) if numero_raw is not None else ""
        indice_norm = str(indice_raw).strip().upper()  if indice_raw is not None else ""
        lookup_key  = (numero_norm, indice_norm)

        if lookup_key not in rapport_index:
            stats["no_match"] += 1
            continue

        record      = rapport_index[lookup_key]
        statut_norm = record["statut"]
        date_fiche  = record["date"]

        if not statut_norm:
            stats["no_match"] += 1
            continue

        # Write col[28]: Réponse donnée le = date_fiche
        row[COL_DATE_REP].value = date_fiche

        # Write col[30]: Réponse = libellé GED
        row[COL_REPONSE].value = STATUT_TO_GED_REPONSE.get(statut_norm, statut_norm)

        # Write col[29]: Écart avec la date de réponse prévue
        date_limite_raw = row[COL_DATE_LIM].value
        if date_limite_raw is not None and date_fiche is not None:
            date_limite = _to_date(date_limite_raw)
            if date_limite is not None:
                ecart_jours = (date_fiche - date_limite).days
                if ecart_jours >= 0:
                    row[COL_ECART].value = f"+ {ecart_jours}"
                else:
                    row[COL_ECART].value = ecart_jours
        # else: leave col[29] as-is

        stats["enriched"] += 1

    # Save via FUSE-safe pattern: tempfile + shutil.copy2
    dest_path = Path(output_dir) / f"GED_dump_updated_{run_timestamp}.xlsx"
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp_name = tmp.name
    wb.save(tmp_name)
    shutil.copy2(tmp_name, str(dest_path))

    return stats
