"""
kml_to_excel.py
---------------
Convertit un ou plusieurs fichiers KML en un fichier Excel.
Chaque fichier KML (ou chaque Placemark) correspond à une ligne.
Les données s'accumulent : si le fichier Excel existe déjà,
les nouvelles lignes sont ajoutées à la suite sans écraser l'existant.

Usage:
    python kml_to_excel.py
    → Le script demande interactivement les chemins des fichiers KML.
"""

import math
import sys
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

KML_NS = "http://www.opengis.net/kml/2.2"
NS = {"kml": KML_NS}


# ── Géométrie ────────────────────────────────────────────────────────────────

def haversine(lon1, lat1, lon2, lat2):
    R = 6_371_000
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlam = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(phi1) * math.cos(phi2) * math.sin(dlam / 2) ** 2
    return 2 * R * math.asin(math.sqrt(a))


def polygon_metrics(coords_text):
    points = [p.strip().split(",") for p in coords_text.split() if p.strip()]
    lons = [float(p[0]) for p in points]
    lats = [float(p[1]) for p in points]
    n = len(lons)

    perim = sum(
        haversine(lons[i], lats[i], lons[(i + 1) % n], lats[(i + 1) % n])
        for i in range(n)
    )

    lat_moy = sum(lats) / n
    area_deg2 = abs(
        sum(lons[i] * lats[(i + 1) % n] - lons[(i + 1) % n] * lats[i] for i in range(n))
    ) / 2
    aire_m2 = area_deg2 * 111_320 * 111_320 * math.cos(math.radians(lat_moy))

    cx = sum(lons) / n
    cy = sum(lats) / n
    coords_wkt = "; ".join(f"{lon},{lat}" for lon, lat in zip(lons, lats))

    return (
        n,
        round(perim, 2),
        round(aire_m2, 2),
        round(cx, 6),
        round(cy, 6),
        round(min(lons), 6),
        round(min(lats), 6),
        round(max(lons), 6),
        round(max(lats), 6),
        coords_wkt,
    )


# ── Extraction KML ────────────────────────────────────────────────────────────

def parse_kml(filepath):
    tree = ET.parse(filepath)
    root = tree.getroot()

    doc_name_el = root.find(".//kml:Document/kml:name", NS)
    doc_name = doc_name_el.text.strip() if doc_name_el is not None else Path(filepath).stem

    rows = []
    for pm in root.findall(".//kml:Placemark", NS):
        row = {"Fichier": Path(filepath).name, "Document": doc_name}

        name_el = pm.find("kml:name", NS)
        row["Nom"] = (name_el.text or "").strip() if name_el is not None else ""

        desc_el = pm.find("kml:description", NS)
        row["Description"] = (desc_el.text or "").strip() if desc_el is not None else ""

        for idx, sd in enumerate(pm.findall(".//kml:SimpleData", NS), start=1):
            field_name = (sd.get("name") or "").strip()
            if not field_name:
                field_name = f"Champ_KML_{idx}"
            row[field_name] = (sd.text or "").strip()

        coords_el = pm.find(".//kml:coordinates", NS)
        if coords_el is not None and coords_el.text:
            nb, perim, aire, cx, cy, lon_min, lat_min, lon_max, lat_max, wkt = polygon_metrics(coords_el.text)
            row["Nb_Points"] = nb
            row["Perimetre_m"] = perim
            row["Superficie_m2"] = aire
            row["Superficie_ha"] = round(aire / 10_000, 4)
            row["Centroide_Lon"] = cx
            row["Centroide_Lat"] = cy
            row["Lon_Min"] = lon_min
            row["Lat_Min"] = lat_min
            row["Lon_Max"] = lon_max
            row["Lat_Max"] = lat_max
            row["Coordonnees_WKT"] = wkt
        else:
            pt_el = pm.find(".//kml:Point/kml:coordinates", NS)
            if pt_el is not None and pt_el.text:
                parts = pt_el.text.strip().split(",")
                row["Centroide_Lon"] = float(parts[0])
                row["Centroide_Lat"] = float(parts[1])

        rows.append(row)
    return rows


# ── Écriture Excel ────────────────────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", start_color="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)
DATA_FONT = Font(name="Arial", size=10)
ALT_FILL = PatternFill("solid", start_color="D6E4F0")
BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)
PRIORITY_COLS = [
    "Fichier", "Document", "Nom", "Description", "ID",
    "Nb_Points", "Perimetre_m", "Superficie_m2", "Superficie_ha",
    "Centroide_Lon", "Centroide_Lat", "Lon_Min", "Lat_Min", "Lon_Max", "Lat_Max",
]


def _build_all_keys(rows):
    """Construit la liste ordonnée des colonnes à partir des lignes."""
    all_keys, seen = [], set()
    for col in PRIORITY_COLS:
        if col not in seen:
            all_keys.append(col)
            seen.add(col)
    for row in rows:
        for k in row:
            if k not in seen and k != "Coordonnees_WKT":
                all_keys.append(k)
                seen.add(k)
    if any("Coordonnees_WKT" in r for r in rows):
        all_keys.append("Coordonnees_WKT")
    return all_keys


def _apply_header_style(cell):
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER


def _apply_data_style(cell, key, fill=None):
    cell.font = DATA_FONT
    cell.border = BORDER
    cell.alignment = Alignment(vertical="center")
    if fill:
        cell.fill = fill
    if key in ("Perimetre_m", "Superficie_m2"):
        cell.number_format = "#,##0.00"
    elif key == "Superficie_ha":
        cell.number_format = "#,##0.0000"
    elif key in ("Centroide_Lon", "Centroide_Lat", "Lon_Min", "Lat_Min", "Lon_Max", "Lat_Max"):
        cell.number_format = "0.000000"


def write_excel(all_rows, output_path):
    output_path = Path(output_path)

    if output_path.exists():
        # ── Mode AJOUT : le fichier existe déjà ───────────────────────────
        wb = load_workbook(output_path)
        ws = wb["Polygones"] if "Polygones" in wb.sheetnames else wb.active

        # Récupérer les en-têtes existants
        existing_keys = []
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=1, column=col_idx).value
            if not val or str(val).strip() == "":
                break
            existing_keys.append(val)

        # Détecter les nouvelles colonnes présentes dans les nouvelles lignes
        new_keys = set()
        for row in all_rows:
            new_keys.update(row.keys())
        extra_keys = [k for k in new_keys if k not in existing_keys]

        # Ajouter les nouvelles colonnes à droite avec le style en-tête
        for key in extra_keys:
            col_idx = len(existing_keys) + 1
            existing_keys.append(key)
            cell = ws.cell(row=1, column=col_idx, value=key)
            _apply_header_style(cell)

        start_row = ws.max_row + 1
        is_new_file = False
    else:
        # ── Mode CRÉATION : premier lancement ───────────────────────────────
        existing_keys = _build_all_keys(all_rows)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Polygones"

        for col_idx, key in enumerate(existing_keys, start=1):
            cell = ws.cell(row=1, column=col_idx, value=key)
            _apply_header_style(cell)
        ws.row_dimensions[1].height = 28

        start_row = 2
        is_new_file = True

    # ── Écriture des données ──────────────────────────────────────────────
    for row_idx, row in enumerate(all_rows, start=start_row):
        fill = ALT_FILL if row_idx % 2 == 0 else None
        for col_idx, key in enumerate(existing_keys, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=row.get(key, ""))
            _apply_data_style(cell, key, fill)

    # ── Ajustements finaux ────────────────────────────────────────────────
    if is_new_file:
        col_widths = {
            "Fichier": 35, "Document": 35, "Nom": 20, "Description": 30,
            "Coordonnees_WKT": 60
        }
        for col_idx, key in enumerate(existing_keys, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = col_widths.get(key, 18)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(output_path)

    action = "créé" if is_new_file else "mis à jour"
    print(f"    ✅ Fichier Excel {action}: {output_path} ({len(all_rows)} ligne(s))")

    # ── Main ──────────────────────────────────────────────────────────────────────


def main():
    print("=== Convertisseur KML → Excel ===")

    kml_files = []
    while True:
        chemin = input("Chemin complet du fichier KML (Entrée pour terminer) : ").strip()
        if chemin == "":
            if not kml_files:
                print("❌ Veuillez entrer au moins un fichier KML.")
                continue
            break
        path = Path(chemin)
        if not path.exists():
            print(f"   ⚠️  Fichier introuvable : {chemin}")
        elif (path.suffix.lower() != ".kml"):
            print(f"   ⚠️  Ce fichier n'est pas un .kml : {chemin}")
        else:
            kml_files.append(path)
            print(f"   ✅ Ajouté : {path.name}")

    defaut = "polygones.xlsx"
    sortie = input(f"Chemin du fichier Excel de sortie (Entrée pour '{defaut}'): ").strip()
    output_path = sortie if sortie else defaut

    print()
    all_rows = []
    for kml_path in kml_files:
        print(f"📂 Lecture : {kml_path}")
        try:
            rows = parse_kml(kml_path)
            all_rows.extend(rows)
            print(f"   → {len(rows)} Placemark(s) extrait(s)")
        except Exception as e:
            print(f"   ⚠️  Erreur : {e}", file=sys.stderr)

    if not all_rows:
        print("❌ Aucune donnée extraite.", file=sys.stderr)
        sys.exit(1)

    write_excel(all_rows, output_path)


if __name__ == "__main__":
    main()
