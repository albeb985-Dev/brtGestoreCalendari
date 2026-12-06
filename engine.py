import json
import re
from pathlib import Path
import openpyxl
from openpyxl.utils import column_index_from_string, coordinate_to_tuple

TARGET_FIELDS = [
    "Data",
    "Ora",
    "Tipo",
    "Serie",
    "Nr. Gara",
    "Squadra Casa",
    "Squadra Ospite",
    "Comune",
    "Campo",
]

CELL_COORD_RE = re.compile(r"^([A-Za-z]{1,3})(\d+)$")


def load_config(config_path: str = "config.json") -> dict:
    p = Path(config_path)
    if not p.exists():
        return {}
    with open(p, "r", encoding="utf-8") as f:
        return json.load(f)


def save_config(cfg: dict, config_path: str = "config.json") -> None:
    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


def _clean_value(val):
    if isinstance(val, str):
        val = val.strip()
        return val if val != "" else None
    return val


def _build_header_lookup(ws, header_row: int) -> dict[str, int]:
    lookup = {}
    if header_row < 1 or header_row > ws.max_row:
        return lookup
    for col_idx in range(1, ws.max_column + 1):
        raw = ws.cell(row=header_row, column=col_idx).value
        if raw is not None:
            key = str(raw).strip().lower()
            if key and key not in lookup:
                lookup[key] = col_idx
    return lookup


def _resolve_output_columns(ws_out, output_columns_cfg: dict, header_row: int) -> dict[str, int]:
    """Risolve {campo_target: indice_colonna_output_1_based}."""
    header_lookup = _build_header_lookup(ws_out, header_row)
    resolved = {}

    for field in TARGET_FIELDS:
        spec = str((output_columns_cfg or {}).get(field) or "").strip()
        if not spec:
            continue

        # Se è solo lettere (es. "A", "B", "AA") e non coincide con un'intestazione, trattala come colonna Excel
        if spec.isalpha() and len(spec) <= 3 and spec.lower() not in header_lookup:
            resolved[field] = column_index_from_string(spec.upper())
        elif spec.lower() in header_lookup:
            resolved[field] = header_lookup[spec.lower()]
        elif spec.isalpha() and len(spec) <= 3:
            resolved[field] = column_index_from_string(spec.upper())
        else:
            raise ValueError(
                f"Colonna di output non trovata per il campo '{field}': '{spec}' "
                f"(verifica lettera colonna o intestazione alla riga {header_row} del template)."
            )

    return resolved


def _read_cell_constant(ws, coord_str: str):
    row_idx, col_idx = coordinate_to_tuple(coord_str.upper())
    if row_idx > ws.max_row or col_idx > ws.max_column:
        return None
    return _clean_value(ws.cell(row=row_idx, column=col_idx).value)


def _read_group_rows(group_name: str, group_cfg: dict, log_fn) -> list[dict]:
    folder_str = str(group_cfg.get("folder_path") or "").strip()
    if not folder_str:
        log_fn(f"[{group_name}] Cartella non impostata: salto gruppo.")
        return []

    folder = Path(folder_str)
    if not folder.exists() or not folder.is_dir():
        log_fn(f"[{group_name}] Cartella non trovata: {folder}")
        return []

    files = sorted(
        p for p in folder.glob("*.xlsx") if not p.name.startswith("~$")
    )
    if not files:
        log_fn(f"[{group_name}] Nessun file .xlsx trovato in {folder}")
        return []

    header_row = int(group_cfg.get("header_row") or 1)
    data_start_row = int(group_cfg.get("data_start_row") or (header_row + 1))
    sheet_name = str(group_cfg.get("sheet_name") or "").strip() or None
    col_mapping = group_cfg.get("columns") or {}

    rows_out = []
    for file_path in files:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
        header_lookup = _build_header_lookup(ws, header_row)

        # Classifica ogni campo configurato: cella fissa (es. A1), colonna lettera, o nome intestazione
        fixed_values = {}
        row_col_indices = {}

        for field in TARGET_FIELDS:
            if field == "Tipo":
                continue
            spec = str(col_mapping.get(field) or "").strip()
            if not spec:
                # Campo lasciato vuoto nel setup -> viene skippato (resta None)
                continue

            if CELL_COORD_RE.match(spec):
                fixed_values[field] = _read_cell_constant(ws, spec)
            elif spec.isalpha() and len(spec) <= 3 and spec.lower() not in header_lookup:
                row_col_indices[field] = column_index_from_string(spec.upper())
            elif spec.lower() in header_lookup:
                row_col_indices[field] = header_lookup[spec.lower()]
            elif spec.isalpha() and len(spec) <= 3:
                row_col_indices[field] = column_index_from_string(spec.upper())
            else:
                log_fn(
                    f"[{group_name}] {file_path.name}: campo '{field}' ('{spec}') non trovato -> lasciato vuoto."
                )

        file_count = 0
        for r in range(data_start_row, ws.max_row + 1):
            record = {field: None for field in TARGET_FIELDS}
            record["Tipo"] = group_name

            # Applica eventuali valori fissi da cella (es. Serie in A1)
            for field, fval in fixed_values.items():
                record[field] = fval

            # Legge i valori riga per riga
            has_row_data = False
            for field, c_idx in row_col_indices.items():
                if c_idx <= ws.max_column:
                    val = _clean_value(ws.cell(row=r, column=c_idx).value)
                    record[field] = val
                    if val is not None:
                        has_row_data = True

            if has_row_data:
                rows_out.append(record)
                file_count += 1

        wb.close()
        log_fn(f"[{group_name}] {file_path.name}: estratte {file_count} righe.")

    return rows_out


def run_merge(cfg: dict, log_fn=print) -> str:
    template_str = str(cfg.get("template_path") or "").strip()
    output_str = str(cfg.get("output_path") or "").strip()
    target_sheet_name = str(cfg.get("target_sheet") or "").strip() or None
    output_header_row = int(cfg.get("output_header_row") or 1)
    output_start_row = int(cfg.get("output_start_row") or 2)

    if not template_str:
        raise ValueError("Percorso del file template non impostato.")
    if not output_str:
        raise ValueError("Percorso del file di output non impostato.")

    template_path = Path(template_str)
    output_path = Path(output_str)

    if not template_path.exists():
        raise FileNotFoundError(f"Template non trovato: {template_path}")

    all_records = []
    for group_name in ("PGS", "FIPAV"):
        group_cfg = (cfg.get("groups") or {}).get(group_name) or {}
        all_records.extend(_read_group_rows(group_name, group_cfg, log_fn))

    all_records.sort(
        key=lambda x: (
            str(x.get("Data") or ""),
            str(x.get("Ora") or ""),
            str(x.get("Tipo") or ""),
        )
    )

    wb_out = openpyxl.load_workbook(template_path)
    ws_out = (
        wb_out[target_sheet_name]
        if (target_sheet_name and target_sheet_name in wb_out.sheetnames)
        else wb_out.active
    )

    out_col_map = _resolve_output_columns(
        ws_out, cfg.get("output_columns") or {}, output_header_row
    )
    if not out_col_map:
        raise ValueError("Nessuna colonna di output configurata per il file complessivo.")

    used_cols = sorted(set(out_col_map.values()))

    # Pulisce eventuali valori precedenti nelle colonne configurate a partire da output_start_row
    for r in range(output_start_row, ws_out.max_row + 1):
        for c in used_cols:
            ws_out.cell(row=r, column=c).value = None

    # Scrive i record nelle colonne scelte dall'utente per ciascun campo
    for idx, rec in enumerate(all_records):
        r_curr = output_start_row + idx
        for field, c_idx in out_col_map.items():
            ws_out.cell(row=r_curr, column=c_idx).value = rec.get(field)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(output_path)
    wb_out.close()

    log_fn(f"Completato: {len(all_records)} gare salvate in '{output_path}'.")
    return str(output_path)