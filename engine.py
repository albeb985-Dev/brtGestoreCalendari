import csv
from datetime import datetime, date, time, timedelta
import json
import re
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string, coordinate_to_tuple, get_column_letter
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn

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

PGS_SERIE_PATTERN = re.compile(
    r"(?:PGS\s+Milano\s*-\s*CALENDARIO\s+)?([A-Za-z]+\d+[A-Za-z]*)(?:\s+\d+)?\s*$",
    re.IGNORECASE,
)


def _extract_pgs_serie_code(val):
    """Estrae ad esempio 'U17F' o 'U11' da 'PGS Milano - CALENDARIO U17F 9'."""
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    m = PGS_SERIE_PATTERN.search(s)
    if m:
        return m.group(1).upper()
    return s


def _parse_pgs_indirizzo(val) -> tuple[str | None, str | None, str | None]:
    """
    Dato un valore 'Indirizzo' formattato con separatori '-', restituisce:
    (indirizzo_originale_pulito, campo_estratti, comune_estratto)
    - Campo: dall'inizio (0) fino al primo '-' (senza spazi superflui)
    - Comune: dall'ultimo '-' fino alla fine (senza spazi superflui)
    """
    if val is None:
        return None, None, None
    s = str(val).strip()
    if not s:
        return None, None, None

    first_dash = s.find("-")
    last_dash = s.rfind("-")

    if first_dash == -1:
        campo = s
        comune = None
    elif first_dash == last_dash:
        campo = s[:first_dash].strip() or None
        comune = s[last_dash + 1 :].strip() or None
    else:
        campo = s[:first_dash].strip() or None
        comune = s[last_dash + 1 :].strip() or None

    return s, campo, comune


DATE_FORMATS = (
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%d/%m/%y",
    "%d-%m-%y",
)

TIME_FORMATS = (
    "%H:%M:%S",
    "%H:%M",
    "%H.%M",
    "%H.%M.%S",
)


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


def _excel_serial_to_datetime(num: float) -> datetime:
    return datetime(1899, 12, 30) + timedelta(days=float(num))


def _parse_date_only(val):
    if val is None or val == "":
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        try:
            return _excel_serial_to_datetime(val).date()
        except Exception:
            return val
    if isinstance(val, str):
        s = val.strip()
        if not s or s.lower() in ("indefinita", "indefinito"):
            return None
        s_date = s.split(" ")[0].split("T")[0]
        for fmt in DATE_FORMATS:
            try:
                return datetime.strptime(s_date, fmt).date()
            except ValueError:
                continue
        return s
    return val


def _parse_time_only(val):
    if val is None or val == "":
        return None
    if isinstance(val, time):
        return val.replace(microsecond=0)
    if isinstance(val, datetime):
        return val.time().replace(microsecond=0)
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        try:
            dt = _excel_serial_to_datetime(val % 1)
            return dt.time().replace(microsecond=0)
        except Exception:
            return val
    if isinstance(val, str):
        s = val.strip()
        if not s or s.lower() in ("indefinita", "indefinito"):
            return None
        if " " in s:
            s = s.split(" ")[-1]
        elif "T" in s:
            s = s.split("T")[-1]
        s = s.replace(".", ":")
        for fmt in TIME_FORMATS:
            try:
                return datetime.strptime(s, fmt).time().replace(microsecond=0)
            except ValueError:
                continue
        return s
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


def _resolve_column_spec(spec: str, header_lookup: dict[str, int]) -> int | None:
    s = str(spec or "").strip()
    if not s:
        return None
    if s.isalpha() and len(s) <= 3 and s.lower() not in header_lookup:
        return column_index_from_string(s.upper())
    if s.lower() in header_lookup:
        return header_lookup[s.lower()]
    if s.isalpha() and len(s) <= 3:
        return column_index_from_string(s.upper())
    return None


def _resolve_output_columns(ws_out, output_columns_cfg: dict, header_row: int) -> dict[str, int]:
    header_lookup = _build_header_lookup(ws_out, header_row)
    resolved = {}

    for field in TARGET_FIELDS:
        spec = str((output_columns_cfg or {}).get(field) or "").strip()
        if not spec:
            continue

        col_idx = _resolve_column_spec(spec, header_lookup)
        if col_idx is not None:
            resolved[field] = col_idx
        else:
            raise ValueError(
                f"Colonna di output non trovata per il campo '{field}': '{spec}' "
                f"(verifica lettera colonna o intestazione alla riga {header_row} del foglio '{ws_out.title}')."
            )

    return resolved


def _read_csv_grid(file_path: Path) -> list[list]:
    encodings = ("utf-8-sig", "cp1252", "latin-1")
    raw_text = None
    for enc in encodings:
        try:
            raw_text = file_path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    if raw_text is None:
        raw_text = file_path.read_text(encoding="utf-8", errors="replace")

    sample = "\n".join(raw_text.splitlines()[:10])
    delimiter = ";" if sample.count(";") >= sample.count(",") else ","
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=";,|\t")
        delimiter = dialect.delimiter
    except csv.Error:
        pass

    reader = csv.reader(raw_text.splitlines(), delimiter=delimiter)
    return [row for row in reader]


def _grid_cell(grid: list[list], row_1_based: int, col_1_based: int):
    if row_1_based < 1 or row_1_based > len(grid):
        return None
    row = grid[row_1_based - 1]
    if col_1_based < 1 or col_1_based > len(row):
        return None
    return row[col_1_based - 1]


def _extract_from_grid(
    grid: list[list],
    max_cols: int,
    group_name: str,
    header_row: int,
    data_start_row: int,
    col_mapping: dict,
    log_fn,
    file_name: str,
) -> list[dict]:
    header_lookup = {}
    if 1 <= header_row <= len(grid):
        for c_idx in range(1, max_cols + 1):
            raw = _grid_cell(grid, header_row, c_idx)
            if raw is not None:
                key = str(raw).strip().lower()
                if key and key not in header_lookup:
                    header_lookup[key] = c_idx

    fixed_values = {}
    row_col_indices = {}
    all_keys = list(dict.fromkeys([*(f for f in TARGET_FIELDS if f != "Tipo"), "Indirizzo", *col_mapping.keys()]))

    for field in all_keys:
        spec = str(col_mapping.get(field) or "").strip()
        if not spec:
            continue

        if CELL_COORD_RE.match(spec):
            r_idx, c_idx = coordinate_to_tuple(spec.upper())
            fixed_values[field] = _clean_value(_grid_cell(grid, r_idx, c_idx))
        else:
            col_idx = _resolve_column_spec(spec, header_lookup)
            if col_idx is not None:
                row_col_indices[field] = col_idx
            else:
                log_fn(
                    f"[{group_name}] {file_name}: campo '{field}' ('{spec}') non trovato -> lasciato vuoto."
                )

    rows_out = []
    for r in range(data_start_row, len(grid) + 1):
        record = {field: None for field in TARGET_FIELDS}
        record["Tipo"] = group_name
        record["Indirizzo"] = None

        for field, fval in fixed_values.items():
            record[field] = fval

        has_row_data = False
        for field, c_idx in row_col_indices.items():
            if c_idx <= max_cols:
                val = _clean_value(_grid_cell(grid, r, c_idx))
                record[field] = val
                if val is not None:
                    has_row_data = True

        # Se per PGS è presente 'Indirizzo' (o una colonna mappata a Campo/Comune contiene il testo con '-'),
        # estrae Campo (0 -> primo '-') e Comune (ultimo '-' -> fine) ripulendo gli spazi.
        if group_name == "PGS":
            raw_addr = record.get("Indirizzo")
            if not raw_addr:
                for candidate in (record.get("Campo"), record.get("Comune")):
                    if isinstance(candidate, str) and "-" in candidate:
                        raw_addr = candidate
                        break
            if raw_addr:
                addr_clean, parsed_campo, parsed_comune = _parse_pgs_indirizzo(raw_addr)
                record["Indirizzo"] = addr_clean
                # Sovrascrive sempre Campo e Comune con quanto estratto da Indirizzo
                record["Campo"] = parsed_campo
                record["Comune"] = parsed_comune
                record["PGS_Campo"] = parsed_campo
                record["PGS_Comune"] = parsed_comune
            else:
                record["PGS_Campo"] = record.get("Campo")
                record["PGS_Comune"] = record.get("Comune")

        if has_row_data:
            rows_out.append(record)

    return rows_out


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
        p
        for p in folder.iterdir()
        if p.is_file()
        and not p.name.startswith("~$")
        and p.suffix.lower() in (".xlsx", ".csv")
    )
    if not files:
        log_fn(f"[{group_name}] Nessun file .xlsx o .csv trovato in {folder}")
        return []

    header_row = int(group_cfg.get("header_row") or 1)
    data_start_row = int(group_cfg.get("data_start_row") or (header_row + 1))
    sheet_name = str(group_cfg.get("sheet_name") or "").strip() or None
    col_mapping = group_cfg.get("columns") or {}

    rows_out = []
    for file_path in files:
        if file_path.suffix.lower() == ".csv":
            grid = _read_csv_grid(file_path)
            max_cols = max((len(r) for r in grid), default=0)
            extracted = _extract_from_grid(
                grid=grid,
                max_cols=max_cols,
                group_name=group_name,
                header_row=header_row,
                data_start_row=data_start_row,
                col_mapping=col_mapping,
                log_fn=log_fn,
                file_name=file_path.name,
            )
        else:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            ws = (
                wb[sheet_name]
                if (sheet_name and sheet_name in wb.sheetnames)
                else wb.active
            )
            grid = [
                [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
                for r in range(1, ws.max_row + 1)
            ]
            max_cols = ws.max_column
            wb.close()
            extracted = _extract_from_grid(
                grid=grid,
                max_cols=max_cols,
                group_name=group_name,
                header_row=header_row,
                data_start_row=data_start_row,
                col_mapping=col_mapping,
                log_fn=log_fn,
                file_name=file_path.name,
            )

        rows_out.extend(extracted)
        log_fn(f"[{group_name}] {file_path.name}: estratte {len(extracted)} righe.")

    return rows_out


def _sort_records(records: list[dict]) -> list[dict]:
    return sorted(
        records,
        key=lambda x: (
            str(_parse_date_only(x.get("Data")) or ""),
            str(_parse_time_only(x.get("Ora")) or ""),
            str(x.get("Tipo") or ""),
        ),
    )


def _sanitize_sheet_name(name: str, existing_names: set[str]) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", str(name).strip()) or "Campo"
    base = cleaned[:31]
    candidate = base
    idx = 2
    while candidate in existing_names:
        suffix = f"_{idx}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        idx += 1
    return candidate


def _get_or_create_target_sheet(wb_out, sheet_name: str, fallback_template_ws):
    """Restituisce il foglio con nome `sheet_name`; se non esiste nel template, clona il foglio base."""
    if sheet_name in wb_out.sheetnames:
        return wb_out[sheet_name]
    cloned = wb_out.copy_worksheet(fallback_template_ws)
    cloned.title = sheet_name
    return cloned


def _copy_cell_style(src_cell, dst_cell) -> None:
    if src_cell.has_style:
        dst_cell.font = src_cell.font.copy()
        dst_cell.fill = src_cell.fill.copy()
        dst_cell.border = src_cell.border.copy()
        dst_cell.alignment = src_cell.alignment.copy()
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = src_cell.protection.copy()


def _resolve_effective_campo(
    rec: dict,
    mio_comune_norm: str | None = None,
    campo_transcoding_norm: dict[str, str] | None = None,
):
    raw_campo = rec.get("Campo")
    if mio_comune_norm:
        rec_comune = str(rec.get("Comune") or "").strip().lower()
        if rec_comune != mio_comune_norm:
            return None
    if raw_campo is None:
        return None
    campo_str = str(raw_campo).strip()
    if not campo_str:
        return None
    if campo_transcoding_norm:
        return campo_transcoding_norm.get(campo_str.lower(), campo_str)
    return campo_str


def _write_records_to_sheet(
    ws_out,
    records: list[dict],
    output_columns_cfg: dict,
    output_header_row: int,
    output_start_row: int,
    extract_pgs_serie: bool = False,
    pgs_extra_indirizzo_cols: bool = False,
    mio_comune: str | None = None,
    campo_transcoding_norm: dict[str, str] | None = None,
) -> None:
    out_col_map = _resolve_output_columns(ws_out, output_columns_cfg, output_header_row)
    if not out_col_map:
        raise ValueError("Nessuna colonna di output configurata per il file complessivo.")

    mio_comune_norm = str(mio_comune or "").strip().lower() or None

    used_cols = sorted(set(out_col_map.values()))
    max_col_to_clean = max(max(used_cols), ws_out.max_column)

    addr_col_idx = None
    campo_extra_col = None
    comune_extra_col = None

    if pgs_extra_indirizzo_cols:
        header_lookup = _build_header_lookup(ws_out, output_header_row)
        addr_col_idx = header_lookup.get("indirizzo")
        if addr_col_idx is None:
            addr_col_idx = max(used_cols) + 1
            hdr_cell = ws_out.cell(row=output_header_row, column=addr_col_idx, value="Indirizzo")
            _copy_cell_style(ws_out.cell(row=output_header_row, column=max(used_cols)), hdr_cell)

        # Riutilizza eventuali colonne Campo/Comune già presenti se non già usate da out_col_map,
        # altrimenti inserisce/usa le due colonne subito dopo Indirizzo senza duplicarle.
        used_set = set(used_cols)
        campo_extra_col = header_lookup.get("campo")
        if campo_extra_col is None or campo_extra_col in used_set:
            campo_extra_col = addr_col_idx + 1
            if campo_extra_col in used_set:
                campo_extra_col = max(used_set) + 1
        used_set.add(campo_extra_col)

        comune_extra_col = header_lookup.get("comune")
        if comune_extra_col is None or comune_extra_col in used_set:
            comune_extra_col = campo_extra_col + 1
            if comune_extra_col in used_set:
                comune_extra_col = max(used_set) + 1
        used_set.add(comune_extra_col)

        max_col_to_clean = max(max_col_to_clean, addr_col_idx, campo_extra_col, comune_extra_col)

        h_campo = ws_out.cell(row=output_header_row, column=campo_extra_col)
        if not str(h_campo.value or "").strip():
            h_campo.value = "Campo"
            _copy_cell_style(ws_out.cell(row=output_header_row, column=addr_col_idx), h_campo)

        h_comune = ws_out.cell(row=output_header_row, column=comune_extra_col)
        if not str(h_comune.value or "").strip():
            h_comune.value = "Comune"
            _copy_cell_style(ws_out.cell(row=output_header_row, column=addr_col_idx), h_comune)

        for extra_c in (campo_extra_col, comune_extra_col):
            src_letter = get_column_letter(addr_col_idx)
            dst_letter = get_column_letter(extra_c)
            if ws_out.column_dimensions[src_letter].width and not ws_out.column_dimensions[dst_letter].width:
                ws_out.column_dimensions[dst_letter].width = ws_out.column_dimensions[src_letter].width

    for r in range(output_start_row, ws_out.max_row + 1):
        for c in range(1, max_col_to_clean + 1):
            ws_out.cell(row=r, column=c).value = None

    for idx, rec in enumerate(records):
        r_curr = output_start_row + idx
        for field, c_idx in out_col_map.items():
            cell = ws_out.cell(row=r_curr, column=c_idx)
            raw_val = rec.get(field)

            if field == "Data":
                parsed_date = _parse_date_only(raw_val)
                cell.value = parsed_date
                if isinstance(parsed_date, date) and not isinstance(parsed_date, datetime):
                    cell.number_format = "DD/MM/YYYY"
            elif field == "Ora":
                parsed_time = _parse_time_only(raw_val)
                cell.value = parsed_time
                if isinstance(parsed_time, time):
                    cell.number_format = "HH:MM"
            elif field == "Serie" and extract_pgs_serie and rec.get("Tipo") == "PGS":
                cell.value = _extract_pgs_serie_code(raw_val)
            elif field == "Campo" and (mio_comune_norm or campo_transcoding_norm):
                cell.value = _resolve_effective_campo(rec, mio_comune_norm, campo_transcoding_norm)
            else:
                cell.value = raw_val

        if pgs_extra_indirizzo_cols and addr_col_idx is not None:
            c_addr = ws_out.cell(row=r_curr, column=addr_col_idx)
            c_campo = ws_out.cell(row=r_curr, column=campo_extra_col)
            c_comune = ws_out.cell(row=r_curr, column=comune_extra_col)

            c_addr.value = rec.get("Indirizzo")
            c_campo.value = rec.get("PGS_Campo")
            c_comune.value = rec.get("PGS_Comune")

            if r_curr > output_start_row:
                _copy_cell_style(ws_out.cell(row=output_start_row, column=addr_col_idx), c_addr)
                _copy_cell_style(ws_out.cell(row=output_start_row, column=addr_col_idx), c_campo)
                _copy_cell_style(ws_out.cell(row=output_start_row, column=addr_col_idx), c_comune)

    # Intestazioni in grassetto e filtri automatici
    last_col = max(used_cols)
    if pgs_extra_indirizzo_cols and comune_extra_col is not None:
        last_col = max(last_col, comune_extra_col)
    for c_idx in range(1, last_col + 1):
        h_cell = ws_out.cell(row=output_header_row, column=c_idx)
        if h_cell.value is not None and str(h_cell.value).strip() != "":
            h_cell.font = h_cell.font.copy(bold=True) if h_cell.has_style else Font(bold=True)

    last_row = max(output_header_row, output_start_row + len(records) - 1)
    ws_out.auto_filter.ref = f"A{output_header_row}:{get_column_letter(last_col)}{last_row}"


def run_merge(cfg: dict, log_fn=print) -> str:
    template_str = str(cfg.get("template_path") or "").strip()
    output_str = str(cfg.get("output_path") or "").strip()
    total_sheet_name = str(cfg.get("target_sheet") or "Totale").strip() or "Totale"
    pgs_sheet_name = str(cfg.get("pgs_sheet") or "PGS").strip() or "PGS"
    fipav_sheet_name = str(cfg.get("fipav_sheet") or "FIPAV").strip() or "FIPAV"
    output_header_row = int(cfg.get("output_header_row") or 1)
    output_start_row = int(cfg.get("output_start_row") or 2)
    output_columns_cfg = cfg.get("output_columns") or {}
    mio_comune = str(cfg.get("mio_comune") or "").strip() or None
    occ_inizio_ore = float(str(cfg.get("occupazione_inizio_ore") if cfg.get("occupazione_inizio_ore") not in (None, "") else 1).replace(",", "."))
    occ_fine_ore = float(str(cfg.get("occupazione_fine_ore") if cfg.get("occupazione_fine_ore") not in (None, "") else 1.5).replace(",", "."))
    campo_transcoding_norm = {
        str(k).strip().lower(): str(v).strip()
        for k, v in (cfg.get("campo_transcoding") or {}).items()
        if str(k).strip() and str(v).strip()
    }

    if not output_str:
        raise ValueError("Percorso del file di output non impostato.")

    output_path = Path(output_str)

    pgs_records = _sort_records(
        _read_group_rows("PGS", (cfg.get("groups") or {}).get("PGS") or {}, log_fn)
    )
    fipav_records = _sort_records(
        _read_group_rows("FIPAV", (cfg.get("groups") or {}).get("FIPAV") or {}, log_fn)
    )
    all_records = _sort_records(pgs_records + fipav_records)

    if template_str:
        template_path = Path(template_str)
        if not template_path.exists():
            raise FileNotFoundError(f"Template non trovato: {template_path}")
        wb_out = openpyxl.load_workbook(template_path)
        base_ws = wb_out[total_sheet_name] if total_sheet_name in wb_out.sheetnames else wb_out.active
        if total_sheet_name not in wb_out.sheetnames:
            base_ws.title = total_sheet_name
    else:
        wb_out = openpyxl.Workbook()
        base_ws = wb_out.active
        base_ws.title = total_sheet_name
        next_col = 1
        used_header_cols = set()
        for field in TARGET_FIELDS:
            spec = str(output_columns_cfg.get(field) or "").strip()
            if not spec:
                continue
            if spec.isalpha() and len(spec) <= 3:
                col_idx = column_index_from_string(spec.upper())
            else:
                while next_col in used_header_cols:
                    next_col += 1
                col_idx = next_col
            used_header_cols.add(col_idx)
            base_ws.cell(row=output_header_row, column=col_idx, value=field)

    ws_total = _get_or_create_target_sheet(wb_out, total_sheet_name, base_ws)
    ws_pgs = _get_or_create_target_sheet(wb_out, pgs_sheet_name, base_ws)
    ws_fipav = _get_or_create_target_sheet(wb_out, fipav_sheet_name, base_ws)

    _write_records_to_sheet(
        ws_total,
        all_records,
        output_columns_cfg,
        output_header_row,
        output_start_row,
        extract_pgs_serie=True,
        pgs_extra_indirizzo_cols=False,
        mio_comune=mio_comune,
        campo_transcoding_norm=campo_transcoding_norm,
    )
    _write_records_to_sheet(
        ws_pgs,
        pgs_records,
        output_columns_cfg,
        output_header_row,
        output_start_row,
        extract_pgs_serie=False,
        pgs_extra_indirizzo_cols=True,
    )
    _write_records_to_sheet(
        ws_fipav,
        fipav_records,
        output_columns_cfg,
        output_header_row,
        output_start_row,
        extract_pgs_serie=False,
        pgs_extra_indirizzo_cols=False,
    )

    # Fogli per singolo campo (tutte le partite del campo con filtro attivo Data >= oggi)
    mio_comune_norm = str(mio_comune or "").strip().lower() or None
    today = date.today()
    campi_distinti = list(
        dict.fromkeys(
            c
            for c in (
                _resolve_effective_campo(rec, mio_comune_norm, campo_transcoding_norm)
                for rec in all_records
            )
            if c
        )
    )
    existing_sheet_names = set(wb_out.sheetnames)
    for campo_name in campi_distinti:
        campo_records = [
            rec
            for rec in all_records
            if _resolve_effective_campo(rec, mio_comune_norm, campo_transcoding_norm) == campo_name
        ]
        sheet_title = _sanitize_sheet_name(campo_name, existing_sheet_names)
        existing_sheet_names.add(sheet_title)
        ws_campo = wb_out.copy_worksheet(ws_total)
        ws_campo.title = sheet_title
        _write_records_to_sheet(
            ws_campo,
            campo_records,
            output_columns_cfg,
            output_header_row,
            output_start_row,
            extract_pgs_serie=True,
            pgs_extra_indirizzo_cols=False,
            mio_comune=mio_comune,
            campo_transcoding_norm=campo_transcoding_norm,
        )
        campo_col_map = _resolve_output_columns(ws_campo, output_columns_cfg, output_header_row)
        data_col_idx = campo_col_map.get("Data")
        ora_col_idx = campo_col_map.get("Ora")

        # Colonne aggiuntive: Inizio Occupazione, Fine Occupazione, Verifica
        base_last_col = max(campo_col_map.values())
        col_occ_inizio = base_last_col + 1
        col_occ_fine = base_last_col + 2
        col_verifica = base_last_col + 3

        for col_i, title in (
            (col_occ_inizio, "Inizio Occupazione"),
            (col_occ_fine, "Fine Occupazione"),
            (col_verifica, "Verifica"),
        ):
            h_cell = ws_campo.cell(row=output_header_row, column=col_i, value=title)
            _copy_cell_style(ws_campo.cell(row=output_header_row, column=base_last_col), h_cell)
            h_cell.font = h_cell.font.copy(bold=True) if h_cell.has_style else Font(bold=True)

        intervals = []
        for rec in campo_records:
            d = _parse_date_only(rec.get("Data"))
            t = _parse_time_only(rec.get("Ora"))
            if isinstance(d, date) and isinstance(t, time):
                dt_base = datetime.combine(d, t)
                intervals.append((dt_base - timedelta(hours=occ_inizio_ore), dt_base + timedelta(hours=occ_fine_ore)))
            else:
                intervals.append(None)

        fill_red = PatternFill(fill_type="solid", start_color="FF9999", end_color="FF9999")
        fill_orange = PatternFill(fill_type="solid", start_color="FFCC99", end_color="FFCC99")
        fill_green = PatternFill(fill_type="solid", start_color="C6EFCE", end_color="C6EFCE")

        ora_letter = get_column_letter(ora_col_idx) if ora_col_idx is not None else None
        for idx, rec in enumerate(campo_records):
            r_curr = output_start_row + idx
            curr_iv = intervals[idx]
            if ora_letter is not None and curr_iv is not None:
                c_ini = ws_campo.cell(row=r_curr, column=col_occ_inizio, value=f"={ora_letter}{r_curr}-({occ_inizio_ore}/24)")
                c_ini.number_format = "HH:MM"
                c_fin = ws_campo.cell(row=r_curr, column=col_occ_fine, value=f"={ora_letter}{r_curr}+({occ_fine_ore}/24)")
                c_fin.number_format = "HH:MM"

            c_ver = ws_campo.cell(row=r_curr, column=col_verifica)
            if curr_iv is None:
                c_ver.value = None
                continue

            s1, e1 = curr_iv
            has_total = False
            has_partial = False
            for nb_idx in (idx - 1, idx + 1):
                if 0 <= nb_idx < len(intervals) and intervals[nb_idx] is not None:
                    s2, e2 = intervals[nb_idx]
                    if s1 < e2 and s2 < e1:
                        if (s1 <= s2 and e1 >= e2) or (s2 <= s1 and e2 >= e1):
                            has_total = True
                        else:
                            has_partial = True

            if has_total:
                c_ver.value = "Sovrapposizione totale"
                c_ver.fill = fill_red
            elif has_partial:
                c_ver.value = "Sovrapposizione parziale"
                c_ver.fill = fill_orange
            else:
                c_ver.value = "OK"
                c_ver.fill = fill_green

        last_row_campo = max(output_header_row, output_start_row + len(campo_records) - 1)
        ws_campo.auto_filter.ref = f"A{output_header_row}:{get_column_letter(col_verifica)}{last_row_campo}"

        if data_col_idx is not None:
            col_id = data_col_idx - 1
            ws_campo.auto_filter.filterColumn.append(
                FilterColumn(
                    colId=col_id,
                    customFilters=CustomFilters(
                        customFilter=[
                            CustomFilter(
                                operator="greaterThanOrEqual",
                                val=today.strftime("%Y-%m-%d"),
                            )
                        ]
                    ),
                )
            )
            for idx, rec in enumerate(campo_records):
                r_curr = output_start_row + idx
                d = _parse_date_only(rec.get("Data"))
                if isinstance(d, date) and d < today:
                    ws_campo.row_dimensions[r_curr].hidden = True

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(output_path)
    wb_out.close()

    log_fn(
        f"Completato: {len(all_records)} gare totali ({len(pgs_records)} PGS, {len(fipav_records)} FIPAV) "
        f"salvate nei fogli '{total_sheet_name}', '{pgs_sheet_name}', '{fipav_sheet_name}' di '{output_path}'."
    )
    return str(output_path)