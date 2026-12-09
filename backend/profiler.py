from collections import Counter
import pandas as pd


def _clean_headers(raw_header_row):
    headers = []
    seen = Counter()

    for idx, cell in enumerate(raw_header_row):
        name = str(cell).strip() if cell is not None and str(cell).strip() != "" else f"Column_{idx + 1}"
        seen[name] += 1
        if seen[name] > 1:
            name = f"{name}_{seen[name]}"
        headers.append(name)

    return headers


def _is_empty_cell(val):
    return val is None or (isinstance(val, str) and val.strip() == "")


def _infer_column_profile(series, col_name):
    non_null = [v for v in series.tolist() if not _is_empty_cell(v)]
    missing = len(series) - len(non_null)
    unique_count = len(set(str(v) for v in non_null))
    samples = [v for v in dict.fromkeys(non_null)][:3]

    if not non_null:
        return {
            "name": col_name,
            "type": "empty",
            "missing": int(missing),
            "unique": 0,
            "samples": [],
            "stats": None,
        }

    bool_count = sum(isinstance(v, bool) for v in non_null)
    num_vals = []
    date_count = 0
    text_count = 0

    for v in non_null:
        if isinstance(v, bool):
            continue
        if isinstance(v, (int, float)):
            num_vals.append(float(v))
        else:
            s = str(v).strip()
            try:
                num_vals.append(float(s.replace(",", "")))
            except ValueError:
                parsed_date = pd.to_datetime(s, errors="coerce")
                if pd.notna(parsed_date) and any(ch in s for ch in ("-", "/", ":")):
                    date_count += 1
                else:
                    text_count += 1

    total = len(non_null)
    if bool_count == total:
        col_type = "boolean"
    elif len(num_vals) == total:
        col_type = "numeric"
    elif date_count == total:
        col_type = "date"
    elif text_count == total:
        col_type = "text"
    else:
        col_type = "mixed"

    stats = None
    if col_type == "numeric" and num_vals:
        s = pd.Series(num_vals)
        stats = {
            "min": round(float(s.min()), 2),
            "max": round(float(s.max()), 2),
            "mean": round(float(s.mean()), 2),
        }

    return {
        "name": col_name,
        "type": col_type,
        "missing": int(missing),
        "unique": int(unique_count),
        "samples": samples,
        "stats": stats,
    }


def _profile_single_sheet(sheet):
    if sheet.is_empty or not sheet.values:
        return {
            "name": sheet.name,
            "is_empty": True,
            "address": None,
            "rows": 0,
            "columns": 0,
            "sampled_rows": 0,
            "tables": sheet.tables,
            "headers": [],
            "column_profiles": [],
            "quality": {
                "missing_values": 0,
                "duplicate_rows": 0,
                "empty_rows": 0,
                "empty_columns": 0,
                "formula_cells": 0,
                "numeric_columns": 0,
                "date_columns": 0,
                "mixed_type_columns": 0,
            },
            "_col_values": {},
        }

    values = sheet.values
    formulas = sheet.formulas or []

    formula_cells = sum(
        1
        for row in formulas
        for cell in row
        if isinstance(cell, str) and cell.startswith("=")
    )

    header_idx = 0
    for i, row in enumerate(values):
        if any(not _is_empty_cell(c) for c in row):
            header_idx = i
            break

    headers = _clean_headers(values[header_idx])
    data_rows = values[header_idx + 1 :]

    empty_rows = sum(1 for row in data_rows if all(_is_empty_cell(c) for c in row))
    non_empty_rows = [row for row in data_rows if any(not _is_empty_cell(c) for c in row)]

    df = pd.DataFrame(non_empty_rows, columns=headers) if non_empty_rows else pd.DataFrame(columns=headers)

    column_profiles = []
    col_values_map = {}
    empty_columns = 0

    for col in headers:
        profile = _infer_column_profile(df[col], col)
        column_profiles.append(profile)
        if profile["type"] == "empty":
            empty_columns += 1
        col_values_map[col] = set(
            str(v).strip() for v in df[col].tolist() if not _is_empty_cell(v)
        )

    duplicate_rows = int(df.astype(str).duplicated().sum()) if len(df) > 0 else 0
    missing_values = sum(c["missing"] for c in column_profiles)

    return {
        "name": sheet.name,
        "is_empty": False,
        "address": sheet.address,
        "rows": max(sheet.total_rows - header_idx - 1, 0),
        "columns": len(headers),
        "sampled_rows": len(non_empty_rows),
        "tables": sheet.tables,
        "headers": headers,
        "column_profiles": column_profiles,
        "quality": {
            "missing_values": int(missing_values),
            "duplicate_rows": duplicate_rows,
            "empty_rows": int(empty_rows),
            "empty_columns": int(empty_columns),
            "formula_cells": int(formula_cells),
            "numeric_columns": sum(1 for c in column_profiles if c["type"] == "numeric"),
            "date_columns": sum(1 for c in column_profiles if c["type"] == "date"),
            "mixed_type_columns": sum(1 for c in column_profiles if c["type"] == "mixed"),
        },
        "_col_values": col_values_map,
    }


def _detect_relationships(sheet_profiles):
    relationships = []
    non_empty = [s for s in sheet_profiles if not s["is_empty"]]

    for i in range(len(non_empty)):
        for j in range(i + 1, len(non_empty)):
            s1, s2 = non_empty[i], non_empty[j]
            for c1, vals1 in s1["_col_values"].items():
                if not vals1:
                    continue
                for c2, vals2 in s2["_col_values"].items():
                    if not vals2:
                        continue
                    same_name = c1.lower() == c2.lower()
                    overlap = len(vals1 & vals2)
                    min_size = min(len(vals1), len(vals2))
                    overlap_ratio = overlap / min_size if min_size else 0

                    if same_name and overlap > 0:
                        relationships.append({
                            "left": f"{s1['name']}.{c1}",
                            "right": f"{s2['name']}.{c2}",
                            "matching_values": overlap,
                            "confidence": "high" if overlap_ratio >= 0.5 else "medium",
                        })

    return relationships


def profile_workbook(workbook_name, sheets):
    profiles = [_profile_single_sheet(s) for s in sheets]
    relationships = _detect_relationships(profiles)

    for p in profiles:
        p.pop("_col_values", None)

    return {
        "workbook_name": workbook_name,
        "sheet_count": len(profiles),
        "sheets": profiles,
        "relationships": relationships,
    }