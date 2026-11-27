"""Parser for the legacy, multi-section 2010 artifact register workbook."""

from datetime import date, datetime
import re


_HEADER_LABELS = {
    "serial no.", "registered", "registered no.", "artifact",
    "artifact registered", "artifact registered no.", "no.", "find spot",
    "excavation pit", "excavation pit no.", "grid squares", "grid squares no.",
    "excavation", "excavation site", "site", "layer", "depth", "depth (cm)",
    "description", "material of manufacture", "obverse", "reverse",
    "measurements", "diameter", "diameter (mm)", "(diameter)", "length",
    "length (mm)", "width", "width (mm)", "height", "height (mm)",
    "thickness", "thickness (mm)", "weight", "weight (g)", "other",
    "other details", "colour (according to the munsell bead colour book)",
}
_EMPTY_VALUES = {"", "-", "–", "—"}
LEGACY_YEAR_CODE = "2010"
LEGACY_PROJECT = "Abhayagiriya"
LEGACY_STORAGE_LOCATION = "Special Artifacts Unit of the Abhayagiriya Project"


def _text(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    value = str(value).strip()
    return "" if value in _EMPTY_VALUES else value


def _is_record(row):
    return (
        len(row) > 1
        and isinstance(row[0], (int, float))
        and not isinstance(row[0], bool)
        and bool(_text(row[1]))
    )


def _is_header(value):
    if not isinstance(value, str):
        return False
    normalized = " ".join(value.strip().lower().split())
    return normalized in _HEADER_LABELS


def _column_name(index):
    name = ""
    while index >= 0:
        index, remainder = divmod(index, 26)
        name = chr(65 + remainder) + name
        index -= 1
    return name


def _section_headers(rows, start, end, column_count):
    headers = [[] for _ in range(column_count)]
    for row in rows[start:end]:
        if _is_record(row):
            continue
        for column, value in enumerate(row):
            is_unit = (
                isinstance(value, str)
                and re.fullmatch(r"\s*\((?:mm|cm|g|inches?)\)\s*", value, re.I)
            )
            if column < column_count and (_is_header(value) or is_unit):
                label = value.strip()
                if label not in headers[column]:
                    headers[column].append(label)
    return [" ".join(labels).lower() for labels in headers]


def _find_column(headers, predicate, start=0, stop=None):
    stop = len(headers) if stop is None else min(stop, len(headers))
    for index in range(start, stop):
        if predicate(headers[index]):
            return index
    return None


def _number(value):
    if isinstance(value, bool) or isinstance(value, datetime):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.strip().replace(",", ""))
        except ValueError:
            return None
    return None


def _append_description(record, label, value):
    value = _text(value)
    if value:
        record["_description_parts"].append(f"{label}: {value}")


def _append_site(record, value):
    value = _text(value)
    if value:
        existing = record["excavation_site"]
        record["excavation_site"] = f"{existing} {value}".strip()


def _artifact_name(reg_number):
    match = re.match(r"^(.*?)\s+\d", reg_number)
    return match.group(1).strip() if match else ""


def _record_from_row(row, headers, imported_by, imported_on):
    reg_number = _text(row[1])
    record = {
        "reg_number": reg_number,
        "year_code": LEGACY_YEAR_CODE,
        "project": LEGACY_PROJECT,
        "storage": LEGACY_STORAGE_LOCATION,
        "name_en": _artifact_name(reg_number),
        "coin_type": "",
        "material": "",
        "munsell_color": "",
        "weight": "",
        "artifact_length": None,
        "artifact_width": None,
        "artifact_height": None,
        "radius": None,
        "thickness": None,
        "description": "",
        "grid_ref": _text(row[2]) if len(row) > 2 else "",
        "excavation_site": "",
        "layer": "",
        "added_by": imported_by,
        "date_added": imported_on,
        "_description_parts": [],
        "_source_measurements": [],
    }

    site_column = _find_column(
        headers,
        lambda label: "site" in label and "excavation" in label,
        start=3,
        stop=7,
    )
    if site_column is None:
        site_column = _find_column(
            headers, lambda label: "site" in label, start=3, stop=7
        )
    layer_column = _find_column(
        headers, lambda label: "layer" in label, start=3, stop=7
    )
    find_depth_column = _find_column(
        headers,
        lambda label: "depth" in label and "cm" in label,
        start=3,
        stop=7,
    )
    description_column = _find_column(
        headers, lambda label: "description" in label
    )
    material_column = _find_column(
        headers, lambda label: "material" in label
    )
    color_column = _find_column(
        headers, lambda label: "colour" in label or "color" in label
    )
    other_columns = [
        index for index, label in enumerate(headers)
        if "other" in label
    ]
    obverse_column = _find_column(headers, lambda label: "obverse" in label)
    reverse_column = _find_column(headers, lambda label: "reverse" in label)

    if len(row) > 2:
        record["grid_ref"] = _text(row[2])
    if site_column is not None and site_column < len(row):
        record["excavation_site"] = _text(row[site_column])
    if layer_column is not None and layer_column < len(row):
        record["layer"] = _text(row[layer_column])
    if description_column is not None and description_column < len(row):
        _append_description(
            record, "Description", row[description_column]
        )
    if material_column is not None and material_column < len(row):
        record["material"] = _text(row[material_column])
    if color_column is not None and color_column < len(row):
        record["munsell_color"] = _text(row[color_column])
    if obverse_column is not None and obverse_column < len(row):
        _append_description(record, "Obverse", row[obverse_column])
    if reverse_column is not None and reverse_column < len(row):
        reverse = _text(row[reverse_column])
        record["coin_type"] = reverse
        _append_description(record, "Reverse", reverse)
    for column in other_columns:
        if column < len(row):
            _append_description(record, "Other details", row[column])
    if find_depth_column is not None and find_depth_column < len(row):
        depth_value = _text(row[find_depth_column])
        depth_label = (
            "Find depth (cm)" if _number(row[find_depth_column]) is not None
            else "Depth/source note"
        )
        _append_description(record, depth_label, depth_value)

    for column in range(4, min(len(row), len(headers))):
        label = headers[column]
        value = row[column]
        if (
            not label or value is None or not _text(value)
            or ("depth" in label and "cm" in label)
            or any(
                field in label
                for field in (
                    "serial", "registered", "find spot", "excavation pit",
                    "site", "layer", "description", "material", "colour",
                    "color", "other", "obverse", "reverse",
                )
            )
        ):
            continue

        if "weight" in label:
            weight = _text(value)
            if _number(value) is not None and "g" in label:
                weight = f"{weight} g"
            record["weight"] = weight
            continue

        field = None
        measurement_name = None
        if "diameter" in label:
            field, measurement_name = "radius", "Diameter"
        elif "thickness" in label:
            field, measurement_name = "thickness", "Thickness"
        elif "length" in label:
            field, measurement_name = "artifact_length", "Length"
        elif "width" in label:
            field, measurement_name = "artifact_width", "Width"
        elif "height" in label or "depth" in label:
            field, measurement_name = "artifact_height", "Height/Depth"

        if field is not None:
            raw_value = _text(value)
            numeric_value = _number(value)
            unit = (
                "mm" if "mm" in label
                else "cm" if "cm" in label
                else "inch" if "inch" in label
                else "mm"
            )
            if numeric_value is not None:
                if unit == "mm" and field == "radius":
                    record[field] = numeric_value / 20
                elif unit == "inch" and field == "radius":
                    record[field] = numeric_value * 1.27
                elif field == "radius":
                    record[field] = numeric_value / 2
                elif unit == "mm":
                    record[field] = numeric_value / 10
                elif unit == "inch":
                    record[field] = numeric_value * 2.54
                else:
                    record[field] = numeric_value
                record["_source_measurements"].append(
                    f"{measurement_name}: {raw_value} {unit}"
                )
            else:
                record["_source_measurements"].append(
                    f"{measurement_name}: {raw_value}"
                )
            continue

        if any(
            column == known
            for known in (
                description_column, material_column, color_column,
                obverse_column, reverse_column,
            )
        ) or column in other_columns:
            continue
        _append_description(
            record,
            f"Source column {_column_name(column)}"
            + (f" ({label})" if label != "measurements" else ""),
            value,
        )

    return record


def _finalize_record(record):
    if record["_source_measurements"]:
        record["_description_parts"].append(
            "Source measurements: "
            + "; ".join(record["_source_measurements"])
        )
    record["description"] = "\n".join(record.pop("_description_parts"))
    record.pop("_source_measurements")


def parse_legacy_archaeology_workbook(workbook, imported_by="legacy_excel_import"):
    """Parse the 2010 workbook into artifact fields, or return None for other layouts."""
    worksheet = workbook.active
    rows = [list(row) for row in worksheet.iter_rows(values_only=True)]
    starts = [
        index for index, row in enumerate(rows)
        if any(
            isinstance(value, str) and value.strip().lower() == "serial no."
            for value in row
        )
    ]
    if not starts:
        return None
    has_legacy_headers = any(
        len(row) > 2
        and any(
            isinstance(value, str)
            and ("registered" in value.lower() or "artifact" in value.lower())
            for value in row[1:2]
        )
        and isinstance(row[2], str)
        and "find spot" in row[2].lower()
        for row in rows[starts[0]:starts[0] + 4]
    )
    if not has_legacy_headers:
        return None

    imported_on = date.today().isoformat()
    records = []
    seen_numbers = set()
    for section_index, start in enumerate(starts):
        end = starts[section_index + 1] if section_index + 1 < len(starts) else len(rows)
        column_count = max((len(row) for row in rows[start:end]), default=0)
        headers = _section_headers(rows, start, end, column_count)
        section_record_start = len(records)
        last_record = None
        for row in rows[start + 1:end]:
            if _is_record(row):
                record = _record_from_row(row, headers, imported_by, imported_on)
                if record["reg_number"] in seen_numbers:
                    raise ValueError(
                        f"Duplicate Registered No. in workbook: {record['reg_number']}"
                    )
                seen_numbers.add(record["reg_number"])
                records.append(record)
                last_record = record
                continue

            if last_record is None:
                continue
            for column, value in enumerate(row):
                text = _text(value)
                if not text or column >= len(headers) or _is_header(value):
                    continue
                label = headers[column]
                if column == 2 and not last_record["grid_ref"]:
                    last_record["grid_ref"] = text
                elif column == 2 and "find spot" in headers[column]:
                    last_record["grid_ref"] = (
                        f"{last_record['grid_ref']} {text}".strip()
                    )
                elif column == 3 and "site" in label:
                    _append_site(last_record, text)
                elif "description" in label:
                    _append_description(last_record, "Description", text)
                elif "other" in label:
                    _append_description(last_record, "Other details", text)
                elif column >= 4 and any(
                    measurement in label
                    for measurement in (
                        "diameter", "length", "width", "height",
                        "depth", "thickness", "weight",
                    )
                ):
                    measurement = next(
                        measurement for measurement in (
                            "diameter", "length", "width", "height",
                            "depth", "thickness", "weight",
                        )
                        if measurement in label
                    )
                    unit = (
                        "mm" if "mm" in label
                        else "cm" if "cm" in label
                        else "g" if "weight" in measurement and "g" in label
                        else ""
                    )
                    _append_description(
                        last_record,
                        f"Additional source measurement ({measurement})"
                        + (f" in {unit}" if unit else ""),
                        text,
                    )
                else:
                    _append_description(
                        last_record,
                        f"Additional source note (column {_column_name(column)})",
                        text,
                    )
        for record in records[section_record_start:]:
            _finalize_record(record)

    if not records:
        raise ValueError("The workbook has legacy section headers but no artifact records.")
    return records
