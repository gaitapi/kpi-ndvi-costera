#!/usr/bin/env python3
"""Combina las exportaciones anuales de Earth Engine mediante el campo id."""

from __future__ import annotations

import argparse
import csv
import re
from pathlib import Path


BASE_FIELDS = [
    "id",
    "fid",
    "orden_costero",
    "departamento",
    "localidad",
    "longitud_m",
]
IGNORED_FIELDS = {"system:index", ".geo"}


def sort_key(value: str):
    try:
        return (0, int(float(value)))
    except (TypeError, ValueError):
        return (1, str(value))


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Combina CSV anuales del KPI NDVI V2 por id."
    )
    parser.add_argument("inputs", nargs="+", type=Path, help="CSV anuales")
    parser.add_argument("-o", "--output", required=True, type=Path)
    args = parser.parse_args()

    merged: dict[str, dict[str, str]] = {}
    ndvi_fields: set[str] = set()
    for path in args.inputs:
        with path.open(newline="", encoding="utf-8-sig") as handle:
            reader = csv.DictReader(handle)
            if not reader.fieldnames or "id" not in reader.fieldnames:
                raise ValueError(f"{path}: falta el campo id")
            annual = [
                field
                for field in reader.fieldnames
                if re.fullmatch(r"NDVI_\d{4}(?:_(?:sd|npix|ndias_med|ndias_min))?", field)
            ]
            if not annual:
                raise ValueError(f"{path}: no contiene campos NDVI_AAAA")
            ndvi_fields.update(annual)
            for row in reader:
                key = str(row.get("id", "")).strip()
                if not key:
                    raise ValueError(f"{path}: hay una fila sin id")
                target = merged.setdefault(key, {"id": key})
                for field, value in row.items():
                    if field in IGNORED_FIELDS or field is None or value in (None, ""):
                        continue
                    previous = target.get(field)
                    if previous not in (None, "", value):
                        raise ValueError(
                            f"Conflicto para id={key}, campo={field}: "
                            f"{previous!r} frente a {value!r}"
                        )
                    target[field] = value

    expected = set(range(2017, 2025))
    present = {
        int(match.group(1))
        for field in ndvi_fields
        if (match := re.fullmatch(r"NDVI_(\d{4})", field))
    }
    missing = sorted(expected - present)
    if missing:
        raise ValueError(f"Faltan exportaciones para los años: {missing}")

    suffix_order = {"": 0, "_sd": 1, "_npix": 2, "_ndias_med": 3, "_ndias_min": 4}

    def field_key(field: str):
        match = re.fullmatch(r"NDVI_(\d{4})(.*)", field)
        return (int(match.group(1)), suffix_order.get(match.group(2), 99), field)

    fields = BASE_FIELDS + sorted(ndvi_fields, key=field_key)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        for key in sorted(merged, key=sort_key):
            writer.writerow(merged[key])

    print(f"{len(merged)} tramos combinados en {args.output}")


if __name__ == "__main__":
    main()
