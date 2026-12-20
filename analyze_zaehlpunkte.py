#!/usr/bin/env python3
"""Analyze consumption and generation per Zählpunkt from an Excel workbook."""

import argparse
import csv
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


CONSUMPTION_PRICE_EUR_KWH = 0.30
GENERATION_PRICE_EUR_KWH = 0.18
SHEET_NAME = "Übersicht"
ENERGY_SHEET_NAME = "Energiedaten"
INPUT_DIR = Path("input")
RESULTS_DIR = Path("results")


def number(value):
    """Convert an Excel cell value to a number, treating blanks as zero."""
    return float(value) if value is not None else 0.0


def date_tag(value):
    if isinstance(value, datetime):
        return value.date().isoformat()
    text = str(value).strip()
    for date_format in (
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
        "%d.%m.%Y",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
    ):
        try:
            return datetime.strptime(text, date_format).date().isoformat()
        except ValueError:
            pass
    raise ValueError(f"Could not parse report date {value!r}")


def report_date_suffix(workbook_path):
    workbook = load_workbook(workbook_path, data_only=True, read_only=True)
    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f"Workbook has no sheet named {SHEET_NAME!r}")
    sheet = workbook[SHEET_NAME]
    start = date_tag(sheet.cell(3, 4).value)
    end = date_tag(sheet.cell(3, 5).value)
    return f"{start}_{end}"


def add_report_filename_parts(path, source_prefix, date_suffix):
    path = Path(path)
    stem = path.stem
    if not stem.startswith(f"{source_prefix}_"):
        stem = f"{source_prefix}_{stem}"
    date_part = f"_{date_suffix}"
    if not stem.endswith(date_part):
        stem = f"{stem}{date_part}"
    return path.with_name(f"{stem}{path.suffix}")


def load_apartment_mapping(mapping_path):
    """Map full Zählpunkt IDs to Haus/Wohnung labels from Zuordnung.xls."""
    # Zuordnung.xls is actually an OOXML workbook despite its .xls extension.
    # Passing a file object lets openpyxl detect the format by its contents.
    with mapping_path.open("rb") as file:
        workbook = load_workbook(file, data_only=True, read_only=True)
        sheet = workbook[workbook.sheetnames[0]]
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, ())
        if not header or tuple(str(value).strip() for value in header[:3]) != (
            "Haus", "Wohnung", "Zählpunkt"
        ):
            raise ValueError("Zuordnung file must start with Haus, Wohnung, Zählpunkt")

        # Match either the exact full ID or the numeric suffix used by this file.
        mapping = {}
        for house, apartment, point in rows:
            if point is None:
                continue
            point = str(point).strip()
            label = str(apartment).strip() if apartment is not None else ""
            if apartment == "Erzeugung":
                label = f"{house} / Erzeugung"
            elif apartment is not None:
                label = f"{house} / Wohnung {label}"
            mapping[point] = label
            if point.isdigit():
                mapping[point.lstrip("0")] = label
        return mapping


def analyze_energiedaten(workbook, mapping):
    """Return dynamic interval sums, static interval rows, and static totals."""
    if ENERGY_SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f"Workbook has no sheet named {ENERGY_SHEET_NAME!r}")

    sheet = workbook[ENERGY_SHEET_NAME]
    points = {}
    for col in range(1, sheet.max_column, 2):
        point = sheet.cell(2, col + 1).value
        direction = sheet.cell(4, col + 1).value
        metric = sheet.cell(14, col + 1).value
        if not point or direction not in ("CONSUMPTION", "GENERATION"):
            continue
        point = str(point).strip()
        points.setdefault(point, {"direction": direction})
        metric_columns = (
            ("consumption_kwh", "Gesamtverbrauch lt. Messung"),
            ("allocated_consumption_kwh", "Verbrauch lt. Messung entsprechend"),
            ("shared_generation_allocated_kwh", "Anteil gemeinschaftliche Erzeugung"),
            ("shared_generation_self_use_kwh", "Eigendeckung gemeinschaftliche Erzeugung"),
            ("renewable_self_use_kwh", "Eigendeckung aus erneuerbarer Energie"),
            ("generation_kwh", "Gesamte gemeinschaftliche Erzeugung"),
            ("allocated_generation_kwh", "Erzeugung lt. Messung entsprechend"),
            ("surplus_generation_kwh", "Gesamt/Überschusserzeugung"),
            ("rest_surplus_kwh", "Restüberschuss bei EG"),
        )
        for key, prefix in metric_columns:
            if isinstance(metric, str) and metric.startswith(prefix):
                points[point][key] = col + 1
        if direction == "CONSUMPTION" and isinstance(metric, str) and metric.startswith(
            "Gesamtverbrauch lt. Messung"
        ):
            points[point]["consumption_col"] = col + 1
        elif direction == "GENERATION" and isinstance(metric, str) and metric.startswith(
            "Gesamte gemeinschaftliche Erzeugung"
        ):
            points[point]["generation_col"] = col + 1

    if not points:
        raise ValueError("Could not identify Zählpunkt interval columns in Energiedaten")

    houses = {}
    house_generation = {}
    house_point_counts = {}
    for label in set(mapping.values()):
        if " / " in label:
            house = label.split(" / ", 1)[0]
            house_point_counts[house] = house_point_counts.get(house, 0) + 1
    for point, details in points.items():
        mapped = mapping.get(point) or mapping.get(point[-6:].lstrip("0")) or ""
        house = mapped.split(" / ", 1)[0] if " / " in mapped else ""
        if not house and not mapping and details["direction"] == "CONSUMPTION":
            house = "Unzugeordnet"
        if not house:
            continue
        houses.setdefault(house, []).append(point)
        if details["direction"] == "GENERATION" and mapped.endswith(" / Erzeugung"):
            house_generation[house] = details

    totals = {}
    for point in points:
        mapped = mapping.get(point) or mapping.get(point[-6:].lstrip("0")) or ""
        house = mapped.split(" / ", 1)[0] if " / " in mapped else ""
        totals[point] = {
            "static_percentage": (
                1 / house_point_counts[house] if house in house_point_counts else 0.0
            ),
            "static_shared_generation_allocated_kwh": 0.0,
            "static_shared_generation_self_use_kwh": 0.0,
        }

    dynamic = {
        point: {
            "consumption_kwh": 0.0,
            "allocated_consumption_kwh": 0.0,
            "shared_generation_allocated_kwh": 0.0,
            "shared_generation_self_use_kwh": 0.0,
            "renewable_self_use_kwh": 0.0,
            "generation_kwh": 0.0,
            "allocated_generation_kwh": 0.0,
            "surplus_generation_kwh": 0.0,
            "rest_surplus_kwh": 0.0,
        }
        for point in points
    }
    interval_rows = []

    # Row 16 is the period sum; interval readings start on row 17.
    for row in sheet.iter_rows(min_row=17, values_only=True):
        timestamp = row[0]
        for point, details in points.items():
            target = dynamic[point]
            for key, prefix in (
                ("consumption_kwh", "Gesamtverbrauch lt. Messung"),
                ("allocated_consumption_kwh", "Verbrauch lt. Messung entsprechend"),
                ("shared_generation_allocated_kwh", "Anteil gemeinschaftliche Erzeugung"),
                ("shared_generation_self_use_kwh", "Eigendeckung gemeinschaftliche Erzeugung"),
                ("renewable_self_use_kwh", "Eigendeckung aus erneuerbarer Energie"),
                ("generation_kwh", "Gesamte gemeinschaftliche Erzeugung"),
                ("allocated_generation_kwh", "Erzeugung lt. Messung entsprechend"),
                ("surplus_generation_kwh", "Gesamt/Überschusserzeugung"),
                ("rest_surplus_kwh", "Restüberschuss bei EG"),
            ):
                if key not in details:
                    continue
                idx = details[key] - 1
                target[key] += number(row[idx] if idx < len(row) else None)

        for house, house_points in houses.items():
            generator = house_generation.get(house)
            generation_col = generator.get("generation_col") if generator else None
            generation_idx = generation_col - 1 if generation_col is not None else None
            generation = (
                number(row[generation_idx])
                if generation_idx is not None and generation_idx < len(row)
                else 0.0
            )
            denominator = house_point_counts.get(house, len(house_points))
            per_point_share = generation / denominator if denominator else 0.0
            for point in house_points:
                details = points[point]
                if details["direction"] != "CONSUMPTION":
                    continue
                consumption_col = details.get("consumption_col")
                consumption_idx = consumption_col - 1 if consumption_col else None
                consumption = (
                    number(row[consumption_idx])
                    if consumption_idx is not None and consumption_idx < len(row)
                    else 0
                )
                dynamic_share_col = details.get("shared_generation_allocated_kwh")
                dynamic_self_use_col = details.get("shared_generation_self_use_kwh")
                dynamic_share = (
                    number(row[dynamic_share_col - 1])
                    if dynamic_share_col and dynamic_share_col - 1 < len(row)
                    else 0.0
                )
                dynamic_self_use = (
                    number(row[dynamic_self_use_col - 1])
                    if dynamic_self_use_col and dynamic_self_use_col - 1 < len(row)
                    else 0.0
                )
                totals[point]["static_shared_generation_allocated_kwh"] += per_point_share
                totals[point]["static_shared_generation_self_use_kwh"] += min(
                    per_point_share, consumption
                )
                interval_rows.append({
                    "timestamp": timestamp,
                    "haus": house,
                    "zaehlpunkt": point,
                    "energierichtung": "CONSUMPTION",
                    "static_percentage": totals[point]["static_percentage"],
                    "consumption_kwh": consumption,
                    "dynamic_shared_generation_allocated_kwh": dynamic_share,
                    "dynamic_shared_generation_self_use_kwh": dynamic_self_use,
                    "static_shared_generation_allocated_kwh": per_point_share,
                    "static_shared_generation_self_use_kwh": min(per_point_share, consumption),
                })
        for point, details in points.items():
            if details["direction"] != "GENERATION":
                continue
            mapped = mapping.get(point) or mapping.get(point[-6:].lstrip("0")) or ""
            house = mapped.split(" / ", 1)[0] if " / " in mapped else ""
            if not house and not mapping:
                house = "Unzugeordnet"

            def interval_value(key):
                col = details.get(key)
                return number(row[col - 1]) if col and col - 1 < len(row) else 0.0

            interval_rows.append({
                "timestamp": timestamp,
                "haus": house,
                "zaehlpunkt": point,
                "energierichtung": "GENERATION",
                "static_percentage": totals[point]["static_percentage"],
                "generation_kwh": interval_value("generation_kwh"),
                "allocated_generation_kwh": interval_value("allocated_generation_kwh"),
                "surplus_generation_kwh": interval_value("surplus_generation_kwh"),
                "rest_surplus_kwh": interval_value("rest_surplus_kwh"),
            })
    return dynamic, interval_rows, totals


def analyze(
    workbook_path,
    mapping_path=None,
    consumption_price_eur_kwh=CONSUMPTION_PRICE_EUR_KWH,
    generation_price_eur_kwh=GENERATION_PRICE_EUR_KWH,
):
    workbook = load_workbook(workbook_path, data_only=True, read_only=True)
    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f"Workbook has no sheet named {SHEET_NAME!r}")

    sheet = workbook[SHEET_NAME]
    headers = [cell.value for cell in sheet[6]]
    columns = {header: index for index, header in enumerate(headers)}

    def col(prefix):
        matches = [i for i, header in enumerate(headers)
                   if isinstance(header, str) and header.startswith(prefix)]
        if not matches:
            raise ValueError(f"Could not find column starting with {prefix!r}")
        return matches[0]

    idx = {
        "id": columns["Zählpunkt"],
        "direction": columns["Energierichtung"],
        "measured_consumption": col("Gesamtverbrauch lt. Messung"),
        "allocated_consumption": col("Verbrauch lt. Messung entsprechend"),
        "shared_allocation": col("Anteil gemeinschaftliche Erzeugung"),
        "shared_self_use": col("Eigendeckung gemeinschaftliche Erzeugung"),
        "measured_generation": col("Gesamte gemeinschaftliche Erzeugung"),
        "allocated_generation": col("Erzeugung lt. Messung entsprechend"),
        "surplus": col("Restüberschuss bei EG"),
    }

    mapping = load_apartment_mapping(mapping_path) if mapping_path else {}
    results = {}
    for row in sheet.iter_rows(min_row=7, values_only=True):
        point = row[idx["id"]]
        if not point:
            continue
        point = str(point).strip()
        suffix = point[-6:].lstrip("0")
        apartment = mapping.get(point) or mapping.get(suffix) or ""
        direction = str(row[idx["direction"]] or "").strip().upper()
        if not direction:
            if number(row[idx["measured_consumption"]]) or number(
                row[idx["allocated_consumption"]]
            ):
                direction = "CONSUMPTION"
            elif number(row[idx["measured_generation"]]) or number(
                row[idx["allocated_generation"]]
            ):
                direction = "GENERATION"
        result = results.setdefault(point, {
            "zaehlpunkt": point,
            "wohnung": apartment,
            "energierichtung": direction,
            "consumption_kwh": 0.0,
            "allocated_consumption_kwh": 0.0,
            "shared_generation_allocated_kwh": 0.0,
            "shared_generation_self_use_kwh": 0.0,
            "generation_kwh": 0.0,
            "allocated_generation_kwh": 0.0,
            "surplus_kwh": 0.0,
        })
        if direction == "CONSUMPTION":
            result["consumption_kwh"] += number(row[idx["measured_consumption"]])
            result["allocated_consumption_kwh"] += number(row[idx["allocated_consumption"]])
            result["shared_generation_allocated_kwh"] += number(row[idx["shared_allocation"]])
            result["shared_generation_self_use_kwh"] += number(row[idx["shared_self_use"]])
        elif direction == "GENERATION":
            result["generation_kwh"] += number(row[idx["measured_generation"]])
            result["allocated_generation_kwh"] += number(row[idx["allocated_generation"]])
            result["surplus_kwh"] += number(row[idx["surplus"]])

    for result in results.values():
        # The generation Zählpunkt's income is based on its surplus, not the
        # community's total generation figure.
        income_kwh = (
            result["surplus_kwh"]
            if result["energierichtung"] == "GENERATION"
            else result["generation_kwh"]
        )
        result["income_kwh_for_credit"] = income_kwh
        result["consumption_cost_eur"] = result["consumption_kwh"] * consumption_price_eur_kwh
        result["generation_credit_eur"] = income_kwh * generation_price_eur_kwh
        result["allocated_generation_cost_eur"] = (
            result["allocated_generation_kwh"] * generation_price_eur_kwh
        )
        result["shared_generation_allocated_cost_eur"] = (
            result["shared_generation_allocated_kwh"] * consumption_price_eur_kwh
        )
        result["shared_generation_self_use_cost_eur"] = (
            result["shared_generation_self_use_kwh"] * consumption_price_eur_kwh
        )
        result["net_cost_eur"] = result["consumption_cost_eur"] - result["generation_credit_eur"]
    return sorted(
        results.values(),
        key=lambda result: result["shared_generation_allocated_kwh"],
        reverse=True,
    )


def write_csv(path, rows):
    if not rows:
        return
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fields = []
    for row in rows:
        for field in row:
            if field not in fields:
                fields.append(field)
    with path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=fields, delimiter=";")
        writer.writeheader()
        writer.writerows(rows)


def upsert_global_overview(path, row):
    """Insert or replace a summary for one source and report interval."""
    path = Path(path)
    existing = []
    if path.exists():
        with path.open("r", newline="", encoding="utf-8-sig") as file:
            existing = list(csv.DictReader(file, delimiter=";"))

    key = (row["source_prefix"], row["report_start"], row["report_end"])
    updated = []
    replaced = False
    for existing_row in existing:
        existing_key = (
            existing_row.get("source_prefix", ""),
            existing_row.get("report_start", ""),
            existing_row.get("report_end", ""),
        )
        if existing_key == key:
            if not replaced:
                updated.append(row)
                replaced = True
        else:
            updated.append(existing_row)
    if not replaced:
        updated.append(row)
    updated.sort(
        key=lambda item: (
            item.get("source_prefix", ""),
            item.get("report_start", ""),
            item.get("report_end", ""),
        )
    )
    write_csv(path, updated)


def write_readable_interval_csv(path, interval_rows, mapping):
    """Write static interval results in a wide, Energiedaten-like layout."""
    points = {}
    directions = {}
    intervals = {}
    for row in interval_rows:
        point = row["zaehlpunkt"]
        points.setdefault(point, row["haus"])
        directions.setdefault(point, row["energierichtung"])
        intervals.setdefault(row["timestamp"], {})[point] = row

    fields = ["Zeitstempel"]
    for point, house in points.items():
        apartment = mapping.get(point) or mapping.get(point[-6:].lstrip("0")) or ""
        apartment = apartment.split(" / ", 1)[1] if " / " in apartment else "unbekannt"
        prefix = f"Haus {house} | {apartment} | Zählpunkt {point}"
        if directions[point] == "GENERATION":
            fields.extend((
                f"{prefix} | gemeinschaftliche Erzeugung [kWh]",
                f"{prefix} | zugeteilte Erzeugung [kWh]",
                f"{prefix} | Überschusserzeugung [kWh]",
                f"{prefix} | Restüberschuss [kWh]",
            ))
        else:
            fields.extend((
                f"{prefix} | Verbrauch [kWh]",
                f"{prefix} | dynamischer Anteil [kWh]",
                f"{prefix} | statischer Anteil [kWh]",
                f"{prefix} | dynamische Eigendeckung [kWh]",
                f"{prefix} | statische Eigendeckung [kWh]",
            ))

    output_rows = []
    for timestamp, point_values in intervals.items():
        output = {"Zeitstempel": timestamp}
        for point in points:
            row = point_values.get(point, {})
            apartment = mapping.get(point) or mapping.get(point[-6:].lstrip("0")) or ""
            apartment = apartment.split(" / ", 1)[1] if " / " in apartment else "unbekannt"
            prefix = f"Haus {points[point]} | {apartment} | Zählpunkt {point}"
            if directions[point] == "GENERATION":
                for key, label in (
                    ("generation_kwh", "gemeinschaftliche Erzeugung"),
                    ("allocated_generation_kwh", "zugeteilte Erzeugung"),
                    ("surplus_generation_kwh", "Überschusserzeugung"),
                    ("rest_surplus_kwh", "Restüberschuss"),
                ):
                    output[f"{prefix} | {label} [kWh]"] = row.get(key, 0.0)
                continue
            output[f"{prefix} | Verbrauch [kWh]"] = row.get("consumption_kwh", 0.0)
            output[f"{prefix} | dynamischer Anteil [kWh]"] = row.get(
                "dynamic_shared_generation_allocated_kwh", 0.0
            )
            output[f"{prefix} | statischer Anteil [kWh]"] = row.get(
                "static_shared_generation_allocated_kwh", 0.0
            )
            output[f"{prefix} | dynamische Eigendeckung [kWh]"] = row.get(
                "dynamic_shared_generation_self_use_kwh", 0.0
            )
            output[f"{prefix} | statische Eigendeckung [kWh]"] = row.get(
                "static_shared_generation_self_use_kwh", 0.0
            )
        output_rows.append(output)
    write_csv(path, output_rows)


def readable_flat_summary(results, consumption_price_eur_kwh):
    rows = []
    for result in results:
        if result["energierichtung"] != "CONSUMPTION":
            continue
        location = result["wohnung"]
        house, _, apartment = location.partition(" / ")
        dynamic_self_use = result["shared_generation_self_use_kwh"]
        static_self_use = result["static_shared_generation_self_use_kwh"]
        rows.append({
            "house": house,
            "apartment": apartment,
            "zaehlpunkt": result["zaehlpunkt"],
            "consumption_kwh": result["consumption_kwh"],
            "allocated_consumption_kwh": result["allocated_consumption_kwh"],
            "dynamic_allocated_generation_kwh": result[
                "shared_generation_allocated_kwh"
            ],
            "dynamic_allocated_self_use_kwh": dynamic_self_use,
            "static_allocated_generation_kwh": result[
                "static_shared_generation_allocated_kwh"
            ],
            "static_allocated_self_use_kwh": static_self_use,
            "consumption_cost_eur": result["consumption_cost_eur"],
            "dynamic_self_use_savings_eur": (
                dynamic_self_use * consumption_price_eur_kwh
            ),
            "static_self_use_savings_eur": (
                static_self_use * consumption_price_eur_kwh
            ),
            "savings_dynamic_minus_static_eur": (
                (dynamic_self_use - static_self_use) * consumption_price_eur_kwh
            ),
        })
    return sorted(rows, key=lambda row: row["consumption_kwh"], reverse=True)


def process_workbook(args, workbook_path, mapping_path):
    if args.consumption_price < 0 or args.generation_price < 0:
        raise ValueError("prices must be zero or greater")
    date_suffix = report_date_suffix(workbook_path)
    source_prefix = workbook_path.stem.split("_", 1)[0]
    output_names = {
        "output": "zaehlpunkt_analyse.csv",
        "static_table": "energiedaten_static_intervalle.csv",
        "static_summary": "energiedaten_static_zaehlpunkt_analyse.csv",
        "readable_static_table": "energiedaten_intervalle_lesbar.csv",
        "dynamic_check": "energiedaten_dynamic_abgleich.csv",
        "readable_summary": "zaehlpunkt_analyse_lesbar.csv",
    }
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    for argument, filename in output_names.items():
        setattr(
            args,
            argument,
            add_report_filename_parts(
                RESULTS_DIR / filename, source_prefix, date_suffix
            ),
        )
    args.final_overview = RESULTS_DIR / "gesamtuebersicht_global.csv"
    results = analyze(
        workbook_path,
        mapping_path,
        consumption_price_eur_kwh=args.consumption_price / 100,
        generation_price_eur_kwh=args.generation_price / 100,
    )
    if not results:
        raise SystemExit("No Zählpunkt data rows found in Übersicht.")

    workbook = load_workbook(workbook_path, data_only=True, read_only=True)
    mapping = load_apartment_mapping(mapping_path) if mapping_path else {}
    dynamic_energy, interval_rows, static_totals = analyze_energiedaten(workbook, mapping)
    write_csv(args.static_table, interval_rows)
    write_readable_interval_csv(args.readable_static_table, interval_rows, mapping)

    overview_by_point = {row["zaehlpunkt"]: row for row in results}
    for point, overview in overview_by_point.items():
        static = static_totals.get(point, {})
        static_allocated = static.get("static_shared_generation_allocated_kwh", 0.0)
        static_self_use = static.get("static_shared_generation_self_use_kwh", 0.0)
        overview["static_percentage"] = static.get("static_percentage", 0.0)
        overview["static_shared_generation_allocated_kwh"] = static_allocated
        overview["static_shared_generation_self_use_kwh"] = static_self_use
        overview["static_shared_generation_allocated_cost_eur"] = (
            static_allocated * args.consumption_price / 100
        )
        overview["static_shared_generation_self_use_cost_eur"] = (
            static_self_use * args.consumption_price / 100
        )
        overview["static_minus_dynamic_shared_generation_allocated_kwh"] = (
            static_allocated - overview["shared_generation_allocated_kwh"]
        )
        overview["static_minus_dynamic_shared_generation_self_use_kwh"] = (
            static_self_use - overview["shared_generation_self_use_kwh"]
        )
    write_csv(args.output, results)
    readable_summary = readable_flat_summary(
        results, args.consumption_price / 100
    )
    write_csv(args.readable_summary, readable_summary)
    consumption_price_eur_kwh = args.consumption_price / 100
    dynamic_self_use_kwh = sum(
        row["shared_generation_self_use_kwh"]
        for row in results
        if row["energierichtung"] == "CONSUMPTION"
    )
    static_self_use_kwh = sum(
        row["static_shared_generation_self_use_kwh"]
        for row in results
        if row["energierichtung"] == "CONSUMPTION"
    )
    export_kwh = sum(
        row["income_kwh_for_credit"]
        for row in results
        if row["energierichtung"] == "GENERATION"
    )
    export_income_eur = sum(
        row["generation_credit_eur"]
        for row in results
        if row["energierichtung"] == "GENERATION"
    )
    dynamic_savings_eur = dynamic_self_use_kwh * consumption_price_eur_kwh
    static_savings_eur = static_self_use_kwh * consumption_price_eur_kwh
    final_overview = [{
        "source_prefix": source_prefix,
        "report_start": date_suffix.split("_", 1)[0],
        "report_end": date_suffix.split("_", 1)[1],
        "report_interval": date_suffix.replace("_", " to "),
        "consumption_price_cents_per_kwh": args.consumption_price,
        "generation_price_cents_per_kwh": args.generation_price,
        "dynamic_self_use_kwh": dynamic_self_use_kwh,
        "dynamic_savings_eur": dynamic_savings_eur,
        "static_self_use_kwh": static_self_use_kwh,
        "static_savings_eur": static_savings_eur,
        "dynamic_minus_static_savings_eur": dynamic_savings_eur - static_savings_eur,
        "einspeisung_surplus_kwh": export_kwh,
        "einspeisung_income_eur": export_income_eur,
        "dynamic_savings_plus_einspeisung_eur": dynamic_savings_eur + export_income_eur,
        "static_savings_plus_einspeisung_eur": static_savings_eur + export_income_eur,
    }]
    upsert_global_overview(args.final_overview, final_overview[0])

    static_summary = []
    for point, energy in dynamic_energy.items():
        mapped = mapping.get(point) or mapping.get(point[-6:].lstrip("0")) or ""
        static = static_totals[point]
        direction = next(
            (r["energierichtung"] for r in results if r["zaehlpunkt"] == point), ""
        )
        income_kwh = (
            energy["rest_surplus_kwh"]
            if direction == "GENERATION"
            else energy["generation_kwh"]
        )
        consumption_cost = energy["consumption_kwh"] * args.consumption_price / 100
        generation_credit = income_kwh * args.generation_price / 100
        static_summary.append({
            "zaehlpunkt": point,
            "wohnung": mapped,
            "energierichtung": direction,
            "consumption_kwh": energy["consumption_kwh"],
            "allocated_consumption_kwh": energy["allocated_consumption_kwh"],
            "dynamic_shared_generation_allocated_kwh": energy[
                "shared_generation_allocated_kwh"
            ],
            "static_shared_generation_allocated_kwh": static[
                "static_shared_generation_allocated_kwh"
            ],
            "static_minus_dynamic_shared_generation_allocated_kwh": (
                static["static_shared_generation_allocated_kwh"]
                - energy["shared_generation_allocated_kwh"]
            ),
            "dynamic_shared_generation_self_use_kwh": energy[
                "shared_generation_self_use_kwh"
            ],
            "static_shared_generation_self_use_kwh": static[
                "static_shared_generation_self_use_kwh"
            ],
            "static_minus_dynamic_shared_generation_self_use_kwh": (
                static["static_shared_generation_self_use_kwh"]
                - energy["shared_generation_self_use_kwh"]
            ),
            "static_percentage": static["static_percentage"],
            "generation_kwh": energy["generation_kwh"],
            "allocated_generation_kwh": energy["allocated_generation_kwh"],
            "surplus_generation_kwh": energy["surplus_generation_kwh"],
            "rest_surplus_kwh": energy["rest_surplus_kwh"],
            "income_kwh_for_credit": income_kwh,
            "consumption_cost_eur": consumption_cost,
            "generation_credit_eur": generation_credit,
            "allocated_generation_cost_eur": (
                energy["allocated_generation_kwh"] * args.generation_price / 100
            ),
            "dynamic_shared_generation_allocated_cost_eur": (
                energy["shared_generation_allocated_kwh"]
                * args.consumption_price / 100
            ),
            "static_shared_generation_allocated_cost_eur": (
                static["static_shared_generation_allocated_kwh"]
                * args.consumption_price / 100
            ),
            "dynamic_shared_generation_self_use_cost_eur": (
                energy["shared_generation_self_use_kwh"]
                * args.consumption_price / 100
            ),
            "static_shared_generation_self_use_cost_eur": (
                static["static_shared_generation_self_use_kwh"]
                * args.consumption_price / 100
            ),
            "net_cost_eur": consumption_cost - generation_credit,
        })
    static_summary.sort(
        key=lambda row: row["static_shared_generation_allocated_kwh"], reverse=True
    )
    write_csv(args.static_summary, static_summary)

    check_fields = (
        ("consumption_kwh", "consumption_kwh"),
        ("allocated_consumption_kwh", "allocated_consumption_kwh"),
        ("shared_generation_allocated_kwh", "shared_generation_allocated_kwh"),
        ("shared_generation_self_use_kwh", "shared_generation_self_use_kwh"),
        ("generation_kwh", "generation_kwh"),
        ("allocated_generation_kwh", "allocated_generation_kwh"),
        ("surplus_kwh", "rest_surplus_kwh"),
    )
    dynamic_check = []
    for point, overview in overview_by_point.items():
        energy = dynamic_energy.get(point, {})
        for overview_key, energy_key in check_fields:
            overview_value = overview[overview_key]
            energy_value = energy.get(energy_key, 0.0)
            dynamic_check.append({
                "zaehlpunkt": point,
                "wohnung": overview["wohnung"],
                "metric": overview_key,
                "uebersicht_kwh": overview_value,
                "energiedaten_dynamic_kwh": energy_value,
                "difference_kwh": energy_value - overview_value,
                "matches": abs(energy_value - overview_value) < 0.000001,
            })
    write_csv(args.dynamic_check, dynamic_check)
    mismatches = sum(not row["matches"] for row in dynamic_check)

    total_consumption = sum(r["consumption_kwh"] for r in results)
    total_generation = sum(r["generation_kwh"] for r in results)
    total_allocated_generation = sum(r["allocated_generation_kwh"] for r in results)
    total_cost = sum(r["consumption_cost_eur"] for r in results)
    total_credit = sum(r["generation_credit_eur"] for r in results)
    total_allocated_credit = sum(r["allocated_generation_cost_eur"] for r in results)
    total_shared_allocation_cost = sum(
        r["shared_generation_allocated_cost_eur"] for r in results
    )
    total_shared_self_use_cost = sum(
        r["shared_generation_self_use_cost_eur"] for r in results
    )
    print(f"Analyzed {len(results)} Zählpunkt(e) from {SHEET_NAME}.")
    print(
        f"Consumption: {total_consumption:.3f} kWh — €{total_cost:.2f} "
        f"at {args.consumption_price:g} c/kWh"
    )
    print(
        f"Generation/income: €{total_credit:.2f} "
        f"at {args.generation_price:g} c/kWh"
    )
    print(
        f"Allocated generation: {total_allocated_generation:.3f} kWh — "
        f"€{total_allocated_credit:.2f} at {args.generation_price:g} c/kWh"
    )
    print(
        f"Shared generation allocated: "
        f"€{total_shared_allocation_cost:.2f} at {args.consumption_price:g} c/kWh"
    )
    print(
        f"Shared generation self-use: "
        f"€{total_shared_self_use_cost:.2f} at {args.consumption_price:g} c/kWh"
    )
    print(f"Net amount:  €{total_cost - total_credit:.2f}")
    print(f"CSV saved to {args.output}")
    print(f"Human-readable per-flat summary saved to {args.readable_summary}")
    print(f"Global savings/export overview updated: {args.final_overview}")
    print(f"Static interval table saved to {args.static_table}")
    print(f"Human-readable static interval table saved to {args.readable_static_table}")
    print(f"Static Zählpunkt summary saved to {args.static_summary}")
    print(
        f"Dynamic Energiedaten vs Übersicht: "
        f"{len(dynamic_check) - mismatches}/{len(dynamic_check)} comparisons match "
        f"(tolerance 0.000001 kWh); details in {args.dynamic_check}"
    )


def main():
    parser = argparse.ArgumentParser(
        description="Summarize measured consumption and generation per Zählpunkt."
    )
    parser.add_argument(
        "workbook", nargs="?", type=Path,
        help="Optional single Excel report; otherwise process all .xlsx files in ./input",
    )
    parser.add_argument(
        "-z", "--zuordnung", type=Path,
        help="Optional mapping workbook; defaults to ./input/Zuordnung.xls when present",
    )
    parser.add_argument(
        "--consumption-price", type=float, default=CONSUMPTION_PRICE_EUR_KWH * 100,
        metavar="CENTS",
        help="Consumption price in cents/kWh (default: 30)",
    )
    parser.add_argument(
        "--generation-price", type=float, default=GENERATION_PRICE_EUR_KWH * 100,
        metavar="CENTS",
        help="Generation price in cents/kWh (default: 18)",
    )
    args = parser.parse_args()

    if args.workbook:
        workbooks = [args.workbook]
    else:
        workbooks = sorted(INPUT_DIR.glob("*.xlsx"))
        if not workbooks:
            parser.error(f"No .xlsx reports found in {INPUT_DIR}")
    default_mapping = INPUT_DIR / "Zuordnung.xls"
    mapping_path = args.zuordnung or (
        default_mapping if default_mapping.is_file() else None
    )
    if args.zuordnung and not args.zuordnung.is_file():
        parser.error(f"Mapping workbook not found: {args.zuordnung}")
    if mapping_path is None:
        print(
            "Warning: no Zuordnung workbook found; dynamic analysis will run, "
            "but house-based static allocation cannot be calculated."
        )

    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    for workbook_path in workbooks:
        per_workbook_args = argparse.Namespace(**vars(args))
        process_workbook(per_workbook_args, workbook_path, mapping_path)


if __name__ == "__main__":
    main()
