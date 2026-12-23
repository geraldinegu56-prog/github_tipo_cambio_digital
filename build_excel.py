"""Genera el Excel público con tipo de cambio digital y oficial."""
from __future__ import annotations

import math
import unicodedata
from datetime import date, datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

SOURCE_URL = "https://api.dolarbluebolivia.click/v1/chart/export"
BCB_URL = "https://www.bcb.gob.bo/tiposDeCambioHistorico/xls.php?anio={year}"
DIGITAL_START = date(2024, 7, 1)
BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "template" / "tc hoy.xlsx"
OUTPUT_PATH = BASE_DIR / "public" / "tipo_cambio_digital.xlsx"
SHEET_NAME = "TC Digital y oficial"
MONTHS = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
          "julio": 7, "agosto": 8, "septiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}


def normalize(value: object) -> str:
    value = unicodedata.normalize("NFKD", str(value))
    return " ".join("".join(char if char.isalnum() else " " for char in value).casefold().split())


def official_rates(years: set[int]) -> dict[date, float]:
    rates: dict[date, tuple[int, float]] = {}
    for year in sorted(years):
        response = requests.get(BCB_URL.format(year=year), timeout=60)
        response.raise_for_status()
        table = pd.read_excel(BytesIO(response.content), header=None)
        headers = [(r, c) for r in range(table.shape[0]) for c in range(table.shape[1]) if normalize(table.iat[r, c]) == "dias"]
        if len(headers) != 1:
            raise ValueError(f"BCB {year}: no se encontró la cabecera DIAS")
        header_row, day_col = headers[0]
        columns = []
        month = None
        for col in range(day_col + 1, table.shape[1]):
            month = MONTHS.get(normalize(table.iat[header_row, col])) or month
            quote = normalize(table.iat[header_row + 1, col])
            if month and quote in {"compra", "oficial"}:
                columns.append((col, month, 1 if quote == "oficial" else 0))
        for row in range(header_row + 2, table.shape[0]):
            day = pd.to_numeric(table.iat[row, day_col], errors="coerce")
            if pd.isna(day) or int(day) != day:
                continue
            for col, month, priority in columns:
                value = pd.to_numeric(table.iat[row, col], errors="coerce")
                if pd.isna(value) or not math.isfinite(float(value)) or float(value) <= 0:
                    continue
                try:
                    current_date = date(year, month, int(day))
                except ValueError:
                    continue
                current = rates.get(current_date)
                if current is None or priority > current[0]:
                    rates[current_date] = (priority, float(value))
    return {current_date: value for current_date, (_, value) in rates.items()}


def fetch_daily_rates() -> list[tuple[datetime, float, int, datetime]]:
    cutoff = date.today() - timedelta(days=1)
    response = requests.get(
        SOURCE_URL,
        params={"from": DIGITAL_START.isoformat(), "to": cutoff.isoformat(), "format": "csv", "bucket": "1d"},
        timeout=60,
    )
    response.raise_for_status()
    table = pd.read_csv(BytesIO(response.content))
    required = {"datetime", "blue_sell"}
    if missing := required.difference(table.columns):
        raise ValueError(f"CSV digital sin columnas: {', '.join(sorted(missing))}")
    table["date"] = pd.to_datetime(table["datetime"], errors="coerce").dt.date
    table["digital"] = pd.to_numeric(table["blue_sell"], errors="coerce")
    table = table.dropna(subset=["date", "digital"]).query("digital > 0")
    if table["date"].duplicated().any():
        raise ValueError("CSV digital con fechas duplicadas")
    updated_at = datetime.now(timezone.utc).replace(tzinfo=None)
    return [(datetime.combine(day, datetime.min.time()), float(value), 1, updated_at)
            for day, value in table.sort_values("date")[["date", "digital"]].itertuples(index=False, name=None)]


def build_workbook(rows: list[tuple[datetime, float, int, datetime]]) -> None:
    official = official_rates({day.year for day, _, _, _ in rows})
    workbook = load_workbook(TEMPLATE_PATH)
    if SHEET_NAME in workbook.sheetnames:
        del workbook[SHEET_NAME]
    sheet = workbook.create_sheet(SHEET_NAME, 0)
    sheet.append(["Fecha", "TC oficial BCB (compra)", "TC digital (venta)", "Observaciones fuente", "Prima digital (%)", "Ultima actualizacion (UTC)"])
    first_date = rows[0][0].date()
    prior_dates = [published_date for published_date in official if published_date < first_date]
    last_official_rate = official[max(prior_dates)] if prior_dates else None
    for current_date, digital, observations, updated_at in rows:
        published_rate = official.get(current_date.date())
        if published_rate is not None:
            last_official_rate = published_rate
        official_rate = last_official_rate
        premium = digital / official_rate - 1 if official_rate else None
        sheet.append([current_date, official_rate, digital, observations, premium, updated_at])
    sheet.freeze_panes = "A2"
    sheet.sheet_view.showGridLines = False
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for column, width in {"A": 15, "B": 23, "C": 22, "D": 16, "E": 18, "F": 29}.items():
        sheet.column_dimensions[column].width = width
    for row in range(2, sheet.max_row + 1):
        sheet.cell(row, 1).number_format = "yyyy-mm-dd"
        sheet.cell(row, 2).number_format = "0.0000"
        sheet.cell(row, 3).number_format = "0.0000"
        sheet.cell(row, 4).number_format = "0"
        sheet.cell(row, 5).number_format = "0.00%"
        sheet.cell(row, 6).number_format = "yyyy-mm-dd hh:mm"
    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(OUTPUT_PATH)


if __name__ == "__main__":
    build_workbook(fetch_daily_rates())
