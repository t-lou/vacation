#!/usr/bin/env python3
"""Create an Excel calendar of public holidays for international teams."""

import argparse
import calendar
import datetime as dt
import re
import urllib.request
from collections.abc import Sequence
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path

import xlsxwriter
import yaml

PROJECT_ROOT = Path(__file__).resolve().parent
HOLIDAY_URL = "https://www.qppstudio.net/publicholidays{year}/{code}.htm"
HOLIDAY_PATTERN = re.compile(r'<time datetime="(\d{4}-\d{2}-\d{2})">')
COLUMN_WIDTH = 20


@dataclass(frozen=True, slots=True)
class Country:
    code: str
    display: str


@dataclass(frozen=True, slots=True)
class Config:
    countries: list[Country]
    persons: list[str]
    year: int
    output: Path


def is_text(value: object) -> bool:
    return isinstance(value, str) and bool(value)


def load_config(path: Path) -> Config:
    match yaml.safe_load(path.read_text(encoding="utf-8")):
        case {
            "countries": [_, *_] as countries,
            "persons": list(persons),
            "year": int(year),
            "output": str(output),
        } if not isinstance(year, bool):
            pass
        case _:
            raise ValueError(
                f"{path} needs: countries (non-empty list), persons (list), "
                "year (number) and output (file name)"
            )

    if not all(
        isinstance(c, dict) and is_text(c.get("code")) and is_text(c.get("display"))
        for c in countries
    ):
        raise ValueError("Each country needs a non-empty code and display")
    if not all(map(is_text, persons)):
        raise ValueError("persons must contain non-empty names")

    return Config(
        countries=[Country(c["code"], c["display"]) for c in countries],
        persons=persons,
        year=year,
        output=Path(output),
    )


def configure_proxy(path: Path) -> None:
    """Use the proxies from `path`, if it exists."""
    if not path.exists():
        return

    proxies = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not (
        isinstance(proxies, dict)
        and proxies
        and all(map(is_text, [*proxies, *proxies.values()]))
    ):
        raise ValueError(f"{path} must contain proxy schemes mapped to URLs")

    urllib.request.install_opener(
        urllib.request.build_opener(urllib.request.ProxyHandler(proxies))
    )


def fetch_holidays(year: int, code: str) -> set[dt.date]:
    """Download the public holidays of one country or region."""
    url = HOLIDAY_URL.format(year=year, code=code)
    try:
        with urllib.request.urlopen(url, timeout=30) as response:
            page = response.read().decode("utf-8")
    except OSError as error:
        raise RuntimeError(f"Could not download {url}: {error}") from error

    dates = map(dt.date.fromisoformat, HOLIDAY_PATTERN.findall(page))
    holidays = {date for date in dates if date.year == year}
    if not holidays:
        # An empty column would look like "everyone is working".
        raise RuntimeError(f"No {year} holidays found for {code!r}, check {url}")
    return holidays


def month_days(year: int, month: int) -> list[dt.date]:
    days = calendar.monthrange(year, month)[1]
    return [dt.date(year, month, day) for day in range(1, days + 1)]


def write_calendar(
    path: Path, config: Config, holidays: dict[str, set[dt.date]]
) -> None:
    """Write one sheet per month. The person columns stay empty for leave."""
    path.parent.mkdir(parents=True, exist_ok=True)
    header = [
        "Date",
        *(c.display.replace("Holiday ", "") for c in config.countries),
        "Weekend",
        *config.persons,
    ]

    with xlsxwriter.Workbook(path) as workbook:
        bold = workbook.add_format({"bold": True, "border": 1, "align": "center"})
        holiday = workbook.add_format({"bg_color": "#ADD8E6"})
        weekend = workbook.add_format({"bg_color": "#D3D3D3"})

        for month in range(1, 13):
            sheet = workbook.add_worksheet(f"{config.year}-{month:02}")
            sheet.write_row(0, 0, header, bold)
            sheet.set_column(1, len(header) - 1, COLUMN_WIDTH)
            sheet.freeze_panes(1, 1)

            for row, date in enumerate(month_days(config.year, month), start=1):
                sheet.write_string(row, 0, f"{date:%m-%d}")
                for col, country in enumerate(config.countries, start=1):
                    if date in holidays[country.code]:
                        sheet.write_blank(row, col, None, holiday)
                if date.weekday() >= 5:
                    sheet.write_blank(row, len(config.countries) + 1, None, weekend)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, default=PROJECT_ROOT / "config.yml")
    parser.add_argument("--year", type=int, help="override the year in the config")
    parser.add_argument("--output", type=Path, help="relative to the config file")
    args = parser.parse_args(argv)

    try:
        config = load_config(args.config)
        year = args.year if args.year is not None else config.year
        if not dt.MINYEAR <= year <= dt.MAXYEAR:
            parser.error(f"year must be between {dt.MINYEAR} and {dt.MAXYEAR}")
        config = Config(config.countries, config.persons, year, config.output)

        configure_proxy(PROJECT_ROOT / ".proxy.yaml")
        codes = [country.code for country in config.countries]
        with ThreadPoolExecutor(max_workers=4) as pool:
            results = pool.map(lambda code: fetch_holidays(year, code), codes)
            holidays = dict(zip(codes, results, strict=True))

        output = args.config.parent / (args.output or config.output)
        write_calendar(output, config, holidays)
    except (OSError, ValueError, RuntimeError, yaml.YAMLError) as error:
        parser.exit(1, f"error: {error}\n")

    print(f"Created {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
