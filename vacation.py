#!/usr/bin/env python3
import argparse
import datetime as dt
import re
import urllib.request
from collections.abc import Sequence
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

PROJECT_ROOT = Path(__file__).resolve().parent
HOLIDAY_URL = "https://www.qppstudio.net/publicholidays{year}/{code}.htm"
HOLIDAY_PATTERN = re.compile(r'<time datetime="(\d{4}-\d{2}-\d{2})">')


def configure_proxy(path: Path) -> None:
    if not path.exists():
        return

    with path.open(encoding="utf-8") as proxy_file:
        proxies = yaml.safe_load(proxy_file)
    if (
        not isinstance(proxies, dict)
        or not proxies
        or not all(
            isinstance(scheme, str) and scheme and isinstance(url, str) and url
            for scheme, url in proxies.items()
        )
    ):
        raise ValueError(f"{path} must contain proxy schemes mapped to URLs")

    urllib.request.install_opener(
        urllib.request.build_opener(urllib.request.ProxyHandler(proxies))
    )


def grab_holiday(year: int, code: str) -> set[str]:
    """
    Get the list of public holidays from internet.

    Args:
        year: the year to look for.
        code: the region/country to check.
    Return:
        Set of strings representing the dates of public holidays.
    """
    url = HOLIDAY_URL.format(year=year, code=code)
    with urllib.request.urlopen(url, timeout=30) as response:
        text = response.read().decode("utf-8")
    return set(HOLIDAY_PATTERN.findall(text))


def load_config(path: str | Path | None = None) -> dict[str, Any]:
    """
    Get the configuration, like the year, countries/regions.

    Return:
        Configuration.
    """
    config_path = Path(path) if path is not None else PROJECT_ROOT / "config.yml"
    if not config_path.is_absolute():
        config_path = PROJECT_ROOT / config_path

    with config_path.open(encoding="utf-8") as config_file:
        config = yaml.safe_load(config_file)

    if not isinstance(config, dict):
        raise ValueError(f"{config_path} must contain a YAML mapping")

    expected = {"countries": list, "persons": list, "year": int, "output": str}
    missing_or_invalid = [
        key
        for key, expected_type in expected.items()
        if key not in config
        or not isinstance(config[key], expected_type)
        or (expected_type is int and isinstance(config[key], bool))
    ]
    if missing_or_invalid:
        names = ", ".join(missing_or_invalid)
        raise ValueError(f"Invalid or missing config values: {names}")

    if not config["countries"]:
        raise ValueError("config.yml countries must not be empty")
    for country in config["countries"]:
        if (
            not isinstance(country, dict)
            or not isinstance(country.get("code"), str)
            or not country["code"]
            or not isinstance(country.get("display"), str)
            or not country["display"]
        ):
            raise ValueError("Each country must contain a non-empty code and display")
    if not all(isinstance(person, str) and person for person in config["persons"]):
        raise ValueError("persons must contain non-empty names")

    return config


def build_calendar(
    year: int,
    countries: dict[str, str],
    holidays: dict[str, set[str]],
) -> dict[str, dict[str, list[str]]]:
    data: dict[str, dict[str, list[str]]] = {}
    date = dt.date(year=year, month=1, day=1)
    one_day = dt.timedelta(days=1)

    while date.year == year:
        str_month = date.strftime("%Y-%m")
        str_day = date.strftime("%m-%d")
        data.setdefault(str_month, {})[str_day] = [
            country for country in countries if str_day in holidays[country]
        ]

        if date.weekday() >= 5:
            data[str_month][str_day].append("weekend")

        date += one_day

    return data


def write_calendar(
    output: str | Path,
    config: dict[str, Any],
    data: dict[str, dict[str, list[str]]],
    countries: dict[str, str],
) -> None:
    taken = "  "
    weekend = " "
    free = ""
    colorization = {
        taken: "background-color: lightblue",
        weekend: "background-color: lightgrey",
    }
    col_width = 20
    output_path = Path(output)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        for month, month_data in data.items():
            dates = sorted(month_data)
            to_write: dict[str, list[str]] = {"Date": dates}
            to_write.update(
                {
                    country_display.replace("Holiday ", ""): [
                        taken if country_code in month_data[date] else free
                        for date in dates
                    ]
                    for country_code, country_display in countries.items()
                }
            )
            to_write["Weekend"] = [
                weekend if "weekend" in month_data[date] else free for date in dates
            ]
            to_write.update(
                {person: [free] * len(month_data) for person in config["persons"]}
            )
            pd.DataFrame(to_write).style.map(
                lambda value: colorization.get(value, "")
            ).to_excel(writer, sheet_name=month, index=False)
            writer.sheets[month].set_column(1, len(to_write) - 1, col_width)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Create an international vacation calendar"
    )
    parser.add_argument("--config", type=Path, default=PROJECT_ROOT / "config.yml")
    parser.add_argument("--year", type=int)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args(argv)

    config = load_config(args.config)
    configure_proxy(PROJECT_ROOT / ".proxy.yaml")
    this_year = args.year if args.year is not None else config["year"]
    if this_year < 1:
        parser.error("--year must be a positive integer")

    countries = {country["code"]: country["display"] for country in config["countries"]}

    holidays = {country: grab_holiday(this_year, country) for country in countries}
    data = build_calendar(this_year, countries, holidays)
    output = args.output if args.output is not None else Path(config["output"])
    if not output.is_absolute():
        output = args.config.parent / output
    write_calendar(output, config, data, countries)
    print(f"Created {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
