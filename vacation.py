#! /bin/env python3
import datetime
import re
import urllib
import urllib.request
from pathlib import Path

import pandas
import yaml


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


def grab_holiday(year: int, code: str) -> list:
    """
    Get the list of public holidays from internet.

    Args:
        year: the year to look for.
        code: the region/conutry to check.
    Return:
        List of strings representing the date of public holidays.
    """
    url = f"https://www.qppstudio.net/publicholidays{year}/{code}.htm"
    pattern = r'<time datetime="\d\d\d\d-\d\d-\d\d">'
    text = urllib.request.urlopen(url).read().decode("utf8")
    matches = re.findall(pattern, text)
    return {it[21:-2] for it in matches}


def load_config() -> dict:
    """
    Get the configuration, like the year, countries/regions.

    Return:
        Configuration.
    """
    expected = {"countries": list, "persons": list, "year": int, "output": str}
    config = yaml.safe_load(open("config.yml"))
    assert all(it in config and type(config[it]) is expected[it] for it in expected)
    return config


def main():
    config = load_config()
    configure_proxy(Path(__file__).with_name(".proxy.yaml"))
    this_year = config["year"]
    countries = {country["code"]: country["display"] for country in config["countries"]}

    holidays = {country: grab_holiday(this_year, country) for country in countries}

    data = {}

    date = datetime.datetime(year=this_year, month=1, day=1)
    one_day = datetime.timedelta(days=1)

    while date.year == this_year:
        str_month = date.strftime("%Y-%m")
        str_day = date.strftime("%m-%d")

        if str_month not in data:
            data[str_month] = {}

        data[str_month][str_day] = [
            country for country in countries if str_day in holidays[country]
        ]

        if date.weekday() >= 5:
            data[str_month][str_day].append("weekend")

        date += one_day

    taken = "  "
    weekend = " "
    free = ""
    colorization = {
        taken: "background-color: lightblue",
        weekend: "background-color: lightgrey",
    }
    col_width = 20

    with pandas.ExcelWriter(config["output"], engine="xlsxwriter") as writer:
        for month, month_data in data.items():
            dates = sorted(month_data.keys())
            to_write = {"Date": dates}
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
            pandas.DataFrame(to_write).style.map(
                lambda x: colorization.get(x, "")
            ).to_excel(writer, sheet_name=month, index=False)
            writer.sheets[month].set_column(1, len(to_write) - 1, col_width)


if __name__ == "__main__":
    main()
