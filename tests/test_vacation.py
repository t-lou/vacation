import datetime as dt
import io
from pathlib import Path

import openpyxl
import pytest

import vacation

CONFIG = """
countries:
  - {code: germany, display: Holiday Germany}
persons: [Ada]
year: 2026
output: calendar.xlsx
"""


def fake_site(monkeypatch: pytest.MonkeyPatch, page: str) -> None:
    monkeypatch.setattr(
        vacation.urllib.request,
        "urlopen",
        lambda *args, **kwargs: io.BytesIO(page.encode()),
    )


def write(tmp_path: Path, text: str) -> Path:
    path = tmp_path / "config.yml"
    path.write_text(text, encoding="utf-8")
    return path


def test_load_config(tmp_path: Path) -> None:
    config = vacation.load_config(write(tmp_path, CONFIG))

    assert config.year == 2026
    assert config.countries == [vacation.Country("germany", "Holiday Germany")]


@pytest.mark.parametrize(
    "old, new",
    [
        (", display: Holiday Germany", ""),
        ("year: 2026", "year: true"),
        ("persons: [Ada]", "persons: ['']"),
        ("output: calendar.xlsx", ""),
    ],
)
def test_load_config_rejects(tmp_path: Path, old: str, new: str) -> None:
    with pytest.raises(ValueError):
        vacation.load_config(write(tmp_path, CONFIG.replace(old, new)))


def test_downloaded_holidays_end_up_in_the_sheet(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fake_site(monkeypatch, '<time datetime="2026-01-01"></time>')

    assert vacation.main(["--config", str(write(tmp_path, CONFIG))]) == 0

    book = openpyxl.load_workbook(tmp_path / "calendar.xlsx")
    assert len(book.sheetnames) == 12
    sheet = book["2026-01"]
    assert [cell.value for cell in sheet[1]] == ["Date", "Germany", "Weekend", "Ada"]
    assert sheet["B2"].fill.fgColor.rgb == "FFADD8E6"  # Jan 1: holiday
    assert sheet["C4"].fill.fgColor.rgb == "FFD3D3D3"  # Jan 3: Saturday
    assert sheet["B3"].fill.fill_type is None


def test_fetch_holidays_ignores_other_years(monkeypatch: pytest.MonkeyPatch) -> None:
    fake_site(
        monkeypatch,
        '<time datetime="2026-12-25"></time><time datetime="2027-01-01"></time>',
    )

    assert vacation.fetch_holidays(2026, "germany") == {dt.date(2026, 12, 25)}


def test_fetch_holidays_fails_on_unexpected_page(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    fake_site(monkeypatch, "<html></html>")

    with pytest.raises(RuntimeError, match="No 2026 holidays"):
        vacation.fetch_holidays(2026, "germany")
