from pathlib import Path

import pytest

import vacation


def test_load_config(tmp_path: Path) -> None:
    config_path = tmp_path / "config.yml"
    config_path.write_text(
        "countries:\n"
        "  - code: germany\n"
        "    display: Holiday Germany\n"
        "persons:\n"
        "  - Ada\n"
        "year: 2026\n"
        "output: calendar.xlsx\n",
        encoding="utf-8",
    )

    assert vacation.load_config(config_path)["year"] == 2026


def test_load_config_rejects_invalid_country(tmp_path: Path) -> None:
    config_path = tmp_path / "config.yml"
    config_path.write_text(
        "countries:\n"
        "  - code: germany\n"
        "persons: []\n"
        "year: 2026\n"
        "output: calendar.xlsx\n",
        encoding="utf-8",
    )

    with pytest.raises(ValueError, match="country"):
        vacation.load_config(config_path)


def test_build_calendar_marks_weekends() -> None:
    data = vacation.build_calendar(
        2026,
        {"germany": "Holiday Germany"},
        {"germany": {"01-01"}},
    )

    assert data["2026-01"]["01-01"] == ["germany"]
    assert data["2026-01"]["01-03"] == ["weekend"]


def test_grab_holiday_extracts_dates(monkeypatch: pytest.MonkeyPatch) -> None:
    class Response:
        def __enter__(self) -> Response:
            return self

        def __exit__(self, *args: object) -> None:
            return None

        def read(self) -> bytes:
            return (
                b'<time datetime="2026-01-01"></time>'
                b'<time datetime="2026-12-25"></time>'
            )

    monkeypatch.setattr(
        vacation.urllib.request,
        "urlopen",
        lambda *args, **kwargs: Response(),
    )

    assert vacation.grab_holiday(2026, "germany") == {"2026-01-01", "2026-12-25"}
