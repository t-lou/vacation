# Vacation calendar for international teams

Colleagues in different countries have different national and regional
holidays, so it's easy to plan a demo or meeting on someone's day off. This
tool creates an Excel file with one sheet per month that shows which region is
on holiday when. Each person also gets a column to fill in their own leave.

## Setup

Needs Python 3.11 or newer.

```bash
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
python -m pip install -e .
cp config.example.yml config.yml   # skip if you already have a config.yml
```

## Use

Put your countries, regions and names into `config.yml`, then run:

```bash
vacation-calendar                  # or: python vacation.py
vacation-calendar --year 2027 --output Vacation.xlsx
```

A relative `--output` is placed next to the config file.

Running it again overwrites the output file, **including any leave people have
typed in**. Use a new file name if you want to keep the old one.

Holidays are scraped from
[qppstudio](https://www.qppstudio.net/worldwide-public-holidays/country-portal.htm).
Look up your country or region there to find the code to use.

## Proxy

The usual proxy environment variables work. To set a proxy just for this tool,
copy `.proxy.yaml.example` to `.proxy.yaml` next to `vacation.py` and set the
`https` URL. Git ignores that file.

## Development

```bash
python -m pip install -e ".[dev]"
pytest
ruff check . && ruff format --check .
```
