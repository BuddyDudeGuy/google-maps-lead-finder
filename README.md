# Lead Finder (Google Maps)

This tool finds Google Maps businesses with no website in a given neighborhood and exports the results to an XLSX file.

## Requirements

- Python 3.10+
- Google Maps API key with Places API (New) and Geocoding enabled

## Setup

1) Install dependencies:

```
pip install -r requirements.txt
```

2) Create a config file:

Copy `config/lead_finder.config.example.json` to `config/lead_finder.config.json` and add your API key.

## Run

Interactive run:

```
scripts\run_lead_finder.bat
```

Or run directly:

```
python src\lead_finder.py
```

## Output

Generated XLSX files are stored by date:

```
outputs/YYYY-MM-DD/<Neighborhood> 01.xlsx
```

If you run the same neighborhood multiple times on the same date, the number increments (01, 02, 03, ...).
