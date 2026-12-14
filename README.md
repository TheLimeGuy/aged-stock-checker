# Aged Stock Checker

Desktop tool for checking Fincon Accounting stock sold after sitting in the store for over 120 days, grouped by week (Monday as the first day of the week).

## Features

- **Portable single Windows `.exe`** with zero external dependencies—drop it into any folder with your Fincon exports and run.
- **Auto-detects `SALESAN.TXT` and `STOCK.TXT`** in the executable's current directory, with **Browse** and **Change Folder** options.
- **Weekly grouping (Monday → Sunday)** displaying Invoice Number, Item Code, Description, Sales Rep, Customer Info, Date Purchased, Date Sold, Days in Store, Quantity, and Sold Price.
- **Live search**, configurable day threshold (default `120`), optional credit note toggle, and **Export to Excel (`.xlsx`) / CSV**.

## Download Windows Executable

Download the latest `AgedStockChecker.exe` from **GitHub Actions** artifacts (or Releases) in this repository.

## Development & Local Testing

```bash
python -m venv .venv
source .venv/bin/activate  # or .venv\Scripts\activate on Windows
pip install -r requirements.txt pytest
pytest
python main.py
```

## Build Single Executable (Windows)

```bat
pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm --onefile --windowed --hidden-import=openpyxl --collect-submodules openpyxl --name AgedStockChecker main.py
```
