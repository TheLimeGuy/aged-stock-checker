# Aged Stock Checker

Desktop tool for checking Fincon Accounting stock sold after sitting in the store for over 120 days, grouped by week (Monday as the first day of the week).

## Features

- **Portable single Windows `.exe`** with zero external dependencies—drop it into any folder with your Fincon exports and run.
- **Auto-detects `SALESAN.TXT` and `STOCK.TXT`** in the executable's current directory, with **Browse** and **Change Folder** options.
- **Weekly & Sales Rep grouping (Monday → Sunday → Sales Rep)** displaying Invoice Number, Item Code, Description, Sales Rep, Customer Info, Date Purchased, Date Sold, Days in Store, Quantity, Sold Price, Profit, and Commission.
- **Automatic credit-note netting** removes credited items from the list before computing rep totals and per-item commissions (R10 increments, capped by item profit).
- **Live search**, configurable day threshold (default `120`), and **Export to Excel (`.xlsx`) / CSV**.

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
