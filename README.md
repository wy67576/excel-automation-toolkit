# Excel Automation Toolkit 📊

[![Python](https://img.shields.io/badge/python-3.8+-blue.svg)](https://www.python.org/)
[![License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![Pandas](https://img.shields.io/badge/pandas-2.0+-orange.svg)](https://pandas.pydata.org/)

**Merge, clean, and convert Excel files from the command line.**  
A lightweight CLI tool for everyday data processing tasks — no GUI, no bloat.

---

## Features

- **Merge** — Combine multiple Excel files into one (with source tracking)
- **Clean** — Auto-dedup, fill nulls, trim whitespace, export clean data
- **Convert** — CSV ↔ Excel format conversion in both directions

## Installation

```bash
pip install pandas openpyxl
```

No package installation needed — just download the script and run:

```bash
wget https://raw.githubusercontent.com/yourname/excel-automation-toolkit/main/excel_buddy.py
chmod +x excel_buddy.py
```

## Usage

### Merge multiple Excel files

```bash
python3 excel_buddy.py --merge "data/*.xlsx" -o merged.xlsx
```

Output:
```
  ✓ data/sales_jan.xlsx: 1500 rows
  ✓ data/sales_feb.xlsx: 1800 rows
  ✓ data/sales_mar.xlsx: 2100 rows

✅ Merged 3 files → merged.xlsx (5400 rows total)
```

### Clean a messy Excel file

```bash
python3 excel_buddy.py --clean dirty_data.xlsx -o clean_data.xlsx
```

Output:
```
📊 Loaded: dirty_data.xlsx
   Rows: 2500, Columns: ['name', 'price', 'date', 'category']
   🗑️  Removed 23 duplicate rows
   ⚠️  Columns with null values:
       price: 5 nulls → filled with 0
       category: 12 nulls → filled with ''

✅ Cleaned: 2500 → 2477 rows → clean_data.xlsx
```

### Convert CSV to Excel

```bash
python3 excel_buddy.py --convert data.csv data.xlsx
```

### Convert Excel to CSV

```bash
python3 excel_buddy.py --convert data.xlsx data.csv
```

---

## Requirements

- Python 3.8+
- pandas
- openpyxl

## License

[MIT](LICENSE)

---

## 💼 Need Custom Development?

This tool covers basic use cases. If you need something more specific:

- **Custom data pipeline** for your business workflows
- **Automated report generation** from databases or APIs
- **Web scraping** + data processing integration
- **Any Python automation** you can imagine

👉 **[Submit your requirements here →](https://rehab-careful-lambda-enhancement.trycloudflare.com/order)**

*Get a quote within 30 minutes. Fast delivery, quality guaranteed.*
