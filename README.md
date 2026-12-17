# 📊 Python Excel Automation

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-Excel%20Automation-217346?style=for-the-badge)

Convert, merge, clean, and summarize Excel and CSV files from the command line.

## ✨ What It Can Do

| Command | What it does |
| --- | --- |
| `csv-to-excel` | 🔄 Convert a CSV file into an Excel workbook |
| `excel-to-csv` | 🔄 Convert an Excel sheet back into CSV |
| `merge` | 🔗 Merge many monthly/weekly workbooks into one (shared header handled automatically) |
| `clean` | 🧹 Remove duplicate and empty rows from every sheet |
| `summary` | 📋 Print sheet names, row/column counts, and column headers |

## 🚀 Usage

```bash
git clone https://github.com/shareyaislam02-bot/python-excel-automation.git
cd python-excel-automation
pip install openpyxl

python excel_automation.py csv-to-excel data.csv data.xlsx
python excel_automation.py excel-to-csv data.xlsx data.csv
python excel_automation.py merge merged.xlsx jan.xlsx feb.xlsx mar.xlsx
python excel_automation.py clean messy.xlsx clean.xlsx
python excel_automation.py summary data.xlsx
```

## 👩‍💻 Author

**Shareya Islam — DEVELOPER** • Freelancer

- 🐙 GitHub ID: [shareyaislam02-bot](https://github.com/shareyaislam02-bot)
- 📧 Email: [shareyaislam02@gmail.com](mailto:shareyaislam02@gmail.com)
- 🌐 Portfolio: https://shareyaislam02-bot.github.io/

Need custom Excel automation or reports? Send me a message! 🚀

## 📄 License

MIT
