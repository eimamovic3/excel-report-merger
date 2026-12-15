# Excel Report Merger

Combine dozens of Excel files into one clean, formatted report in seconds.

**The problem:** a business gets the same spreadsheet every month from every shop, branch or employee. Someone copies and pastes them together by hand, fixes typos, removes duplicates and builds totals. It takes hours and errors creep in.

**The solution:** this script reads every `.xlsx` file in a folder and produces one report with:

- **All Data**: every row combined, with the source file noted
- **By Product**: quantity and revenue per product, best sellers first
- **By Source**: totals per shop/branch/file
- **By Month**: monthly totals

It also cleans the data automatically: trims extra spaces, unifies product names (`coffee`, ` Coffee ` → `Coffee`), fixes number and date types and removes duplicate rows. The output has styled headers, filters, frozen header row and proper number formats.

## Example

Input: 3 messy files (`sample_data/`), 189 rows with duplicates and inconsistent names.
Output: `report.xlsx`, 180 clean rows and 3 summary sheets.

```
Read   63 rows from shop_centar.xlsx
Read   63 rows from shop_ilidza.xlsx
Read   63 rows from shop_novo_sarajevo.xlsx

Done: 180 rows -> report.xlsx
Grand total: 5,071.60
```

## How to run

```bash
pip install -r requirements.txt
python make_sample_data.py              # optional: create demo files
python merge_reports.py sample_data report.xlsx
```

## Built with

Python, pandas, openpyxl

**Need something similar for your own files?** Different columns, extra calculations, charts or a one-click version are easy to add.
