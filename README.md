# Excel Folder Processor (Python)

A practical Python project to process multiple Excel files from a folder — commonly requested in freelance tasks.

## What it does

- Reads all `.xlsx` files from the `data/` folder
- Merges them into a single dataset
- Cleans data:
  - removes empty rows
  - removes duplicates
  - trims text columns
  - converts dates and numeric values (supports comma decimals)
- Generates outputs in `output/`:
  - `combined_data.xlsx`
  - `summary_by_customer.xlsx`
  - `summary_by_month.xlsx`

## Requirements

Install dependencies:

```bash
pip install -r requirements.txt