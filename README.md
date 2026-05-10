# CSV → Excel Converter

Convert one CSV file into an `.xlsx` file with basic cleaning/normalization.

## Features

- Column name normalization (trim + collapse whitespace)
- Optional column renames (`--rename Old=New,...`)
- Optional date parsing for given columns (`--date-columns col1,col2`)
- Missing values handling via NA tokens (`--na-values ...`)
- Simple logging + friendly error messages

## Requirements

- Python 3.9+ recommended
- Dependencies:
  - `pandas`
  - `openpyxl` (used by pandas for `.xlsx` output)

Install:

```bash
pip install pandas openpyxl
```

## Usage

Convert a CSV:

```bash
python3 csv_to_excel_converter.py --input path/to/input.csv --output path/to/output.xlsx
```

If `--output` is not provided, output will be `INPUT_BASENAME.xlsx`.

### Parse dates

```bash
python3 csv_to_excel_converter.py \
  --input headlines.csv \
  --output headlines.xlsx \
  --date-columns published
```

### Rename columns

```bash
python3 csv_to_excel_converter.py \
  --input data.csv \
  --rename "Old Name=New Name,old2=old2_renamed"
```

### Custom missing-value tokens

Treat extra tokens as missing:

```bash
python3 csv_to_excel_converter.py \
  --input data.csv \
  --na-values "NA,N/A,missing"
```

### Logging to a file

```bash
python3 csv_to_excel_converter.py \
  --input data.csv \
  --log-file converter.log
```

## Exit codes

- `0` success
- `1` unexpected error
- `2` input file not found
- `3` invalid CSV/empty CSV
