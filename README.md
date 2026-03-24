# excel-to-pg

`excel-to-pg` is a small Python library for importing Excel sheets into PostgreSQL tables.

## Features

- Converts every worksheet into a PostgreSQL table
- Detects `NUMERIC` vs `VARCHAR` column types from sample values
- Handles duplicate or empty Excel headers with safe fallback names
- Supports both library usage and a CLI command

## Installation

```bash
pip install .
```

For development:

```bash
pip install -e .
```

## Library Usage

```python
from excel_to_pg import ExcelToPostgresImporter, PostgresConfig

config = PostgresConfig(
    user="postgres",
    password="postgres",
    host="localhost",
    port=5432,
    database="test_data_set",
)

importer = ExcelToPostgresImporter(config=config)
importer.import_workbook("Students Social Media Addiction.xlsx")
```

## CLI Usage

```bash
excel-to-pg "Students Social Media Addiction.xlsx" \
  --user postgres \
  --password postgres \
  --database test_data_set \
  --host localhost \
  --port 5432
```

Import selected sheets only:

```bash
excel-to-pg data.xlsx --user postgres --password postgres --database test_data_set --sheet Sheet1 --sheet Sheet2
```

## Build Distribution

```bash
python -m build
```

This will generate package artifacts in the `dist/` directory.
