import sys
from pathlib import Path

CURRENT_DIR = Path(__file__).resolve().parent
SRC_DIR = CURRENT_DIR / "src"
if SRC_DIR.exists():
    sys.path.insert(0, str(SRC_DIR))

from excel_to_pg import ExcelToPostgresImporter, PostgresConfig


def main() -> None:
    config = PostgresConfig(
        user="postgres",
        password="postgres",
        host="localhost",
        port=5432,
        database="test_data_set",
    )

    importer = ExcelToPostgresImporter(config=config)
    importer.import_workbook("Students Social Media Addiction.xlsx")


if __name__ == "__main__":
    main()
