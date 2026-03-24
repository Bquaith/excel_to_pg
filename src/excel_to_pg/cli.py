from __future__ import annotations

import argparse

from .importer import ExcelToPostgresImporter, PostgresConfig


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Import Excel workbook sheets into PostgreSQL tables."
    )
    parser.add_argument("excel_file", help="Path to the source Excel workbook")
    parser.add_argument("--host", default="localhost", help="PostgreSQL host")
    parser.add_argument("--port", default=5432, type=int, help="PostgreSQL port")
    parser.add_argument("--user", required=True, help="PostgreSQL user")
    parser.add_argument("--password", required=True, help="PostgreSQL password")
    parser.add_argument("--database", required=True, help="PostgreSQL database name")
    parser.add_argument(
        "--sheet",
        action="append",
        dest="sheets",
        help="Sheet name to import. Repeat to import multiple sheets.",
    )
    parser.add_argument(
        "--quiet",
        action="store_true",
        help="Disable progress output.",
    )

    return parser.parse_args()


def main() -> None:
    args = parse_args()

    config = PostgresConfig(
        host=args.host,
        port=args.port,
        user=args.user,
        password=args.password,
        database=args.database,
    )

    importer = ExcelToPostgresImporter(config=config, verbose=not args.quiet)
    importer.import_workbook(file_path=args.excel_file, sheet_names=args.sheets)

    if not args.quiet:
        print("Done!")


if __name__ == "__main__":
    main()
