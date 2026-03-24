from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Iterable, Sequence

import psycopg2
from openpyxl import load_workbook
from psycopg2 import sql
from psycopg2.extensions import connection as PgConnection


@dataclass(frozen=True)
class PostgresConfig:
    """Connection settings for a PostgreSQL database."""

    user: str
    password: str
    host: str = "localhost"
    port: int = 5432
    database: str = "postgres"


class ExcelToPostgresImporter:
    """Imports sheets from an Excel workbook into PostgreSQL tables."""

    def __init__(self, config: PostgresConfig, autocommit: bool = True, verbose: bool = True) -> None:
        self.config = config
        self.autocommit = autocommit
        self.verbose = verbose

    @staticmethod
    def detect_sql_type(value: Any) -> str:
        """Detects a SQL column type from an example cell value."""
        if value is None:
            return "VARCHAR"

        if isinstance(value, (int, float)):
            return "NUMERIC"

        if isinstance(value, str):
            clean_value = value.strip().replace(",", ".")
            try:
                float(clean_value)
                return "NUMERIC"
            except ValueError:
                return "VARCHAR"

        return "VARCHAR"

    def import_workbook(self, file_path: str | Path, sheet_names: Sequence[str] | None = None) -> None:
        """Imports selected sheets from a workbook into PostgreSQL."""
        workbook_path = Path(file_path)
        workbook = load_workbook(filename=workbook_path, data_only=True)

        try:
            with self._connect() as connection:
                with connection.cursor() as cursor:
                    target_sheets = list(sheet_names) if sheet_names else list(workbook.sheetnames)

                    for sheet_name in target_sheets:
                        if sheet_name not in workbook.sheetnames:
                            raise ValueError(f'Sheet "{sheet_name}" does not exist in {workbook_path}.')

                        sheet = workbook[sheet_name]
                        self._log(f"Processing sheet: {sheet_name}")
                        self._import_sheet(cursor=cursor, table_name=sheet_name, sheet=sheet)
        finally:
            workbook.close()

    def _connect(self) -> PgConnection:
        connection = psycopg2.connect(**asdict(self.config))
        connection.autocommit = self.autocommit
        return connection

    def _import_sheet(self, cursor: Any, table_name: str, sheet: Any) -> None:
        self._drop_and_create_table(cursor=cursor, table_name=table_name)

        header_row = list(sheet[1])
        if not header_row:
            self._log(f"Skipping empty sheet: {table_name}")
            return

        data_row = list(sheet[2]) if sheet.max_row > 1 else header_row

        column_names = self._build_unique_column_names(header_row)
        column_types: list[str] = []

        for index, column_name in enumerate(column_names):
            sample_value = data_row[index].value if index < len(data_row) else None
            sql_type = self.detect_sql_type(sample_value)
            column_types.append(sql_type)
            self._log(f"  - Column: {column_name} ({sql_type})")

            cursor.execute(
                sql.SQL("ALTER TABLE {} ADD COLUMN {} {} NULL;").format(
                    sql.Identifier(table_name),
                    sql.Identifier(column_name),
                    sql.SQL(sql_type),
                )
            )

        self._insert_rows(
            cursor=cursor,
            table_name=table_name,
            column_names=column_names,
            column_types=column_types,
            sheet=sheet,
        )

    def _drop_and_create_table(self, cursor: Any, table_name: str) -> None:
        cursor.execute(sql.SQL("DROP TABLE IF EXISTS {};").format(sql.Identifier(table_name)))
        cursor.execute(
            sql.SQL("CREATE TABLE {} (id SERIAL PRIMARY KEY);").format(
                sql.Identifier(table_name)
            )
        )

    def _build_unique_column_names(self, header_row: Iterable[Any]) -> list[str]:
        column_names: list[str] = []
        seen: dict[str, int] = {}

        for index, cell in enumerate(header_row, start=1):
            raw_name = "" if cell.value is None else str(cell.value).strip()
            base_name = raw_name if raw_name and raw_name.lower() != "none" else f"column_{index}"

            if base_name not in seen:
                seen[base_name] = 1
                column_names.append(base_name)
                continue

            seen[base_name] += 1
            column_names.append(f"{base_name}_{seen[base_name]}")

        return column_names

    def _insert_rows(
        self,
        cursor: Any,
        table_name: str,
        column_names: Sequence[str],
        column_types: Sequence[str],
        sheet: Any,
    ) -> None:
        insert_query = sql.SQL("INSERT INTO {} ({}) VALUES ({});").format(
            sql.Identifier(table_name),
            sql.SQL(", ").join(sql.Identifier(name) for name in column_names),
            sql.SQL(", ").join(sql.Placeholder() for _ in column_names),
        )

        for row_index in range(2, sheet.max_row + 1):
            row_cells = list(sheet[row_index])
            values = [
                self._prepare_value(cell.value, column_types[idx])
                for idx, cell in enumerate(row_cells[: len(column_names)])
            ]

            if len(values) < len(column_names):
                values.extend([None] * (len(column_names) - len(values)))

            if all(value is None for value in values):
                continue

            try:
                cursor.execute(insert_query, values)
            except Exception as error:
                self._log(f"Insert error at row {row_index}: {error}")

    @staticmethod
    def _prepare_value(value: Any, sql_type: str) -> Any:
        if value is None:
            return None

        if sql_type == "NUMERIC":
            if isinstance(value, (int, float)):
                return value

            if isinstance(value, str):
                clean_value = value.strip().replace(",", ".")
                try:
                    return float(clean_value)
                except ValueError:
                    return value

        return value

    def _log(self, message: str) -> None:
        if self.verbose:
            print(message)
