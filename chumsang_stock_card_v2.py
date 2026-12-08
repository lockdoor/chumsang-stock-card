from __future__ import annotations

import argparse
import os
from dataclasses import dataclass, field
from datetime import datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from time import perf_counter
from typing import Callable, Mapping, Sequence

import pytds
from openpyxl import load_workbook


DEFAULT_TEMPLATE = Path(__file__).with_name("stock_card_template.xlsx")
DEFAULT_OUTPUT_DIR = Path(__file__).with_name("output")
PRODUCT_LOOKUP_BATCH_SIZE = 500
MOVEMENT_QUERY_BATCH_SIZE = 100
DEFAULT_QUERY_TIMEOUT_SECONDS = 60
ZERO = Decimal("0")


@dataclass(frozen=True)
class DatabaseConfig:
    server: str
    database: str
    user: str
    password: str = field(repr=False)
    port: int = 1433
    query_timeout_seconds: int = DEFAULT_QUERY_TIMEOUT_SECONDS

    @classmethod
    def from_environment(cls, environment: Mapping[str, str] = os.environ) -> DatabaseConfig:
        required = {
            "server": "CHUMSANG_DB_SERVER",
            "database": "CHUMSANG_DB_NAME",
            "user": "CHUMSANG_DB_USER",
            "password": "CHUMSANG_DB_PASSWORD",
        }
        missing = [env_name for env_name in required.values() if not environment.get(env_name)]
        if missing:
            raise ValueError(f"Missing database environment variables: {', '.join(missing)}")

        try:
            port = int(environment.get("CHUMSANG_DB_PORT", "1433"))
        except ValueError as error:
            raise ValueError("CHUMSANG_DB_PORT must be an integer") from error
        try:
            query_timeout = int(
                environment.get(
                    "CHUMSANG_DB_QUERY_TIMEOUT",
                    str(DEFAULT_QUERY_TIMEOUT_SECONDS),
                )
            )
        except ValueError as error:
            raise ValueError("CHUMSANG_DB_QUERY_TIMEOUT must be an integer") from error
        if query_timeout <= 0:
            raise ValueError("CHUMSANG_DB_QUERY_TIMEOUT must be greater than zero")

        return cls(
            server=environment[required["server"]],
            database=environment[required["database"]],
            user=environment[required["user"]],
            password=environment[required["password"]],
            port=port,
            query_timeout_seconds=query_timeout,
        )

    def connection_kwargs(self) -> dict[str, object]:
        return {
            "server": self.server,
            "database": self.database,
            "user": self.user,
            "password": self.password,
            "port": self.port,
            "tds_version": pytds.tds_base.TDS71,
            "readonly": True,
            "timeout": self.query_timeout_seconds,
            "login_timeout": min(self.query_timeout_seconds, 15),
        }


@dataclass(frozen=True)
class DateBounds:
    start_inclusive: datetime | None
    end_inclusive: datetime | None = None
    end_exclusive: datetime | None = None


@dataclass(frozen=True)
class StockTotals:
    received_before: Decimal = ZERO
    issued_before: Decimal = ZERO
    received_in_range: Decimal = ZERO
    issued_in_range: Decimal = ZERO


@dataclass(frozen=True)
class StockSummary:
    opening_balance: Decimal
    received: Decimal
    issued: Decimal
    closing_balance: Decimal


@dataclass(frozen=True)
class StockData:
    existing_skus: frozenset[str]
    totals_by_sku: Mapping[str, StockTotals]


ConnectionFactory = Callable[..., object]
TemplateSkus = dict[str, list[tuple[int, str]]]


def parse_iso_datetime(value: str) -> datetime:
    try:
        parsed = datetime.fromisoformat(value)
    except ValueError as error:
        raise argparse.ArgumentTypeError(
            "Expected an ISO 8601 date/datetime, e.g. 2026-12-08 or 2026-12-08T15:30:00"
        ) from error
    if parsed.utcoffset() is not None:
        raise argparse.ArgumentTypeError(
            "Timezone-aware values are unsupported; provide a local ISO date/datetime without an offset"
        )
    return parsed


def resolve_date_bounds(
    from_date: datetime | None,
    to_date: datetime | None,
    *,
    now: datetime | None = None,
) -> DateBounds:
    if from_date is not None and from_date.utcoffset() is not None:
        raise ValueError("from_date must be a timezone-naive datetime")
    if to_date is not None and to_date.utcoffset() is not None:
        raise ValueError("to_date must be a timezone-naive datetime")

    current_time = now or datetime.now()
    if current_time.utcoffset() is not None:
        raise ValueError("now must be a timezone-naive datetime")

    if from_date is not None and to_date is None and from_date > current_time:
        raise ValueError("from_date cannot be in the future when to_date is omitted")
    if from_date is not None and to_date is not None and from_date.date() > to_date.date():
        raise ValueError("from_date must be on or before to_date")

    start = from_date
    end_inclusive: datetime | None = None
    end_exclusive: datetime | None = None

    if to_date is not None:
        if to_date.time() == time.min:
            end_exclusive = datetime.combine(to_date.date() + timedelta(days=1), time.min)
        else:
            end_inclusive = to_date
    elif from_date is not None:
        end_inclusive = current_time

    return DateBounds(
        start_inclusive=start,
        end_inclusive=end_inclusive,
        end_exclusive=end_exclusive,
    )


def read_template_skus(template_path: Path) -> TemplateSkus:
    if not template_path.is_file():
        raise FileNotFoundError(f"Template not found: {template_path}")

    workbook = load_workbook(template_path, read_only=True, data_only=True)
    sheets: TemplateSkus = {}
    try:
        if not workbook.worksheets:
            raise ValueError("The template must contain at least one worksheet")

        for sheet in workbook.worksheets:
            if sheet.max_column < 2:
                raise ValueError(f"Worksheet {sheet.title!r} must contain SKU values in column B")
            for cell_reference in ("A1", "B4", "D5", "F5", "H5", "C6"):
                if sheet[cell_reference].value is None:
                    raise ValueError(
                        f"Worksheet {sheet.title!r} is missing required template header "
                        f"{cell_reference}"
                    )

            skus: list[tuple[int, str]] = []
            for row_number in range(7, sheet.max_row + 1):
                value = sheet.cell(row_number, 2).value
                if value is None or (isinstance(value, str) and not value.strip()):
                    continue
                if not isinstance(value, str):
                    raise ValueError(
                        f"SKU in {sheet.title}!B{row_number} must be text, got {type(value).__name__}"
                    )
                skus.append((row_number, value.strip()))

            if not skus:
                raise ValueError(f"Worksheet {sheet.title!r} has no SKUs starting at B7")
            sheets[sheet.title] = skus
    finally:
        workbook.close()
    return sheets


def build_stock_query(
    sku_batch: Sequence[str],
    bounds: DateBounds,
) -> tuple[str, tuple[object, ...]]:
    if not sku_batch:
        raise ValueError("Cannot build a stock query without SKU values")

    code_expression = "stock.ProductCode"
    parameters: list[object] = []

    if bounds.start_inclusive is None:
        before_received = "0 AS ReceivedBefore"
        before_issued = "0 AS IssuedBefore"
    else:
        before_received = (
            "SUM(CASE WHEN stock.DocDate < %s "
            "THEN ISNULL(stock.QtyIn, 0) ELSE 0 END) AS ReceivedBefore"
        )
        before_issued = (
            "SUM(CASE WHEN stock.DocDate < %s "
            "THEN ISNULL(stock.QtyOut, 0) ELSE 0 END) AS IssuedBefore"
        )
        parameters.extend((bounds.start_inclusive, bounds.start_inclusive))

    range_conditions: list[str] = []
    range_parameters: list[object] = []
    if bounds.start_inclusive is not None:
        range_conditions.append("stock.DocDate >= %s")
        range_parameters.append(bounds.start_inclusive)
    if bounds.end_exclusive is not None:
        range_conditions.append("stock.DocDate < %s")
        range_parameters.append(bounds.end_exclusive)
    elif bounds.end_inclusive is not None:
        range_conditions.append("stock.DocDate <= %s")
        range_parameters.append(bounds.end_inclusive)
    range_condition = " AND ".join(range_conditions) or "1 = 1"

    received_in_range = (
        f"SUM(CASE WHEN {range_condition} "
        "THEN ISNULL(stock.QtyIn, 0) ELSE 0 END) AS ReceivedInRange"
    )
    issued_in_range = (
        f"SUM(CASE WHEN {range_condition} "
        "THEN ISNULL(stock.QtyOut, 0) ELSE 0 END) AS IssuedInRange"
    )
    parameters.extend(range_parameters)
    parameters.extend(range_parameters)

    sku_placeholders = ", ".join(
        ["CONVERT(VARCHAR(30), %s)"] * len(sku_batch)
    )
    where_conditions = [f"stock.ProductCode IN ({sku_placeholders})"]
    parameters.extend(sku_batch)
    if bounds.end_exclusive is not None:
        where_conditions.append("stock.DocDate < %s")
        parameters.append(bounds.end_exclusive)
    elif bounds.end_inclusive is not None:
        where_conditions.append("stock.DocDate <= %s")
        parameters.append(bounds.end_inclusive)

    query = (
        f"SELECT {code_expression} AS ProductCode, "
        f"{before_received}, {before_issued}, "
        f"{received_in_range}, {issued_in_range} "
        "FROM ttStockCard AS stock "
        f"WHERE {' AND '.join(where_conditions)} "
        f"GROUP BY {code_expression} "
        f"ORDER BY {code_expression}"
    )
    return query, tuple(parameters)


def build_existing_sku_query(sku_batch: Sequence[str]) -> tuple[str, tuple[str, ...]]:
    if not sku_batch:
        raise ValueError("Cannot build an existence query without SKU values")

    sku_placeholders = ", ".join(
        ["CONVERT(VARCHAR(30), %s)"] * len(sku_batch)
    )
    query = (
        "SELECT product.ProductCode "
        "FROM tmProduct AS product "
        f"WHERE product.ProductCode IN ({sku_placeholders})"
    )
    parameters = tuple(sku_batch)
    return query, parameters


def _decimal(value: object) -> Decimal:
    if value is None:
        return ZERO
    try:
        return Decimal(str(value))
    except (InvalidOperation, ValueError) as error:
        raise ValueError(f"Database returned a non-numeric stock quantity: {value!r}") from error


def calculate_summary(totals: StockTotals) -> StockSummary:
    opening_balance = totals.received_before - totals.issued_before
    closing_balance = opening_balance + totals.received_in_range - totals.issued_in_range
    return StockSummary(
        opening_balance=opening_balance,
        received=totals.received_in_range,
        issued=totals.issued_in_range,
        closing_balance=closing_balance,
    )


def fetch_stock_data(
    skus: Sequence[str],
    bounds: DateBounds,
    database: DatabaseConfig,
    *,
    connection_factory: ConnectionFactory = pytds.connect,
    progress: Callable[[str], None] | None = None,
) -> StockData:
    unique_skus = list(dict.fromkeys(sku.strip() for sku in skus if sku.strip()))
    if not unique_skus:
        raise ValueError("No SKU values were provided for the database query")

    existing_skus: set[str] = set()
    totals_by_sku: dict[str, StockTotals] = {}
    lookup_batches = (
        len(unique_skus) + PRODUCT_LOOKUP_BATCH_SIZE - 1
    ) // PRODUCT_LOOKUP_BATCH_SIZE
    if progress is not None:
        progress(f"Checking {len(unique_skus)} SKUs in tmProduct...")
    with connection_factory(**database.connection_kwargs()) as connection:
        with connection.cursor() as cursor:
            for batch_number, start in enumerate(
                range(0, len(unique_skus), PRODUCT_LOOKUP_BATCH_SIZE),
                start=1,
            ):
                sku_batch = unique_skus[start : start + PRODUCT_LOOKUP_BATCH_SIZE]
                query_started = perf_counter()
                query, parameters = build_existing_sku_query(sku_batch)
                cursor.execute(query, parameters)
                for (product_code,) in cursor.fetchall():
                    if product_code is not None:
                        existing_skus.add(str(product_code).strip().casefold())
                if progress is not None:
                    elapsed = perf_counter() - query_started
                    progress(
                        f"tmProduct batch {batch_number}/{lookup_batches} complete "
                        f"({len(existing_skus)} matched; {elapsed:.1f}s)"
                    )

            existing_sku_values = [
                sku for sku in unique_skus if sku.casefold() in existing_skus
            ]
            movement_batches = (
                len(existing_sku_values) + MOVEMENT_QUERY_BATCH_SIZE - 1
            ) // MOVEMENT_QUERY_BATCH_SIZE
            if progress is not None:
                progress(
                    f"Querying movements for {len(existing_sku_values)} existing SKUs "
                    f"in {movement_batches} batches..."
                )
            for start in range(0, len(existing_sku_values), MOVEMENT_QUERY_BATCH_SIZE):
                sku_batch = existing_sku_values[
                    start : start + MOVEMENT_QUERY_BATCH_SIZE
                ]
                query_started = perf_counter()
                query, parameters = build_stock_query(sku_batch, bounds)
                cursor.execute(query, parameters)
                rows = cursor.fetchall()
                for product_code, before_in, before_out, range_in, range_out in rows:
                    if product_code is None:
                        continue
                    totals_by_sku[str(product_code).strip().casefold()] = StockTotals(
                        received_before=_decimal(before_in),
                        issued_before=_decimal(before_out),
                        received_in_range=_decimal(range_in),
                        issued_in_range=_decimal(range_out),
                    )
                if progress is not None:
                    elapsed = perf_counter() - query_started
                    movement_batch_number = start // MOVEMENT_QUERY_BATCH_SIZE + 1
                    progress(
                        f"Movement batch {movement_batch_number}/{movement_batches} "
                        f"complete ({len(rows)} SKUs; {elapsed:.1f}s)"
                    )
    return StockData(frozenset(existing_skus), totals_by_sku)


def _excel_number(value: Decimal) -> int | float:
    if value == value.to_integral_value():
        return int(value)
    return float(value)


def _default_output_path(
    output_dir: Path,
    bounds: DateBounds,
) -> Path:
    if bounds.start_inclusive is None and bounds.end_exclusive is None and bounds.end_inclusive is None:
        period = "all"
    else:
        start = bounds.start_inclusive.strftime("%Y%m%d") if bounds.start_inclusive else "all"
        if bounds.end_exclusive is not None:
            end = (bounds.end_exclusive - timedelta(days=1)).strftime("%Y%m%d")
        elif bounds.end_inclusive is not None:
            end = bounds.end_inclusive.strftime("%Y%m%d")
        else:
            end = "open"
        period = f"{start}_to_{end}"

    base = output_dir / f"stock_card_{period}.xlsx"
    candidate = base
    suffix = 2
    while candidate.exists():
        candidate = base.with_name(f"{base.stem}_{suffix}{base.suffix}")
        suffix += 1
    return candidate


def write_report(
    template_path: Path,
    output_path: Path,
    template_skus: TemplateSkus,
    stock_data: StockData,
    bounds: DateBounds,
) -> Path:
    _validate_output_path(template_path, output_path)

    workbook = load_workbook(template_path)
    try:
        for sheet_name, sku_rows in template_skus.items():
            if sheet_name not in workbook.sheetnames:
                raise ValueError(f"Worksheet {sheet_name!r} is missing from the workbook")
            sheet = workbook[sheet_name]
            sheet["B2"] = _format_period(bounds)
            sheet["H6"] = None

            sku_by_row = dict(sku_rows)
            for row_number in range(7, sheet.max_row + 1):
                sku = sku_by_row.get(row_number)
                sheet.cell(row_number, 1).value = None
                for column in range(3, 11):
                    sheet.cell(row_number, column).value = None
                if sku is None:
                    sheet.cell(row_number, 2).value = None
                    continue

                sheet.cell(row_number, 2).value = sku
                if sku.casefold() not in stock_data.existing_skus:
                    sheet.cell(row_number, 10).value = "missing"
                    continue

                summary = calculate_summary(
                    stock_data.totals_by_sku.get(sku.casefold(), StockTotals())
                )
                sheet.cell(row_number, 3).value = _excel_number(summary.opening_balance)
                sheet.cell(row_number, 4).value = _excel_number(summary.received)
                sheet.cell(row_number, 6).value = _excel_number(summary.issued)
                sheet.cell(row_number, 8).value = _excel_number(summary.closing_balance)

        workbook.save(output_path)
    finally:
        workbook.close()
    return output_path


def _validate_output_path(template_path: Path, output_path: Path) -> None:
    if template_path.resolve() == output_path.resolve():
        raise ValueError("Output path must not overwrite the source template")
    if output_path.exists():
        raise FileExistsError(f"Output file already exists: {output_path}")
    if not output_path.parent.is_dir():
        raise FileNotFoundError(f"Output directory does not exist: {output_path.parent}")


def _format_period(bounds: DateBounds) -> str:
    if bounds.start_inclusive is None and bounds.end_exclusive is None and bounds.end_inclusive is None:
        return "ทั้งหมด"
    start = bounds.start_inclusive.date().isoformat() if bounds.start_inclusive else "เริ่มต้น"
    if bounds.end_exclusive is not None:
        end = (bounds.end_exclusive - timedelta(days=1)).date().isoformat()
    elif bounds.end_inclusive is not None:
        end = bounds.end_inclusive.date().isoformat()
    else:
        end = "ปัจจุบัน"
    return f"{start} ถึง {end}"


def generate_report(
    from_date: datetime | None,
    to_date: datetime | None,
    database: DatabaseConfig,
    *,
    template_path: Path = DEFAULT_TEMPLATE,
    output_path: Path | None = None,
    output_dir: Path | None = None,
    connection_factory: ConnectionFactory = pytds.connect,
    now: datetime | None = None,
    progress: Callable[[str], None] | None = None,
) -> Path:
    bounds = resolve_date_bounds(from_date, to_date, now=now)
    template_skus = read_template_skus(template_path)
    if output_path is None:
        destination_dir = output_dir or DEFAULT_OUTPUT_DIR
        destination_dir.mkdir(parents=True, exist_ok=True)
        destination = _default_output_path(destination_dir, bounds)
    else:
        destination = output_path
    _validate_output_path(template_path, destination)
    all_skus = [
        sku
        for sku_rows in template_skus.values()
        for _, sku in sku_rows
    ]
    stock_data = fetch_stock_data(
        all_skus,
        bounds,
        database,
        connection_factory=connection_factory,
        progress=progress,
    )
    return write_report(
        template_path,
        destination,
        template_skus,
        stock_data,
        bounds,
    )


def _configured_output_dir(value: str | None) -> Path:
    if value is None or not value.strip():
        return DEFAULT_OUTPUT_DIR
    directory = Path(value).expanduser()
    if not directory.is_absolute():
        directory = Path(__file__).parent / directory
    return directory.resolve()


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Query read-only SQL Server stock movements and fill the stock-card template."
    )
    parser.add_argument("--from-date", type=parse_iso_datetime, help="ISO date/datetime, inclusive")
    parser.add_argument("--to-date", type=parse_iso_datetime, help="ISO date/datetime, inclusive")
    parser.add_argument(
        "--current-date",
        action="store_true",
        help="Query from local midnight today through the current time",
    )
    parser.add_argument(
        "--template",
        type=Path,
        default=DEFAULT_TEMPLATE,
        help=f"Excel template path (default: {DEFAULT_TEMPLATE})",
    )
    parser.add_argument("--output", type=Path, help="New report file path; existing files are not overwritten")
    args = parser.parse_args(argv)

    if args.current_date and (args.from_date is not None or args.to_date is not None):
        parser.error("--current-date cannot be combined with --from-date or --to-date")

    from dotenv import load_dotenv

    load_dotenv(Path(__file__).with_name(".env"), override=False)
    try:
        database = DatabaseConfig.from_environment()
        current_time = datetime.now() if args.current_date else None
        from_date = args.from_date
        to_date = args.to_date
        if current_time is not None:
            from_date = datetime.combine(current_time.date(), time.min)
            to_date = current_time
        report_path = generate_report(
            from_date,
            to_date,
            database,
            template_path=args.template,
            output_path=args.output,
            output_dir=_configured_output_dir(os.environ.get("OUTPUT_DIR")),
            now=current_time,
            progress=print,
        )
    except (FileExistsError, FileNotFoundError, ValueError) as error:
        parser.error(str(error))
    print(f"Report written to {report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
