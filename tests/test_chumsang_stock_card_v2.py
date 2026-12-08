from datetime import datetime
from decimal import Decimal
from pathlib import Path
from argparse import ArgumentTypeError

import pytest
from openpyxl import Workbook, load_workbook

import chumsang_stock_card_v2
from chumsang_stock_card_v2 import (
    DatabaseConfig,
    build_existing_sku_query,
    StockTotals,
    build_stock_query,
    calculate_summary,
    generate_report,
    parse_iso_datetime,
    read_template_skus,
    resolve_date_bounds,
)


def test_parse_iso_datetime_and_reject_timezone_offset() -> None:
    assert parse_iso_datetime("2026-12-08T13:30:00") == datetime(2026, 12, 8, 13, 30)
    with pytest.raises(ArgumentTypeError, match="Timezone-aware"):
        parse_iso_datetime("2026-12-08T13:30:00+07:00")


def test_database_config_uses_read_only_connection_and_query_timeout() -> None:
    config = DatabaseConfig("server", "database", "user", "password")

    assert config.connection_kwargs()["readonly"] is True
    assert config.connection_kwargs()["timeout"] == 60


def test_inclusive_end_date_uses_next_midnight_as_exclusive_bound() -> None:
    bounds = resolve_date_bounds(
        datetime(2026, 12, 1),
        datetime(2026, 12, 3),
    )
    assert bounds.start_inclusive == datetime(2026, 12, 1)
    assert bounds.end_exclusive == datetime(2026, 12, 4)
    assert bounds.end_inclusive is None


def test_from_only_runs_through_now_and_to_only_covers_history() -> None:
    now = datetime(2026, 12, 8, 13, 30)
    from_only = resolve_date_bounds(datetime(2026, 12, 1), None, now=now)
    to_only = resolve_date_bounds(None, datetime(2026, 12, 3), now=now)

    assert from_only.end_inclusive == now
    assert to_only.start_inclusive is None
    assert to_only.end_exclusive == datetime(2026, 12, 4)


def test_date_range_validation() -> None:
    with pytest.raises(ValueError, match="on or before"):
        resolve_date_bounds(datetime(2026, 12, 4), datetime(2026, 12, 3))

    with pytest.raises(ValueError, match="in the future"):
        resolve_date_bounds(
            datetime(2026, 12, 8, 13, 31),
            None,
            now=datetime(2026, 12, 8, 13, 30),
        )


def test_current_date_cli_queries_from_local_midnight_through_now(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    current_time = datetime(2026, 12, 8, 14, 40, 38, 616000)
    database = DatabaseConfig("server", "database", "user", "password")
    calls = {}

    class FixedDateTime(datetime):
        @classmethod
        def now(cls, tz=None):
            fixed_time = cls.fromisoformat(current_time.isoformat())
            return fixed_time if tz is None else fixed_time.astimezone(tz)

    def fake_generate_report(from_date, to_date, received_database, **kwargs):
        calls.update(
            from_date=from_date,
            to_date=to_date,
            database=received_database,
            **kwargs,
        )
        return Path("report.xlsx")

    monkeypatch.setattr(chumsang_stock_card_v2, "datetime", FixedDateTime)
    monkeypatch.setenv("OUTPUT_DIR", "..")
    monkeypatch.setattr(
        DatabaseConfig,
        "from_environment",
        classmethod(lambda _cls: database),
    )
    monkeypatch.setattr(chumsang_stock_card_v2, "generate_report", fake_generate_report)

    assert chumsang_stock_card_v2.main(["--current-date"]) == 0

    assert calls["from_date"] == datetime(2026, 12, 8)
    assert calls["to_date"] == current_time
    assert calls["now"] == current_time
    assert calls["database"] is database
    assert calls["output_dir"] == Path(chumsang_stock_card_v2.__file__).resolve().parent.parent
    assert "Report written to report.xlsx" in capsys.readouterr().out


def test_current_date_cli_rejects_explicit_date_arguments(
    capsys: pytest.CaptureFixture[str],
) -> None:
    with pytest.raises(SystemExit) as error:
        chumsang_stock_card_v2.main(
            ["--current-date", "--from-date", "2026-12-08"]
        )

    assert error.value.code == 2
    assert "--current-date cannot be combined" in capsys.readouterr().err


def test_calculate_summary_uses_opening_and_closing_equations() -> None:
    summary = calculate_summary(
        StockTotals(
            received_before=Decimal("100"),
            issued_before=Decimal("25"),
            received_in_range=Decimal("40"),
            issued_in_range=Decimal("15"),
        )
    )

    assert summary.opening_balance == Decimal("75")
    assert summary.received == Decimal("40")
    assert summary.issued == Decimal("15")
    assert summary.closing_balance == Decimal("100")


def test_query_uses_indexable_sku_filter_and_parameterized_dates() -> None:
    bounds = resolve_date_bounds(
        datetime(2026, 12, 1),
        datetime(2026, 12, 2),
    )
    query, parameters = build_stock_query(["SKU%_[A"], bounds)

    assert query.lstrip().startswith("SELECT")
    assert "INSERT" not in query.upper()
    assert "UPDATE" not in query.upper()
    assert "DELETE" not in query.upper()
    assert "stock.ProductCode IN (CONVERT(VARCHAR(30), %s))" in query
    assert "CONVERT(VARCHAR(255), stock.ProductCode)" not in query
    assert "SKU%_[A" not in query
    assert parameters.count(datetime(2026, 12, 1)) == 4
    assert datetime(2026, 12, 3) in parameters
    assert "SKU%_[A" in parameters


def test_existence_query_uses_product_code_index_and_parameters() -> None:
    query, parameters = build_existing_sku_query(["SKU%_[A"])

    assert query.lstrip().startswith("SELECT")
    assert "FROM tmProduct" in query
    assert "product.ProductCode IN (CONVERT(VARCHAR(30), %s))" in query
    assert parameters == ("SKU%_[A",)


def test_output_directory_configuration_is_project_relative() -> None:
    project_dir = Path(chumsang_stock_card_v2.__file__).resolve().parent

    assert chumsang_stock_card_v2._configured_output_dir(None) == project_dir / "output"
    assert chumsang_stock_card_v2._configured_output_dir("..") == project_dir.parent


def _make_template(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Category"
    sheet["A1"] = "Stock Card"
    sheet["B4"] = "Description"
    sheet["D5"] = "Received"
    sheet["F5"] = "Issued"
    sheet["H5"] = "Balance"
    sheet["C6"] = "Opening"
    sheet["H6"] = 999
    sheet["B7"] = "SKU-A"
    sheet["C7"] = 999
    sheet["D7"] = "=1+2"
    sheet["B8"] = "SKU-B"
    sheet["B9"] = "SKU-MISSING"
    workbook.save(path)
    workbook.close()


class _FakeCursor:
    def __init__(self) -> None:
        self.rows = []
        self.query = ""
        self.parameters = ()
        self.queries = []

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        return _args[0] is None

    def execute(self, query, parameters):
        self.query = query
        self.parameters = parameters
        self.queries.append(query)
        if "FROM tmProduct" in query:
            self.rows = [("SKU-A",), ("SKU-B",)]
        else:
            self.rows = [
                ("SKU-A", Decimal("100"), Decimal("20"), Decimal("30"), Decimal("5"))
            ]

    def fetchall(self):
        return self.rows


class _FakeConnection:
    def __init__(self) -> None:
        self.fake_cursor = _FakeCursor()
        self.kwargs = {}

    def __call__(self, **kwargs):
        self.kwargs = kwargs
        return self

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        return _args[0] is None

    def cursor(self):
        return self.fake_cursor


def test_generate_report_fills_template_without_modifying_source(tmp_path: Path) -> None:
    template = tmp_path / "template.xlsx"
    output = tmp_path / "report.xlsx"
    _make_template(template)
    connection = _FakeConnection()
    database = DatabaseConfig("server", "database", "user", "password")
    progress_messages = []

    result = generate_report(
        datetime(2026, 12, 1),
        datetime(2026, 12, 2),
        database,
        template_path=template,
        output_path=output,
        connection_factory=connection,
        progress=progress_messages.append,
    )

    assert result == output
    assert connection.kwargs["readonly"] is True
    assert connection.kwargs["timeout"] == 60
    assert any("Checking 3 SKUs" in message for message in progress_messages)
    assert any("Movement batch 1/1 complete" in message for message in progress_messages)
    assert all(query.lstrip().startswith("SELECT") for query in connection.fake_cursor.queries)
    source = load_workbook(template, data_only=False)
    report = load_workbook(output, data_only=True)
    try:
        assert source["Category"]["H6"].value == 999
        assert source["Category"]["C7"].value == 999
        assert report["Category"]["H6"].value is None
        assert report["Category"]["B2"].value == "2026-12-01 ถึง 2026-12-02"
        assert report["Category"]["B7"].value == "SKU-A"
        assert report["Category"]["C7"].value == 80
        assert report["Category"]["D7"].value == 30
        assert report["Category"]["F7"].value == 5
        assert report["Category"]["H7"].value == 105
        assert report["Category"]["E7"].value is None
        assert report["Category"]["B8"].value == "SKU-B"
        assert report["Category"]["C8"].value == 0
        assert report["Category"]["D8"].value == 0
        assert report["Category"]["F8"].value == 0
        assert report["Category"]["H8"].value == 0
        assert report["Category"]["B9"].value == "SKU-MISSING"
        assert report["Category"]["C9"].value is None
        assert report["Category"]["D9"].value is None
        assert report["Category"]["F9"].value is None
        assert report["Category"]["H9"].value is None
        assert report["Category"]["J9"].value == "missing"
    finally:
        source.close()
        report.close()


def test_generate_report_creates_and_uses_default_output_directory(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    template = tmp_path / "template.xlsx"
    output_dir = tmp_path / "generated" / "output"
    _make_template(template)
    monkeypatch.setattr(chumsang_stock_card_v2, "DEFAULT_OUTPUT_DIR", output_dir)
    database = DatabaseConfig("server", "database", "user", "password")

    result = generate_report(
        datetime(2026, 12, 1),
        datetime(2026, 12, 2),
        database,
        template_path=template,
        connection_factory=_FakeConnection(),
    )

    assert output_dir.is_dir()
    assert result.parent == output_dir
    assert result.is_file()


def test_generate_report_refuses_to_overwrite_template(tmp_path: Path) -> None:
    template = tmp_path / "template.xlsx"
    _make_template(template)
    database = DatabaseConfig("server", "database", "user", "password")

    with pytest.raises(ValueError, match="must not overwrite"):
        generate_report(
            None,
            None,
            database,
            template_path=template,
            output_path=template,
            connection_factory=_FakeConnection(),
        )


def test_template_validation_rejects_missing_header(tmp_path: Path) -> None:
    template = tmp_path / "template.xlsx"
    _make_template(template)
    workbook = load_workbook(template)
    workbook["Category"]["H5"] = None
    workbook.save(template)
    workbook.close()

    with pytest.raises(ValueError, match="missing required template header H5"):
        read_template_skus(template)
