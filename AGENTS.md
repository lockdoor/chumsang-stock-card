# Project direction

## Purpose and business rules

- Build a Python 3.12 application that queries the existing Microsoft SQL Server stock data and exports stock summaries to Excel.
- Users select a start date and an end date. Both dates are inclusive.
- For each SKU, calculate the opening balance as the net movement before the start date: total quantity received minus total quantity issued.
- Aggregate receipts and issues for the selected date range. Calculate the closing balance as opening balance plus receipts minus issues.
- Use the existing transaction fields `ProductCode`, `DocDate`, `QtyIn`, and `QtyOut` as the basis for these calculations. Do not substitute the current `QtyStock` value for the agreed opening-balance calculation.
- Keep date-boundary handling explicit. When querying date/time values, include the full end date without accidentally including the following day.

## Excel template and output

- Treat `stock_card_template.xlsx` as the user-maintained report template and source of truth for worksheets and SKU selection. Each worksheet represents a category and retains the stock-card title, metadata, grouped table headers, and opening-balance row. SKU values are listed in column B starting at row 7.
- Read worksheet names and SKUs from the template at runtime. Do not hardcode the current sheet names or product list; users may add or remove either in the template.
- Preserve the template's worksheet order, header labels, grouped columns, and visual styling, including subtle vertical borders that distinguish table fields. The template body should contain only the user-maintained SKU values; do not retain old quantities, formulas, or transaction data.
- Validate the template and report invalid or missing required data clearly instead of silently generating a misleading workbook.
- Write reports to a new output file. Never overwrite `stock_card_template.xlsx`.
- Keep template-reading, report calculation, and Excel-writing logic separate enough to test independently.

## Application structure

- Keep the current application straightforward and usable from the command line. Separate database access, stock calculations, and report generation so the same logic can later be called from a UI or API.
- Keep business rules independent of the command-line interface, database driver, and Excel formatting. Do not add a UI, API framework, or other architecture until requested.
- Prefer small, typed functions with explicit inputs and outputs. Surface database, validation, and file-writing errors; do not hide them with broad exception handling or success-shaped fallbacks.

## SQL Server and configuration

- Database access is strictly read-only. Only `SELECT` queries are allowed; never modify database data or schema.
- Do not execute `INSERT`, `UPDATE`, `DELETE`, `MERGE`, DDL, stored procedures, or any command or function that can change database state. If a task cannot be completed with read-only access, stop and explain the limitation.
- Before executing a database query, verify that it is read-only. Prefer a database account with read-only permissions where available.
- Use parameterized SQL for all user-provided values, including dates and product codes. Never interpolate user input into SQL text.
- Read connection settings and credentials from environment configuration; never hardcode or commit secrets. Do not log credentials.
- Keep SQL queries focused on the required date range and SKU set. Avoid querying or exporting unrelated product data.

## Python and dependencies

- Use Python 3.12, as declared in `.python-version` and `pyproject.toml`.
- Use `uv` for project dependencies and environments: `uv add` for runtime dependencies, `uv add --dev` for development dependencies, and `uv sync` to install from the project metadata and lockfile.
- Treat `pyproject.toml` as the dependency declaration and `uv.lock` as generated lock data. Do not edit the lockfile manually. `requirements.txt` is an exported compatibility file, not the source of truth.

## Validation

- Add focused tests for business rules, especially inclusive date boundaries, opening-balance calculation, and the closing-balance equation.
- Test template parsing with added/removed worksheets and SKUs, and verify report generation does not modify the source template.
- Keep tests independent of a live SQL Server. Use controlled fixtures or a replaceable database boundary for database-related tests.
- Before considering a change complete, run the relevant tests and verify the project still syncs with `uv`.
