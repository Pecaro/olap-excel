# olap-excel

Drag-and-drop OLAP analysis of Excel files, in your browser. Load a workbook, drag fields
onto rows and columns, and slice, dice and drill down, in the spirit of Executive Viewer
or Tableau.

It runs entirely on your own computer: no data leaves your machine. The interface is in French.

![Nested pivot table with subtotals](docs/screenshot.png)

## Features

- **Drag and drop** fields between Rows, Columns, Values and Filters, or straight from the table headers
- **Nested headers** on rows and columns: each label is shown once, in a merged cell
- **Subtotals**, and groups you can collapse and expand
- **Slice and dice** by value or date range; dates are split into year, quarter and month
- **Drill down** from any label, and click any number to see the source rows behind it
- **Aggregations**: sum, mean, median, min, max, count, distinct count, plus percentages of the total, row or column
- **Sorting** within each group, charts, and undo for every action
- **Excel export** with the same nested layout

Totals of means, medians and distinct counts are recomputed from the source rows, so they stay exact.

## Installation

Requires Python 3.10 or later.

```bash
pip install git+https://github.com/pecaro/olap-excel.git
```

## Usage

```bash
olap-excel
```

Your browser opens on http://127.0.0.1:8050. Without a file, the app starts on 3,000 fictitious sales rows.

| Option | Effect |
|---|---|
| `--port 8051` | Use another port |
| `--sans-navigateur` | Do not open the browser |

Your file should be an `.xlsx` or `.xlsm` with one header row and one record per row. If the
headers are not on the first row, set "Ligne des en-têtes" in the app.

## Limits

- Data is held in memory; files can be up to 200 MB
- The screen shows up to 1,000 rows (the export has them all) and 200 column groups
- Only row groups can be collapsed
- Built for one local user: do not expose it on a network, as it has no login

## Development

```bash
git clone https://github.com/pecaro/olap-excel.git
cd olap-excel
python -m venv .venv && source .venv/bin/activate
pip install -e ".[test]"
pytest
```

Everything is in `app_olap.py`: the OLAP engine (pandas), the local server (Flask) and the web
page (plain HTML and JavaScript, no external libraries).

## License

[MIT](LICENSE)
