# Excel Reconciliation Toolkit

Compare amounts across two Excel files even when the rows are in a different order.
The tool runs locally, reads both sources and writes a new workbook. It refuses to overwrite existing files.

## Try it with fictional data

Download the repository with **Code → Download ZIP**, extract it, and open a terminal in the extracted folder.
Use Python 3.10 or newer. On Windows, substitute `py` for `python` if needed.

```sh
python -m pip install "openpyxl>=3.1,<4"
python reconcile.py --demo
```

Run the demo in a folder without files named left.xlsx, right.xlsx or report.xlsx.
It creates those three files. Open **report.xlsx** and filter the **Comparison** sheet by Status.
The **Summary** sheet counts unique IDs, not rows.

| Demo ID | Status | Why |
| --- | --- | --- |
| A | Match | 10.00 and 10.10 are within the inclusive 0.10 tolerance |
| B | Mismatch | The right amount exceeds the left by 1 |
| C | Only left | Missing from the right file |
| D | Duplicate ID | Left rows 5 and 6 share the same ID |
| E | Only right | Missing from the left file |
| F | Invalid amount | The right amount is text |

## Compare your own files

```sh
python reconcile.py budget.xlsx actual.xlsx review.xlsx --key "Work Code" --amount "Expenditure" --tolerance 0.10
```

- Both sheets must have the same ID and amount headers in row 1. Defaults are **ID** and **Amount**.
- The first sheet in each file is used unless you specify `--left-sheet "Plan"` and/or `--right-sheet "Payments"`.
- Differences are right minus left. Tolerance defaults to zero and uses the same units as the amounts.
- IDs are case-sensitive after trimming spaces. Store codes with leading zeros as text. Blank and formula IDs stop the comparison.
- Use plain numeric amounts. Paste formulas as values in a copy first. Blank, formula and nonnumeric amounts are flagged for paired IDs.
- Duplicate IDs take priority over missing records, then amount validation. Review the listed source rows before rerunning. Duplicates are never summed.
- Remove total rows first. Hidden rows are included. Keep real financial files out of public repositories.

## Development

Run `python -m unittest -v` from the project directory. Issues and pull requests are welcome.
Please use fictional examples when reporting a problem.

MIT licensed. See [LICENSE](LICENSE).
