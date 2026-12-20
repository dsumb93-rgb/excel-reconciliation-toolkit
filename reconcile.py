"""Compare two Excel sheets without modifying either source."""
import argparse
from collections import defaultdict, Counter
from decimal import Decimal, InvalidOperation
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill


def number(value):
    try:
        n = Decimal(str(value).strip())
        return n if n.is_finite() else None
    except InvalidOperation:
        return None


def read(path, key, amount, sheet):
    book = load_workbook(path, read_only=True)
    records = defaultdict(list)
    try:
        rows = (book[sheet] if sheet else book.worksheets[0]).values
        headers = [str(v).strip() for v in next(rows, ())]
        if key == amount or any(headers.count(h) != 1 for h in (key, amount)):
            raise ValueError(f"{path}: expected distinct, unique headers {key} and {amount}")
        i, j = headers.index(key), headers.index(amount)
        for line, row in enumerate(rows, 2):
            if all(v is None for v in row):
                continue
            ident = row[i]
            if ident is None or not str(ident).strip() or str(ident).startswith("="):
                raise ValueError(f"{path}: blank or formula ID on row {line}")
            records[str(ident).strip()].append((line, number(row[j])))
        return records
    finally:
        book.close()


def save(book, path):
    for sheet in book:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="174665")
            sheet.column_dimensions[cell.column_letter].width = 23
    with open(path, "xb") as dest:
        book.save(dest)


def reconcile(left, right, output, key="ID", amount="Amount", tolerance="0",
              left_sheet=None, right_sheet=None):
    limit = number(tolerance)
    if limit is None or limit < 0:
        raise ValueError("Tolerance must be a finite nonnegative number")
    a, b = [read(p, key, amount, s) for p, s in
            ((left, left_sheet), (right, right_sheet))]
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    details = book.create_sheet("Comparison")
    details.append(["ID", "Status", "Left rows", "Right rows", "Left amount",
                    "Right amount", "Right minus left"])
    counts = Counter()
    for ident in sorted(a.keys() | b.keys()):
        x, y = a[ident], b[ident]
        u, v = [r[0][1] if len(r) == 1 else None for r in (x, y)]
        diff = None
        if max(len(x), len(y)) > 1:
            status = "Duplicate ID"
        elif not x or not y:
            status = "Only left" if x else "Only right"
        elif u is None or v is None:
            status = "Invalid amount"
        else:
            diff = v - u
            status = "Match" if abs(diff) <= limit else "Mismatch"
        counts[status] += 1
        lines = [", ".join(str(i) for i, _ in r) for r in (x, y)]
        details.append([ident, status, *lines, u, v, diff])
        details.cell(details.max_row, 1).data_type = "s"
        details.cell(details.max_row, 2).fill = PatternFill(
            "solid", fgColor="DEF5E6" if status == "Match" else "FFE1CF")
    summary.append(["Status", "Unique IDs"])
    for status, count in sorted(counts.items()):
        summary.append([status, count])
    summary.append(["Total", sum(counts.values())])
    summary.append(["Tolerance", limit])
    save(book, output)
    return dict(counts)


def demo():
    for name, rows in [
        ("left.xlsx", [("A", 10), ("B", 8), ("C", 5), ("D", 1), ("D", 2), ("F", 3)]),
        ("right.xlsx", [("B", 9), ("A", 10.1), ("E", 4), ("D", 3), ("F", "pending")])
    ]:
        book = Workbook()
        book.active.append(["ID", "Amount"])
        for row in rows:
            book.active.append(row)
        save(book, name)
    print(reconcile("left.xlsx", "right.xlsx", "report.xlsx", tolerance="0.10"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("files", nargs="*", metavar="FILE")
    parser.add_argument("--demo", action="store_true")
    for option, default in [("key", "ID"), ("amount", "Amount"), ("tolerance", "0"),
                            ("left-sheet", None), ("right-sheet", None)]:
        parser.add_argument("--" + option, default=default)
    args = vars(parser.parse_args())
    files, example = args.pop("files"), args.pop("demo")
    try:
        if example and not files:
            demo()
        elif not example and len(files) == 3:
            print(reconcile(*files, **args))
        else:
            parser.error("Use --demo or LEFT.xlsx RIGHT.xlsx OUTPUT.xlsx")
    except (OSError, ValueError, KeyError) as error:
        parser.error(str(error))
