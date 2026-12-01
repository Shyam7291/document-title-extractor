"""Export the extractor workbook as a GitHub-previewable CSV."""
import argparse
import csv
from pathlib import Path

from openpyxl import load_workbook


def export(workbook, output):
    book = load_workbook(workbook, read_only=True)
    try:
        rows = book['PDF dates'].values
        headers = list(next(rows))
        first = ['pdf_created', 'pdf_modified', 'pdf_status', 'pdf_date_source', 'pdf_dates_verified_utc', 'pdf_review']
        order = [headers.index(name) for name in first]
        order.extend(i for i, name in enumerate(headers) if name not in first)
        output.parent.mkdir(parents=True, exist_ok=True)
        with output.open('w', encoding='utf-8', newline='') as f:
            writer = csv.writer(f)
            writer.writerow(headers[i] for i in order)
            for row in rows:
                writer.writerow(safe_cell(row[i]) for i in order)
    finally:
        book.close()


def safe_cell(value):
    if isinstance(value, str) and value.lstrip().startswith(('=', '+', '-', '@')):
        return "'" + value
    return value


if __name__ == '__main__':
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('workbook', type=Path)
    cli.add_argument('output', type=Path)
    args = cli.parse_args()
    export(args.workbook, args.output)
