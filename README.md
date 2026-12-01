# PDF date extractor

[View the latest Created and Modified dates](data/output/pdf_dates.csv) directly on GitHub. The repository includes 50 randomly selected public PDF links from the earlier 100-document test and their sample results.

## Run on GitHub

1. Use the [sample links](data/input/links.csv) or replace them with your own. Keep a column named `url`. Other columns, such as company or document name, appear in the results. An optional `data/input/links.xlsx` takes precedence over the CSV.
2. Open **Actions → Extract PDF dates → Run workflow**. Select **Allow complete PDFs in memory** to reproduce the sample settings. Leave it clear to restrict the extractor to partial transfers.
3. When the run finishes, open [data/output/pdf_dates.csv](data/output/pdf_dates.csv). The workflow updates this file on the branch you ran. The run summary also links to its result, and an Excel copy is available as an artifact.

Input URLs and published results are visible to anyone while this repository is public. Use public links in this repository.

## Reading the output

The first two columns contain the selected dates in the time zone and precision stored by the PDF. The extractor checks the standard Info dictionary and falls back to document-level XMP if needed. Filter `pdf_review` for conflicting or invalid metadata. The raw columns show the original values. `pdf_precision_note` marks timestamps that agree to the minute when one source omits seconds. Missing dates stay blank. A status of `full_read_required` means you can retry with the full-read option enabled.

## Local run

Use Python 3.12 and run these commands from the repository root.

```bash
python -m pip install -r requirements.txt
python src/pdf_dates.py data/input/links.csv --allow-full -o pdf_dates.xlsx
python src/export_results.py pdf_dates.xlsx data/output/pdf_dates.csv
PYTHONPATH=src python -m unittest discover -s tests
```

The extractor reuses results for duplicate links, follows redirects, and retries transient failures. Defaults are 12 concurrent jobs, up to 3 per input hostname and a 64 MiB limit per complete transfer. PDF bytes are kept in memory. Run `python src/pdf_dates.py --help` to see the options.

### When a publisher returns HTTP 403

`access_denied` means the publisher refused the request from that runner. With the full-read option enabled, the extractor also tries one ordinary GET after a range request receives 403. If both are refused, enabling the same option again does not resolve the denial.

The workflow looks up the exact URL in the previous output CSV. When a current read is denied or requires a disallowed full transfer, it can show previously observed dates with `pdf_date_source=last_verified` and the original `pdf_dates_verified_utc`. The status and request details still describe the current attempt. `live` means the dates were read in that run. A URL without a dated prior observation stays blank if access is denied.

For a new URL that GitHub cannot read, run the local commands above from a network with authorized access to the document and commit the exported CSV to seed that URL's history.
