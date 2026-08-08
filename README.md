# PDF Record Extractors

Redacted Python utilities for extracting structured fields from PDF record collections and writing Excel-ready audit workbooks.

## Included scripts

- `extract_all_hcpi_redacted.py`
- `extract_all_la_fixed_redacted.py`
- `extract_all_sr_redacted.py`

The public copies omit project-specific site records, coordinates, source-document references, file fingerprints, and manual correction tables. They retain the general PDF parsing and workbook-generation approach as a reference implementation.

## Dependencies

The scripts use Python 3 with [PyMuPDF](https://pymupdf.readthedocs.io/) and `openpyxl`. Some workflows also expect project-specific helper modules and local input records, which are intentionally not included here.

## Data handling

Do not add sensitive source PDFs, generated audit workbooks, site locations, credentials, or client data to this repository. Review generated outputs before sharing them publicly.
