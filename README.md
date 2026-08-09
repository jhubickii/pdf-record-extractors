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

## Synthetic example outputs

The `examples/` folder contains small, fictional final-output workbooks that mirror the column layouts written by the three scripts. Every site name, identifier, coordinate, field number, and data value is invented for demonstration purposes; these files contain no real project data.

| Extractor | Synthetic final output | Visual preview |
| --- | --- | --- |
| HCPI | [Download workbook](examples/hcpi_synthetic_final_output.xlsx) | [View preview](examples/previews/hcpi_synthetic_final_output.png) |
| LA | [Download workbook](examples/la_synthetic_final_output.xlsx) | [View preview](examples/previews/la_synthetic_final_output.png) |
| SR | [Download workbook](examples/sr_synthetic_final_output.xlsx) | [View preview](examples/previews/sr_synthetic_final_output.png) |

Representative HCPI output preview:

![Synthetic HCPI final output preview](examples/previews/hcpi_synthetic_final_output.png)
