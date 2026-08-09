# PDF Record Extractors

I built these Python scripts during my MOS Research internship to turn batches of cultural-resource PDF records into standardized Excel workbooks.

Each script reads PDF records, extracts key site fields, flags missing or conflicting values for review, and writes a final Excel output.

## Scripts

- `extract_all_hcpi_redacted.py`
- `extract_all_la_redacted.py`
- `extract_all_sr_redacted.py`

I also built three supporting scripts for the LA workflow. I left them out of this repository to keep the public sample focused on the three main extractors.

## Examples

The `examples/` folder contains fictional final-output workbooks for each extractor. Every site name, ID, and coordinate is invented; no real project data is included.

- [HCPI output](examples/hcpi_synthetic_final_output.xlsx)
- [LA output](examples/la_synthetic_final_output.xlsx)
- [SR output](examples/sr_synthetic_final_output.xlsx)

## Requirements

Python 3, [PyMuPDF](https://pymupdf.readthedocs.io/), and `openpyxl`.

The source PDFs, activity indexes, helper modules, and project-specific rules are intentionally excluded from this public version.
