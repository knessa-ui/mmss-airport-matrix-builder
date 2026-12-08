# MMSS Airport Matrix Builder

A Python-based operations tool originally developed for Michigan Math and Science Scholars (MMSS) to streamline airport transportation planning across three summer sessions. It turns travel form responses into a structured Excel workbook that staff can review and use to coordinate airport pickups and drop-offs.

**Portfolio demonstration only.** The sample contains 90 fictional student records (30 per session). All included student names, contact details, dates, flight examples, and notes are fictional. No official travel spreadsheet, actual student records, credentials, or private links are included. This is an independently packaged work sample, not an official University distribution.

[Download the sample Excel workbook](sample_output/demo_airport_matrix.xlsx)

## Why it was created

Creating airport matrices manually requires staff to sort travel responses, standardize inconsistent airline and flight information, identify the correct terminal, group travelers, and calculate pickup timing. The goal was to reduce repetitive administrative work while keeping important transportation decisions with staff.

## What it does

- Accepts a downloaded CSV or a non-confidential public Google Sheets CSV export.
- Normalizes airline names, dates, times, phone formats, and flight numbers.
- Includes only airport-shuttle travel in the arrival and departure matrices.
- Maps recognized airlines and flight prefixes to DTW terminals.
- Flags missing, ambiguous, conflicting, or invalid flight details for review.
- Calculates campus departure time 30 minutes before scheduled arrivals.
- Groups students by flight and generates an Excel workbook with 12 sheets.
- Keeps van assignments, check-in/check-out, final departure timing, and flight status under staff control.

## AI-assisted development

I used AI-assisted coding and iteration to help translate the operational requirements into Python logic, build spreadsheet-generation routines, and explore approaches to flight-data integration. The project illustrates how AI-supported development can turn a repetitive operational workflow into a reusable tool. The matrix itself is deterministic Python automation; it is not an autonomous AI agent. The attached demo is a portfolio-safe adaptation of the original project, not a new production system. 

## Quick start

Requires Python 3 and openpyxl.

```bash
python -m pip install -r requirements.txt
python mmss_airport_matrix_builder.py sample_data/demo_travel_responses.csv -o sample_output/demo_airport_matrix.xlsx
python -m unittest discover -s tests -v
```

Open the example workbook in Excel. Start with **Summary**, then **Review Flags**, and then the session matrices. See [staff handoff guide](docs/staff_handoff.md) for the workflow.

| Workbook section | Purpose |
| --- | --- |
| Summary and Settings | Counts, timing rules, terminal reference |
| Clean Student Travel Data | Standardized records |
| Review Flags | Exceptions requiring manual verification |
| Arrival / Departure Flight Trackers | Grouped flights; manual status and update fields |
| Session 1, 2, 3 Arrival / Departure Matrices | Six scheduling sheets for staff |

## Development Status and Limitations

- **Core functionality:** The matrix builder is functional and generates a complete Excel workbook from CSV or Google Sheets inputs.
- **Live flight tracking:** Currently exploring API integrations to retrieve flight updates and reduce manual status checks.
- **Manual review:** Staff remain responsible for confirming flagged records, departure shuttle times, van assignments, and flight status.
- **Data privacy:** All sample records and generated outputs in this repository are fictional to protect student confidentiality. Actual student records must remain within authorized systems.
