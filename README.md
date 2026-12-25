# Audit Analysis Tool

An offline desktop GUI built with Python and `tkinter` to audit beneficiary or registration datasets (`.xlsx`, `.xlsm`, `.csv`, `.tsv`, `.txt`), flag data-quality issues, suggest cleaned beneficiary names, and export multi-sheet Excel reports or filtered CSV lists.

> All parsing, checks, and **Putu** (the built-in rule-based assistant) run locally—no data is sent externally.

## What It Does

- **Multi-format input & sheet picker:** Reads Excel workbooks (`.xlsx`, `.xlsm`, prompting for a sheet when multiple sheets exist) and delimited text files (auto-detecting `\t`, `|`, `;`, or `,` with UTF-8 BOM, UTF-16, or CP1252 fallback).
- **Automated column detection:** Looks for registration number (`reg no`, `registration`, `reg. no`), entity (`entities`, `entity`, `category`), and beneficiary name (`beneficiary name`, `name`) columns, falling back to columns `0`, `1`, and `2`.
- **Issue detection:**
  - **Blank field** (empty/whitespace-only cells)
  - **Invalid registration number** (expects 2 uppercase letters + 9 digits, e.g., `AA123456789`)
  - **Duplicate registration number** (case-insensitive duplicates grouped with source row numbers)
  - **Extra spaces in name** (2+ consecutive whitespace characters)
  - **KYC note in name** (matches terms like `KYC REQUIRED`, `KYC PENDING`, `NKYC`, `UPDATE KYC`, etc.)
  - **Possible typo / joined text** (flags `BRNACH`, `KYCTOBE`, or `KYC KYC`)
- **Interactive audit workspace:**
  - KPI strip (`Total records`, `Issue entries`, `Entity categories`, `Total columns`)
  - **Overview:** Clean-rate donut chart and clickable issue bars
  - **Issues:** Searchable, filterable issue table + CSV export of the current view
  - **Find a record:** Live search across registration number, entity, and name (capped at 500 displayed matches)
  - **Entities:** Record counts and KYC-note share per entity category
  - **File details:** Summary metadata and check counts
  - **Ask Putu:** Offline Q&A helper with quick chips and record/issue lookups
- **Exports & formula-safe CSVs:**
  - **Export Excel report (`.xlsx`):** Generates `Dashboard`, `Raw Data`, `Entity Analysis` (with percentage share and bar chart), `KYC Analysis`, `Pivot Summary`, `Issue Details`, and `Name Review`.
  - **Save cleaned data / KYC follow-up list / filtered issues (`.csv`):** Appends `Suggested clean name` and `KYC note` (where applicable) and prefixes cells starting with `=`, `+`, or `@` with `'` to mitigate spreadsheet formula injection.
- **Fun mode (toggleable):** Animated mascot (**Putu**), celebration pop-up after analysis, and a floating **Dancers** overlay (`click` to play/stop the generated WAV tune, `drag` to move, `right-click` to hide, bottom button for hammer/reset).

## Requirements

- **Python 3.x** with `tkinter` (standard library modules used: `csv`, `io`, `math`, `random`, `tempfile`, `time`, `wave`, `re`, `collections`, `datetime`, `pathlib`).
- **`openpyxl`** (optional for CSV/TXT analysis; **required** for `.xlsx`/`.xlsm` input and **Export Excel report**):
some glimpses

<img width="959" height="599" alt="image" src="https://github.com/user-attachments/assets/65b32f2e-8d2c-42ac-a575-ce3d4bdcbab7" />

<img width="955" height="599" alt="image" src="https://github.com/user-attachments/assets/8fe46709-8763-4f8b-94aa-cb7bcbcdcb5c" />

```bash
python -m pip install openpyxl



