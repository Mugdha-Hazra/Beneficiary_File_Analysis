# Audit Analysis Tool

A desktop GUI built with Python and `tkinter` to audit beneficiary or registration datasets (`.xlsx`, `.xlsm`, `.csv`, `.tsv`, `.txt`), flag data-quality issues, suggest cleaned beneficiary names, export multi-sheet Excel reports or filtered CSV lists, and query records through **Putu** (local RAG + optional [Ollama](https://ollama.com/) chat with offline fallback).

> Row indexing, issue checks, and TF-IDF retrieval run locally on your machine. When the **Ollama** toggle is enabled in **Ask Putu**, prompts and recent chat turns are sent only to your local Ollama server (`http://localhost:11434`); when off or unreachable, Putu falls back to grounded local replies.

## What It Does

- **Multi-format input & sheet picker:** Reads Excel workbooks (`.xlsx`, `.xlsm`, prompting for a sheet when multiple sheets exist) and delimited text files (auto-detecting `\t`, `|`, `;`, or `,` with UTF-8 BOM, UTF-16, or CP1252 fallback).
- **Banner-row filtering & column detection:** Skips leading title/subtitle banner rows during table tidying, then detects registration number (`reg no`, `registration`, `reg. no`), entity (`entities`, `entity`, `category`), and beneficiary name (`beneficiary name`, `name`) columns (falling back to indices `0`, `1`, and `2`).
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
  - **Ask Putu (RAG + Chat):** Background-threaded Q&A over a per-analysis `AuditRAGIndex` (row chunks, issue summaries, summary/entity metadata, and policy docs) with exact-match boosting, quick chips, conversation history, an **Ollama** toggle, and live connection status.
- **Exports & formula-safe CSVs:**
  - **Export Excel report (`.xlsx`):** Generates sanitized, deduplicated sheets (`Dashboard`, `Raw Data`, `Entity Analysis` with percentage share and bar chart, `KYC Analysis`, `Pivot Summary`, `Issue Details`, and `Name Review`) with formula-safe string cells.
  - **Save cleaned data / KYC follow-up list / filtered issues (`.csv`):** Appends `Suggested clean name` and `KYC note` (where applicable) and prefixes cells starting with `=`, `+`, or `@` with `'` to mitigate spreadsheet formula injection.
- **Fun mode (toggleable):** Animated mascot (**Putu**), celebration pop-up after analysis, and a floating **Dancers** overlay (`click` to play/stop the generated WAV tune, `drag` to move, `right-click` to hide, bottom button for hammer/reset).

## Project Structure

- `app.py` — Tkinter GUI, file/sheet loading, audit rules, charts, CSV/Excel exporters, and mascot/dancer overlays.
- `putu_rag.py` — `AuditRAGIndex` (local TF-IDF + substring retrieval), casual/structured fallbacks, and Ollama `/api/chat` client.

## Requirements

- **Python 3.x** with `tkinter` (standard library modules used: `csv`, `io`, `json`, `math`, `random`, `tempfile`, `threading`, `time`, `urllib.request`, `wave`, `re`, `collections`, `datetime`, `pathlib`).
- **`openpyxl`** (optional for CSV/TXT analysis; **required** for `.xlsx`/`.xlsm` input and **Export Excel report**):


# Glimpses of the tool

<img width="959" height="599" alt="image" src="https://github.com/user-attachments/assets/65b32f2e-8d2c-42ac-a575-ce3d4bdcbab7" />
<img width="1917" height="1075" alt="image" src="https://github.com/user-attachments/assets/f9b3fb74-cf3e-4498-8a1a-beb3f315a221" />




