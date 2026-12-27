# Build the Audit Analysis Tool from Scratch

A step-by-step guide for beginners to build **Audit Analysis Tool**—a desktop GUI in Python ([Tkinter](https://docs.python.org/3/library/tkinter.html)) that audits beneficiary/registration spreadsheets (`.xlsx`, `.xlsm`, `.csv`, `.tsv`, `.txt`), flags data-quality issues, exports reports, and includes **Putu**, a local RAG + chat assistant with an offline fallback.

---

## 1. What You Will Build

- **Data Ingestion:** Reads Excel workbooks (via [openpyxl](https://openpyxl.readthedocs.io/)) and delimited text files with automatic delimiter/encoding detection and banner-row filtering.
- **Audit Engine:** Detects blank fields, invalid registration numbers (`AA123456789`), case-insensitive duplicates, extra spaces in names, KYC notes, and common typos/joined text (`BRNACH`, `KYCTOBE`, `KYC KYC`).
- **Interactive GUI:** KPI cards, **Overview** donut/bar canvas, **Issues** filterable table, **Find a record** search, **Entities** breakdown, **File details**, and **Ask Putu**.
- **Exporters:** Formula-safe CSV exports (cleaned data, KYC follow-up list, filtered issues) and multi-sheet Excel reports.
- **Putu (RAG + Chat):** Indexes rows, issue summaries, entity metadata, and policy rules locally using TF-IDF + exact-match boosting, optionally paired with a local [Ollama](https://ollama.com/) model over `/api/chat`.
- **Fun Mode:** Animated Putu mascot, post-analysis celebration window, and a draggable floating dancers overlay.

---

## 2. Prerequisites & Environment Setup

1. **Install Python 3.10+** from [python.org](https://www.python.org/downloads/) (on Windows, check **Add Python to PATH** and ensure `tkinter` is included).
2. **Create a project folder**, for example `E:\Desktop\test\`, and open it in [VS Code](https://code.visualstudio.com/).
3. **Create & activate a virtual environment** (recommended):

   ```bash
   python -m venv .venv
   # Windows (PowerShell)
   .\.venv\Scripts\Activate.ps1
   # macOS / Linux
   source .venv/bin/activate
   ```

4. **Install `openpyxl`** (needed for `.xlsx`/`.xlsm` input and Excel report export):

   ```bash
   python -m pip install openpyxl
   ```

5. **Optional — Install [Ollama](https://ollama.com/) for conversational replies:**

   ```bash
   ollama serve
   ollama pull llama3.2
   ```

---

## 3. Project Folder Structure

Create these files inside your project folder:

```text
test/
├── app.py                        # Tkinter UI, file loader, audit rules, exporters, Fun Mode
├── putu_rag.py                   # AuditRAGIndex, casual/structured fallbacks, Ollama client
├── audit_test_beneficiaries.xlsx # Sample dataset for testing (optional)
└── BUILD_FROM_SCRATCH.md         # This guide
```

---

## 4. Step-by-Step Build

### Step 1: Create `putu_rag.py` (Retrieval + Fallback + Ollama)

Why separate this module? Keeping indexing and network/thread logic out of `app.py` makes it easier to test retrieval independently and swap models later.

Key components to implement in `putu_rag.py`:
- **`AuditRAGIndex`:**
  - Tokenizes text and builds document chunks for each row (headers, values, KYC hits, and row-level flags).
  - Adds issue-type summary chunks, dataset summary/entity chunks, and audit policy docs (e.g., registration format and KYC rules).
  - Computes TF-IDF weights + cosine similarity and applies a substring boost so exact IDs/registration numbers rank reliably.
- **Intent & Casual Handlers:** Handle greetings (`hi`, `hey`), help prompts, and exact counts (`Summary`, `How many KYC?`, `Top entities`, `duplicates`) deterministically so arithmetic is never hallucinated.
- **Ollama Client (`generate_ollama_chat`):** Sends recent chat history + retrieved context to `http://localhost:11434/api/chat` with a timeout, falling back cleanly to grounded local replies if Ollama is off.

### Step 2: Create `app.py` (Core Audit Logic & Exporters)

Implement these building blocks in order:
1. **Constants & KYC Regex:** Color palette (`INK`, `SIDE`, `PAGE`, `CARD`, `MUTED`), `ISSUE_COLORS`, `KYC_TERMS`, and compiled `KYC_RE`.
2. **File Readers:**
   - `sheet_names(path)` and `read_table(path, sheet)` for `.xlsx`/`.xlsm` (read-only, `data_only=True`).
   - Delimited text fallback handling UTF-16 BOM, UTF-8 BOM, and CP1252, auto-detecting `\t`, `|`, `;`, or `,`.
   - `tidy(rows, delimiter)` to drop empty rows, pad jagged rows, normalize headers, and skip leading banner rows.
3. **Name Cleaner & CSV Exporter:** `clean_name()` strips extra spaces and KYC notes; `save_csv()` prefixes leading `=`, `+`, or `@` with `'` to reduce formula injection risk.
4. **Analyzer (`analyse_file`):** Maps registration, entity, and name columns, collects issues into `found`, computes `summary`, `entities`, `kyc`, `issues`, `review`, and `kyc_column`.
5. **Excel Exporter (`export_excel`):** Strips illegal Excel characters, deduplicates table headers, forces string cells where appropriate, freezes panes, formats percentages, and adds a bar chart on `Entity Analysis`.

### Step 3: Build the Tkinter `App` & Threaded `Ask Putu` Tab

1. **State Initialization:** Store `self.path`, `self.result`, `self.sheet`, `self.rag_index`, and `self.chat_history`.
2. **Sidebar & KPI Strip:** File picker, **Analyse file**, **Export Excel report**, **Save cleaned data**, **Save KYC follow-up list**, **Fun mode** checkbox, and four KPI cards.
3. **Notebook Tabs:** **Overview** (donut chart + clickable issue bars), **Find a record**, **Issues** (filter + CSV export), **Entities**, **File details**, and **Ask Putu**.
4. **Non-Blocking Chat (`ask`):**
   - Append the user message and recent history.
   - Run `answer_with_rag(...)` inside a daemon `threading.Thread`, disabling **Send** while busy.
   - Deliver the reply back to the UI thread via `self.root.after(0, ...)`.
   - Include an **Ollama** checkbox and live status indicator (`connected` vs. `offline (local RAG mode)`).
5. **Lifecycle Hygiene:** Clear `self.result` and `self.rag_index` when picking a new file or on analysis errors; return early from `select()` if opening a workbook fails.

### Step 4: Add `Dancers` & `draw_buddy` (Fun Mode)

- Keep animations tied to `self.fun` and `self.root.state() != "iconic"` so the overlay withdraws when minimized.
- Generate the WAV melody and smash sound into `tempfile.gettempdir()` rather than the project folder.

---

## 5. Run & Verify

1. Start the app:

   ```bash
   python app.py
   ```

2. **Excel flow:** Click **Select data file**, choose `audit_test_beneficiaries.xlsx` (pick a sheet if prompted), and click **Analyse file**.
3. **Tabs check:** Confirm KPIs populate, click an issue bar in **Overview** to jump to **Issues**, and search a registration number in **Find a record**.
4. **RAG & fallback check:**
   - With Ollama running and checked: ask `"Which rows have KYC issues?"` and follow up with `"Summarize those for an audit note."`
   - Uncheck **Ollama** (or stop the service): ask `"Summary"` and `"duplicates"` to confirm deterministic offline fallback.
5. **Export check:** Export an `.xlsx` report and a cleaned `.csv`, then open both to verify sheets, charts, and formula-escaped cells.

---

## 6. Troubleshooting for Novices

| Symptom | Likely Cause | Fix |
| --- | --- | --- |
| `No module named 'openpyxl'` | Installed in a different Python/venv than VS Code selected | Run `python -m pip install openpyxl` in the active interpreter and reload VS Code. |
| Banner text shows up as Row 2 | File has title/subtitle rows above headers | Tighten `tidy()` banner detection or test against a sheet where row 1 is headers. |
| **Ask Putu** gives short/offline answers with **Ollama** checked | Daemon not running or model not pulled | Run `ollama serve` and `ollama pull llama3.2`, or use offline RAG mode. |
| Excel export fails with permission error | Target `.xlsx` is open in Excel | Close the workbook or save under a new filename. |
| UI freezes during large audits | Heavy work on main thread | Keep RAG queries threaded; for 50k+ rows, cap row chunks to flagged records. |
