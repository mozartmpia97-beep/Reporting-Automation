# Reporting-Automation
Python pipeline automating semi-annual contractor evaluation reporting. 93% reduction in processing time.
================================================================================
Excel Reporting Automation — Semi-Annual Contractor Evaluation Pipeline
================================================================================

A modular Python automation pipeline that replaced a 3-to-4-day manual
Excel/VBA reporting process with an automated workflow completing in under
2 hours, achieving a ~93% reduction in manual effort.

Built for the semi-annual contractor evaluation reporting cycle at a Belgian
utility company. The system handles data ingestion from a survey platform
export, Excel file construction, report distribution, and per-contractor
file splitting — all with full formatting preservation and an optional
graphical launcher for non-technical end users.

--------------------------------------------------------------------------------
IMPACT AT A GLANCE
--------------------------------------------------------------------------------

  Before    3 to 4 full working days of manual effort per reporting cycle
  After     Under 2 hours end-to-end, including manual verification steps
  Saving    ~93% reduction in processing time
  Scope     Semi-annual cycles with additional update rounds per period
  Users     Finance and project management teams, non-technical staff


--------------------------------------------------------------------------------
THE PROBLEM
--------------------------------------------------------------------------------

The contractor evaluation process produced a set of Excel-based reports
every six months. Each cycle involved:

  - Exporting raw evaluation data from a survey platform (Medallia)
  - Manually filtering and copying thousands of rows into a central master
    file spanning multiple derived sheets and formula dependencies
  - Creating three filtered variants of the master file (by evaluation count
    thresholds and time window)
  - Distributing a WebI report export across a specific folder structure
    of 15+ subfolders
  - Splitting overview sheets into individual Excel files per contractor,
    with full visual formatting preserved
  - Repeating a subset of this process for update rounds within the same
    period (typically 2-3 times per cycle)

Each step was performed manually in Excel, with VBA macros handling the
file splitting. The macro-based approach was fragile: it failed silently
at scale when the number of contractors exceeded approximately 120, due to
Windows exceeding its 260-character path limit when writing to SharePoint
sync paths.

The process was owned by one person, with no written documentation and no
reproducibility guarantee across reporting cycles.


--------------------------------------------------------------------------------
THE SOLUTION
--------------------------------------------------------------------------------

A pipeline of five Python scripts covering the full reporting workflow,
complemented by a graphical launcher for non-technical users.

The scripts are intentionally standalone — each has a single responsibility
and can be run independently. There is no orchestration layer. Execution
order is defined by the process manual, not by code dependencies.

SCENARIO A — NEW REPORTING PERIOD

  Step 1   rapportering_aannemers.py
           Reads the Medallia export, filters by configured date range,
           builds the master file, generates three filtered variants,
           and copies to the shared BI4 network location.

  Step 2   [Manual] WebI report refresh and export (3 files)

  Step 3   Webi_Tabs_split.py
           Distributes the three WebI exports across 15+ subfolders.

  Step 4   Split_Fiches_met_opm.py
           Splits the overview file into per-contractor Excel files
           with full formatting, for contractors with comments.

  Step 5   Split_Fiches_zonder_opm.py
           Same as step 4, for contractors without comments.

SCENARIO B — UPDATE ROUND (within existing period)

  Step 1   [Manual] Apply corrections directly in the existing master file

  Step 2   Aannemers_evaluatie_update.py
           Rebuilds the three filtered variants from the corrected master
           file. Does not touch the master file itself.

  Steps 3-5   Identical to Scenario A steps 3-5


--------------------------------------------------------------------------------
SCRIPTS
--------------------------------------------------------------------------------

  rapportering_aannemers.py     861 lines   33 functions
  Aannemers_evaluatie_update.py 462 lines   18 functions
  Webi_Tabs_split.py            222 lines    6 functions (+1 nested callback)
  Split_Fiches_met_opm.py       162 lines    7 functions
  Split_Fiches_zonder_opm.py    157 lines    7 functions
  launcher.py                   700 lines   GUI launcher (tkinter)

  Total                        2564 lines


--------------------------------------------------------------------------------
TECHNICAL HIGHLIGHTS
--------------------------------------------------------------------------------

1. OPENPYXL CELL-LEVEL EXCEL CONSTRUCTION

The master file is built on top of an existing previous-period file rather
than from scratch. This approach preserves complex formula structures,
conditional formatting, and named ranges that would be difficult to
reconstruct programmatically.

New rows are written using a position-based approach rather than header
matching. Medallia exports can vary in column header wording between cycles;
position-based writing is robust against those variations.

Formula propagation for "orange columns" (derived formula columns) uses a
custom adjust_formula_row() function:

  re.sub(rf"(?<=[A-Za-z]){old_row}(?=[^0-9]|$)", str(new_row), formula)

The lookbehind ensures only genuine cell references (e.g. A5, AW5) are
updated. Absolute references ($A$5) are correctly excluded because $ is not
a letter. This handles the full range of relative formula patterns present
in the workbooks without a dedicated formula parser.

Each new row is written with both data values and full cell style copying:
font, fill, border, alignment, number_format, protection, hyperlinks, and
comments. Without this, new rows would adopt the default worksheet styling,
producing a visually inconsistent output file.


2. CHART-SAFE XLSX MANIPULATION VIA ZIP

openpyxl corrupts chart XML when it opens and resaves an Excel file
containing charts. The internal relationship IDs that link chart objects
to their data sources become invalid, rendering the charts blank in Excel.

The solution: treat the .xlsx file as the ZIP archive it is, and modify
only xl/workbook.xml (which controls sheet visibility) without touching
the chart XML files.

  with zipfile.ZipFile(source_path, 'r') as z:
      files = {name: z.read(name) for name in z.namelist()}

  # Modify only workbook.xml — hide all sheets except the target
  workbook_xml = files['xl/workbook.xml'].decode('utf-8')
  workbook_xml = re.sub(r'<sheet\b[^>]*/?>', callback, workbook_xml)
  files['xl/workbook.xml'] = workbook_xml.encode('utf-8')

  with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as z:
      for name, data in files.items():
          z.writestr(name, data)

The chart XML (xl/charts/chart1.xml, xl/drawings/drawing1.xml) is written
back byte-for-byte from the original. Charts survive intact.


3. WINDOWS PATH LIMIT WORKAROUND

Windows enforces a 260-character maximum path length by default. SharePoint
sync paths are long; adding a contractor name and .xlsx extension frequently
exceeded this limit, which caused the original VBA macro to fail silently.

The split scripts write output to C:\Temp\ first, then the user copies
to SharePoint. File paths to both source and output are prefixed with the
Windows extended-length path prefix:

  "\\\\?\\" + str(path.resolve())   # evaluates to \\?\ + absolute path

This prefix instructs Windows to bypass MAX_PATH, raising the effective
limit to 32,767 characters. Contractor names are additionally sanitised
and truncated to 80 characters, keeping total path lengths manageable.


4. REFRESH_ONLY ARCHITECTURE

The update-round script (Aannemers_evaluatie_update.py) introduces a
REFRESH_ONLY flag that documents a deliberate architectural constraint:

  REFRESH_ONLY = True   # documentation flag — no if-check at runtime

During update rounds, the master file has already been manually corrected
by the reporting team. Rebuilding it programmatically would overwrite those
corrections. The update script therefore rebuilds only the three filtered
variants (which are always derived from the master file) and never touches
the master file itself.

The flag is not evaluated at runtime. Its purpose is to communicate intent
to anyone reading the code: this script is not a full rebuild.


5. FORMULA RESULT FALLBACK FOR FILTERED VARIANTS

The three filtered variants require reading the value of a COUNTIFS formula
in column BM (number of evaluation forms per contractor). openpyxl can only
read formula results when a workbook is opened with data_only=True; opening
with data_only=True loses the formula text, which must be preserved.

The solution: open the workbook without data_only (preserving formulas),
then reimplement the BM formula logic in Python as a fallback:

  for r, aw, b in records:
      if b in {"Transport", "Comm"}:
          counts[r] = sum(1 for _, aw2, b2 in records
                          if aw2 == aw and b2 in {"Transport", "Comm"})
      else:
          counts[r] = sum(1 for _, aw2, b2 in records
                          if aw2 == aw and b2 == b)

This is O(n²) over NPS rows. At the current scale (~500-1000 rows) runtime
is under one second. The trade-off is acceptable; a groupby-based rewrite
is noted as a future improvement.


6. DUPLICATE DETECTION VIA SET LOOKUP

Before adding new evaluation forms to the NPS sheet, the script builds a
set of existing (project, lot, timing) tuples:

  existing = {
      (str(ws.cell(r, col_project).value),
       str(ws.cell(r, col_lot).value),
       str(ws.cell(r, col_timing).value))
      for r in range(2, ws.max_row + 1)
  }

Set membership testing is O(1). Each incoming row is checked against this
set before insertion. Duplicates are logged as warnings rather than errors,
since a partial overlap between export periods is expected behaviour.


7. THV DETECTION

Contractors structured as a temporary joint venture (Tijdelijke Handels-
vereniging, or THV) appear under a combined name in exports but must be
split into individual records in the output. The script detects likely
THV entries automatically:

  Mask 1   name contains "THV" (case-insensitive)
  Mask 2   name contains & or /
  Mask 3   same contractor name maps to more than one unique code
           (detected via groupby + nunique on the NPS DataFrame)

Detected entries are written to THV_check_manueel.xlsx for manual review.
The script does not attempt to auto-split THV entries — this requires
domain knowledge of the specific contractor combinations that the
automated step cannot reliably infer.


8. GRAPHICAL LAUNCHER

launcher.py provides a tkinter GUI that allows non-technical users to
configure and run the pipeline without opening the scripts.

Key implementation decisions:

  - Scripts are imported as modules (importlib.reload() before each run),
    not as subprocesses. CONFIG dicts and module-level variables are
    overwritten in memory before calling main(). This avoids subprocess
    overhead and allows clean re-runs within the same session.

  - print() output and logging messages are captured via a custom
    QueueStream and QueueHandler. Both forward (tag, message) tuples to
    a thread-safe queue.Queue. The GUI drains this queue every 80ms via
    self.after() polling, producing live log output without blocking the
    UI event loop.

  - Script execution runs in a daemon thread. The UI remains responsive
    during long-running operations. The thread is daemon=True so closing
    the window terminates the process cleanly.

  - The MAPPING dict in Webi_Tabs_split.py uses export file paths as
    dict keys. After overwriting the path variables, MAPPING is fully
    rebuilt to avoid stale key references.


--------------------------------------------------------------------------------
STACK
--------------------------------------------------------------------------------

  Language        Python 3.10+
  Excel I/O       openpyxl 3.1+
  Data processing pandas 1.5+
  GUI             tkinter (Python standard library)
  ZIP handling    zipfile (Python standard library)
  Logging         logging (Python standard library)

  No external APIs. No database. No cloud dependencies.
  Runs entirely on local/OneDrive-synced files.


--------------------------------------------------------------------------------
WHAT THIS DEMONSTRATES
--------------------------------------------------------------------------------

  - Practical automation of a real, multi-step business process
  - Cell-level Excel manipulation with full style preservation (openpyxl)
  - Working around library limitations (ZIP manipulation, formula fallback)
  - Architecture decisions that protect manual work from being overwritten
    (REFRESH_ONLY pattern)
  - Building for non-technical users (GUI launcher, process documentation)
  - Production-level code practices: timestamped logging, duplicate detection,
    safe file handling, user-independent paths, inline documentation
  - Full written documentation: process manual, technical reference,
    optimisation report, launcher documentation — all delivered alongside
    the code


--------------------------------------------------------------------------------
FOLDER STRUCTURE
--------------------------------------------------------------------------------

  rapportering_aannemers.py       Main script — new period
  Aannemers_evaluatie_update.py   Update script — existing period
  Webi_Tabs_split.py              WebI export distribution
  Split_Fiches_met_opm.py         Per-contractor split (with comments)
  Split_Fiches_zonder_opm.py      Per-contractor split (without comments)
  launcher.py                     GUI launcher
  |
  docs/
    README.txt                    This file
    TECHNICAL_README_EN.txt       Full technical documentation (English)
    LAUNCHER_DOCUMENTATION_EN.txt Launcher technical documentation (English)
    Handleiding_v2.docx           Process manual (Dutch, for end users)
    Optimalisatiedocumentatie.docx Optimisation report (Dutch)


--------------------------------------------------------------------------------
CONFIGURATION
--------------------------------------------------------------------------------

All scripts are user-independent. Paths are built via Path.home() or
os.path.expanduser("~") and do not contain hardcoded usernames.

Before each reporting cycle, update the following:

rapportering_aannemers.py — CONFIG block (new period only):

  "semester"         e.g. "2026 1"       format: "YYYY [1|2]"
  "periode_label"    e.g. "2026/1"       format: "YYYY/[1|2]"
  "periode_start"    e.g. "2026-01-01"   ISO date
  "periode_einde"    e.g. "2026-06-30"   ISO date
  "versie"           e.g. "v1"           increment for update rounds

Aannemers_evaluatie_update.py — CONFIG block (update rounds):

  "versie"              e.g. "v4"
  "bestand_3_bestaand"  full path to the corrected master file

Webi_Tabs_split.py — two constants:

  SEMESTER = "2026 1"
  VERSIE   = "v1"

Split scripts — BRON_MAP (period-specific path fragment after SharePoint root)


--------------------------------------------------------------------------------
REQUIREMENTS
--------------------------------------------------------------------------------

  Python    3.10 or higher
  pandas    1.5 or higher
  openpyxl  3.1 or higher

  pip install pandas openpyxl

  Windows 10/11 with OneDrive sync active.
  tkinter is included in the standard Python Windows installation.


--------------------------------------------------------------------------------
CONTEXT AND CONFIDENTIALITY
--------------------------------------------------------------------------------

This project was built for a Belgian utility company. All client-identifying
information has been removed from this repository. File names, folder paths,
and configuration values shown in this documentation use generic placeholders.
The code itself contains no client data.

The business problem, technical approach, architecture decisions, and
documented outcomes are shared here as a portfolio demonstration.


--------------------------------------------------------------------------------
AUTHOR
--------------------------------------------------------------------------------

Mozart Mpia-Mu-Nzali
Senior Data & Analytics Consultant
linkedin.com/in/mozart-mpia-data-analyst-finance-consultant

Finance background (FP&A, business controlling, M&A) combined with hands-on
technical delivery in Python, Power BI, and AI automation. This project is
one example of applied automation work at the intersection of finance process
knowledge and technical execution.

================================================================================
