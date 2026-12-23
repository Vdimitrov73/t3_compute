# Changelog

All notable changes to T3 Compute are listed here, newest first.

---
## v1.6.7 — 2026-12-23
**Fixed**
- parse_t3_pdfs: multi-page PDF distributions are identified by header number
  and record date, keeping same-date distributions on separate pages apart
  while still merging repeated headers with matching number and date
- parse_t3_pdfs: cash and non-cash rows are read as dollars per unit in both
  RATE and PERCENT methods; only box rows use percentages in PERCENT mode, and
  a cash + non-cash total mismatch now emits a warning (Step 1 exit 2)
- parse_t3_pdfs: for XLS files (2024 and earlier), every non-cash amount now
  raises ACB, in both RATE and PERCENT files; the ACB helper and console
  summary fall back to `nonCashCapitalGains` when `_nonCashAmount` is absent
- build_assets: Step 3 rejects `--funds`, fails with exit 1 before writing
  assets when distribution JSONs or fund sheets are missing, validates ACB
  column A dates strictly, and writes asset files atomically (preserving the
  existing file on write failure)
- run_t3: `--funds` applies to Steps 1, 2 and 4 (Step 3 rejects it);
  `--step` exits nonzero when a step returns a nonzero code; HTML export
  applies the configured fund list and selected-fund date validation
- compute_t3: selected funds with missing or unparseable `recordDate` or
  `paymentDate` now fail with exit 1; invalid dates in unselected funds are
  still warned and skipped
- update_acb: Step 2 validates ACB column A dates with the shared strict date
  parser (Excel dates, `YYYY-MM-DD`, `YYYY-Mon-DD`), skips sheets with invalid
  dates and exits 2; blank F–J formula cells on Buy/Sell/ROC rows are no
  longer treated as manual overrides and are filled without touching styles

**Known limitations**
- Boxes 24, 30 and 33 are not reported
- Row insertion does not update references from other sheets
- Step 4 does not flag assets written with share balance warnings
- If Step 3 fails, Step 4 and HTML export still use the asset files from the
  last successful run
- `--all --funds` still needs distribution data for every configured fund,
  because Step 3 processes all of them

## v1.6.6 — 2026-12-22
**Fixed**
- parse_t3_pdfs: PERCENT-mode cash/non-cash conversion fixed in both the PDF
  and XLS Step 1 parsers, preventing cash capital gains from being
  misclassified as phantom distributions
- build_assets: stale `*_{year}.json` files in `assets/` are removed on
  Step 3 reruns, sanitized account-name collisions are detected and exit 1,
  and compute_t3 filters Step 4 to the configured funds
- update_acb: added `find_manual_overrides` so Step 2 detects and skips
  manually edited ACB formula cells instead of overwriting them; same-date,
  same-sign ROC rows are summed; missing JSONs or sheets now exit with
  warning code 2
- t3_gui: GUI fund filter inputs are upper-cased
- install/docs: minimum Python requirement raised to 3.10+, stale `xlrd`
  install hint corrected, and the ACB spreadsheet settlement-date requirement
  is documented

## v1.6.5 — 2026-12-22
**Fixed**
- configure_utf8_stdio (t3_colors) called from every entry point reconfigures
  stdout/stderr to UTF-8, preventing UnicodeEncodeError crashes when output is
  piped or redirected on Windows
- run_t3 --all and the interactive all-steps option stop at the first step
  returning warnings (no "All steps completed", no --export, non-zero exit)
- t3_gui: Run All stops on the first warning step; Step 3 no longer loops
  forever on the auto-answered input prompt when a fund/year is missing from
  account_periods.json — build_assets fails with exit 1 and a clear message
- update_acb: user abort at the year-boundary confirmation now exits 1
- account and distribution JSON files are written with explicit UTF-8 encoding
- compute_t3: corrected prerequisite message to "Run Step 3 (build_assets.py)"
- parse_t3_pdfs: support multi-page PDFs; case-insensitive RATE/PERCENT
  detection across all pages with component-sum sanity warning (exit 2);
  mode-based PERCENT cash/non-cash conversion; XLS column loop warns and
  continues on zero/blank totals instead of truncating later columns
- update_acb: atomic ACB workbook save via temp file + os.replace; on save
  failure the temp file is removed, the timestamped backup is restored and the
  step exits 1

**Changed**
- test_pipeline.py is now tracked in git
- pinned dependencies in requirements.txt and requirements-build.txt; setup.bat
  and build_exe.bat install from them; build_exe.bat bundles
  acb_worksheet_template.xlsx like CI
- documentation alignment: CLAUDE.md entry point and config path, README file
  table, docs/BUILD_EXE.md single --windowed CI build, GitHub release ZIP list

**CI / Testing**
- GitLab and GitHub workflows run test_pipeline.py -v before building the exe;
  GitLab test stage runs on branches, merge requests and tags; GitLab build
  uses explicit venv python paths instead of activate; GitLab release artifacts
  expire_in never; GitHub workflow adds permissions: contents: write

## v1.6.4 — 2026-11-02
- run_t3/t3_gui: locate the ACB template beside the exe first, then in the
  PyInstaller bundle, then the script folder — fixes first-run template copy
  in the Microsoft Store/MSIX build
- copy the template with exclusive-create mode so an existing
  acb_worksheet.xlsx is never overwritten, even in a race
- place a copy of acb_worksheet_template.xlsx in Documents\T3Compute at
  startup/setup, visible via the GUI's Open Config Folder button
- log startup template-copy failures quietly; show a warning only in the
  setup wizard, where the template is actually needed
- show a clear wizard warning when the template cannot be found or copied
- bundle acb_worksheet_template.xlsx inside the exe as a fallback

## v1.6.3 — 2026-11-01
- build_assets: accept any *.json distribution file — funds with digits in
  their ticker (e.g. TDB900) are no longer silently skipped during the
  prerequisite check or fund auto-discovery
- build_assets: warn when no account period covers a fund on a record date,
  instead of silently writing 0 shares for every account
- compute_t3: missing or non-numeric tax_rates values now raise a clear
  ValueError naming the required keys, instead of a raw KeyError
- parse_t3_pdfs: reject an invalid tax year (e.g. FY25) before creating
  any output folders

## v1.6.2 — 2026-05-23
- t3_gui: strip ANSI escape codes in _log_write() — fixes raw color
  codes appearing in GUI log when launched from PowerShell
- t3_gui: _run_worker now detects exit code 2 (warnings) and shows
  amber 'Completed with warnings' instead of green 'Completed ✓'
- run_t3: run_step returns 0 for success, 1 for warnings to support
  GUI status detection
- build_assets: use json.dumps() for string values in JSON writer to
  correctly escape quotes and special characters in account names
- parse_t3_pdfs: add explicit None → null check in to_json() serializer"

## v1.6.1 — 2026-04-06
- Fix: frozen .exe no longer spawns a background console window on launch
  (PyInstaller --windowed flag added to build)
- Fix: file/folder browser dialogs now save backslash paths on Windows
  (os.path.normpath applied to tkinter filedialog results in t3_gui.py)
- Fix: path separators in config.json written correctly as backslashes
  when using the Setup Wizard on Windows
- Fix: t3_colors.py guards sys.stdout None to prevent crash in windowed exe
  when running CLI flags (e.g. --all --export) from a terminal

## v1.6.0 — 2026-04-06
- Added: Windows GUI (t3_gui.py) — Tkinter shell replacing the
  interactive CLI menu; all pipeline logic unchanged
- Added: SetupWizard GUI dialog — 4-page visual replacement for
  the CLI first-run wizard; doubles as an edit dialog for existing config
- Added: run_t3.py --gui flag to launch GUI from source install
- Changed: frozen .exe now launches GUI by default instead of CLI menu
- Added: T3 HTML export — generates a CRA-layout T3 slip per brokerage
  account, styled with the official 5-column grid, bilingual labels,
  and print-ready page breaks
- Added: generate_t3_html() in run_t3.py — recomputes T3 from source
  JSONs at export time; never reads stale results
- Added: --export CLI flag — generate T3 HTML after --step 4 or --all
- Added: --funds filter for export — e.g. --export --funds VBAL generates
  T3_2025_VBAL.html matching the exact slip TD sent for that fund only
- Added: GUI Export T3 HTML button — respects year and funds override
  fields; opens generated file in browser automatically
- Added: Session guard in interactive menu — E (Export) only appears
  after Step 4 completes successfully in the current session; stale
  results files from prior runs do not unlock it
- Added: Session state captures exact year and funds used in Step 4
  so E exports the identical selection without re-prompting

## v1.5.1 — 2026-03-31
- Removed: `broker_rounding` config option and all LRM code — accumulate
  mode with fund-boundary rounding is now the only mode. Results match
  broker T3 slips across all tested brokers (TD DI, Wealthsimple, Disnat)
  for both 2024 and 2025 data. No config changes required — the key is
  simply ignored if present in older configs.
- Fix: cross-fund float accumulation corrected — each fund's subtotal is
  now rounded to 2dp before being added to the account total, eliminating
  a $0.01 discrepancy when the same box appears in multiple funds
  
## v1.5.0 — 2026-03-28
- Added: ANSI colour output for all interactive menus
- Fix: PERCENTAGE-method ETFs (ZCN, etc.) dominant component rounded to 5dp
- Fix: genuine_constraint guard prevents LRM from firing on PERCENTAGE funds
  whose components already sum to the cash total, eliminating penny adjustments
- Fix: SAFE_LRM_THRESHOLD (0.05) — LRM skipped when no component is near the
  rounding midpoint, preventing false corrections on clean distributions
- Per-unit precision in breakdown lines: 4dp -> 5dp

## v1.4.9 — 2026-03-26
- Change: `broker_rounding` default set to `true` (largest_remainder method)
  for all new installations and for users without a `broker_rounding` key in
  their config. This matches the observed behaviour of Canadian brokers for
  2025 PDF-based CDS data.
- Note: users processing 2024 or earlier (XLS-based CDS data) should set
  `"broker_rounding": false` in config.json for closer accumulate-mode results.

## v1.4.8 — 2026-03-22
- Fix: year and fund overrides in interactive mode no longer carry over
  into subsequent menu iterations (pressing Enter now correctly resets
  to config default)
- Fix: Box 50/51 and Box 32/39 now computed from rounded intermediate
  values at each step, eliminating a $0.01 cascade error on derived boxes
- Fix: Step 4 (Compute T3) now supports --funds override, matching
  steps 1–3 behaviour
- Fix: interactive menu option labels aligned for consistency

## v1.4.7 — 2026-03-18
 - Fix: use FOLDERID_Documents to bypass MSIX filesystem virtualization

## v1.4.6 — 2026-03-13
- Fix: GitLab CI YAML syntax error in release job

## v1.4.5 — 2026-03-13
- Fix: GitLab CI release job failing to attach artifacts

## v1.4.4 — 2026-03-13
- GitLab set as primary repository; GitHub remains as mirror
- Added GitLab CI workflow (equivalent to GitHub Actions build)

## v1.4.3 — 2026-03-12
- Fix: ACB spreadsheet default path in setup wizard now points to
  base_dir (e.g. Documents\Tax Documents) instead of AppData

## v1.4.2 — 2026-03-12
- Fix: config files now stored in %LOCALAPPDATA%\T3Compute\ for
  .exe and MSIX users so they persist across relaunches
- Python and setup.bat users are unaffected — no behaviour change

## v1.4.1 — 2026-03-12
- Fix: "Done" message in update_acb.py now always prints before exit
- Fix: clean_dist() no longer overwrites nonCashCapitalGains from XLS path
- Fix: standardized output_txt filename across all steps
- Fix: transfer date in setup wizard now validated with date.fromisoformat()
- Fix: menu box alignment in interactive mode

## v1.4.0 — 2026-03-12
- Added: first-run setup wizard — guides users through creating all
  config files on first launch; no manual JSON editing required
- Wizard covers tax year, base folder, ACB path, fund tickers,
  and brokerage account periods including mid-year transfers

## v1.3.6 — 2026-03-12
- Fix: Option B download link corrected to point to source ZIP

## v1.3.5 — 2026-03-12
- Fix: Option B instructions updated to reference source code ZIP

## v1.3.4 — 2026-03-12
- setup.bat added as explicit release asset in GitHub Actions workflow

## v1.3.3 — 2026-03-12
- README improvements

## v1.3.2 — 2026-03-12
- Release ZIP now bundles exe with config templates, ACB template,
  README.FIRST.txt, README.md, and BUILD_EXE.md

## v1.3.1 — 2026-03-12
- setup.bat added as downloadable asset in CI release workflow

## v1.3.0 — 2026-03-12
- Added: GitHub Actions CI/CD workflow — builds and releases .exe
  automatically on version tags
- Added: setup.bat — double-click to install Python dependencies
- Added: BUILD_EXE.md — explains SmartScreen warning and how to
  build the .exe yourself from source

## v1.2.5 — 2026-03-11
- Added: XLS format parsing for CDS statements from 2024 and earlier
  (CDS switched from XLS to PDF starting with the 2025 tax year)

## v1.2.2 — 2026-03-11
- Improved warning and error handling across all pipeline steps

## v1.2.0 — 2026-03-11
- Fix: partial phantom ROC handling corrected
- Fix: duplicate ROC row insertion now detected and skipped
- Fix: share balance calculation after Step 4 corrected
- Added: formulas and dropdowns to ACB worksheet template

## v1.0.0 — 2026-03-10
- Initial public release
- Supports CDS T3 PDF format (2025+)
- Computes T3 boxes 21, 23, 25, 26, 32, 34, 39, 42, 49, 50, 51
- Supports multiple brokerages and mid-year account transfers
