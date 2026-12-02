# Changelog

All notable changes to `dpia100.ps1`, `dpia100.bat` and `dpia100.html`. Newest first. Format based on
[Keep a Changelog](https://keepachangelog.com/). Releases are numbered from v1.0.0 (tag `vX.Y.Z`,
zip on the GitHub Releases page); older entries are dated.

## v1.5.1 (2026-12-02)

Empty CSV templates. This is also the first release with inzetregels: v1.5.0 was not released on its own,
so its changes are part of this release: see the v1.5.0 section of
[docs/CHANGELOG.md](https://github.com/japie06/dpia100-converter/blob/main/docs/CHANGELOG.md).

### Added
- **CSV templates** on the page: step 1 has two buttons, *Rubriekmutaties* and *Inzetregels*, that download
  an empty CSV with only the column headers (`mutaties.csv`, `inzetregels.csv`; Windows-1252, `;`, CRLF, so
  Dutch Excel opens them in columns). The same files are in `sjablonen/` in the repo, linked from the README.
  The headers are the ones the mapping finds for every field. Page only; the script is unchanged.

### Changed
- The release zip no longer contains CSV files: `voorbeeld.csv` stays in the repo and the README.

## v1.5.0 (not released separately, part of v1.5.1)

Inzetregels (gegevenssoort IZ).

### Added
- **Inzetregels CSV** (decision 21), in the script and the page. A CSV without a Rubriek column but with a
  Functie and an OE sleutel column is an inzetregels CSV, shaped like the HR Core Inzet tab: one row per
  regel with Pers. Nr, Dienstverband, OE sleutel, Functie, Datum vanaf and the values Soort inzet, Uren
  and Datum t/m. Each filled value gives one record (P01123, P01124, P01126, in that order); an empty cell
  leaves the value unchanged. Power BI headers (`Pers.nr.`, `Dvb`, `OU_Key`, `Functie code inzet`,
  `Startdatum`, `Einddatum`, `Uren per week inzet`) are recognised; other columns, also *Ind. Afw.*, are
  ignored. The console prints `CSV kind`, the page shows *soort bestand* and an inzet preview.
- **IZ Object_id** (decision 22): pers 6, dv 4, OE sleutel 11, functie 8 and Datum vanaf as `d-M-yyyy` in
  11, right-aligned, byte-identical to the Excel tool. Datum vanaf is also the ingangsdatum.
- Checks: Dienstverband required and not 0; OE sleutel digits only, 1-10, not 0; Functie 1-7 characters
  without spaces, Windows-1252; Datum vanaf a date; Uren, Soort inzet and Datum t/m checked as their
  standard rubriek (decision 20); Datum t/m not before Datum vanaf; a row that changes nothing is an error.
- A CSV with only an OE code column stops and explains that the key needs the OE sleutel. A CSV without
  value columns stops. A missing-columns message for a CSV without a Rubriek column names the inzetregels
  columns.
- An IZ rubriek in a rubriek CSV is an error that points to the inzetregels CSV (decision 23).
- A functie of digits only that does not start with 0 gets one grouped warning: Excel drops leading zeros
  when it opens a CSV, and Beaufort rejects a functie that does not match exactly (probe P10-6, PI_0802).

### Changed
- Standard rubrieken refreshed from the Beaufort export of 27-11-2026: 4,243 instead of 4,227. Seven new
  standard DV rubrieken (P03420-P03423, P05031, P13295, PI0453) and the nine IZ rubrieken P01121-P01129;
  nothing removed or changed. The table now holds PS, DV and IZ (decision 17).

### Tools
- `convert-rubrieken.ps1`: `-OnlyScope` keeps PS, DV and IZ. Handles a page break inside a rubriek (in its
  detail block, or between the code and the columns of its record line), a column header overprinted by
  text of the previous page, and an omschrijving that wraps over more than one line. A page footer without
  a column header within 25 lines stops the cleaner, so no rubriek is dropped silently.
- `update-standard-rubrieken.ps1` accepts gegevenssoort IZ.

### Tests
- `tests/rubrieken`: a synthetic IZ rubriek (ZZ0009) and the cases `page-break-in-block`,
  `page-break-in-record` and `err-page-break-without-header`.
- `make-probes.ps1 -Inzet`: Beaufort probe round 6 (P10) for inzetregels, results in `findings.md`.
  `-Web -Inzet` (W08, round 6c): an inzetregels CSV through the page's core.
- Cases `ok-inzet-*`, `err-inzet-*` and `err-iz-rubriek-in-normal-csv`; `ok-inzet-reference-excel-tool`
  holds two real Excel-tool IZ records (pers_nr replaced). Unit tests (`describe('inzetregels')`), a UI
  test with the exact download bytes, an inzet share of about 25% in `differential.ps1`, and the demo
  files `5-inzet-fouten.csv`, `6-inzet-meldingen.csv` and `bestand-inzet-*.csv`.
- The web harness writes control characters in every error value as `<line break/tab>`, so a multi-line
  value no longer splits a console line (found by the differential test).
- Headless Edge no longer runs with `--dump-dom`: in an interactive terminal it printed the whole harness
  page into the console. The test helper now stops that Edge itself once the result is in.
- Probe round 6 (2026-11-27): the IZ records work in Beaufort; results in `findings.md`.

## v1.4.1 (2026-11-05)

Fixes from the code review of v1.4.0. Completes the #14 fix for leading-decimal amounts.

### Changed
- A leading-dot amount (`.50`, `-.50`) in a **standard numeric** rubriek is written as `0.50` / `-0.50`
  and reported; before, it gave an error although it is a valid number. For an **eigen** rubriek it is
  written as typed with a warning (decision 8, warn don't block): before, it passed without a message.
  Beaufort was not probed with a leading dot.
- The report line for rewritten values now reads "Date, time or number written in the shape of the
  rubriek" (page: *Datums, tijden en getallen aangepast*).

### Fixed
- Delimiter detection was slow on a header with an unclosed quote: it re-split the growing header for
  every following line (quadratic in the file size). It now counts quotes per line.

### Tests
- `run-tests.ps1` starts the extra harness page only for `page-version`, `page-rubrieken` and
  `page-1252-table`, not for `page-security` or `page-smoke-*`.
- `make-probes.ps1` lists the second P07k record in `index.txt`.
- Case `ok-amounts-leading-dot`, unit tests, differential values and demo rows for the leading dot.

## v1.4.0 (2026-11-04)

Two fixes from the review of the open issues, and probe rounds 4 (runs 3 and 4) and 5 in Beaufort, which
settle the open questions about special characters, short rubriek codes and keys.

### Changed
- A leading-decimal amount (`,50`, `-,50`) is written as `0.50` / `-0.50` and listed with the other comma
  conversions (decision 8; reported in a `;` file, a warning otherwise). Before, it was written as typed
  without a message for an eigen rubriek, and a numeric rubriek rejected it at processing (PI_2229); a
  standard numeric rubriek gave an error (#14).

### Fixed
- Delimiter detection no longer counts delimiters inside quoted header names, and follows a quoted name
  onto the next line. A header such as `"Waarde (bedrag, uren, tekst, ...)";...` with more commas inside
  quotes than semicolons was taken for a comma file and stopped with a mapping error (#17).

### Documentation
- Beaufort probe round 5 (2026-11-04): a rubriek code shorter than 6 characters is processed left-aligned,
  as the converter writes it, and right-aligned (#25). A PS rubriek with a DV key is processed on the person
  and the dienstverband is ignored (#2). All ASCII punctuation and an accent in position 50 are stored as
  sent (#1). No change to the converter.
- Beaufort probe round 4 run 3 (2026-11-04, text rubrieken with history, #21): `€`, curly quotes,
  dashes and the other characters 0x80-0x9F and 0xFF are **stored correctly**; only the processing report
  leaves them out (#20). README, `field-layout.md` and `tests/beaufort/findings.md` no longer call them
  unverified. Keys, dates, the 50-character cut and an empty Waarde were also stored as intended. A value
  too long for a numeric rubriek is rejected at processing with PI_0637, which confirms the Lengte rule
  of decision 20. Run 4 (probe W07): a minus sign does not count towards the Lengte (`-9.99` fits N 4,2),
  as decision 20 already assumed.

### Tests
- `run-tests.ps1 -Filter page-*` failed `page-version`, `page-rubrieken` and `page-1252-table`: without a
  selected case the Edge harness did not run, so these checks read an empty result. The runner now runs the
  harness without cases when needed, and the page checks always read the page with the real standard
  rubrieken table, never one with a case's extra rubrieken.
- Cases `ok-delimiter-quoted-header` (#17) and `ok-amounts-leading-decimal` (#14), with unit tests.
- Probe round 5 in `tests/beaufort/make-probes.ps1`: P09 short rubriek code left- and right-aligned (#25),
  and every raw record gets its own ingangsdatum, so P04-7 (#2), P01 and P03-5 (#1) can be checked in the
  history after processing. One file: `-Only P01,P03-5,P04-7,P09`.
- Unit tests of the page core pin the confirmed Beaufort findings: every defined character 0x80-0xFF is
  accepted and written as its byte; a minus sign and leading zeros do not count towards a numeric length;
  50 characters are kept whole and longer values keep the first 50; spaces around keys are trimmed and dv
  `0` gives a PS key; S of V and codes in any case; `;` and `"` inside a value; a tab is rejected; 187
  bytes + CRLF per line with every field at its maximum.

## v1.3.0 (2026-10-30)

Changes after reviewing the source of the official Excel tool and the Beaufort rubrieken export (owner
decisions). Script and page alike.

### Added
- **Standard rubrieken** (decisions 17-20). The 4,227 standard PS/DV rubrieken of Beaufort (export of
  function 210006, 30-10-2026) are built into the script and the page, with the attributes a customer
  cannot change. The console and the page show the count and the export date. For a standard rubriek:
  - a **Dienstverband** that does not fit is an error: a DV rubriek needs one (empty or `0` gave a PS key,
    which Beaufort rejects), a PS rubriek may not have one (decision 18);
  - an **S of V** the rubriek does not allow (stam only or variabel only) is an error (decision 18);
  - a rubriek **blocked for indirect mutation** (Blok ind mut = J) gets a warning: Beaufort does not import
    it through DPIA100 (decision 19);
  - the **Waarde is checked by type** (decision 20): a numeric value must be a number that fits the
    rubriek's digits and decimals (`12.345` in a 2-decimal rubriek is an error, Beaufort would store
    12,34); a date is written as `dd-mm-yyyy` and a time as `hh:mm` (type T) or `hh:mm:ss` (type U), which
    is reported; anything else is an error; a text value is written as typed and may not exceed the
    rubriek's length.

  Any other code is an eigen rubriek: allowed without a message and checked as before. Supplying eigen
  rubrieken is #24.
- Productiesoort **COR** is accepted, next to NOR (decision 11).
- Warning for an **empty Waarde**, which deletes the current value in Beaufort (decision 16). One warning
  lists the rows. Before, an empty value was written without a message.
- Warning for a Waarde of an eigen rubriek that looks like a **date not written as dd-mm-yyyy**
  (`1-11-2026`, `1/11/26`, `2026-11-01`, `1.11.2026`) or a **time in neither hh:mm nor hh:mm:ss** (`8:30`,
  `8:30:00`) (decision 16). Values are still written as typed. A date with dots used to pass silently.
- `tools/update-standard-rubrieken.ps1` writes the standard rubrieken into both files from a new export;
  `tools/convert-rubrieken.ps1` (the cleaner it uses) also outputs Stam and Var.

### Changed
- A standard **text** rubriek gets its value exactly as typed: no comma -> dot conversion and no amount,
  date or time warnings (decision 20). The comma message says so: "a text rubriek that is not a standard
  rubriek gets the dot too".
- Rubriek codes stay 1-6 characters, left-aligned, as in v1.2.0: the export has real shorter codes
  (`SETKB`, eigen `E0010`). The alignment is not yet probed in Beaufort (#25).

### Tests
- New cases `ok-standard-rubrieken`, `ok-standard-blok`, `err-standard-keys`, `err-standard-waarde`,
  `ok-rubriek-short`, and `ok-/err-standard-time` with the new case file `extra-rubrieken.txt` (test-only
  T and U rubrieken). New page check `page-rubrieken`: the table is the same in script and page.
- The differential test mixes in standard rubrieken with fitting and unfitting keys and values.
- `tests/rubrieken/run-tests.ps1` (cleaner and generator on a synthetic export) runs in CI.
- New `tests/demo`: CSV files that show every error, warning and report line, with a remark column, for a
  visible check and to show users. Made by `make-demo.ps1`; `check-demo.mjs` lists any message of the page
  core that no demo file shows. Not in CI.

### Documentation
- `field-layout.md`: new *Excel tool* section (how it built each field, its bugs); positions 149-178 are
  the productiesoort padding, not a field; the Object_id widths of BG, LV, SD and IZ from the tool's
  source (unverified); procescode and rubriek have length 3 and 6 in the PDF, no alignment; rubriek type H
  has no effect; `NULL` is written as typed.
- The round 4 finding that Beaufort drops `€`, curly quotes and dashes (0x80-0x9F, 0xFF) is now marked
  **unverified**: the Beaufort GUI accepts these characters when typed. They stay accepted; retest in #20.
- `docs/rubrieken-export.md`: the rubrieken export, what is taken from it and how to refresh the list.
  README: new section *Standaardrubrieken*. `field-layout.md`: *Standard rubrieken* and the Waarde rules
  per type. `docs/privacy-en-beveiliging.md`: the page contains the standard rubriek codes, no personal
  data. `tests/beaufort/findings.md`: P02748 (round 1-2, PI_2250) is gegevenssoort V1, not DV; the length of
  a numeric rubriek includes the decimal point and the decimals (Beaufort GUI: N 4,2 rejects `12,34`).

## v1.2.0 (2026-10-30)

### Added
- **Web version `dpia100.html`** (decision 15): one self-contained page that does what the script does,
  without a console and without installing anything. It works offline from the release zip or a network
  share, and is published on GitHub Pages (<https://japie06.github.io/dpia100-converter/>) for every
  release. The interface is Dutch:
  - Step 1: drop or choose the CSV.
  - Step 2: the check, with the column mapping, every error with a fix hint, warnings, and a preview of
    the records.
  - Step 3: procescode, creatiedatum and creatiegebruiker. With warnings, a checkbox replaces typing `Y`.
  - In Edge and Chrome, *Opnieuw controleren* re-reads the CSV after it was fixed in Excel.
  - The file is saved through a save dialog where available, or as a download otherwise. After a
    download the page warns that Edge may name a second copy `… (1).txt`.
  - *Onthoud* stores the procescode and user name in the browser; nothing from the CSV is ever stored.
  - Same rules and byte-identical output as the script. The page cannot rename an old output file
    (decision 10); it writes nothing until the user saves, and refuses a file name that does not start
    with `DPIA100` (decision 12).
- Privacy guardrails for the page:
  - A Content Security Policy that allows no network access and only the page's own hashed inline blocks.
  - Trusted Types.
  - No external resources.
  - A test (`page-security`) that rejects network, navigation and code-from-string APIs in its scripts.
  - Explained for IT and privacy officers in `docs/privacy-en-beveiliging.md`.
- Tests: `tests/run-tests.ps1` runs every case also on the page, in headless Edge (`-Engine edge`), plus
  checks of the CSP, the version, the Windows-1252 table and a smoke test of the real page (CRLF and LF).
  `tests/web/differential.ps1` compares the script and the page on random CSV files.
  `tests/web/update-csp.ps1` rewrites the CSP hashes after a change.
- Developer test tooling for the page, with Node.js (#19): `npm test` runs unit tests of the core
  (`node:test`) and UI tests with Playwright in the installed Edge, with the file input and Blob download
  as the primary route and the open and save dialogs stubbed. CI runs it in a separate `web` job.
- The *Privacy en veiligheid* section of the page is collapsed by default; the link in the header opens it.
- Beaufort probe round 4 for the web app: `tests/beaufort/make-probes.ps1 -Web` writes one probe CSV and
  lets the page make one import file from it (`DPIA100_web-probes.txt`). Run 1: all 151 records imported
  and processed. Each row now has its own ingangsdatum, so stored values can be checked.
- Documented from probe round 4: Beaufort drops the characters 0x80-0x9F and 0xFF (`€`, curly quotes,
  dashes, `…`, `ÿ`) without a message. The README now advises plain characters; what the converter
  should do is open in #20. Extra decimals are not rounded up (`12.345` became 12,34).
- CI runs the web tests and the differential test, checks the page version on a release tag, adds
  `dpia100.html` to the zip and deploys it to GitHub Pages.

### Fixed
- A first data row starting with `#` (for example an Excel `#N/B` in the first column) was dropped
  without a message: `ConvertFrom-Csv` read it as a `#TYPE` line. It is now validated like any row. Test
  `err-hash-first-row`.
- When the header had as many of two delimiters (for example 6 `;` and 6 `,`), PowerShell 7 chose one at
  random on each run. Ties now go in the fixed order `;`, tab, `,` (what Windows PowerShell 5.1 already
  did). Test `ok-delimiter-tie`.

## v1.1.0 (2026-10-29)

### Added
- `voorbeeld.csv`: an example input file, included in the release zip and shown in the README. Test case
  `ok-voorbeeld` keeps it valid.

### Changed
- The CSV is checked before the three questions (decision 14, #11). On errors the script stops right
  away, without asking procescode, creatiedatum and creatiegebruiker. Without errors it prints
  `[OK] N row(s) checked, no errors found.`, lists any warnings, asks the questions, and then asks the
  `Y` confirmation for warnings (`Create the file anyway, with the N warning(s) above?`).
- Test runner: `expected-output.txt` lines must now appear in order, a new `unexpected-output.txt` lists
  lines that must not appear, and a failure case without `answers.txt` must stop before the prompts.
  New cases `ok-order-no-warnings` and `ok-order-warnings`; the `err-warnings-*` cases check the order.
- The output file is written next to the input CSV and named after it: `mutaties oktober.csv` gives
  `DPIA100_mutaties oktober.txt` in the same folder (decision 13, #10). It used to be `dpia100.txt` in
  the working directory, which after a drag-and-drop onto the `.bat` was an unpredictable folder. Users
  who looked for `dpia100.txt` in a fixed place now find the file next to their CSV. An explicit
  `-OutputTxtPath` works as before. The stale-file protection (`.old`) applies to the new name.
- The input and output paths are printed up front (`Input file`, `Output file`), before the encoding and
  delimiter lines. The `[SUCCESS]` line puts the path on its own line, so a long path stays readable.
  Test cases `ok-output-default` and `err-output-default`; the test runner has a new
  `default-output` marker to run a case without `-OutputTxtPath`.
- The prompts are spelled as correct Dutch: `Creatiedatum` and `Creatiegebruiker` (were `Creatie datum`
  and `Creatie gebruiker`), also in the related warnings. Header matching is unchanged: a CSV header
  `Ingangs datum` or `Mutatie waarde` is still recognised.
- README rewritten for less technical users: an *Installeren* section (download, unblock, unzip), an
  example of the console window and of `voorbeeld.csv`, an explanation of *Column mapping*, a simpler
  section on amounts, and Dutch spelling fixes.

## v1.0.0 (2026-10-28)

First numbered release.

### Added
- The version is shown in the start banner (`=== Beaufort DPIA100 Generator v1.0.0 ===`).
- MIT license.
- GitHub Actions: the regression suite runs on PowerShell 5.1 and 7 for every push and pull request.
  A `v*` tag publishes a GitHub Release with a zip of `dpia100.ps1`, `dpia100.bat`, `README.md` and
  `LICENSE`.
- README: download from Releases, unblocking a downloaded zip, and a note that the project is not
  affiliated with Visma/Raet.

### Changed
- Republished as the public repository `dpia100-converter` with a fresh history. Personal data was
  removed from examples and tests, and the Visma/Raet PDFs are no longer included.

## 2026-10-28 (amount warnings)

### Added
- The CSV delimiter decides the number notation (decision 8). In a `;` file (Dutch Excel) the comma is
  the decimal sign: `12,50` and `1,234` become `12.50` and `1.234` and are only reported, without a
  confirmation prompt. In a `,` file (English Excel) the dot is the decimal sign: `3.250` passes without
  a warning, and `1,234` is written as typed with a thousand-separator warning. A tab file keeps
  warning in both directions. Tests: `ok-amounts`, `ok-amounts-delimiter-comma`,
  `ok-amounts-delimiter-comma-decimals`, `ok-amounts-delimiter-tab`.

### Changed
- Amounts that Beaufort may read differently are no longer rejected but give a warning, because the
  rubriek may be a text rubriek (decision 8, based on Beaufort probes P08): `3.250`, `12.345`,
  `1.234,56`, `1,234.56`, `1.234.567` are written as typed; `1,234` becomes `1.234` with a warning.
- The comma -> dot conversion (`12,50` -> `12.50`) is kept and now always listed (see Added).
- With warnings (including truncation), the script asks `Create the file anyway?` before writing. Only
  `Y` continues; anything else, also end of input, cancels without a file (decision 3).

### Fixed
- A date with dots in Waarde (`1.11.2026`) was rejected as an amount with a thousand separator.

## 2026-10-28

### Fixed
- Ingangsdatum and the creatiedatum prompt now accept `2026-11-01` and `01112026`, as documented.
  `Test-And-ParseDate` passed an untyped array to `TryParseExact`, so PowerShell picked the
  single-format overload and no format ever matched. Only the regex fallback (day-month-year with
  separators) worked.
- `dpia100.ps1` ended in a lone CR without LF, which made git treat it as a binary file.

### Added
- The output file name must start with `DPIA100` (any case); otherwise Beaufort does not find it.
  Another `-OutputTxtPath` name stops the script before any prompt, and an existing file with that name is
  left alone (not renamed to `.old`). Decision 12.
- Git repository with `.gitattributes` (test fixtures stored as raw bytes) and `.gitignore`.
- Regression suite `tests/run-tests.ps1` with 43 cases in `tests/cases`, run on PowerShell 5.1 and 7.
  It covers Dutch special characters (accents, `€`, curly quotes, dashes) in every input encoding,
  letters typed with combining accents, and characters outside Windows-1252 (`ĳ`, `Ł`, `ş`, emoji).
- Beaufort probe generator `tests/beaufort/make-probes.ps1` (special characters, file format, amounts) and
  results sheet `tests/beaufort/findings.md`. All probes that can share a file go into one file,
  `DPIA100_probes.txt`; only the LF line-ending probe is a separate file. Round 1 results are recorded.
- Project documentation: `README.md` (Dutch user guide), `CLAUDE.md` (agent/developer notes),
  `docs/CHANGELOG.md`, `field-layout.md`.

### Changed
- `CHANGELOG.md` moved to `docs/`.
- The Waarde TODO about date values is replaced by an owner decision: no forced format on Waarde.
- Amount handling (comma -> dot, thousand-separator rejection, decision 8) is marked as unconfirmed
  (TODO) until Beaufort probes P08 are done.

## 2026-10-21 (documentation in script)

### Added
- `.NOT_IN_CURRENT_SPEC` section in the script header covering:
  - other object types (BG, IZ, IP, LV, SD, ZG, ZT);
  - verrekenperiode and JWP;
  - the rubriek lookup with per-type Waarde formatting;
  - the undocumented positions 149-178.

### Changed
- Comments on the NOR-only decision, the PS/DV assumption, the object_id build and the verrekenperiode
  now say these are limits of the current spec that may be lifted later.
- Positions 149-178 are no longer called "externe referentie"; neither PDF describes them.

## 2026-10-21

### Added
- Rejects Waarde amounts with a thousand separator (`3.250`, `1.234,56`, `1,234.56`). Beaufort would
  read `3.250` as 3.25.
- Prints the column mapping (field ← CSV header) on every run.
- Aborts if one CSV column is matched to more than one field.
- After any failed run, an existing output file is renamed to `<name>.old` so a stale file cannot be
  imported. A successful run reports when it replaced an existing file.
- Stops early with a clear message when PowerShell runs in Constrained Language Mode (AppLocker/WDAC).
- `TODO` for date values in Waarde (passed through as typed).

### Changed
- The script now parses the header row itself. Empty or duplicate header names (for example a header
  ending in `;;`) are made unique, so Windows PowerShell 5.1 and PowerShell 7 behave the same.
- Header patterns of 1-2 characters (`Dv`) must match the whole header. Before, `Advies` was matched
  as Dienstverband.
- Productiesoort: only `NOR` is accepted. `JWP` is rejected because the verrekenperiode is not
  implemented.
- Field labels are consistent in all messages: Rubriek, Pers. Nr, Dienstverband, S of V, Mutatiewaarde,
  Ingangsdatum, Productiesoort.
- The script file is saved as UTF-8 with BOM and CRLF, so Windows PowerShell 5.1 reads it correctly.
- Extra header patterns: `Persoonsnummer`, `Dienstverband`, `Dv`, `Mutatiewaarde`, `Productiesoort`,
  `Productiecode`.

### Removed
- Unused `-Encoding` parameter. Output is always Windows-1252.

## 2026-10-07

### Added
- Reads the CSV as raw bytes with encoding detection (UTF-8/UTF-16 BOM, strict UTF-8, otherwise
  Windows-1252), so Windows PowerShell 5.1 and PowerShell 7 read the same file the same way.
- A strict Windows-1252 encoder: characters outside Windows-1252 are reported instead of written as `?`.
- Waarde is normalized to NFC; line breaks, tabs and control characters are rejected.
- Completely empty rows are skipped and counted.
- The console window stays open on exit (`Press ENTER to close`) unless `-NoPause` is passed.
- Catch-all for unexpected errors with a readable message.

### Changed
- Pers. Nr and Dienstverband must be digits only. Before, non-digits were stripped silently
  (`1234.0` became `12340`). A Dienstverband of all zeros counts as empty (PS record).
- The file picker now appears when no input file is given. The input path no longer has a default.
- The output path works for both relative and absolute `-OutputTxtPath`; the full path is printed.
- The input file is read with `-LiteralPath` and shared read access, so it can stay open in Excel.
- The validation error table has a fixed width, so it also prints with redirected output.
- `dpia100.bat` passes `-InputCsvPath "%~1" -NoPause` to avoid a double pause prompt.

### Verified
- Output for a 5-record sample (pers_nr lengths 2-6) is byte-identical to the official Excel tool.

## Initial version

- CSV to fixed-width `dpia100.txt` (187 characters, Windows-1252) for PS and DV mutations.
- Delimiter detection (`;`, `,`, tab), column-order independent header matching.
- Prompts for procescode (default `CMT`), creatiedatum (default today) and creatiegebruiker.
- Validation of all rows with a combined error report; abort without output on any error.
- Waarde truncated to 50 characters with a warning; Dutch decimal comma converted to a dot.
