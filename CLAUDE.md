# Notes for Claude sessions on this repo

Read README.md first: it maps every button to its macro, Excel module, file and update macro.

## How work flows

- The user runs these macros in Excel on Windows (`XMaster.xlsm`); Claude cannot run Excel
  or compile VBA. Check logic with a Python port against the user's sample files, and say
  plainly what was and wasn't tested.
- Push changes to `claude/tender-ramanujan-047vzz` (the only branch, and the one the Update
  buttons read). The user pulls a change by clicking that module's **Update** button.
- Changes to `Updater.bas` need a manual paste into the **Updaters** module; say so.
- The user reports results with screenshots. Ask for the Immediate window (Ctrl+G) output if
  temporary `Debug.Print` logging is needed, and remove the logging afterwards.

## Code rules

- **Every module is self-contained,** with one deliberate exception: the recovered
  importers. RCPTImport holds the RCPT analysis as `Public Sub RCPTAnalyzeLog` and
  NTBuild492 holds the NT492 analysis as `Public Sub NT492AnalyzeLog`; RCPTRecovered and
  NTBuild492Recovered only read their file and name the sample, then call
  `RCPTImport.RCPTAnalyzeLog` / `NTBuild492.NT492AnalyzeLog`. Analysis changes go in
  RCPTImport / NTBuild492 only (arriving with their Update buttons). If a shared routine's
  arguments change, tell the user to click both Update buttons.
  Second exception: the two graph modules. Either graph button takes `graph` and `bargraph`
  tags alike and hands each tag to `LineGraph.BuildLineGraph` or `BarGraph.BuildBarGraph`
  (both `Public`, same arguments). If those arguments change, update both modules. Otherwise no module calls
  into another; helpers are `Private` and copied where needed (e.g. `NiceScale`, `IsNum`,
  `CellText` in both graph modules). Only button macros, the two shared analysis routines and the two graph builders are
  `Public`.
- **VBA is case-insensitive.** No two names in a procedure may differ only by case
  (`eh`/`eH` broke a compile), and no name may be a keyword in disguise (`oR` = `Or`).
  Before pushing, scan each procedure for case-insensitive duplicate declarations.
- `VBA And` does not short-circuit: never compare a cell that may hold an error value
  (`#N/A`) directly; use `IsNum` / `CellText` / `IsBlankValue`.
- No success message boxes for the graphs, updaters or NT492 (errors only). RCPT keeps its
  per-import summary.
- Excel module names equal file names (BarGraph, LineGraph, RCPTImport, RCPTRecovered,
  NTBuild492, NTBuild492Recovered); keep the button macro names stable so existing button assignments work.
- Graph settings are fixed cells on the Buttons sheet (no header search, by the user's
  choice), the same column for the same setting in both graphs: row 6 = Bar Graph, row 10 =
  Line Graph; A scheme, B width, C labels, D label size, E legend on/off, F legend overflow,
  G logo position, H logo width; Line only: I line, J marker size, K line width (table in
  README). If the user moves them, update the constants.
  A graph's own override rows (setting name in the tag column, value to its left, inside
  the graph's rows) win over these cells: every reader goes through `SettingValue`.
  Both graphs export a PNG of each chart to the fixed folder `FIG_DIR` (user's choice), and take logos from the fixed folder `LOGO_DIR`.
- Numbers written into worksheet formulas go through `Num()` (locale-safe decimal point).

## Domain notes

- TTi logger CSVs: `#TimeStamp,Volts,TimeStamp,Amps,...` (also a 9-column layout and Test
  Bridge "recovered" exports, where headers may label every channel Volts or name one
  column more than the rows hold; the recovered readers therefore always take Volts from
  field 2 and Amps from field 4). Rows with blank
  readings are skipped. Switch-on/off transients (a reading between levels) must not be taken
  as initial or final currents.
- RCPT (ASTM C1202): 60 V, 6 h, charge in coulombs; a file may contain several runs.
- NT BUILD 492: Table 1 picks U and t from the 30 V current; Dnssm uses the inverse error
  function via `NORM.S.INV`.
- Graph conventions follow the user's MATLAB `xgrapher.m` / `resize.m` (tags, column layout,
  palette, marker order, 550x400 figure proportions).
