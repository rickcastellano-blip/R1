# XMaster macros

VBA modules for the `XMaster.xlsm` workbook: concrete test imports (RCPT, NT BUILD 492)
and MATLAB-style line and bar charts. Each button on the workbook's **Buttons** sheet runs
one macro, and the **Update** button next to it pulls that macro's module from this repo.

## Buttons, modules and files

| Button | Macro | Excel module | File | Update macro |
|---|---|---|---|---|
| Bar Graph | `GenerateStrengthBarGraph` | BarGraph | `BarGraph.bas` | `UpdateBarGraph` |
| Line Graph | `GenerateLineGraph` | LineGraph | `LineGraph.bas` | `UpdateLineGraph` |
| RCPT | `AddRCPTRunFromCSV` | RCPTImport | `RCPTImport.bas` | `UpdateRCPT` |
| RCPT Recovered | `AddRun_RecoveredTTi` | RCPTRecovered | `RCPTRecovered.bas` | `UpdateRCPTRecovered` |
| NT492 | `AnalyzeNTBuild492` | NTBuild492 | `NTBuild492.bas` | `UpdateNTBuild492` |
| NT492 Recovered | `AnalyzeNTBuild492Recovered` | NTBuild492Recovered | `NTBuild492Recovered.bas` | `UpdateNTBuild492Recovered` |
| (the Update buttons) | – | Updaters | `Updater.bas` | – |
| Do not click | `DoNotClick` | Module7 | not in the repo | – |

**XGrapher** (either `GenerateStrengthBarGraph` or `GenerateLineGraph`; the two macros do the same thing): either one draws every `graph` and
`bargraph` tag in the selection, each with the right module (the tag says which). An Update button replaces exactly one module. The modules are self-contained except the
two recovered importers: **RCPT Recovered** and **NT492 Recovered** only read their file,
then use the analysis in **RCPTImport** and **NTBuild492**. So analysis changes arrive with
the RCPT / NT492 Update buttons and apply to both buttons of a pair; a recovered Update
button only changes how its files are read.

## Updating

- The update macros download from the branch `claude/tender-ramanujan-047vzz` (the repo's
  default and only branch) through the GitHub API, and replace the module's code.
- Excel needs **File > Options > Trust Center > Trust Center Settings > Macro Settings >
  "Trust access to the VBA project object model"**.
- The updater never overwrites its own module. When `Updater.bas` changes, paste it into
  the **Updaters** module by hand.
- The Excel module names must match the table (the updater finds modules by name and
  creates a missing one).
- An update is silent when it works; a message appears only when something fails.
- After an update: Debug > Compile VBAProject, then save.

## Line Graph

Select a block containing one or more `graph` tags (also `graph linlog`, `graph loglin`,
`graph loglog`); each tag makes its own chart.

- The tag cell is the X column; Y is the next column; the series name is in the column left
  of X, on the series' first row. Axis titles are the row below the tag (linked to the cells).
- A row where X **and** Y are both blank starts a new series. The graph ends at two rows in a
  row that are completely empty from the name column to the last header column (the same rule
  for the Bar Graph, and for finding a `logo` tag).
  A row with one value or `#N/A` stays in the series with no point.
- Column-header tags (in the row below the tag, right of Y): `errorbar` = ±Y errors,
  `errorbarx` = ±X errors, `note` = point labels. If any is present only those columns are
  used; otherwise the columns right of Y are read as below.
- Columns right of Y: numeric ±Y, then ±X error bars (drawn in the series colour), and
  point labels in the first text column. Only columns up to the first column that is
  blank over all the graph's data rows are used, so a table beyond a blank column is
  never read as error bars or labels.
- Both axes are fitted to the data and start at 0 only when that adds little (e.g. data
  around 26–31 gives about 25–32, not 0–40).
- Settings: see **Graph settings** below (row 10 of the Buttons sheet).

- The legend goes in a corner where it covers no data (1 or 2 columns, raising the axes a
  step if needed), or outside the plot (right or above, per Legend Overflow) when nothing fits.
- Point labels are kept inside the plot and off the legend (axes widened a step at a time).
- Both graphs: no fill behind the figure, white behind the axes.
- Logos (both graphs): a `logo` tag in the graph tag's column, below the tag with at most one
  fully empty row (name column to last header column) between it and the graph's rows, with the logo's name in the cell to its left, e.g. `CHASM | logo`. The picture
  `<name>.png/.jpg/.svg` comes from the fixed `LOGO_DIR` (Logos\External), as wide as Logo Width in
  inches (blank = 1.25 in). Logo Position: `auto` takes the clearest inside corner (upper left first),
  a named corner is used as given, `above` puts it over the plot; the legend never shares its
  corner and the axis is raised (within 2x) so data stays clear of it.
- Both graphs save a PNG of every chart (`<sheet> <chart name>.png`) to the fixed folder
  `FIG_DIR` at the top of each module (the team's OneDrive `General\Fig Pix`), at screen resolution.

## Bar Graph

Select a block with one or more `bargraph` tags (each optionally with an `xlabels` tag below it,
in the same column); each tag makes its own chart, stacked down the right of the selection. Each block of values is a
series (legend entry); each row within a block is a group on the x axis. A blank cell ends a
block; `#N/A` stays in it as a group with no bar. The series name is in the column left of
the tag, on the block's first row. The column right of the values holds ± errors; bar labels
(data tags) are text in that column (then no error bars), or whatever is in the next
column (text or numbers, shown as displayed), drawn above the error bars. Header tags `errorbar` and `note` in the row below the tag
(right of the values) pick those columns instead, as in the Line Graph. An empty column stops
the search. Colour schemes: standard (the xgrapher.m colour list, as in the Line Graph);
darkening pairs (light blue, light red, blue, red, dark blue, dark red, from the standard blue
and red; just blue and red when there is only one pair; with four pairs, four shades: the
light and dark ones and two evenly between); darkening triplets (the same with
gray as a third colour: light blue, light red, light gray, blue, red, gray, dark blue, dark
red, black; just blue, red, gray for up to three series); darkening quads (adds the standard
green as a fourth colour). With darkening triplets / quads the legend (inside or above) always
has 3 / 4 columns: one shade per row, one colour per column. Pairs: each standard colour light
then full (light blue, blue, light red, red, gray, black, ...). Triplets: light, full, dark of
each standard colour. The legend is placed like the Line Graph's. Settings: see **Graph
settings** below (row 6 of the Buttons sheet).

## Graph settings (Buttons sheet)

Fixed cells; row 5 / 9 hold the headings, row 6 the Bar Graph's values, row 10 the Line
Graph's. The same setting is in the same column for both. If cells move, the constants at the
top of BarGraph / LineGraph must change.

| Col | Setting | Bar Graph (row 6) | Line Graph (row 10) |
|---|---|---|---|
| A | Color scheme | standard, darkening pairs, darkening triplets, darkening quads, pairs, triplets | standard, stoplight, green→red, darkening pairs, pairs |
| B | Width (in) | figure width 1–20; blank = 5. Only the plot widens | same |
| C | Labels | horiz (default) / vert | right (default), above, below, left, in, upper right, auto |
| D | Label size (pt) | 4–72; blank = 10 | same |
| E | Legend | on / off | same |
| F | Legend overflow | right (default), above, force right, force above | same |
| G | Logo position | auto (default), upper left, upper right, lower left, lower right, above | same |
| H | Logo width (in) | 0.25–10; blank = 1.25 | same |
| I | Line | – | TRUE / 1 = connecting lines, FALSE / 0 = markers only |
| J | Marker size (pt) | – | 2–72; blank = default |
| K | Line width (pt) | – | 0.25–10, line and marker outline; blank = default |

**Per-graph overrides.** A graph can override any of these settings for itself: in the graph
tag's column, below the logo row (or the data) with no empty row in between, write the
setting's name (the heading above, e.g. `color scheme`, `width`, `legend overflow`; case and
`(in)` / `(pt)` don't matter) and put the value in the cell to its left, e.g.
`darkening pairs | color scheme`. One setting per row; rows not naming a setting are ignored.

## RCPT

Imports a TTi CPX400DP logger CSV into the **RCPT** sheet, one row (and current chart) per
6 h run; a file holding several runs gives several rows. Columns are read from the
`#TimeStamp` header (5- and 9-column layouts). A log with both supply channels gives a run
for each channel that reached test voltage, named from the file name split at commas
(`11368J, 11366J` → channel 1 = 11368J, channel 2 = 11366J), else the name plus ` ch2`. **RCPT Recovered** reads Test Bridge
recovered logs (Volts in field 2, Amps in field 4) and uses the same analysis.

## NT BUILD 492

Imports a TTi logger CSV into the **NT492** sheet, one row per specimen. Columns A:M match
the *Data Summary* sheet of the NT492 Measurement workbook so rows copy straight across;
N:P add an RCPT-equivalent charge, its class and bulk resistivity. **NT492 Recovered**
reads Test Bridge recovered logs and uses the same analysis.
