# Waypoint

Keyboard-first navigation and formula auditing for Excel financial models.

Version 3.6.0 (build 111) · Excel for Windows · single add-in file: `Waypoint.xlam`

---

## Contents

1. [What Waypoint is for](#1-what-waypoint-is-for)
2. [Terms used in this document](#2-terms-used-in-this-document)
3. [Features](#3-features)
4. [Keyboard shortcuts](#4-keyboard-shortcuts)
5. [Ribbon reference](#5-ribbon-reference)
6. [Installation and requirements](#6-installation-and-requirements)
7. [Architecture](#7-architecture)
8. [Code reference](#8-code-reference)
9. [Testing](#9-testing)
10. [Version history](#10-version-history)

---

## 1. What Waypoint is for

Investment bankers build and review **financial models**: large Excel workbooks that forecast a company's or project's revenue, costs, cash flows, debt and valuation, year by year, often 20 to 40 years out. A typical model has 20 to 60 sheets and tens of thousands of formulas that link to each other across sheets. A sale or financing process produces many versions of the same model (`Project_Model_v17.xlsx`, `_v18`, …), each passed between analysts, associates, clients and lenders.

Most of an analyst's time in a model is spent on three things, and Excel's built-in tools handle all three poorly:

- **Getting around.** Finding "Revenue in 2030" means scrolling through a sheet, finding the row label, then finding the year column. Moving between 40 sheets with Ctrl+PgUp/PgDn is slow, and there is no history of where you've been.
- **Understanding a number.** When a figure looks wrong, the analyst has to work out what feeds it (its *precedents*) and what it feeds (its *dependents*), often across several sheets. Excel's Trace Precedents draws arrows that stop at sheet boundaries and disappear on the next edit.
- **Checking a model.** Before a model goes to a client, it is reviewed for typed numbers hidden inside formulas, formulas that break the pattern of their row, broken links, and what changed since the last version.

Bankers work almost entirely from the keyboard, under time pressure, and the mouse is the slow path. Waypoint gives every one of these jobs a keyboard shortcut and a window that stays out of the way.

**Design rules the code follows throughout:**

- **Read-only by default.** Waypoint never changes a model unless the user explicitly asks it to: writing a formula from the Formula Builder, or running a formatting utility. Highlights are drawn over the grid by transparent windows, or as conditional-formatting rules Waypoint removes before any save, so the file is never altered and Excel's undo list survives.
- **Never slow Excel down.** Nothing runs on a timer unless something is on screen. Work done on every selection or edit is a few microseconds. Sheets are read in one batched call each, never cell by cell. Performance Mode turns even that off for very large models.
- **No dependencies.** One `.xlam` file, no installer, no references beyond Excel's defaults, no network access, and no "Trust access to the VBA project" setting.

---

## 2. Terms used in this document

| Term | Meaning |
| --- | --- |
| Model | A financial model: an Excel workbook that forecasts a business's financials. |
| Input / hard-code | A number typed into a cell rather than calculated, such as a growth rate or a price. Bankers format inputs in **blue** text. A typed number *inside* a formula (`=B5*1.05`) is a "hard-code" and usually counts as a mistake, because nobody can see or change the 1.05. |
| Formula / calculation | A cell that calculates from other cells. Formatted in **black**. |
| Link | A formula that only points at one other cell, often on another sheet (`=Inputs!C5`). Formatted in **green**. |
| Output | A result at the end of the chain: valuation, returns, debt capacity. |
| Precedents | The cells a formula reads. |
| Dependents | The cells that read a given cell. |
| Row label / column header | Models are laid out with line items down the side (Revenue, EBITDA, Capex) and periods across the top (2027, 2028, FY30, Q3). A cell is described by the two: "Revenue 2030". |
| Pattern / copied formula | A row of a model normally holds the same formula copied across every year. A cell whose formula differs from its neighbours "breaks the pattern" and is a common source of error. |
| Version | Models are saved with a version number in the file name (`_v12`, `_v13`). "Next version" means Save As with the number increased. |
| Cover sheet | The first sheet of a model, which shows the project name, date and contents. |
| Multiple | A ratio written like `8.5x` (for example, enterprise value divided by EBITDA). |

---

## 3. Features

### 3.1 The Waypoint panel (Ctrl+Q)

A floating, borderless search window that sits beside the model. Ctrl+Q opens it with the cursor in its search box. Esc returns to Excel.

**Search.** Typing searches sheet names, pins, recent places and cell addresses (`CF!F120` jumps straight there). Up and Down move through the results and Enter goes there. With the box empty, Left and Right step to the previous or next sheet, and Home and End jump to the first or last used cell.

**Why bankers use it:** jumping between sheets by name ("debt", "tax", "cf") is far quicker than Ctrl+PgDn through 40 tabs.

**Find in a sheet.** Shift+Enter on a highlighted sheet searches *inside* that sheet for a word. Enter steps through the matches.

**Sniper search.** Finds the cell where a row label and a column header cross. Type `Revenue`, press Shift+Enter to lock it as the row, then type `2030`: the list shows the cell(s) where the Revenue row meets the 2030 column, and Enter goes there. Shift+Enter on an empty box swaps row and column. Backspace on an empty box unlocks.

**Why:** "take me to EBITDA in 2031" is the most common navigation request in a model review, and this answers it in about ten keystrokes.

**Bookmarks and the primary sheet.** One bookmark per workbook (Ctrl+Shift+B sets it, Ctrl+B jumps between it and where you were). Each workbook also has a *primary sheet*, usually the outputs or cash-flow sheet; Ctrl+H toggles between it and where you were.

**Pins.** Named shortcuts to cells or ranges ("Senior debt sizing", "IRR"). Ctrl+Enter pins the Excel selection. Pins can be renamed (F2), re-pointed (Ctrl+E), reordered (Alt+Up/Down) and stepped through from anywhere in Excel (Ctrl+Alt+Shift+Down/Up). Pins are stored both with the project and as hidden names inside the workbook, so a pin travels with the file.

**Projects.** A project is one workspace shared by every version of a model. When `Model_v18.xlsx` is saved from `Model_v17.xlsx`, its pins, bookmark and primary sheet carry over. Waypoint recognises a version by an ID it stores as a custom document property in the workbook, so this survives Save As and file copies. It never merges anything without asking.

**History.** Every deliberate jump (panel, pin, sniper, trace) is recorded. Back and Forward (Alt+Left/Right in the panel, Ctrl+Alt+Shift+Left/Right in Excel) work like a browser's. Recent places appear as chips across the panel.

**Same cell on another sheet.** Ctrl+Alt+PgUp/PgDn moves to the same cell address on the previous or next sheet. This is useful because models often lay out several sheets identically (one per asset, one per scenario).

**Changed-sheet marks.** Sheets with cell content (formulas or typed values) changed since the workbook was last saved are marked with a dot. Recalculated results and formatting changes don't count.

**Macro scan (Macros tab, Ctrl+3).** Some models contain VBA macros that write into cells, which is a common cause of numbers that "change by themselves". Waypoint reads the macro code straight from the saved file and lists every range each macro reads or writes, so the analyst can see which cells a macro owns. It runs only when asked (Ctrl+R in the tab) and never reads password-protected projects.

**Trace inside the panel.** Ctrl+P (precedents) and Ctrl+D (dependents) trace the Excel selection inside the panel as an expandable tree, with the traced cells outlined on the grid. Ctrl+F turns on "follow", where Excel moves to each cell as you arrow through the tree.

### 3.2 Trace window (Ctrl+[ and Ctrl+])

Ctrl+[ explores what the active cell reads; Ctrl+] explores what reads it. The window lists each precedent or dependent with its sheet, address, value and formula.

- Up and Down move Excel to each cell as you go, without leaving the window.
- Right opens a row into its own precedents in place; Left closes it.
- Ctrl+[ or Ctrl+] on a row starts a new step from that cell; Esc steps back.
- Enter closes the window and leaves you on that cell; Ctrl+Backspace returns to where you started.
- Ctrl+Shift+] also finds dependents reached through OFFSET and INDIRECT, which Excel itself cannot trace.

While exploring, the starting cell is outlined in pink, precedents in blue and dependents in green. This works across sheets, tables, defined names and whole-column references.

**Why:** "where does this number come from?" is answered by walking the chain with the arrow keys, instead of clicking through arrows and Go To dialogs.

The ribbon also offers **by-sheet** analysis (precedents or dependents summarised per sheet), **multi-cell** analysis (everything a whole selection depends on), and **Feeds / Reads This Block** (what crosses the boundary of a selected block, such as a debt schedule: what goes in and what comes out).

### 3.3 Formula Builder (Shift+F2)

A formula editor for writing and checking formulas from the keyboard.

- **Find cells by label.** Type `@rev 2027` in the formula and Enter puts in the cell where the Revenue row crosses the 2027 column. `@Revenue` + Enter locks the row, after which typing `2027` is enough. Ctrl+L unlocks.
- **Point with the arrow keys.** After `=`, `(`, `,` or an operator, the arrow keys move a cell on the grid and put its address in, as in Excel's own point mode. Shift+arrows select a range and Ctrl+arrows jump to the edge of the data.
- **Live checks** a quarter-second after you stop typing: unbalanced brackets, wrong argument counts, SUMIF/SUMIFS ranges of different sizes, a break from the row's pattern or its `$` anchoring, an error result, and numbers typed into the formula.
- **See the result before writing.** Each part of the formula is shown with its value.
- **Write.** Enter writes the formula and moves down a cell. Ctrl+Enter writes it to every selected cell, Ctrl+Shift+Enter writes it and fills it across the row, and Ctrl+Alt+Enter fills it down as far as the data beside it runs. Undo Change on the ribbon puts the previous formula back.
- **Change the target cell** without leaving: Alt+arrows move it, and Ctrl+G types another address.
- Function and name suggestions (Tab takes the first), F4 to cycle `$` anchoring, and references coloured and boxed on the grid the way Excel does.

**Why:** bankers write the same kinds of formula hundreds of times a day. Finding the right cell by its label is faster and less error-prone than scrolling for it.

### 3.4 Evaluate Formula

Shows any formula as a tree of its parts, each with its current value, and explains the result:

- **Branches:** which side of an IF, IFS, CHOOSE, SWITCH or IFERROR is active.
- **Lookups:** which row or column a VLOOKUP, XLOOKUP, INDEX/MATCH, OFFSET or INDIRECT actually hit.
- **Criteria:** which rows a SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT or FILTER included.
- **Extremes:** which value won a MIN, MAX, LARGE or SMALL, and which condition decided an AND or OR.
- Data validation rules on the cell.

**Why:** a long nested formula in a model can be impossible to read. This shows exactly why it returned what it did.

### 3.5 Calculation Flow

Classifies every cell in a selection, sheet or workbook by its role, and colours them:

| Role | Meaning |
| --- | --- |
| Input | A typed value that something reads |
| Linked | A formula that only points at another cell |
| Calculation | Reads cells and is read by cells |
| Output | Reads cells; nothing reads it |
| Orphan | A formula that neither reads nor is read |
| Unused | A typed value nothing reads |

**Why:** orphans and unused inputs are leftovers that clutter a model and mislead reviewers. The flow view also shows at a glance where a sheet's inputs and outputs are.

### 3.6 Formula Map and Highlight References

**Formula Map** colours every cell by what it holds: input, formula, link to another sheet, link to another file, typed number inside a formula, error, and cells that break their row's pattern. The **References Map** colours by what each cell refers to. Palettes, priority and colour strength are configurable. Colours are applied as Waypoint-owned conditional-formatting rules, removed before any save, so the model's own formatting is never touched. "Remove Colours" clears them.

**Highlight References** outlines the cells the selected formula reads.

**Why:** a coloured map shows a reviewer, in seconds, where the hard-codes and pattern breaks are on a 5,000-cell sheet.

### 3.7 Compare

Compares two versions of a model, or two states of the same one.

1. **Set Reference** takes a snapshot of a range, sheet or workbook.
2. **Compare** reads the current state and lists every difference: formula changed, value changed, typed number changed, rows or columns inserted or deleted, sheets added or removed.
3. **Export Change Log** writes the list to a new workbook.

Inserted and deleted rows are lined up automatically, so adding one row near the top doesn't make every later row look "changed". Formulas are compared in R1C1 form, so a formula copied down matches its copy. Values are compared within a tolerance (Options). From the results, a change can be coloured on the grid or copied back from the reference.

**Why:** "what changed between v17 and v18?" is asked before every model is sent out. Doing it by hand takes hours.

### 3.8 Diagnostics

Scans a selection, sheet or workbook and lists blocks of cells for each finding:

- numbers typed inside formulas
- typed numbers (inputs), for review
- numbers stored as text
- errors
- formulas that read another sheet, or another workbook (external links listed without opening the files)
- formulas that break their row's pattern
- volatile functions (OFFSET, INDIRECT, NOW and similar, which slow a model down)
- array formulas and spills
- circular references

### 3.9 Replace in Formulas

Find and replace inside the selected formulas only, never inside quoted text, with a preview of every change before it's written. Every cell is recorded before it is changed, so Undo Change can put it back. (Excel's own undo can't see changes made by VBA.) A formula is only written if Waypoint can reproduce its exact text, and never into array formulas, spilled ranges or data tables.

### 3.10 Utilities

Formatting and housekeeping commands that bankers use constantly, each on the ribbon and each assignable to a shortcut under Settings > Shortcuts and Styles.

| Utility | What it does | Why |
| --- | --- | --- |
| Paste Values / Formulas / Formats | Paste only that part of what's copied | Faster than the Paste Special dialog |
| Number / Percentage / Multiple Formats | Each press moves the selection to the next format in the user's list (`#,##0`, `0.0%`, `0.0x` …) | Model formatting standards |
| Style by Content | Colours every cell by what it holds: input blue, formula black, link green | The banking colour convention, applied in one go |
| Font Colour Cycle / Fill Cycle | Cycle the font through input, formula and link colours; cycle the fill between light yellow (input) and none | Quick manual formatting |
| Next / Previous Cell Style | Apply the next or previous saved cell style | See 3.11 |
| Centre Across Selection | Centres text across cells without merging | Merged cells break copying and sorting |
| Auto-Fit Columns | Fit columns to content | |
| Unhide / Re-hide Sheets | Unhide every sheet; press again to hide the same ones | Review hidden workings, then restore |
| Select A1 on Every Sheet | Every sheet back to A1 and scrolled to the top | Tidy before sending |
| Zoom Every Sheet | Same zoom on every sheet | Tidy before sending |
| Toggle Gridlines | Gridlines on or off | |
| Next / Previous Unique Formula | Jump to the next formula that isn't a copy of its neighbour | Review only the formulas that matter |
| Copy Sum | Copy the sum of the selection, ready to paste | Quick checks |
| Select Typed Numbers | Select every typed number in the selection or sheet | Find inputs and hard-codes |
| Beauty Save | Every sheet: gridlines off, 100% zoom, A1 selected; then the cover sheet, then Save As the next version | The standard "clean save" before a model is sent |
| Save Next Version | Save As with the next version number filled in (`v12` → `v13`, `v09` → `v10`) | |

### 3.11 Cell styles

Save the formatting of a cell (font colour, fill, bold/italic, number format and borders, but not font name or size) under a name. **Ctrl+Shift+.** and **Ctrl+Shift+,** cycle the selection forwards and backwards through the saved styles. Styles are kept per user, not in the workbook.

### 3.12 Settings

- **Shortcuts and Styles:** assign a key to any utility, edit the format lists, and set the colours Style by Content uses.
- **Options:** comparison tolerance (absolute, or relative as a percentage) and map colour strength.
- **Refresh / Cancel:** re-read the model for the open analysis, or stop a long one.
- **Performance Mode** (panel menu): for very large models. Calculation goes to manual (F9 recalculates; the previous setting returns when it's switched off), animations are turned off, and Waypoint stops all per-edit and per-selection work.

---

## 4. Keyboard shortcuts

### 4.1 In Excel (always available)

| Keys | Action |
| --- | --- |
| Ctrl+Q | Open the panel / focus its search box |
| Ctrl+Alt+Shift+G | Open the panel (fallback if another add-in takes Ctrl+Q) |
| Ctrl+Shift+Q | Close the panel |
| Ctrl+[ | Trace window: precedents of the active cell |
| Ctrl+] | Trace window: dependents of the selection |
| Shift+F2 | Formula Builder |
| Ctrl+Alt+Shift+Left / Right | Back / Forward through jump history |
| Ctrl+Alt+PgUp / PgDn | Same cell, previous / next sheet |
| Ctrl+Alt+Shift+Down / Up | Next / previous pin |
| Ctrl+Shift+. / Ctrl+Shift+, | Next / previous saved cell style |
| Alt, K | The Waypoint ribbon tab (then each button's key tip) |
| *(user-assigned)* | Any utility in 3.10, set in Shortcuts and Styles |

### 4.2 In the panel

| Keys | Action |
| --- | --- |
| *type* | Search sheets, pins, places, or a cell address (`CF!F120`) |
| Up / Down, PgUp / PgDn | Move through results |
| Left / Right *(empty box)* | Previous / next sheet |
| Home / End | Top-left / last used cell |
| Enter | Go to the highlighted item |
| Tab | Switch between search box and list |
| Shift+Tab, or Ctrl+1 / Ctrl+2 | Sheets / Bookmarks tab |
| Ctrl+3 | Macros tab (when enabled under Menu > Advanced) |
| Ctrl+H | Primary sheet ↔ where you were |
| Ctrl+B | Bookmark ↔ where you were |
| Ctrl+Shift+B | Set the bookmark (selection or highlighted item) |
| Alt+Left / Right | Back / Forward |
| Alt+PgUp / PgDn | Same cell, previous / next sheet |
| Ctrl+Shift+P | Projects |
| Ctrl+M | Menu |
| F1 | Shortcut guide |
| Esc | Clear the box / leave a mode / back to Excel |

**Find in a sheet and sniper search**

| Keys | Action |
| --- | --- |
| Shift+Enter *(on a sheet)* | Start finding a word inside that sheet |
| Enter / Up / Down | Next match / walk through matches |
| Shift+Enter *(while finding)* | Lock the typed word as the row (sniper) |
| *type* | The column header to cross with it (2030, FY30, Q3) |
| Shift+Enter *(empty box)* | Swap row ↔ column |
| Shift+Enter *(column typed)* | Previous crossing |
| Backspace *(empty box)* | Unlock |
| Esc | Stop finding |

**Trace in the panel**

| Keys | Action |
| --- | --- |
| Ctrl+P / Ctrl+D | Trace precedents / dependents of the Excel selection |
| Up / Down | Move through the tree |
| Right / Left | Open the next level / back up |
| Enter | Go there (trace stays open) |
| Space | Peek at the cell, then come back |
| Ctrl+F | Follow: Excel goes to each cell as you move |
| Tab | Flip to the other direction |
| Backspace | Back to the starting cell |
| Esc | Close the trace |

**Pins and macros**

| Keys | Action |
| --- | --- |
| Ctrl+Enter | Pin the Excel selection |
| Ctrl+Down / Up | Next / previous pin |
| F2 | Rename pin |
| Ctrl+E | Re-point the pin (or primary sheet) to the selection |
| Del or Ctrl+Del | Delete pin |
| Alt+Up / Down | Move pin up / down |
| Ctrl+R *(Macros tab)* | Scan or rescan the workbook's macros |
| Enter *(Macros tab)* | Go to a range a macro reads or writes |

### 4.3 In every audit window

| Keys | Action |
| --- | --- |
| Up / Down, PgUp / PgDn, Home / End | Move through rows |
| Right / Left | Open / close a branch |
| Enter | Go to the cell |
| Space | Show the cell on the grid without leaving the window |
| Tab | Move to the window's input boxes |
| Ctrl+C | Copy the row |
| Ctrl+E | Export the list to a new workbook |
| F5 | Refresh |
| F1 | List this window's keys |
| Ctrl+W | Close the window |
| Esc | Back to Excel |

### 4.4 Window-specific keys

**Trace window**

| Keys | Action |
| --- | --- |
| Ctrl+[ / Ctrl+] *(on a row)* | New step: precedents / dependents of that row's cell |
| Ctrl+Shift+] | Dependents including those reached through OFFSET and INDIRECT |
| Space | Open / close the row |
| Esc | Close this step and go back to the previous one |
| Enter | Close and stay on the current cell |
| Ctrl+Backspace | Back to the cell the first step started from |
| F5 or Alt+R | Read the cells again |
| F2 | Open the Formula Builder on the selected cell |

**Formula Builder**

| Keys | Action |
| --- | --- |
| Enter | Write the formula and move down a cell (or accept a found reference) |
| Ctrl+Enter | Write to every cell selected when the builder opened |
| Ctrl+Shift+Enter | Write and fill across the row |
| Ctrl+Alt+Enter | Write and fill down as far as the data beside it |
| Alt+Enter | New line in the formula |
| Alt+arrows | Move the cell being written to |
| Ctrl+G | Write to another cell (type its address) |
| Arrows *(after `=` `(` `,` or an operator)* | Point at a cell; Shift+arrows for a range, Ctrl+arrows to the data edge |
| `@label` + Enter | Find a cell by row label and column header; `@Revenue` + Enter locks the row |
| Ctrl+L | Unlock the row |
| Tab | Take the first suggestion |
| F4 | Cycle `$` anchoring of the reference at the caret |
| Ctrl+S | Step through the evaluation |
| Ctrl+U | Back to the cell's current formula |
| Esc | Back to the list |

**Evaluate Formula:** Ctrl+L evaluate all · Ctrl+X expand all · Ctrl+P precedents · Ctrl+D dependents · Ctrl+K Formula Builder · Ctrl+S step through.

**By-sheet analysis:** Ctrl+P precedents · Ctrl+D dependents · Ctrl+B both · Ctrl+T Evaluate Formula.

**Formula Map:** Ctrl+R change the scope.

**Compare:** Ctrl+K mark the selection as key outputs · Ctrl+U unmark · Ctrl+G colour the changes on the grid · Ctrl+R copy the reference's content into the selected change.

**Diagnostics:** Ctrl+S selection only · Ctrl+R check again.

---

## 5. Ribbon reference

The **Waypoint** tab (Alt, K). Every button calls `Aud_RibbonClick` in modAudit with its control id; the Styles menu calls `Util_StyleClick` in modAudUtil.

| Group | Buttons (control id) | Procedure |
| --- | --- | --- |
| Waypoint | Navigation (wpOpen), Back (wpBackM), Forward (wpForward), Close (wpClose) | WaypointOpen, Nav_Back, Nav_Forward, WaypointClose |
| Formulas | Formula Builder (fxBuild), Evaluate Formula (fxTreeM), Replace in Formulas (edReplace) | ShowFormulaBuilder, ShowFormulaTree, ReplaceFormulas |
| Formulas | Trace (dpPrec), Trace Dependents (dpDep), by sheet (dpPrecSheet, dpDepSheet), Multi-Cell (dpMulti), Feeds / Reads This Block (dpBound) | ExplorePrecedents, ExploreDependents, AnalysePrecedents, AnalyseDependents, AnalyseMultipleCells, ShowBoundaryFlows |
| Formulas | Highlight References (vsHighlight), Close All (awCloseAll), Undo Change (edUndo) | HighlightReferences, CloseAuditWindows, UndoLastAuditChange |
| Analysis | Pattern Map (vsMapPattern), References Map (vsMapRefs), Remove Colours (vsRemove), Calculation Flow (dpFlow) | ShowFormulaMapAs, RemoveAuditColours, ShowCalculationFlow |
| Analysis | Set Reference (cmRef), Compare (cmCompare), Export Change Log (cmReport), Diagnostics (dgDiag) | SetComparisonReference, CompareModels, compare report, RunModelDiagnostics |
| Utilities | The utilities in 3.10 (ut_…) | Util_Run with the id after `ut_` |
| Cell Styles | Save Style (stSave), Styles (stMenu) | Util_StyleClick, Util_StyleMenu |
| Save | Beauty Save (ut_beautysave), Next Version (ut_vup) | Util_Run |
| Settings | Shortcuts and Styles (awUtilities), Options (awOptions), Refresh (awRefresh), Cancel (awCancel) | Util_ShowSetup, ShowAuditOptions, RefreshAnalysis, CancelAnalysis |

---

## 6. Installation and requirements

**Requirements**

- Excel for Microsoft 365, or Excel 2016 and later, on Windows; 32- or 64-bit (the API declarations have `#If VBA7` branches for both).
- No references beyond Excel's defaults. Scripting.Dictionary, FileSystemObject, VBScript.RegExp, ADODB.Stream and WScript.Shell are created with late binding.
- No "Trust access to the VBA project" setting. The macro scan reads code from the saved file.

**Install**

1. Copy `Waypoint.xlam` to a local, trusted folder. `%APPDATA%\Microsoft\AddIns` is recommended. Avoid OneDrive and network folders, where Excel can lose track of an add-in.
2. If Windows has blocked the downloaded file: right-click > Properties > tick **Unblock**.
3. Excel > File > Options > Add-ins > Manage: Excel Add-ins > Go > Browse, select the file and tick **Waypoint**.
4. The Waypoint tab appears (Alt, K). Waypoint starts when the add-in opens (`Workbook_Open` calls `Nav_Init`) and stops when it closes (`Nav_Shutdown`).

**Reset a user** by closing Excel and deleting the registry key `HKCU\Software\VB and VBA Program Settings\Waypoint` and the folder `Documents\Waypoint\Projects`.

---

## 7. Architecture

### 7.1 Layers

Everything starts in Excel and flows down through five layers. Windows only draw and report key presses back; they never decide anything themselves.

```mermaid
flowchart TB
  subgraph Excel["Excel calls in"]
    R["Ribbon (customUI14.xml)<br/>every button: Aud_RibbonClick<br/>Styles menu: Util_StyleClick"]
    K["Shortcuts (Application.OnKey)<br/>Ctrl+Q, Ctrl+[, Shift+F2 ...<br/>bound by Nav_Init"]
    E["Application events<br/>clsNavEvents: selection, edits, sheets"]
  end
  subgraph Ctl["Controllers"]
    N["modNav<br/>start/stop, keys, events, history"]
    A["modAudit<br/>routes ribbon commands"]
    U["modAudUtil<br/>utilities, styles, Next Version"]
  end
  subgraph Win["Windows (controls made at runtime)"]
    FN["frmNav<br/>Ctrl+Q panel"]
    FA["frmAudit<br/>every audit window"]
    OV["frmAudOverlay, frmTraceOverlay<br/>boxes on the grid (modWpTimer)"]
  end
  subgraph Eng["Engines"]
    T["modNavTrace"]; X["modFxTree"]; P["modAudProv"]; B["modAudBuild"]
    C["modAudCompare"]; F["modAudFlow, modAudMap"]; XP["modAudExplore"]; D["modAudDiag, modAudEdit"]
    NF["modNavFind"]; NP["modNavProj"]; NS["modNavStore"]; NV["modNavVba"]
  end
  subgraph Store["Stored on the PC"]
    REG["Registry: VB and VBA Program Settings\\Waypoint"]
    FIL["Documents\\Waypoint\\Projects"]
  end
  Excel -->|calls| Ctl -->|open and fill| Win -->|ask for results| Eng -->|read and save| Store
```

| Layer | Modules | Role |
| --- | --- | --- |
| Excel | Ribbon XML, `Application.OnKey`, application events | Entry points |
| Controllers | modNav, modAudit, modAudUtil | Decide what happens; open and fill windows |
| Windows | frmNav, frmAudit, frmAudOverlay, frmTraceOverlay | Draw lists and highlights; report keys and clicks |
| Engines | modNavTrace, modFxTree, modAudBuild, modAudProv, modAudFlow, modAudMap, modAudCompare, modAudDiag, modAudEdit, modAudExplore, modNavFind, modNavProj, modNavStore, modNavVba | Do the work; return results |
| Storage | modNavStore, `SaveSetting` | Settings in the registry; projects in files |

### 7.2 Key implementation choices

- **Batched reads.** Every engine reads a sheet's `FormulaR1C1` and `Value2` in one call into memory and works on the arrays. Each distinct R1C1 formula is parsed once and its copies are resolved by arithmetic. This is what makes 20 sheets × 10,000 formulas tractable in VBA.
- **Own formula parser (modFxTree).** Handles everything Excel accepts: array constants, LET, LAMBDA names, spill (`A1#`), implicit intersection (`@`), structured table references, 3-D and external references, R1C1. It can reproduce a formula's exact text from its tree, which the safe-editing guard uses.
- **Overlays, not formatting.** Trace outlines and builder boxes are drawn by transparent, click-through windows (`frmTraceOverlay`, `frmAudOverlay`) positioned over the grid. An 80 ms Windows timer (`modWpTimer`) keeps them aligned while the sheet scrolls; it runs only while something is drawn and stops whenever Excel is busy.
- **Map colours** are conditional-formatting rules tagged as Waypoint's own (`="Waypoint"="Waypoint"`), removed before any save and restored after, so they never reach the file.
- **Runtime-built forms.** All four UserForms have no design-time controls; every control is created in code. The look (palette, type scale, icon font, borderless chrome, light and dark themes following Office/Windows) is shared.
- **Transactions for writes (modAudEdit).** Every cell is recorded before Waypoint writes to it; a failure part-way restores everything, and Undo Change reverses the last write.
- **Macro scan without trust access (modNavVba).** Reads `xl/vbaProject.bin` from the saved file, inflates it with a pure-VBA DEFLATE implementation, parses the compound file and decompresses the module streams (MS-OVBA 2.4.1).
- **Test mode.** `gNavTestMode` suppresses message boxes, posted clicks and anything else that needs a person, so the test suites can drive every public procedure.

### 7.3 Naming

- **modNav… / frmNav:** the panel and its trace engine. **modAud… / frmAudit:** the audit windows. **modWp…:** shared parts. **cls…:** small event-sink and record classes.
- Public procedures carry their module's prefix: `Nav_`, `Aud_`, `Build_`, `Cmp_`, `Util_`, `Fx_`, `Store_`, `Proj_`, `Explore_`, `Vba_`.
- Comments and test names cite feature numbers F01–F22 (8.2).

### 7.4 What Waypoint stores

| Where | Name | Holds |
| --- | --- | --- |
| Registry: `HKCU\Software\VB and VBA Program Settings\Waypoint` | Aud | Audit options (tolerance, strength, last choices) |
| Same | Aud_&lt;window kind&gt; | Each audit window's size and position |
| Same | AudPalette | Formula Map and flow colours |
| Same | UI | Panel size, position and theme |
| Same | Util | Number, percentage and multiple format lists; Style by Content colours |
| Same | UtilKeys | Utility shortcuts (`none` = a default switched off) |
| Same | CellStyles | Saved cell styles: `Order` plus one `S_<name>` per style |
| `Documents\Waypoint\Projects` | one `.navproj` file per project | Projects, pins, bookmarks; falls back to `%LOCALAPPDATA%\Waypoint`, then `%TEMP%` |
| Inside each workbook | custom property `NavigatorProjectId` | The workbook's project ID (an earlier product name, kept for compatibility) |
| Inside each workbook | hidden names `NavPin_<id>` | Pins, so they travel with the file |

---

## 8. Code reference

### 8.1 Modules

| Module | Kind | Purpose |
| --- | --- | --- |
| ThisWorkbook | workbook | Starts Waypoint (`Nav_Init`) on open, stops it (`Nav_Shutdown`) on close |
| modNav | controller | Startup, shutdown, shortcuts, Excel events, history, pins, Performance Mode |
| frmNav | window | The Ctrl+Q panel |
| modNavFind | engine | Panel search, find in sheet, sniper crossings |
| modNavProj | engine | Projects: recognising versions of a model |
| modNavStore | engine | Saving projects to disk with fallback folders |
| modNavTrace | engine | Precedent and dependent tracing across sheets, tables and names |
| modNavVba | engine | Macro scan: reads VBA from the saved file and finds ranges read and written |
| frmTraceOverlay | window | Transparent overlay outlining traced cells |
| modAudit | controller | Routes every ribbon command to its window |
| frmAudit | window | The one window class behind every audit view |
| frmAudOverlay | window | Transparent overlay for builder reference boxes, tips and flow/compare colours |
| modAudBuild | engine | Formula Builder and step-through evaluation |
| modAudExplore | engine | The Trace window |
| modFxTree | engine | Formula parser |
| modAudProv | engine | Why a formula returned what it did (branches, lookups, criteria, extremes) |
| modAudFlow | engine | Calculation Flow and block boundaries |
| modAudMap | engine | Formula Map colours and palettes |
| modAudCompare | engine | Snapshots, row/column alignment, change log |
| modAudDiag | engine | Diagnostics |
| modAudEdit | engine | Replace in Formulas and transactional writes |
| modAudUtil | controller | Utilities, format cycles, cell styles, Next Version, shortcut set-up |
| modWpTimer | shared | 80 ms overlay timer and the builder's typing pause |
| modWpLogo | shared | Panel header logo bitmaps |
| clsNavEvents | class | Receives Excel application events for modNav |
| clsAudCtl | class | Event sink for frmAudit's runtime controls |
| clsNavBtn, clsNavChip, clsNavRow | class | Event sinks for the panel's buttons, chips and rows |
| clsNavPin, clsNavProject | class | Pin and project records |
| modAudTests | tests | Audit suite (`Aud_RunTests`) and Compare stress test (`Aud_CompareStress`) |
| modNavTests | tests | Panel and trace suite (`Nav_RunTests`) |

Every module opens with a header describing its job, its public entry points and any non-obvious technique; forms list their Windows API calls and what each is for.

### 8.2 Feature numbers

| No. | Feature | No. | Feature |
| --- | --- | --- | --- |
| F01 | Formula tree (parse into parts) | F12 | Formula Map: classify every cell |
| F02 | Trace precedents | F13 | Map palettes |
| F03 | Trace dependents | F14 | Calculation Flow: cell roles |
| F04 | Multi-cell analysis | F15 | Block boundary (feeds / reads) |
| F05 | Value of each part | F16 | Flow colours and compare highlights |
| F06 | Active branch (IF, IFS, CHOOSE, SWITCH, IFERROR) | F17 | Compare: set the reference |
| F07 | Lookups (VLOOKUP, XLOOKUP, INDEX, MATCH, OFFSET, INDIRECT) | F18 | Compare: align rows and columns |
| F08 | Criteria (SUMIF(S), COUNTIF(S), SUMPRODUCT, FILTER) | F19 | Compare: report, copy back |
| F09 | Extremes and logic (MIN, MAX, LARGE, AND, OR) | F20 | Diagnostics |
| F10 | Advanced syntax (spill, @, LET, 3-D, external) | F21 | Replace in Formulas |
| F11 | Data validation rule | F22 | Safe formula editing |

---

## 9. Testing

### 9.1 Automated suites

The tests ship inside the add-in: about 540 checks across two suites, plus a stress test. They run in Excel against workbooks the tests build themselves, and call the same public procedures the ribbon and shortcuts call. Each check has a plain-English name ("Builder: Enter writes M2 and moves to M3"), so the list doubles as a behaviour specification.

Run from the VBA editor's Immediate window (Ctrl+G), with no client files open:

| Suite | Command | Covers | Time |
| --- | --- | --- | --- |
| Audit | `Application.Run "Waypoint.xlam!Aud_RunTests"` | Parsing, evaluation, branches, lookups, criteria, validation, trace, Formula Map, Trace window, utilities, Calculation Flow, Compare, Diagnostics, Replace, editor, windows, Formula Builder | ~40 s; result in the Immediate window |
| Panel and trace | `Application.Run "Waypoint.xlam!Nav_RunTests"` | Adversarial trace, macro scan, sniper, trace, change tracking, trace reach, pins, bookmarks, storage, find, versions, projects, history | ~3 min; report workbook, summary in A2 |
| Compare stress | `Application.Run "Waypoint.xlam!Aud_CompareStress"` | Two generated models of 10 sheets × 3,000 rows × 25 years with rows inserted, deleted and changed | ~2 min |

How a run works: test mode is switched on; scratch workbooks are built with known formulas (from small models up to 20 sheets × 10,000 formulas); each check compares the result with the expected value and logs PASS or FAIL with the actual value; everything opened is closed without saving. The panel suite uses its own project store in a scratch folder under `%TEMP%`, so the user's projects are never touched. Speed checks should be run on mains power.

### 9.2 Adversarial checks

About a third of the checks are written to break Waypoint rather than confirm the normal case. They cover what real models contain:

- **Formulas that confuse a parser:** array constants, LET names, a 2,000-character nonsense word that isn't a reference, R1C1 whole rows and columns, spill (`A1#`), implicit intersection (`@`), 3-D and external references.
- **Ranges Excel implies:** SUMIF's sum range taking the criteria range's size; whole-column SUMIFS; dependents found inside an implied range.
- **Broken references:** `#REF!`, INDIRECT pointing nowhere and OFFSET too large to evaluate are reported as "can't resolve" and never stop a trace.
- **Scale:** a formula with 1,000 references listed in under 1 s; a cell with 25,000 dependents in under 100 ms after warm-up; on 20 sheets × 10,000 formulas the first search reads only the 2 sheets that matter.
- **Tables and names:** `[@Col]` means the same row; two tables with the same column name stay separate; a table that grows is still read correctly from other sheets; names built with OFFSET resolve as calculated.
- **Structure changes:** inserted and deleted rows and columns, which Compare lines up without marking every later row as changed.
- **Compare edges:** clearing the last row reads as deleted cells, not a deleted row; padding outside the used range is never "inserted"; a renamed sheet is matched by its labels.
- **Keyboard-first builder:** `@label` lookups, the row lock, arrow-key pointing, Enter to write and move down, retargeting to another sheet.

### 9.3 Manual checks

VBA cannot press Ctrl+Q or click a window, so keyboard focus, clicking and on-screen appearance are verified by hand: the panel opening with focus in its search box, the ribbon key tip, cell-style cycling, overlays staying aligned while scrolling, trace on OneDrive and network files, the builder's keyboard flow, and the Trace window taking focus and keys on first click.

### 9.4 Results

Latest: build 111, 11 December 2026. All checks pass.

| Date | Build | Audit | Panel and trace | Compare stress |
| --- | --- | --- | --- | --- |
| 11 Dec 2026 | 111 | 265 / 265 | 254 / 254 | not re-run (comments only) |
| 11 Dec 2026 | 110 | 265 / 265 | 254 / 254 | 20 / 20 |
| 9 Dec 2026 | 109 | 265 / 265 | 254 / 254 | — |
| 9 Dec 2026 | 105–106 | 251 / 251 | 252 / 254 (2 speed limits, on battery) | — |
| 9 Dec 2026 | 101–104 | 245 / 245 | 252 / 254 (2 speed limits, on battery) | — |
| 17 Nov 2026 | 47 | 176 / 176 (single suite) | | — |

Manual checks were last signed off on 9 December 2026.

---

## 10. Version history

Newest first.

| Build | Date | Change |
| --- | --- | --- |
| 111 | 11 Dec 2026 | Documentation: this guide; code comments tidied. No behaviour change. |
| 110 | 11 Dec 2026 | Code comments for every module: feature numbers, settings, the audit window's interface, Windows API notes, section maps. No behaviour change. |
| 109 | 9 Dec | Builder shows "Finding a cell" while an `@label` is typed, instead of `#NAME?` |
| 107–108 | 9 Dec | Keyboard-first Formula Builder: `@label` find, row lock, Enter writes and moves down, Alt+arrows and Ctrl+G retarget, arrow-key pointing, argument line, suggestions, Write / Fill row / Fill down, larger window |
| 105–106 | 9 Dec | Trace window takes focus and keys reliably; Calculation Flow progress; locked row feeds suggestions; Ctrl+Alt+Enter fill down |
| 101–104 | 9 Dec | Panel trace on OneDrive and SharePoint files; workbook name in the panel header; cell styles with borders; cycle messages in the status bar; ribbon key tip Alt, K |
| 100 | 9 Dec | Crash fix: no activation clicks into a closing window or during tests |
| 99 | 1 Dec | Esc in the Trace window returns to the previous row; first click lands in audit windows |
| 97–98 | 1 Dec | Compare: cleared last row reads as deleted cells; padding never "inserted"; Performance Mode restores animations |
| 76–96 | 1 Dec | Builder editor in Excel's reference colours, with caret and selection; reference boxes on the grid |
| 72–75 | 30 Nov | Builder point mode: clicking a cell inserts its reference |
| 70–71 | 29–30 Nov | Compare for large models (sheets matched by name or labels); Trace window opens rows in place; "linked" role in Calculation Flow; Next Version naming; Performance Mode |
| 61 | 24 Nov | Builder evaluates what's typed, not the cell's old value |
| 55–60 | 24 Nov | Trace reads each sheet once into memory: 20 sheets × 5 terms from seconds to under 1 s |
| 51–54 | 24 Nov | Compare aligns rows by label; a typed number added to a formula counts as a formula change |
| 48–50 | 24 Nov | Restored a set of 17 November fixes |
| 37–47 | 15–17 Nov | Audit windows (F01–F22) |
| 31–36 | 31 Oct – 15 Nov | Trace engine, on-grid outlines, formula parser |
| 2–18 | 24–28 Oct | The Ctrl+Q panel: search, sniper, bookmarks, pins, projects, storage |
