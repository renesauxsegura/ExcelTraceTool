# Excel Trace Precedents / Dependents + Border Cycles + formatting shortcuts

A keyboard-driven toolkit for financial modelling in Excel: jump to a formula's precedents or dependents with a
keyboard shortcut, in a small pop-up you can arrow through without leaving the keyboard;
cycle borders with one shortcut per edge; plus a set of finance-formatting shortcuts
(font color-coding, number/percent/multiple formats, add/remove a decimal).

| Shortcut | Action |
|---|---|
| **Ctrl+Shift+[** | Trace **precedents** of the active cell |
| **Ctrl+Shift+]** | Trace **dependents** of the active cell |
| **Ctrl+Alt+Shift+7** | Outside border cycle |
| **Ctrl+Alt+Shift+↑** | Top border cycle |
| **Ctrl+Alt+Shift+↓** | Bottom border cycle |
| **Ctrl+Alt+Shift+←** | Left border cycle |
| **Ctrl+Alt+Shift+→** | Right border cycle |
| **Ctrl+Alt+Shift+-** | Clear all borders |
| **Ctrl+Alt+A** | Wall-Street font color-coding (blue = hard-coded, black = same-sheet formula, green = cross-sheet, red = external link) |
| **Ctrl+Shift+1 / 5 / 8** | Number / percent / multiple format (zero shows as "-") |
| **Ctrl+, / Ctrl+.** | Add / remove a decimal place |
| **Ctrl+Shift+R** | Fill right: copy the formula right as far as the row above goes (formats kept) |
| **Ctrl+Shift+D** | Fill down: copy the formula down as far as the column to the left goes (formats kept) |

Zero values show as "-" (standard finance convention) in all three number formats, and
**Ctrl+Z undoes** the format change immediately after pressing any of these.

VBA only, no add-in/installer to run — six files, install once into your Personal Macro
Workbook, works in every workbook you open afterward. No special security settings needed
for this manual install.

## Install (5 minutes)

**If you don't already have a Personal Macro Workbook:** Record any throwaway macro once
(**View → Macros → Record Macro**, set "Store macro in" to **Personal Macro Workbook**, click
OK, then **Stop Recording**) — this makes Excel create `PERSONAL.XLSB` for you. You only need
to do this once, ever.

**Important: always use "Import File," never copy-paste code into a new module.** Copy-paste
(or any form of retyping/re-pasting code directly into the VBA editor repeatedly) can leave a
`.xlsb` file's internal compiled state out of sync with its own source in a way that's invisible
reading the code but can eventually block macros from running at all. "Import File" avoids this
because it's a clean, single build from the file on disk every time.

**Then — pick whichever matches you:**

### A) You don't have your own macros/shortcuts yet (the simple path)

1. Press **Alt+F11** to open the VBA editor.
2. In the Project pane, find **VBAProject (PERSONAL.XLSB)**, right-click it → **Import File...**
   — do this six times, once each for `modTrace.bas`, `clsRefToken.cls`, `frmTrace.frm`,
   `modBorders.bas`, `modFill.bas`, and `Module1.bas`.
   (`frmTrace.frx` must stay in the same folder as `frmTrace.frm` — don't move one without the
   other; you don't import it separately, Excel pulls it in automatically.)
3. Press **Ctrl+S** (choose "Keep current format" if prompted — `.xlsb` is correct).
4. Close and reopen Excel once, so it re-loads `PERSONAL.XLSB` fresh.

Done — every shortcut above is live in every workbook you open.

### B) You already have your own Auto_Open / macros in PERSONAL.XLSB

Import `modTrace.bas`, `clsRefToken.cls`, `frmTrace.frm`, `modBorders.bas` and `modFill.bas` exactly
as in path A — those five are self-contained and can't conflict with anything you already have.

**Don't import `Module1.bas` directly** — if you already have a module with its own `Auto_Open`,
importing a second one risks two `Auto_Open` subs in the same project, which Excel does not
handle predictably. Instead, open `Module1.bas` in Notepad and hand-pick what you want:

- Want the trace tool, border cycles and fill right / down? Add these lines inside your existing `Auto_Open`:
  ```vb
  Application.OnKey "^{{}", "'PERSONAL.XLSB'!TracePrecedentsHotkey"
  Application.OnKey "^{}}", "'PERSONAL.XLSB'!TraceDependentsHotkey"
  Application.OnKey "^%+7", "'PERSONAL.XLSB'!OutsideBorderCycle"
  Application.OnKey "^%+{UP}", "'PERSONAL.XLSB'!TopBorderCycle"
  Application.OnKey "^%+{DOWN}", "'PERSONAL.XLSB'!BottomBorderCycle"
  Application.OnKey "^%+{LEFT}", "'PERSONAL.XLSB'!LeftBorderCycle"
  Application.OnKey "^%+{RIGHT}", "'PERSONAL.XLSB'!RightBorderCycle"
  Application.OnKey "^%+-", "'PERSONAL.XLSB'!ClearAllBorders"
  Application.OnKey "^+r", "'PERSONAL.XLSB'!FillRightSmart"
  Application.OnKey "^+d", "'PERSONAL.XLSB'!FillDownSmart"
  ```
- Want the formatting shortcuts too? Also copy the `ColorCodeCells`, `FormatNumber` /
  `FormatPercent` / `FormatMultiple`, `IncreaseDecimal` / `DecreaseDecimal`, and their private
  helpers (`ApplyFmt`, `ShiftDecimals`, `AdjustSection`, `HasReference`) into your own module (or
  a new one), and add the matching `Application.OnKey` lines from `Module1.bas`'s `Auto_Open`
  into yours — skip any shortcut keys that collide with ones you already use.

Then save and restart Excel as in path A.

## Border cycles

All five cycle shortcuts (Top/Bottom/Left/Right/Outside) step through the exact same sequence,
applied to whichever edge(s) that shortcut manages:

**None → Dotted → Thin → Thick → Double → None**

Each reads the active cell's *current* border on that edge and steps to the next stage — it's
not tracking separate state, so it still behaves sensibly if you've manually changed the border
between presses (an unrecognized state just restarts the cycle). Each cycle only touches the
edge(s) it manages — Bottom won't disturb a border Left set. **Ctrl+Alt+Shift+-** clears
everything regardless of which cycle applied it.

(Top is included for symmetry with the other edges.)

## Using the trace pop-up

| Key | Action |
|---|---|
| **↑ / ↓** (or click a row) | Select a row — jumps you there immediately, switching sheets if needed, and selects the **whole range** if that row is a multi-cell reference (not just its first cell). Focus stays in the pop-up. |
| **Enter** | Close, stay on the selected cell/range. |
| **→** | Drill in — trace precedents/dependents of the highlighted row. |
| **←** | Drill back out to the previous view. |
| **Esc** | *Doesn't register* — click the **✕** in the corner instead (same effect: closes and returns you to the cell you started from). This is a genuine Excel limitation on modeless pop-ups, not a bug in this tool. |
| **Enlarge / Shrink** button (top-right) | Toggles a larger fixed size, re-centered — handy for long formulas or dependent lists. The choice carries over for the rest of the Excel session. |

The pop-up opens centered on the Excel window, at a fixed, compact size.
First row is always the cell you started from. Ranges (e.g. `SUM(B4:B20)`) show as one row —
and selecting that row highlights the whole range, exactly as Excel's own precedent arrows would.

**Formula tracking strip**: just above the list, a one-line formula preview bolds (in blue) the
piece the highlighted row corresponds to, so arrowing up/down visibly tracks movement through
the formula. Tracing precedents, this is always the
*original* cell's formula (only the bolded piece changes); tracing dependents, each row has its
own formula, with the piece that points back at your original cell bolded within it. The first
row (your starting cell) shows its formula with nothing bolded. A formula too long to fit gets
trimmed with "..." on whichever side matters less, keeping the bolded piece fully visible.

## What the trace tool understands

Same-sheet & cross-sheet refs, quoted sheet names, 3D ranges, whole rows/columns, spilled
ranges, named ranges (resolved to address), structured table references, `INDIRECT`/`OFFSET`/
`INDEX` (shown as a "dynamic reference" with the evaluated target, where resolvable), and
external workbook links (navigable if that workbook is open). Dependents scan the whole
workbook including hidden sheets, active sheet first.

## If a step doesn't quite match your machine

- **The `Application.OnKey` strings for `[` / `]` / `7` / `-`** were determined by testing on a
  US keyboard. They *should* work the same everywhere, since OnKey keys off the character Shift
  produces, not the physical key — but if a shortcut doesn't fire after installing, open the
  Immediate window in the VBA editor (Ctrl+G) and try the "obvious" form instead, e.g.:
  ```vb
  Application.OnKey "^+[", "'PERSONAL.XLSB'!TracePrecedentsHotkey"
  ```
  If that line itself throws an error when you run it, your keyboard needs the special-character
  form instead (what's in the installed code); if it runs without error, test the real keystroke
  to see which one actually fires.
- **Spilled-range precedents** (`A1#`) resolve to the full spilled range only on Excel versions
  with dynamic arrays (Microsoft 365 or Excel 2021+). On older Excel, the base cell is still
  shown correctly — just not the full spill extent.
- Drilling (→) into a multi-cell row still drills from that range's *top-left cell* —
  "precedents of a whole range" isn't well-defined the same way tracing from a single cell is.
- Needs `VBScript.RegExp` and `Scripting.Dictionary`, both standard on any Windows + Office
  install. If your IT department has locked those down, the tool won't load.
- If macros in `PERSONAL.XLSB` ever stop running entirely (a generic "macro may not be
  available" error, even for macros that worked moments before), the fix is to re-import every
  `.bas`/`.cls`/`.frm` fresh via **Import File** into a clean copy of the workbook — see the
  warning at the top about why copy-paste editing can cause this.
