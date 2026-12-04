# Trace Precedents / Dependents + Border Cycles — how to use

Installed in your Personal Macro Workbook (`PERSONAL.XLSB`), so it works in every workbook you open.

## Shortcuts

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

The trace shortcuts replace Excel's built-in Ctrl+Shift+{ / Ctrl+Shift+} (select-all-precedents/dependents) — intentional, per your original request. The border shortcuts are Outside, Bottom, Left, Right and Clear, plus Top (Ctrl+Alt+Shift+↑) for symmetry with the other three edges.

Your existing shortcuts are unaffected: Ctrl+Alt+A (color coding), Ctrl+Shift+1 / 5 / 8 (number/percent/multiple format), Ctrl+, and Ctrl+. (add/remove a decimal).

**Fill right / fill down (Ctrl+Shift+R / Ctrl+Shift+D):** click the first formula in a row and press Ctrl+Shift+R to copy it right as far as the row above goes (for example, across the whole timeline). Ctrl+Shift+D copies down as far as the column to the left goes. If that neighbour is empty, the row below (or column to the right) is used instead. With several cells selected, only those are filled. Only formulas and values are copied, so the target cells keep their formatting, and Ctrl+Z undoes the fill.

**Zero values now show as "-"** (standard finance convention) in all three number formats — Ctrl+Shift+1/5/8 and the decimal +/- shortcuts. **Ctrl+Z undoes** the format change immediately after pressing any of these, same as it would for a manual edit.

## Border cycles

All five cycle shortcuts (Top/Bottom/Left/Right/Outside) step through the exact same sequence, applied to whichever edge(s) that shortcut manages:

**None → Dotted → Thin → Thick → Double → None**

Each reads the active cell's *current* border on that edge and steps to the next stage — it's not tracking separate state, so it still behaves sensibly if you've manually changed the border between presses (an unrecognized state just restarts the cycle). Each cycle only touches the edge(s) it manages — the Bottom cycle won't disturb a border you set with the Left cycle. **Ctrl+Alt+Shift+-** clears everything regardless of which cycle applied it.

## Inside the trace pop-up

| Key | Action |
|---|---|
| **↑ / ↓** (or click a row) | Select a row — jumps you there immediately, switching sheets if needed, and selects the **whole range** if that row is a multi-cell reference (not just its first cell). Focus stays in the pop-up, so you can keep arrowing. |
| **Enter** | Close the pop-up, stay on the selected cell/range. |
| **→** | Drill in — trace precedents/dependents of the highlighted row (from its *top-left cell* if it's a multi-cell range). |
| **←** | Drill back out to the previous view. |
| **Esc** | *Doesn't register* — see Known limitations. **Click the ✕ in the pop-up's corner instead**: it does exactly what Esc should (closes the pop-up, returns you to the cell you started from). |
| **Enlarge / Shrink** button (top-right) | Toggles a larger fixed size, re-centered — useful when formulas or dependent lists run long. Your choice carries over to the next time you open the pop-up, for the rest of the Excel session. |

The pop-up opens centered on the Excel window, at a fixed size (now a bit more compact). The first row is always the cell you started from. For precedents, the rows below are listed left-to-right in the order they appear in the formula. Ranges (e.g. `SUM(B4:B20)`) show as one row, not one per cell — and selecting that row highlights all of `B4:B20`, exactly as Excel's own precedent arrows would.

**Formula tracking strip**: just above the list, a one-line formula preview shows *where* the highlighted row sits — the matching piece shown in **bold blue** — so arrowing up/down visibly tracks movement through the formula.
- Tracing **precedents**: this always shows the *original* cell's formula; only which piece is bolded changes as you arrow through rows.
- Tracing **dependents**: each row is a different cell with its own formula, so the formula shown changes per row, with the piece that references your original cell bolded within it.
- Selecting the first row (the cell you started from) shows its formula with nothing bolded — there's no "piece" to point at for that one.
- A formula too long to fit is trimmed with "..." on whichever side is least relevant, keeping the bolded piece (or the start of the formula, if nothing's highlighted) fully visible.

## What the trace tool understands

- Same-sheet and cross-sheet references, including quoted sheet names (`'Income Statement'!B4`) and 3D ranges (`Sheet1:Sheet3!A1`).
- Whole rows/columns, spilled ranges (`A1#`), named ranges (shown resolved to their address).
- Structured table references (`Table1[Column1]`).
- `INDIRECT` / `OFFSET` / `INDEX`: shown as a "dynamic reference" row with the evaluated target address, where it can be resolved. `OFFSET`/`INDEX`'s literal base cell is also listed separately as a normal precedent, since it genuinely is one.
- External workbook references: navigable if that workbook is currently open; if not, shown greyed-out-in-spirit (not navigable, with a note) — click does nothing rather than erroring.
- Dependents scan the whole workbook, including hidden sheets (flagged `[hidden]`), active sheet first then tab order.

## Known limitations

- **Esc doesn't close the trace pop-up.** Confirmed by testing, not just unimplemented: Excel never delivers the Esc keystroke to a modeless VBA window, by design. **Click the ✕** instead — a complete substitute, including returning you to your original cell.
- Drilling (→) into a multi-cell precedent/dependent row drills from that range's *top-left cell* — "precedents of a whole range" isn't well-defined the same way tracing from a single cell is.
- 3D references (`Sheet1:Sheet3!A1`) navigate to the *first* sheet only, same as Excel's own precedent arrows do.
- Spilled ranges are detected for precedents; for dependents, a formula referencing `A1#` is matched against the spill's anchor cell only.

## Source files

Saved in this folder, so you can reinstall later — **Alt+F11 → right-click VBAProject (PERSONAL.XLSB) → Import File**, once per file:

- `modTrace.bas` — the trace engine (formula tokenizer + precedent/dependent logic)
- `clsRefToken.cls` — small data-holder class the engine uses internally
- `frmTrace.frm` + `frmTrace.frx` — the trace pop-up window (import the `.frm`; keep the `.frx` alongside it in the same folder — you don't import it separately, Excel pulls it in automatically)
- `modBorders.bas` — the border-cycle macros
- `Module1.bas` — your Personal Macro Workbook's module (your original formatting shortcuts, plus `Auto_Open` now also wiring up the trace and border shortcuts)

**Use "Import File," not copy-paste**, if you're ever rebuilding this from these files — see the note below on why that matters.

A backup of your original, pre-change `PERSONAL.XLSB` (`PERSONAL_backup_20261007_224203.XLSB`) is in this folder.

`TraceTestBook.xlsx` / `ExternalBook.xlsx` are test fixtures used to validate the trace tool — not needed for normal use, kept here for reference.

## A note on today's troubleshooting

While adding the border tool, `PERSONAL.XLSB` stopped running *any* macro — including ones that had worked fine moments earlier — with a generic "macro may not be available" error. That took a long time to track down. The short version: I'd been repeatedly editing the file's VBA code via direct in-place text replacement (fast, but it's not how Excel's own "Import File" works), and after enough rapid cycles of that, something in the file's internal compiled state got out of sync with its own source code — invisible when reading the code, but enough to block execution entirely. The fix was rebuilding the file from a clean base using proper file import for every component, which is now what's installed and verified working after a full Excel restart. If this ever recurs, that same rebuild — Import File for each `.bas`/`.cls`/`.frm` into a fresh copy of the pre-trace-tool backup — is the reliable fix.

## A note on this round's troubleshooting

While adding the formula-tracking strip, my own install script briefly got confused between two *different* VBA projects that both happen to be named "VBAProject" internally — yours (`PERSONAL.XLSB`) and Microsoft's own Analysis ToolPak add-in (`FUNCRES.XLAM`), which Excel also loads automatically. Looking it up by that name returned Microsoft's one instead of yours, so for a while I was correctly building and testing the new feature, just in the wrong project — which looked exactly like your whole toolkit had vanished, when really it was untouched the entire time. Nothing was written to the Microsoft file (it never got saved), and once I looked projects up by their file path instead of by name, everything lined up and the real fix went into your actual `PERSONAL.XLSB` and is now verified to survive a full Excel restart.

## One thing to undo

Turn back off: **File → Options → Trust Center → Trust Center Settings → Macro Settings → "Trust access to the VBA project object model"** — only needed while I was installing this.
