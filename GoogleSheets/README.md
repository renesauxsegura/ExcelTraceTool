# Trace Tool for Google Sheets

> **Experimental, not released.** This version still needs work on speed and reliability.
> Use the Excel add-in for now.

The Excel Trace Tool, rebuilt for Google Sheets with Apps Script: a trace pop-up for
precedents and dependents (with the formula strip that highlights where you are), plus
colour coding and the finance number formats.

## Shortcuts

Google only lets scripts use **Ctrl+Alt+Shift + a number** (Mac: **Cmd+Option+Shift + a number**),
so the trace keys are the closest match to Ctrl+Shift+9 / 0:

| Shortcut | Action |
|---|---|
| **Ctrl+Alt+Shift+9** | Trace precedents |
| **Ctrl+Alt+Shift+0** | Trace dependents |
| Ctrl+Alt+Shift+2 | Colour code (blue inputs, black formulas, green other sheets, red other files) |
| Ctrl+Alt+Shift+1 / 5 / 8 | Number / percent / multiple (0.0x) format |
| Ctrl+Alt+Shift+3 / 4 | Add / remove a decimal |

Everything is also in the **Trace Tool** menu.

In the trace pop-up: **↑/↓** move (the sheet jumps there), **→** drill in, **←** go back,
**Enter** close and stay, **Esc** close and return to where you started. Click **Enlarge** for a
bigger window.

## Set it up (once, about 5 minutes)

1. Create a new Google Sheet (go to `sheets.new`) and name it something like **Trace Tool template**.
2. Click **Extensions → Apps Script**.
3. In the Apps Script editor, click the **gear (Project Settings)** on the left and tick
   **Show "appsscript.json" manifest file in editor**. Go back to the **Editor** (`< >` icon).
4. Add the four files from this folder:
   - `Code.gs`: replace everything in the existing `Code.gs` with this file's contents.
   - `Parser.gs`: click **+ → Script**, name it `Parser`, paste.
   - `TraceDialog.html`: click **+ → HTML**, name it `TraceDialog`, paste.
   - `appsscript.json`: replace its contents with this file's contents.
5. Click **Save** (disk icon), go back to the sheet and **reload the page**. A **Trace Tool** menu appears.
6. The first time, run **Trace Tool → Trace precedents** from the menu. Google asks for permission:
   **Continue → choose your account → Advanced → Go to (project name) (unsafe) → Allow**.
   It says "unsafe" only because Google hasn't reviewed a script you wrote yourself; it can only
   read and change the spreadsheet it's attached to.

After that, the shortcuts work in that spreadsheet.

## Using it in other spreadsheets

The script lives **inside** the spreadsheet you added it to, so:

- **New models:** start from a copy of your template (**File → Make a copy**). The script and
  shortcuts come along.
- **Sharing with someone:** share the template, but change the end of the link from `/edit` to
  `/copy`. They get their own copy and do step 6 once.
- **An existing spreadsheet:** repeat steps 2–6 in that file.

(A Google "add-on" would work in every spreadsheet at once, but Google doesn't allow add-ons to
have keyboard shortcuts, and publishing one requires Google's review. The template keeps your shortcuts.)

## Differences from the Excel version

- Shortcuts use Ctrl+Alt+Shift + number (see above).
- Opening the pop-up takes a second or two: the script reads the whole spreadsheet once. After that,
  tracing, drilling in (→) and going back (←) happen instantly inside the pop-up. Moving through
  the list jumps the sheet in the background, which can lag slightly behind fast key presses.
- The pop-up works from a snapshot taken when it opened. Close and reopen it after editing formulas.
- `INDIRECT` / `OFFSET` / `INDEX` show as "dynamic reference" and can't be followed;
  `IMPORTRANGE` shows as "another file".
- Border cycles aren't included yet.

## Files

| File | What it is |
|---|---|
| `Code.gs` | Menu, spreadsheet snapshot for the pop-up, formatting |
| `Parser.gs` | Formula parsing (same logic as the Excel version) and the trace engine the pop-up runs |
| `TraceDialog.html` | The trace pop-up |
| `appsscript.json` | Permissions and keyboard shortcuts |
| `test/parser.test.js` | Parser tests: `node GoogleSheets/test/parser.test.js` |
