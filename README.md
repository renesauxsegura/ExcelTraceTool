# Trace Tool

Keyboard-driven formula tracing for financial models: a pop-up that lists a cell's
precedents or dependents, jumps to each one as you arrow through, and highlights where you
are in the formula. It also includes colour coding, finance number formats and border cycles.

## What it does

| Function | Excel (Windows) | Google Sheets |
|---|---|---|
| **Trace precedents**: list the cells a formula uses | Ctrl+Shift+[ | Ctrl+Alt+Shift+9 |
| **Trace dependents**: list the cells that use this cell | Ctrl+Shift+] | Ctrl+Alt+Shift+0 |
| **Colour code**: blue inputs, black formulas, green links to other sheets, red links to other files | Ctrl+Alt+A | Ctrl+Alt+Shift+2 |
| **Number format** `#,##0;(#,##0);-` | Ctrl+Shift+1 | Ctrl+Alt+Shift+1 |
| **Percent format** `0.0%` | Ctrl+Shift+5 | Ctrl+Alt+Shift+5 |
| **Multiple format** `0.0x` | Ctrl+Shift+8 | Ctrl+Alt+Shift+8 |
| **Add / remove a decimal** | Ctrl+, / Ctrl+. | Ctrl+Alt+Shift+3 / 4 |
| **Border cycles**: outside, top, bottom, left, right | Ctrl+Alt+Shift+7 / ↑ / ↓ / ← / → | not available |
| **Clear borders** | Ctrl+Alt+Shift+- | not available |

On a Mac, Google Sheets uses Cmd+Option+Shift instead of Ctrl+Alt+Shift. The Excel version is
Windows-only. In Excel, every function is also a button on the **Trace Tool** ribbon tab; in Google
Sheets, they are in the **Trace Tool** menu.

**Inside the trace pop-up:**

| Key | Action |
|---|---|
| ↑ / ↓ | Move through the list; the sheet jumps to that cell |
| → (or double-click) | Drill in: trace that cell next |
| ← | Go back one step |
| Enter | Close and stay where you are |
| Esc | Close and return to the cell you started from |

The strip at the top shows the formula with the current reference highlighted.

## Pick your version

| Version | For | How to get it |
|---|---|---|
| **Excel add-in (easiest)** | Excel 2016+ on Windows | Download `ExcelAddin/dist/TraceTool-Excel.zip`, unzip, double-click **Install Trace Tool.cmd**, restart Excel. See `ExcelAddin/installer/READ ME FIRST.txt`. |
| Excel, PERSONAL.XLSB | Windows Excel, manual install | Import the `.bas` / `.cls` / `.frm` files. See `TraceTool-Share/README.md`. |
| **Google Sheets** | Any browser | Add the files in `GoogleSheets/` to a sheet via Extensions → Apps Script. See `GoogleSheets/README.md`. |

Google Sheets shortcuts differ from Excel's because Google only allows Ctrl+Alt+Shift + a number
for scripts.

## Folder map

- **Main folder**: the Excel VBA source (`modTrace.bas`, `frmTrace.frm`/`.frx`, `clsRefToken.cls`,
  `modBorders.bas`, `Module1.bas`). Both Excel versions are built from these.
- `ExcelAddin/`: add-in build script (`Build-AddIn.ps1`), add-in-only code and ribbon (`src/`),
  installer scripts (`installer/`) and the built files (`dist/`).
- `GoogleSheets/`: the Apps Script version and its parser tests.
- `TraceTool-Share/` + `ExcelTraceTool.zip`: the manual PERSONAL.XLSB package.

## Rebuilding the Excel add-in after changing the VBA

```powershell
powershell -ExecutionPolicy Bypass -File .\ExcelAddin\Build-AddIn.ps1
```

This needs "Trust access to the VBA project object model" turned on in Excel's Trust Center.

## Licence and disclaimer

Free to use, change and share under the [MIT licence](LICENSE).

The tool is provided **as is, with no warranty**. It only reads formulas and changes formatting,
but always check your own model's numbers; the author isn't responsible for errors in models
built or reviewed with it. This is an independent project, not affiliated with or endorsed by
Microsoft, Google or any other software company.
