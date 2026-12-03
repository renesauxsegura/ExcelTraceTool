# Trace Tool

Macabacus-style formula tracing for financial models: a pop-up that lists a cell's
precedents or dependents, jumps to each one as you arrow through, and highlights where you
are in the formula. It also includes colour coding, finance number formats and border cycles.

## Pick your version

| Version | For | How to get it |
|---|---|---|
| **Excel add-in (easiest)** | Excel 2016+ on Windows | Download `ExcelAddin/dist/TraceTool-Excel.zip`, unzip, double-click **Install Trace Tool.cmd**, restart Excel. See `ExcelAddin/installer/READ ME FIRST.txt`. |
| Excel, PERSONAL.XLSB | Windows Excel, manual install | Import the `.bas` / `.cls` / `.frm` files. See `TraceTool-Share/README.md`. |
| **Google Sheets** | Any browser | Add the files in `GoogleSheets/` to a sheet via Extensions → Apps Script. See `GoogleSheets/README.md`. |

Shortcuts: Excel uses **Ctrl+Shift+[ / ]**. Google Sheets uses **Ctrl+Alt+Shift+9 / 0**, because
Google only allows Ctrl+Alt+Shift + a number for scripts.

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
