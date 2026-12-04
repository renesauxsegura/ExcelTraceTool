# Trace Tool

Keyboard-driven formula tracing for financial models: a pop-up that lists a cell's
precedents or dependents, jumps to each one as you arrow through, and highlights where you
are in the formula. It also includes colour coding, finance number formats and border cycles.

## What it does

| Function | Shortcut |
|---|---|
| **Trace precedents**: list the cells a formula uses | Ctrl+Shift+[ |
| **Trace dependents**: list the cells that use this cell | Ctrl+Shift+] |
| **Colour code**: blue inputs, black formulas, green links to other sheets, red links to other files | Ctrl+Alt+A |
| **Number format** `#,##0;(#,##0);-` | Ctrl+Shift+1 |
| **Percent format** `0.0%` | Ctrl+Shift+5 |
| **Multiple format** `0.0x` | Ctrl+Shift+8 |
| **Add / remove a decimal** | Ctrl+, / Ctrl+. |
| **Fill right**: copy the formula right, as far as the row above goes | Ctrl+Shift+R |
| **Fill down**: copy the formula down, as far as the column to the left goes | Ctrl+Shift+D |
| **Border cycles**: outside, top, bottom, left, right | Ctrl+Alt+Shift+7 / ↑ / ↓ / ← / → |
| **Clear borders** | Ctrl+Alt+Shift+- |

Every function is also a button on the **Trace Tool** ribbon tab.

**Fill right / down** copy only the formula, so the cells you fill keep their own formatting.
With one cell selected, fill right goes as far as the row above (or the row below, if the row
above is empty there), and fill down as far as the column to the left (or the right). With several
cells selected, they fill just those cells. Ctrl+Z undoes a fill.

**Inside the trace pop-up:**

| Key | Action |
|---|---|
| ↑ / ↓ | Move through the list; the sheet jumps to that cell |
| → (or double-click) | Drill in: trace that cell next |
| ← | Go back one step |
| Enter | Close and stay where you are |
| Esc | Close and return to the cell you started from |

The strip at the top shows the formula with the current reference highlighted.

## Install

For Excel 2016 or later (including Microsoft 365) on **Windows**. It doesn't work on Excel for Mac
or Excel on the web.

1. Download [`ExcelAddin/dist/ExcelTracingTool.zip`](ExcelAddin/dist/ExcelTracingTool.zip)
   (open the file, then click the download button).
2. Right-click the zip → **Properties** → tick **Unblock** → OK. Then right-click it →
   **Extract All**. (Skipping Unblock is the most common reason Excel refuses to run the macros.)
3. Close Excel, open the extracted folder and double-click **Install ExcelTracingTool.cmd**.
   If Windows warns you, click **More info → Run anyway**.
4. Open Excel. A **Trace Tool** tab appears on the ribbon.

To remove it, double-click **Uninstall ExcelTracingTool.cmd**.

### University or work computer?

Managed computers often block `.cmd` installers. A UC Berkeley or company Microsoft 365 licence
doesn't block add-ins by itself, but device management can. No administrator rights are needed
for any of these routes:

- **Installer blocked?** Double-click **ExcelTracingTool-Setup.xlam** in the same folder, click
  **Enable Macros** if asked, then **Yes**. It installs itself from inside Excel.
- **That's blocked too?** Copy `ExcelTracingTool.xlam` into `%APPDATA%\Microsoft\AddIns`, then in
  Excel go to File → Options → Add-ins → Manage: Excel Add-ins → **Go…** and tick ExcelTracingTool.
- **"Macros have been disabled by your administrator"** means your organisation blocks macros
  by policy. Only IT can allow it. `READ ME FIRST.txt` has a short message you can send them.

Full steps are in [`ExcelAddin/installer/READ ME FIRST.txt`](ExcelAddin/installer/READ%20ME%20FIRST.txt).

Prefer not to run an installer? You can import the code into your PERSONAL.XLSB by hand instead;
see `TraceTool-Share/README.md`.

## Privacy and security

- **No network access.** The tool makes no internet or network connections and sends nothing
  anywhere. The code contains no web requests, no links, no email and no calls to outside
  programs. The only Windows components it uses are the built-in text pattern matcher
  (`VBScript.RegExp`) and list object (`Scripting.Dictionary`), both of which work locally.
- **Your files stay put.** It works only inside the workbook you have open: it reads formulas,
  moves the selection, fills formulas and changes formatting. It never saves, copies or reads
  your workbooks or any other files.
- **What installing changes.** The add-in file is copied into your personal add-ins folder
  (`%APPDATA%\Microsoft\AddIns`) and added to Excel's list of add-ins to load, a setting under
  your own Windows account. The setup file also deletes an older `TraceTool.xlam` there if one
  exists. Nothing else on the computer is changed, and no administrator rights are used.
- **Check it yourself.** All the code is in this repository, and the add-in's VBA isn't
  password-protected: in Excel press **Alt+F11** to read exactly what is running. IT teams can
  search the code for `http`, `XMLHTTP`, `WinHttp`, `Shell` or `Declare` and find nothing.

### Check your download

Only use copies from this repository or the shared Drive folder. To confirm a file is exactly the
published one, run this in PowerShell in the folder that holds it and compare the result with the
table below:

```powershell
Get-FileHash .\ExcelTracingTool.zip
```

| File | SHA-256 |
| --- | --- |
| `ExcelTracingTool.zip` | `9B3636D5FCB9C8F8554D963F6E05AD0AC80CDD31813E3CF76B5B4E9025ECF80F` |
| `ExcelTracingTool.xlam` | `80B2691991C11A33E0BD6CA0D34DDC34B81CB11F49A0171790BD3751E9AAD699` |
| `ExcelTracingTool-Setup.xlam` | `80B2691991C11A33E0BD6CA0D34DDC34B81CB11F49A0171790BD3751E9AAD699` |

(The two `.xlam` files are the same file under two names, so they share a fingerprint.)

## Folder map

- **Main folder**: the Excel VBA source (`modTrace.bas`, `frmTrace.frm`/`.frx`, `clsRefToken.cls`,
  `modBorders.bas`, `Module1.bas`). Both Excel install options are built from these.
- `ExcelAddin/`: add-in build script (`Build-AddIn.ps1`), add-in-only code and ribbon (`src/`),
  installer scripts (`installer/`) and the built files (`dist/`).
- `TraceTool-Share/` + `ExcelTraceTool.zip`: the manual PERSONAL.XLSB package.
- `GoogleSheets/`: an experimental Google Sheets version. Not released yet.

## Rebuilding the Excel add-in after changing the VBA

```powershell
powershell -ExecutionPolicy Bypass -File .\ExcelAddin\Build-AddIn.ps1
```

This needs "Trust access to the VBA project object model" turned on in Excel's Trust Center.
Every build produces new files, so update the fingerprints under **Check your download** afterwards:

```powershell
Get-ChildItem .\ExcelAddin\dist -File | Get-FileHash
```

## Licence and disclaimer

Free to use, change and share under the [MIT licence](LICENSE).

The tool is provided **as is, with no warranty**. It only reads formulas and changes formatting,
but always check your own model's numbers; the author isn't responsible for errors in models
built or reviewed with it. This is an independent project, not affiliated with or endorsed by
Microsoft or any other software company.
