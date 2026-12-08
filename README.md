# SAP B1 Excel Helper

A lightweight Windows tray utility that validates copied Excel A/P Invoice rows and fills them into a new SAP Business One A/P Invoice through the SAP Business One UI API. It reads every value back from SAP and never clicks **Add**.

## Daily workflow

1. In Excel, select one invoice across exactly columns **B:N**, without the Excel header.
2. Press `Ctrl+C`. The helper validates and prepares the invoice immediately; its status shows **Ready**.
3. In SAP Business One, open a new, empty **A/P Invoice** and leave it as the active SAP window.
4. Press the configured global hotkey (`F8` by default) or **Run Now**. The helper fills, in order:
   1. Supplier (from Excel B)
   2. Posting Date (from C; SAP sets Document Date and Due Date)
   3. Supplier Ref. No. and Remarks (both from D)
   4. Every item row (from E:N), cell by cell
5. When the status says **Filled and checked**, review the invoice and click **Add** yourself.

SAP does not have to stay in front while the helper works, and no mouse or keyboard input is sent. After a stopped run you can open a new A/P Invoice and press the hotkey again for the same copy. After a successful fill, the same Document Number asks for confirmation first: once you click Add, SAP shows a new empty A/P Invoice, and a second press would otherwise create a duplicate.

Click the **Hotkey** link in the main status panel, or choose **Hotkey Settings** from the tray menu, to change the shortcut. Function keys F1–F24 can be used alone; other keys require Ctrl or Alt. The setting is saved under `%LOCALAPPDATA%\SapB1ExcelHelper\Config` and remains after updates.

### Supplier matching

The Excel supplier text goes into SAP's supplier **Name** field, the same as typing it there. SAP picks the supplier whose name starts with that text:

- **One match:** SAP fills the supplier code and name, and the helper continues.
- **Several matches** (for example `SIN HWA` for both a trade and a non-trade supplier): SAP opens its **List of Business Partners**. Choose the right supplier there. The helper waits up to five minutes, continues by itself once the invoice shows a supplier, and remembers the choice for that supplier text. Next time the remembered supplier code is entered directly and the list does not open.
- **No match, or the list is closed without a choice:** the helper stops before the Posting Date.

**Remembered Suppliers** (main window or tray menu) lists the remembered choices. Select one and click **Forget** to be asked again next time. Excel text is matched without case and extra spaces.

### Safety checks

- The run starts only when the active SAP window is a new A/P Invoice (Add mode). A saved invoice is never changed: the helper stops with **Nothing was changed**.
- If that new invoice already has data (for example from a stopped run), the helper shows what it holds and asks whether to clear it. On **Yes** it does what you would do by hand with Ctrl+F then Ctrl+A: SAP's Data > Find empties the invoice, then Data > Add starts a new, empty one in its place (neither saves anything), and the helper fills it. If SAP asks whether to continue without saving, click **Yes** in SAP. Answering **No** in either place fills nothing.
- After every field the helper checks that the A/P Invoice is still the active SAP window. If SAP opens a message or any other window, the helper stops and names it.
- Each header field and each item row is read back and compared with Excel (amounts by value, so `SGD 297.54` equals `297.54`). The first difference stops the run with the row, column and both values.
- Empty Excel item cells are skipped, so SAP keeps its own default (for example a default VAT Code or warehouse).
- Choose **Stop** from the tray menu to cancel at the next field. The invoice stays partly filled; check it or close it without adding. A SAP call that is already waiting for SAP finishes first.
- If a remembered supplier code is no longer accepted by SAP, the helper forgets it, so SAP's list opens again next time.
- The helper never clicks SAP **Add** or **Update**.

### Different column layouts on other PCs

The helper writes every value into its SAP column by the column's internal id, not by position, so a different column order in the A/P Invoice item table on a colleague's PC does not matter. If a column the Excel copy needs is hidden by that PC's form settings, the helper shows it in the open invoice (the saved form settings stay as they are). If SAP does not allow that, the helper stops before writing anything and names the column to turn on under **Form Settings > Table Format** (Visible and Active). Hidden columns that the Excel copy leaves empty are left alone.

### Administrator level

SAP Business One only accepts a UI API connection from a program that runs with the same administrator level as SAP. Normally neither runs as administrator. If the helper cannot connect, its message says whether SAP is not running, or which of the two runs as administrator.

## Clipboard validation

The helper expects 13 tab-separated columns corresponding to Excel B:N. It validates:

- exactly 13 columns on every row;
- data rows only, without the Excel header;
- Supplier Name, Document Date, and Document Number from the first row only; later B:D cells may repeat the same values or remain blank;
- a nonblank SAP Code / Item No. in column E for every selected row;
- dates in `dd-MM-yyyy`, `dd/MM/yyyy`, `dd.MM.yyyy`, or `yyyy-MM-dd` format.
- Excel quoted cells and escaped quotes; embedded tabs, line breaks, and NUL characters inside cells are rejected to prevent item-column misalignment.

The helper keeps the validated copy in memory. Excel B goes to the supplier Name field, C to Posting Date (sent to SAP as `yyyyMMdd`, whatever the Windows date format), and D to both Supplier Ref. No. and Remarks; these come from the first row only. Every row's E:N goes to the item columns Item No., Outlets/Location, Quantity, Total (LC), Unit Price, VAT Code, Department, Discount %, UoM Name and Whse.

The helper only reads the clipboard; it never writes to it.

## Data locations

User-editable data and logs are stored under:

```text
%LOCALAPPDATA%\SapB1ExcelHelper\
├── Config\supplier_choices.json   remembered supplier choices
├── Config\hotkey.json
└── Logs\                          one log per month, with what SAP showed for each field
```

These files are kept when the application is updated. A `calibration.json` from version 0.1 is no longer used and can be deleted.

## Install and update

Download the latest `SapB1ExcelHelper-Setup-...-win-x64.exe` from the GitHub Releases page. The installer is per-user and does not require Administrator permission. Start the helper normally, the same way as SAP (see **Administrator level**).

Installing a newer version over the existing version updates the application while preserving remembered suppliers, hotkey settings, and logs under `%LOCALAPPDATA%`. Older `supplier_mapping.csv` and `calibration.json` files are left untouched but are no longer used.

The helper checks this repository for a newer GitHub Release at startup, at most once every 12 hours. When an update is available it shows a visible prompt with **Download & Install** and **Later** options. It never installs silently. Choosing Download & Install downloads the Windows installer, verifies its GitHub-provided SHA-256 digest, and opens the normal setup wizard for the user to complete. A manual **Check for Updates** action is available in the main window and tray menu.

## Building locally

Requirements:

- Windows x64
- .NET 8 SDK
- NSIS 3.12 for the installer

```powershell
dotnet run --project .\tests\SapB1ExcelHelper.SmokeTests\SapB1ExcelHelper.SmokeTests.csproj -c Release
dotnet publish .\SapB1ExcelHelper\SapB1ExcelHelper.csproj -c Release -r win-x64 --self-contained true -o .\artifacts\publish
& "${env:ProgramFiles(x86)}\NSIS\makensis.exe" /DAPP_VERSION=0.2.0-beta.1 .\installer\SapB1ExcelHelper.nsi
```

Optional native clipboard integration verification:

```powershell
dotnet run --project .\tests\SapB1ExcelHelper.SmokeTests\SapB1ExcelHelper.SmokeTests.csproj -c Release -- --native-clipboard-integration
```

This launches a disposable child process in a new noninteractive window station so the real user's clipboard is never accessed. Some Windows accounts refuse this isolation; the explicit integration run then fails before clipboard access. Ordinary smoke tests print a clear skip notice. They cover the parser, the supplier memory, and the invoice writer against a simulated SAP A/P Invoice (write order, refusals, supplier list, cancellation, popups and read-back differences). Passing simulations are not SAP acceptance: test new versions on the company PC with a real SAP A/P Invoice, and do not click Add on test documents you do not want.
The Windows release CI opts into the clipboard integration test.

## Publishing a new version

Update the version in `SapB1ExcelHelper.csproj`, commit it, and push a version tag:

```powershell
git tag v0.1.1
git push origin main --tags
```

GitHub Actions builds the self-contained executable, Windows installer, portable ZIP, and GitHub Release automatically.

## Current limitations

- Windows x64 and SAP Business One only. Verified against SAP Business One 9.2 (9.20.190) PL09, 64-bit.
- The A/P Invoice field ids and item column ids are fixed in `Services/Sap/ApInvoiceLayout.cs`. If a PC's A/P Invoice form settings hide one of these item columns, SAP may refuse that cell; the helper then stops with SAP's message.
- The helper connects with SAP's development connection string, which SAP accepts only from a program at the same administrator level.
- Read-back proves what SAP shows in each field, not that SAP will accept the document on **Add**: SAP's own validation (for example period locks or approval rules) still runs when you add it.
- The self-contained package includes .NET so company PCs do not need to install a runtime.
