
# Daily Cash Entry

![Build](https://github.com/vishala5000/Daily-Cash-Entry/actions/workflows/build.yml/badge.svg)

A colorful, lightweight **native C++ Win32** cash-register app for daily operator entries.
**One universal 32-bit EXE** runs on **Windows 7, 8, 8.1, 10 and 11 - both 32-bit and 64-bit**
(on 64-bit Windows it runs through WoW64). No .NET, no runtime, no dependencies.

## Features
- **+ ADD OPERATOR** - fetches today's date (dd/mm/yyyy) automatically and asks:
  Name, Amount, Expense, Swipe/QR, **Cash Paid (auto = Amount - Expense - Swipe, editable)**.
- **+ ADD MORE** appears after the first entry to keep adding operators for that date.
- **Auto-save** after every change into ONE real Excel workbook `DailyCashEntry.xlsx`
  located **next to the app**. Styled exactly like the register sheet:
  `DATE | NAME | AMOUNT | EXP | SWIPE | CASH PAID` with a bold **TOTAL** row per date
  and thousands separators (313,748).
- **VIEW DATA** - pick any saved date and see exactly the entries entered on that date
  (rows keep their own dates, e.g. a 04/12 session can contain 03/12 rows), plus TOTAL.
  "All Dates" shows everything.
- **PRINT A4** - perfectly centered, Excel-style grid table on A4 paper, with title,
  date, header band, alternating rows and highlighted TOTAL. Multi-page aware.
- **DELETE** entry, **OPEN EXCEL** button, live totals dashboard cards,
  keyboard shortcuts: Ctrl+N add, Ctrl+P print, Del delete, F5 view.
- If the xlsx is open in Excel while saving, the app keeps data in memory, writes a
  recovery copy and auto-retries every 15 seconds.

## Download
Get `DailyCashEntry-Windows-Universal.zip` from the latest **Release**. It contains:
- `DailyCashEntry-Setup.exe` - installer (per-user, no admin required)
- `Portable\DailyCashEntry.exe` - portable version (same app)

## Build
Push to `main` - GitHub Actions compiles with MSVC (x86, `/MT` static CRT,
`/arch:IA32`, subsystem 6.00), builds the NSIS installer and publishes the ZIP.
