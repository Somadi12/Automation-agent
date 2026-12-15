# Department Sync

Run the command for your computer from any folder. Use it again to reopen the app. No Git, Python, uv or manual download is required.

**Windows PowerShell**

```powershell
irm https://raw.githubusercontent.com/Somadi12/Automation-agent/main/w.ps1 | iex
```

**macOS Terminal**

```sh
curl -fsSL https://raw.githubusercontent.com/Somadi12/Automation-agent/main/m.sh | sh
```

These commands execute code from the repository's current main branch. Only run them if you trust the repository. They require public access and an internet connection. Each launch downloads a temporary copy of the app. The launcher caches uv, Python and dependencies between runs.

Settings and reviews are in the Department Sync folder under your home directory.

## For workbook reviews

- Desktop Microsoft Excel and access to your planning template and department Access database.
- Windows requires the Microsoft Access ODBC driver for .accdb files matching Python's bitness.
- macOS requires mdb-export from MDB Tools. With Homebrew, run `brew install mdbtools`. Allow Excel automation when prompted.

## First review

Select **Prepare Review**, enter the department name and choose the shared .xlsx or .xlsm template. Enter the fiscal year (for example 25/26), then select the .accdb file. Review and save in Excel, then close the workbook. Use **Choose template…** to change setup.

Settings are saved in depts_config.csv. The reviews folder can contain financial records and database exports. Keep both private.
