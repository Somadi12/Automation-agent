# Department Sync

Open macOS Terminal or Windows PowerShell 7+ in a writable folder. Run this line once to download and launch the app from the public GitHub repository.

```
curl -fLO https://github.com/Somadi12/Automation-agent/archive/refs/heads/main.tar.gz && tar -xzf main.tar.gz && ./Automation-agent-main/go.cmd
```

To reopen from the same folder, run `./Automation-agent-main/go.cmd`. Inside the extracted folder, use `./go.cmd`.

This uses curl and tar. Windows PowerShell 5.1 does not support this command. The first launch downloads uv, verifies its checksum and installs Python and the dependencies automatically. No Git or manual file download is needed.

Settings and reviews are in the Department Sync folder under your home directory.

## For workbook reviews

- Desktop Microsoft Excel and access to your planning template and department Access database.
- Windows requires the Microsoft Access ODBC driver for .accdb files matching Python's bitness.
- macOS requires mdb-export from MDB Tools. With Homebrew, run `brew install mdbtools`. Allow Excel automation when prompted.

## First review

Select **Prepare Review**, enter the department name and choose the shared .xlsx or .xlsm template. Enter the fiscal year (for example 25/26), then select the .accdb file. Review and save in Excel, then close the workbook. Use **Choose template…** to change setup.

Settings are saved in depts_config.csv. The reviews folder can contain financial records and database exports. Keep both private.
