# Department Sync

With Git installed and access to the repository, open macOS Terminal or Windows PowerShell in a writable folder. Run this line once to download and launch the app.

```
git clone https://github.com/Somadi12/Automation-agent && ./Automation-agent/run.cmd
```

In Windows PowerShell 5.1, run the two commands separately because it does not support `&&`.

To reopen from the same parent folder, run `./Automation-agent/run.cmd`.

The first launch downloads uv, verifies its checksum and installs Python and the dependencies automatically. Add `--check` to test imports without opening the window.

If uv and Git are already installed, you can also run directly from Git without a local checkout.

```
uvx git+https://github.com/Somadi12/Automation-agent
```

Settings and reviews are in the Department Sync folder under your home directory.

## For workbook reviews

- Desktop Microsoft Excel and access to your planning template and department Access database.
- Windows requires the Microsoft Access ODBC driver for .accdb files matching Python's bitness.
- macOS requires mdb-export from MDB Tools. With Homebrew, run `brew install mdbtools`. Allow Excel automation when prompted.

## First review

Select **Prepare Review**, enter the department name and choose the shared .xlsx or .xlsm template. Enter the fiscal year (for example 25/26), then select the .accdb file. Review and save in Excel, then close the workbook. Use **Choose template…** to change setup.

Settings are saved in depts_config.csv. The reviews folder can contain financial records and database exports. Keep both private.
