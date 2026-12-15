# Department Sync

Use macOS Terminal or Windows PowerShell 7+. Run both commands from the same folder.

## Install and run

Run this once. Repeat only to update from GitHub and launch the latest version.

```
curl -fLO https://github.com/Somadi12/Automation-agent/archive/refs/heads/main.zip && tar -xf main.zip && ./Automation-agent-main/go.cmd
```

## Older Windows PowerShell (5.1)

If PowerShell rejects `&&`, use this command instead to install or update and launch the app.

```powershell
cmd.exe /d /c "curl.exe -fLO https://github.com/Somadi12/Automation-agent/archive/refs/heads/main.zip && tar.exe -xf main.zip && Automation-agent-main\go.cmd"
```

## Run without updating

For everyday use, run just this command.

```
./Automation-agent-main/go.cmd
```

Python installs automatically. Workbook reviews require desktop Excel and either the Access ODBC driver (Windows) or MDB Tools (Mac).
