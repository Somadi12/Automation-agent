# Department Sync

Use the same folder each time.

## Install and run

Run this once. Repeat only to update from GitHub and launch the latest version.

**Windows PowerShell (including 5.1)**

```powershell
cmd.exe /d /c "curl.exe -fLO https://github.com/Somadi12/Automation-agent/archive/refs/heads/main.zip && tar.exe -xf main.zip && Automation-agent-main\go.cmd"
```

**macOS Terminal**

```sh
curl -fLO https://github.com/Somadi12/Automation-agent/archive/refs/heads/main.zip && tar -xf main.zip && ./Automation-agent-main/go.cmd
```

## Run without updating

For everyday use, run just this command.

```
./Automation-agent-main/go.cmd
```

Python installs automatically. Workbook reviews require desktop Excel and either the Access ODBC driver (Windows) or MDB Tools (Mac).
