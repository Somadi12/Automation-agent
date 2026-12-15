: <<'MAC'
@echo off
setlocal
cd /d "%~dp0" || exit /b 1
set "TOOLS=%LOCALAPPDATA%\Department Sync\uv-0.8.22"
if exist "%TOOLS%\uv.exe" goto launch
echo Preparing Department Sync...
powershell.exe -NoProfile -NonInteractive -Command "$ErrorActionPreference='Stop'; $a='x86_64'; $h='5049375aa2a5162f132b2c1cb992e25d42d47d934cab8c174dbe6f60973dcc12'; if ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64') {$a='aarch64'; $h='dbb3a5bd06d20c9ab8bb9a79c7c4fb5832ca1c7ba5f231a020bc92e5a3c6dcf4'}; $z=[IO.Path]::GetTempFileName()+'.zip'; try { $ProgressPreference='SilentlyContinue'; Invoke-WebRequest -UseBasicParsing ('https://github.com/astral-sh/uv/releases/download/0.8.22/uv-'+$a+'-pc-windows-msvc.zip') -OutFile $z; if ((Get-FileHash $z).Hash -ne $h) {throw 'Download verification failed'}; Expand-Archive -LiteralPath $z -DestinationPath $env:TOOLS -Force } finally {Remove-Item -LiteralPath $z -ErrorAction SilentlyContinue}"
if errorlevel 1 exit /b 1
:launch
"%TOOLS%\uv.exe" run --no-project --managed-python --python 3.13 --with-requirements requirements.txt department_sync.py %*
exit /b %errorlevel%
MAC
set -eu
cd "$(dirname "$0")"
tools="$HOME/Library/Application Support/Department Sync/uv-0.8.22"
if [ ! -x "$tools/uv" ]; then
    echo "Preparing Department Sync..."
    case "$(uname -m)" in
        arm64) arch=aarch64; hash=3f61099e261e449527141dbf125629fab33ad696468c8c90cebbac40185a306c ;;
        x86_64) arch=x86_64; hash=76638fdcfa91357858771551a1c88de1f7c3b270b33ab1866f8a0618d9e442d8 ;;
        *) echo "Unsupported Mac architecture"; exit 1 ;;
    esac
    mkdir -p "$tools"
    tmp=$(mktemp -d "$tools/download.XXXXXXXX")
    asset="uv-$arch-apple-darwin"
    curl -fLsS "https://github.com/astral-sh/uv/releases/download/0.8.22/$asset.tar.gz" -o "$tmp/archive"
    echo "$hash  $tmp/archive" | shasum -a 256 -c -
    tar -xzf "$tmp/archive" -C "$tmp" "$asset/uv"
    mv "$tmp/$asset/uv" "$tools/uv"
    unlink "$tmp/archive"
    rmdir "$tmp/$asset" "$tmp"
fi
exec "$tools/uv" run --no-project --managed-python --python 3.13 --with-requirements requirements.txt department_sync.py "$@"
