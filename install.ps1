$ErrorActionPreference = 'Stop'
try {
    $dest = Join-Path $env:LOCALAPPDATA 'OriginPlotAssistant\v07'
    New-Item -Path $dest -ItemType Directory -Force | Out-Null
    foreach ($file in @('app.py','demo_data.py','time_units.py','preview_nav.py','cell_analysis.py','metrics.py','ai_diagnosis.py','plot_core.py','origin_bridge.py','requirements.txt','app.ico','app.png','README.md','build_exe.ps1','Build_EXE.vbs')) {
        $from=Join-Path $PSScriptRoot $file; $to=Join-Path $dest $file
        if ($from -ne $to) { Copy-Item -LiteralPath $from -Destination $to -Force }
    }
    if ($PSScriptRoot -ne $dest) { foreach ($folder in @('examples','docs','screenshots')) { Copy-Item -LiteralPath (Join-Path $PSScriptRoot $folder) -Destination $dest -Recurse -Force } }
    Set-Location -LiteralPath $dest
    $python = Join-Path $dest '.venv\Scripts\python.exe'
    $pythonw = Join-Path $dest '.venv\Scripts\pythonw.exe'
    if (-not (Test-Path -LiteralPath $python)) {
        if (Get-Command py -ErrorAction SilentlyContinue) {
            & py -3.12 -m venv .venv
            if ($LASTEXITCODE -ne 0) { & py -3 -m venv .venv }
        } else { & python -m venv .venv }
        if ($LASTEXITCODE -ne 0) { throw 'Python installation not found. Install Python 3.12 first.' }
    }
    & $python -m pip install -r requirements.txt
    if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed.' }
    & $python -c 'import tkinter, openpyxl, matplotlib, win32com.client, win32crypt'
    if ($LASTEXITCODE -ne 0) { throw 'Python dependency check failed.' }
    $iconPath = Join-Path $dest 'app.ico'
    $shell = New-Object -ComObject WScript.Shell
    foreach ($dir in @([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('Programs'))) {
        $link = $shell.CreateShortcut((Join-Path $dir 'Origin Plot Assistant v0.7.lnk'))
        $link.TargetPath = $pythonw
        $link.Arguments = '"' + (Join-Path $dest 'app.py') + '"'
        $link.WorkingDirectory = $dest
        $link.IconLocation = $iconPath + ',0'
        $link.Description = 'Origin Plot Assistant v0.7 - Battery Figure Tool'
        $link.Save()
    }
    Start-Process -FilePath $pythonw -ArgumentList ('"' + (Join-Path $dest 'app.py') + '"') -WorkingDirectory $dest
    exit 0
} catch { Write-Host $_ -ForegroundColor Red; Read-Host 'Press Enter to close'; exit 1 }
