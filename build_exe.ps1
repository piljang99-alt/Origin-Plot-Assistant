$ErrorActionPreference='Stop'
try {
    $dest=Join-Path $env:LOCALAPPDATA 'OriginPlotAssistant\v07'
    Set-Location -LiteralPath $dest
    $python=Join-Path $dest '.venv\Scripts\python.exe'
    if (-not (Test-Path $python)) { throw 'Run Install.vbs first.' }
    & $python -m pip install 'pyinstaller>=6,<7'
    if ($LASTEXITCODE -ne 0) { throw 'PyInstaller install failed.' }
    $iconPath = Join-Path $dest 'app.ico'
    & $python -m PyInstaller --noconfirm --clean --onedir --windowed --name OriginPlotAssistant --icon $iconPath --add-data 'app.ico;.' --add-data 'app.png;.' --add-data 'examples;examples' --hidden-import win32com.client.dynamic --hidden-import pythoncom --hidden-import pywintypes --hidden-import win32crypt app.py
    if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }
    $exe=Join-Path $dest 'dist\OriginPlotAssistant\OriginPlotAssistant.exe'
    if (-not (Test-Path $exe)) { throw 'Executable not found.' }
    $shell=New-Object -ComObject WScript.Shell
    foreach ($dir in @([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('Programs'))) {
        $link=$shell.CreateShortcut((Join-Path $dir 'Origin Plot Assistant v0.7.lnk'))
        $link.TargetPath=$exe; $link.Arguments=''; $link.WorkingDirectory=Split-Path $exe; $link.IconLocation=$iconPath+',0'; $link.Save()
    }
    Write-Host "Executable created: $exe"; Start-Process explorer.exe (Split-Path $exe); Read-Host 'Press Enter to close'
} catch { Write-Host $_ -ForegroundColor Red; Read-Host 'Press Enter to close'; exit 1 }
