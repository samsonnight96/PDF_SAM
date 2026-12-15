# Crea dist\PDF Sam Setup.exe, da dare a chi non ha Python. Servono: pip install pyinstaller, e Inno Setup 6.
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean --windowed --name 'PDF Sam' --icon (Resolve-Path ui\icona.ico) `
  --add-data "$PWD\ui;ui" --add-data "$PWD\tessdata;tessdata" --collect-data docx --collect-data pdf2docx --hidden-import pdf2docx `
  --exclude-module onnxruntime --exclude-module pymupdf.layout --exclude-module pymupdf4llm --exclude-module networkx `
  --exclude-module tkinter --specpath build --log-level WARN app.py
if ($LASTEXITCODE) { throw 'PyInstaller non riuscito' }
Get-ChildItem 'dist\PDF Sam' -Recurse -Filter 'opencv_videoio_ffmpeg*.dll' | Remove-Item  # solo per i video
$iscc = "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe", "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe" | Where-Object { Test-Path $_ } | Select-Object -First 1
& $iscc /Q installer.iss
if ($LASTEXITCODE) { throw 'Inno Setup non riuscito' }
Get-Item 'dist\PDF Sam Setup.exe' | Select-Object Name, @{ n = 'MB'; e = { [math]::Round($_.Length / 1MB) } }
