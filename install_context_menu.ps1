$ErrorActionPreference = "Stop"

$appPath = Join-Path $PSScriptRoot "app.py"
$requirementsPath = Join-Path $PSScriptRoot "requirements.txt"
if (-not (Test-Path -LiteralPath $appPath)) {
    throw "Application not found: $appPath"
}
if (-not (Test-Path -LiteralPath $requirementsPath)) {
    throw "Requirements file not found: $requirementsPath"
}

$pythonCommand = Get-Command python.exe -All -ErrorAction Stop |
    Where-Object { $_.Source -notlike "*\WindowsApps\*" } |
    Select-Object -First 1
if (-not $pythonCommand) {
    throw "Install Python 3.10+ with Tcl/Tk support and add it to PATH."
}

$pythonPath = $pythonCommand.Source
$pythonwPath = Join-Path (Split-Path $pythonPath) "pythonw.exe"
if (-not (Test-Path -LiteralPath $pythonwPath)) {
    throw "pythonw.exe was not found beside $pythonPath. Install Python with Tcl/Tk support."
}

& $pythonPath -m pip install -r $requirementsPath
if ($LASTEXITCODE -ne 0) {
    throw "Dependency installation failed. See the pip output above."
}

$menuKey = "HKCU:\Software\Classes\SystemFileAssociations\image\shell\FormatConverter"
$commandKey = Join-Path $menuKey "command"
New-Item -Path $commandKey -Force | Out-Null
Set-Item -Path $menuKey -Value "Convert image..."
Set-Item -Path $commandKey -Value "`"$pythonwPath`" `"$appPath`" `"%1`""

$startupKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
$backgroundCommand = "`"$pythonwPath`" `"$appPath`" --background"
New-ItemProperty -Path $startupKey -Name "FormatConverter" -Value $backgroundCommand -PropertyType String -Force | Out-Null
Start-Process -FilePath $pythonwPath -ArgumentList "`"$appPath`" --background" -WindowStyle Hidden

Write-Host "Installed. The Ctrl+drag format wheel will run at sign-in."
Write-Host "Hold Ctrl while dragging an image, then drop it on a format slice."
