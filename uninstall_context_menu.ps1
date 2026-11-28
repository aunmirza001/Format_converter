$ErrorActionPreference = "Stop"
$menuKey = "HKCU:\Software\Classes\SystemFileAssociations\image\shell\FormatConverter"
$startupKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"

if (Test-Path -LiteralPath $menuKey) {
    Remove-Item -LiteralPath $menuKey -Recurse -Force
}

Remove-ItemProperty -LiteralPath $startupKey -Name "FormatConverter" -ErrorAction SilentlyContinue
Write-Host "Removed the Explorer menu and automatic startup entry. Quit the tray app from its icon if it's still running."
