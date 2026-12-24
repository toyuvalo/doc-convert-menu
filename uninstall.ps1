# uninstall.ps1 — Remove Doc Convert context menu entries
# Run: powershell -ExecutionPolicy Bypass -File uninstall.ps1

Write-Host "Uninstalling Doc Convert Context Menu..." -ForegroundColor Cyan
Write-Host ""

function Remove-DocConvertRegistryKeys {
    param(
        [string[]]$Extensions = @(
            '.jpg', '.jpeg', '.png', '.webp', '.bmp',
            '.tiff', '.tif', '.gif', '.heic', '.heif',
            '.avif', '.jxl', '.jp2',
            '.pdf',
            '.docx', '.doc', '.odt', '.rtf',
            '.xlsx', '.xls', '.ods',
            '.pptx', '.ppt', '.odp'
        ),
        [string]$MenuName = "DocConvert"
    )
    $removed = 0
    foreach ($ext in $Extensions) {
        $regPath = "HKCU:\Software\Classes\SystemFileAssociations\$ext\shell\$MenuName"
        if (Test-Path -LiteralPath $regPath) {
            Remove-Item -LiteralPath $regPath -Recurse -Force -ErrorAction SilentlyContinue
            Write-Host "  Removed: $ext" -ForegroundColor DarkGray
            $removed++
        }
    }
    return $removed
}

Remove-DocConvertRegistryKeys | Out-Null

Write-Host ""
Write-Host "Uninstall complete." -ForegroundColor Green
Write-Host ""
Read-Host "Press Enter to close"
