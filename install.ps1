# PowerShell One-Line Installer for PrintQ
$repo = "izrael254/printq"
$installDir = "$env:LOCALAPPDATA\PrintQ"

if (-not (Test-Path $installDir)) {
    New-Item -ItemType Directory -Path $installDir -Force | Out-Null
}

Write-Host "Fetching latest PrintQ release..." -ForegroundColor Green
$releaseUrl = "https://api.github.com/repos/$repo/releases/latest"

try {
    $release = Invoke-RestMethod -Uri $releaseUrl
    $asset = $release.assets | Where-Object { $_.name -like "*.exe" } | Select-Object -First 1

    if ($null -eq $asset) {
        Write-Host "Error: No .exe file found in GitHub Releases." -ForegroundColor Red
        exit
    }

    $exePath = Join-Path $installDir "PrintManager.exe"
    Write-Host "Downloading $($asset.name)..." -ForegroundColor Yellow
    Invoke-WebRequest -Uri $asset.browser_download_url -OutFile $exePath

    # Create Desktop Shortcut
    $WshShell = New-Object -ComObject WScript.Shell
    $Shortcut = $WshShell.CreateShortcut("$env:USERPROFILE\Desktop\PrintQ Manager.lnk")
    $Shortcut.TargetPath = $exePath
    $Shortcut.Save()

    Write-Host "PrintQ installed! Launching app..." -ForegroundColor Green
    Start-Process $exePath
} catch {
    Write-Host "Installation failed: $_" -ForegroundColor Red
}
