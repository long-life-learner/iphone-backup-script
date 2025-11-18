# ===================================================================================
# iPhone MTP Backup Script - FINAL VERSION
# Auto-scan all folders, file-type filter, retry logic, progress, MTP-safe
# ===================================================================================

$phoneName = 'Apple iPhone'
$targetRootFolder = 'D:\Backup'
$filter = '(.jpg|.jpeg|.png|.mp4|.mov)$'
$maxRetry = 5

function Get-ShellProxy {
    if (-not $global:ShellProxy) {
        $global:ShellProxy = New-Object -ComObject Shell.Application
    }
    $global:ShellProxy
}

# Get the iPhone under "This PC"
function Get-Phone {
    param($phoneName)

    $shell = Get-ShellProxy
    $root = $shell.NameSpace(17)   # Virtual folder "This PC"

    $phone = $root.Items() | Where-Object { $_.Name -eq $phoneName }

    if (-not $phone) {
        Write-Host "❌ iPhone tidak ditemukan. Pastikan iPhone sudah unlock dan pilih 'Trust This Computer'." -ForegroundColor Red
        return $null
    }

    return $phone.GetFolder()
}

# Navigate the MTP folder path step-by-step
function Get-SubFolder {
    param($parentFolder, [string]$path)

    $parts = $path -split '\\'
    $current = $parentFolder

    foreach ($part in $parts) {
        if (-not $part) { continue }

        $item = $current.Items() | Where-Object { $_.Name -eq $part }
        if (-not $item) { return $null }

        $current = $item.GetFolder()
    }

    return $current
}

# Copy a file with retry (MTP can fail frequently)
function CopyWithRetry {
    param(
        $destination,
        $item,
        [string]$targetFilePath,
        [int]$maxRetry
    )

    for ($i = 1; $i -le $maxRetry; $i++) {

        $destination.CopyHere($item, 16)
        Start-Sleep -Milliseconds 400   # MTP delay

        if (Test-Path $targetFilePath) {
            return $true
        }

        Write-Host "⚠️ Retry $i/$maxRetry gagal copy: $($item.Name)" -ForegroundColor Yellow
        Start-Sleep -Milliseconds 800
    }

    Write-Host "❌ Gagal copy setelah retry: $($item.Name)" -ForegroundColor Red
    return $false
}

# -----------------------------------------------------------------------------------
# MAIN PROCESS
# -----------------------------------------------------------------------------------

$phoneRoot = Get-Phone $phoneName
if (-not $phoneRoot) { exit }

# Access "Internal Storage"
$internal = $phoneRoot.Items() | Where-Object { $_.Name -eq 'Internal Storage' }
if (-not $internal) {
    Write-Host "❌ Internal Storage tidak ditemukan." -ForegroundColor Red
    exit
}
$internalFolder = $internal.GetFolder()

# Get ALL folders in Internal Storage (any naming)
$sourceFolders = $internalFolder.Items() | Where-Object { $_.IsFolder }

Write-Host "📂 Ditemukan $($sourceFolders.Count) folder di Internal Storage"
Write-Host "==============================================="

foreach ($folderItem in $sourceFolders) {

    $folderName = $folderItem.Name
    $folder = $folderItem.GetFolder()

    # Filter files by extension
    $items = $folder.Items() | Where-Object { $_.Name -match $filter }

    $total = [int]($items.Count | ForEach-Object { if ($_ -eq $null) { 0 } else { $_ } })

    if ($total -eq 0) {
        Write-Host "⚪ Skip (tidak ada file media): $folderName"
        continue
    }

    # Prepare destination folder
    $destinationFolderPath = Join-Path $targetRootFolder $folderName
    if (-not (Test-Path $destinationFolderPath)) {
        New-Item -ItemType Directory -Path $destinationFolderPath | Out-Null
    }

    $shell = Get-ShellProxy
    $destination = $shell.NameSpace($destinationFolderPath)

    Write-Host "📁 Memproses folder: $folderName — $total file"

    $count = 0

    foreach ($item in $items) {
        $count++
        $fileName = $item.Name
        $targetFile = Join-Path $destinationFolderPath $fileName

        # Progress bar (safe)
        $percent = [math]::Min([int](($count / $total) * 100), 100)
        Write-Progress -Activity "Copying $folderName" `
            -Status "$count / $total" `
            -CurrentOperation $fileName `
            -PercentComplete $percent

        # Skip if exists
        if (Test-Path $targetFile) {
            Write-Host "✔ Skip (exists): $fileName"
            continue
        }

        # Safe copy
        CopyWithRetry -destination $destination -item $item -targetFilePath $targetFile -maxRetry $maxRetry | Out-Null
    }

    Write-Host "✔ Folder selesai: $folderName" -ForegroundColor Green
    Write-Host "-----------------------------------------------"
}

Write-Host ""
Write-Host "======================="
Write-Host "   BACKUP COMPLETED"
Write-Host "=======================" -ForegroundColor Cyan
