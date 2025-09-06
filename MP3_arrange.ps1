# mp3_organizer_progress.ps1
$logFile = "G:\MP3_Organizer_Log.txt"
"=== MP3 Organizer Log - $(Get-Date) ===" | Out-File -FilePath $logFile

$path = Read-Host "Enter the path where your MP3 files are (default G:\)"
if ([string]::IsNullOrWhiteSpace($path)) { $path = "G:\" }

Write-Output "Scanning $path for MP3 files..." | Tee-Object -FilePath $logFile -Append

$shell = New-Object -ComObject Shell.Application

$files = Get-ChildItem -Path $path -Filter *.mp3 -Recurse -File

if ($files.Count -eq 0) {
    Write-Output "No MP3 files found in $path." | Tee-Object -FilePath $logFile -Append
    Pause
    exit
}

$total = $files.Count
Write-Output "Found $total MP3 file(s)." | Tee-Object -FilePath $logFile -Append

$counter = 0
foreach ($file in $files) {
    $counter++
    Write-Progress -Activity "Organizing MP3s" -Status "Processing $counter of $total" -PercentComplete (($counter / $total) * 100)

    try {
        $folder = $shell.Namespace($file.DirectoryName)
        $fileItem = $folder.ParseName($file.Name)

        $artist = $folder.GetDetailsOf($fileItem, 13)
        $album = $folder.GetDetailsOf($fileItem, 14)

        if ([string]::IsNullOrWhiteSpace($artist)) { $artist = "Unknown Artist" }
        if ([string]::IsNullOrWhiteSpace($album)) { $album = "Unknown Album" }

        # Sanitize folder names
        $invalidChars = [System.IO.Path]::GetInvalidFileNameChars() + [System.IO.Path]::GetInvalidPathChars()
        foreach ($c in $invalidChars) {
            $artist = $artist -replace [Regex]::Escape($c), '_'
            $album = $album -replace [Regex]::Escape($c), '_'
        }
        $artist = $artist.Trim()
        $album = $album.Trim()
        if ($artist.Length -eq 0) { $artist = "Unknown Artist" }
        if ($album.Length -eq 0) { $album = "Unknown Album" }

        # Destination path
        $newDir = Join-Path -Path "G:\" -ChildPath "$artist\$album"
        if (-not (Test-Path $newDir)) { New-Item -Path $newDir -ItemType Directory -Force | Out-Null }

        $destination = Join-Path $newDir $file.Name

        # Move file
        Move-Item -Path $file.FullName -Destination $destination -Force

        # Log and display
        "$($file.FullName) → $destination" | Out-File -FilePath $logFile -Append
        Write-Host "[$counter/$total] Moved: $($file.Name)"

    } catch {
        "Failed: $($file.FullName) → $($_.Exception.Message)" | Out-File -FilePath $logFile -Append
        Write-Host "[$counter/$total] Failed: $($file.Name)"
    }
}

Write-Output "All MP3 files organized under G:\ArtistName\AlbumName." | Tee-Object -FilePath $logFile -Append
Pause
