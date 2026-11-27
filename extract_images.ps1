Add-Type -AssemblyName System.IO.Compression.FileSystem
$docxFiles = Get-ChildItem -Filter "*.docx"
$outDir = Join-Path (Get-Location) "extracted_images"
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$docx = [System.IO.Compression.ZipFile]::OpenRead($docxFiles[0].FullName)
foreach ($entry in $docx.Entries) {
    if ($entry.FullName -like "word/media/*") {
        $destPath = Join-Path $outDir $entry.Name
        [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $destPath, $true)
    }
}
$docx.Dispose()
Write-Host "Extracted media files."
