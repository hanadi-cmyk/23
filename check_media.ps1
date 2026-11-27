Add-Type -AssemblyName System.IO.Compression.FileSystem
$docxFiles = Get-ChildItem -Filter "*.docx"
$docx = [System.IO.Compression.ZipFile]::OpenRead($docxFiles[0].FullName)
$media = $docx.Entries | Where-Object { $_.FullName -like "word/media/*" }
Write-Host "Total images/media:" $media.Count
foreach ($item in $media) {
    Write-Host "$($item.FullName) - $([math]::Round($item.Length / 1024, 2)) KB"
}
$docx.Dispose()
