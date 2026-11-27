Add-Type -AssemblyName System.IO.Compression.FileSystem

$docxFiles = Get-ChildItem -Path . -Filter "*.docx"
if ($docxFiles.Count -eq 0) {
    Write-Host "No docx file found"
    exit 1
}

$docxPath = $docxFiles[0].FullName
$outputPath = Join-Path (Get-Location) "analysis_extracted.txt"

Write-Host "Processing: $($docxFiles[0].Name)"

$zip = [System.IO.Compression.ZipFile]::OpenRead($docxPath)
$entry = $zip.GetEntry("word/document.xml")
$stream = $entry.Open()
$reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
$xmlContent = $reader.ReadToEnd()
$reader.Close()
$stream.Close()
$zip.Dispose()

[xml]$xml = $xmlContent
$ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")

$paragraphs = $xml.SelectNodes("//w:p", $ns)
$lines = New-Object System.Collections.Generic.List[string]

foreach ($p in $paragraphs) {
    $texts = $p.SelectNodes(".//w:t", $ns)
    $pText = ""
    foreach ($t in $texts) {
        $pText += $t.InnerText
    }
    if (-not [string]::IsNullOrWhiteSpace($pText)) {
        $lines.Add($pText)
    }
}

[System.IO.File]::WriteAllLines($outputPath, $lines, [System.Text.Encoding]::UTF8)
Write-Host "Done! Extracted $($lines.Count) lines to $outputPath"
