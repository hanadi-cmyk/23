Add-Type -AssemblyName System.IO.Compression.FileSystem
$docxFiles = Get-ChildItem -Filter "*.docx"
$docx = [System.IO.Compression.ZipFile]::OpenRead($docxFiles[0].FullName)
$entry = $docx.GetEntry("word/document.xml")
$reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
$xml = [xml]$reader.ReadToEnd()
$reader.Close()
$docx.Dispose()

$ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
$ns.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")

$paras = $xml.SelectNodes("//w:p", $ns)
$lines = New-Object System.Collections.Generic.List[string]

for ($i = 0; $i -lt $paras.Count; $i++) {
    $p = $paras[$i]
    $hasDrawing = $p.SelectNodes(".//w:drawing", $ns).Count -gt 0
    $textNodes = $p.SelectNodes(".//w:t", $ns)
    $text = ""
    foreach ($tn in $textNodes) { $text += $tn.InnerText }
    
    if ($hasDrawing) {
        $lines.Add("DRAWING at paragraph $($i): Text = $text")
        if ($i + 1 -lt $paras.Count) {
            $nextNodes = $paras[$i+1].SelectNodes(".//w:t", $ns)
            $nextText = ""
            foreach ($tn in $nextNodes) { $nextText += $tn.InnerText }
            $lines.Add("   Followed by: $nextText")
        }
        if ($i -gt 0) {
            $prevNodes = $paras[$i-1].SelectNodes(".//w:t", $ns)
            $prevText = ""
            foreach ($tn in $prevNodes) { $prevText += $tn.InnerText }
            $lines.Add("   Preceded by: $prevText")
        }
    }
}

[System.IO.File]::WriteAllLines((Join-Path (Get-Location) "diagram_locations.txt"), $lines, [System.Text.Encoding]::UTF8)
Write-Host "Done, found $($lines.Count) lines."
