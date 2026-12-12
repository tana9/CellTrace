param([string]$Path)
# Excel writes the Office user's name as the author and the folder it saved to; remove both so a fixture names
# no one.
if (-not (Test-Path $Path)) { throw "No workbook at $Path" }
Add-Type -AssemblyName System.IO.Compression
$zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Update)
function Edit-Part($name, [scriptblock]$change) {
    $entry = $zip.GetEntry($name)
    $reader = New-Object IO.StreamReader($entry.Open())
    $text = $reader.ReadToEnd()
    $reader.Close()
    $entry.Delete()
    $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
    $writer.Write((& $change $text))
    $writer.Close()
}
try {
    Edit-Part 'docProps/core.xml' {
        param($xml)
        $xml -replace '<dc:creator>[^<]*</dc:creator>', '<dc:creator>CellTrace</dc:creator>' `
            -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy>CellTrace</cp:lastModifiedBy>'
    }
    Edit-Part 'xl/workbook.xml' { param($xml) $xml -replace '<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath[^>]*/></mc:Choice></mc:AlternateContent>', '' }
}
finally {
    $zip.Dispose()
}
