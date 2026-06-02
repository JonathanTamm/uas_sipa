Add-Type -AssemblyName "System.IO.Compression.FileSystem"
$zip = [System.IO.Compression.ZipFile]::OpenRead("d:\kuliah\SEM 4\SIPA\Ch 06 Inventories.pptx")
$entries = $zip.Entries | Where-Object { $_.FullName -like "ppt/slides/slide*.xml" } | Sort-Object { [int]($_.Name -replace '[^0-9]','') }
$first20 = $entries | Select-Object -First 20
foreach($entry in $first20) {
    $sr = New-Object System.IO.StreamReader($entry.Open())
    $content = $sr.ReadToEnd()
    $sr.Close()
    $matches2 = [regex]::Matches($content, '<a:t>(.*?)</a:t>')
    $text = ($matches2 | ForEach-Object { $_.Groups[1].Value }) -join " "
    Write-Host "=== $($entry.Name) ==="
    Write-Host $text
    Write-Host ""
}
$zip.Dispose()
