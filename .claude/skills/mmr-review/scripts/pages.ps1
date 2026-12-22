param([string[]]$Files)
$w = New-Object -ComObject Word.Application
$w.Visible = $false
try {
  foreach ($f in $Files) {
    $d = $w.Documents.Open($f, $false, $true)
    "{0}`t{1}" -f $d.ComputeStatistics(2), (Split-Path $f -Leaf)
    $d.ExportAsFixedFormat(($f -replace '\.docx$', '.pdf'), 17)
    $d.Close($false)
  }
} finally { $w.Quit() }
