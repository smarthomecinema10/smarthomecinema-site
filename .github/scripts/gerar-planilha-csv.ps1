# Baixa a planilha do Google Drive e gera planilha.csv para o site.
# Coluna 8 ("h") = 1 quando a linha está oculta na planilha.
# Uso (na pasta site): powershell -ExecutionPolicy Bypass -File robo\gerar-planilha-csv.ps1
$ErrorActionPreference = "Stop"
$id  = "1s4f_V4Tf-w8GxeNLqYS3TJav9XZKX1DN"
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("shc-planilha-" + [guid]::NewGuid().ToString("N"))  # funciona no Windows e no GitHub (Linux)
New-Item -ItemType Directory -Force $tmp | Out-Null
try {
  Invoke-WebRequest "https://docs.google.com/spreadsheets/d/$id/export?format=xlsx" -OutFile "$tmp\p.zip" -UseBasicParsing
  Invoke-WebRequest "https://docs.google.com/spreadsheets/d/$id/export?format=csv"  -OutFile "$tmp\raw.csv" -UseBasicParsing
  Expand-Archive "$tmp\p.zip" "$tmp\x" -Force
  [xml]$s    = Get-Content (Join-Path $tmp "x/xl/worksheets/sheet1.xml") -Encoding UTF8
  [xml]$rels = Get-Content (Join-Path $tmp "x/xl/worksheets/_rels/sheet1.xml.rels") -Encoding UTF8
  $map = @{}; foreach ($r in $rels.Relationships.Relationship) { $map[$r.Id] = $r.Target }
  $ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $links = @{}; foreach ($h in $s.worksheet.hyperlinks.hyperlink) { $links[$h.ref] = $map[$h.GetAttribute('id', $ns)] }
  $hidden = @{}; foreach ($row in $s.worksheet.sheetData.row) { if ($row.hidden -eq '1') { $hidden[[int]$row.r] = 1 } }
  $csv = Import-Csv "$tmp\raw.csv" -Header a,b,c,d,e,f,g -Encoding UTF8
  $L = 'a','b','c','d','e','f','g'
  $out = for ($i = 0; $i -lt $csv.Count; $i++) {
    $rn = $i + 1; $row = $csv[$i]
    foreach ($k in 0..6) { $ref = ([char](65 + $k)) + "$rn"; if ($links.ContainsKey($ref) -and $row.($L[$k]) -notmatch '^\s*https?://') { $row.($L[$k]) = $links[$ref] } }
    $row | Add-Member h $(if ($hidden.ContainsKey($rn)) { "1" } else { "" }) -PassThru
  }
  $lines = $out | ConvertTo-Csv -NoTypeInformation | Select-Object -Skip 1
  [IO.File]::WriteAllLines((Join-Path (Get-Location) "planilha.csv"), $lines, (New-Object Text.UTF8Encoding $false))
  "planilha.csv: $($csv.Count) linhas ($($hidden.Count) ocultas marcadas)"
} finally { Remove-Item -Recurse -Force $tmp }
