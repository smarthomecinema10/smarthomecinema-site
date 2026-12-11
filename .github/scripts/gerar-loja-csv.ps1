# Baixa a planilha da Lojinha do Canal (projetores à venda pelo próprio canal) e gera loja.csv para o site.
# Só entram as linhas NÃO ocultas. Projetor = linha com nome e link; aviso = linha só com texto na coluna do link.
# Uso (na pasta do site): powershell -ExecutionPolicy Bypass -File robo\gerar-loja-csv.ps1
$ErrorActionPreference = "Stop"
$id  = "1ri3xHSuAvZjTJO4ewnHURjRQCSKhgXUE"
$gid = "1057333361"
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("shc-loja-" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Force $tmp | Out-Null
try {
  Invoke-WebRequest "https://docs.google.com/spreadsheets/d/$id/export?format=xlsx" -OutFile (Join-Path $tmp "p.zip") -UseBasicParsing
  Invoke-WebRequest "https://docs.google.com/spreadsheets/d/$id/export?format=csv&gid=$gid" -OutFile (Join-Path $tmp "raw.csv") -UseBasicParsing
  Expand-Archive (Join-Path $tmp "p.zip") (Join-Path $tmp "x") -Force
  [xml]$s = Get-Content (Join-Path $tmp "x/xl/worksheets/sheet1.xml") -Encoding UTF8
  $relsPath = Join-Path $tmp "x/xl/worksheets/_rels/sheet1.xml.rels"
  $map = @{}
  if (Test-Path $relsPath) { [xml]$rels = Get-Content $relsPath -Encoding UTF8; foreach ($r in $rels.Relationships.Relationship) { $map[$r.Id] = $r.Target } }
  $ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  $links = @{}; foreach ($h in $s.worksheet.hyperlinks.hyperlink) { $links[$h.ref] = $map[$h.GetAttribute('id', $ns)] }
  $hidden = @{}; foreach ($row in $s.worksheet.sheetData.row) { if ($row.hidden -eq '1') { $hidden[[int]$row.r] = 1 } }

  $cols = 'rank','nome','tipo0','preco','link','rev','painel','res','ansi','tr','d3','keystone','luz','ruido','lag','sistema','mirror','bt','selada'
  $csv = Import-Csv (Join-Path $tmp "raw.csv") -Header $cols -Encoding UTF8
  $out = New-Object System.Collections.Generic.List[object]
  for ($i = 1; $i -lt $csv.Count; $i++) {          # linha 1 = cabeçalho
    $rn = $i + 1; if ($hidden.ContainsKey($rn)) { continue }
    $x = $csv[$i]
    foreach ($par in @(@('E','link'), @('F','rev'))) {  # link escondido atrás de texto
      $ref = $par[0] + $rn; if ($links.ContainsKey($ref) -and $x.($par[1]) -notmatch '^\s*https?://') { $x.($par[1]) = $links[$ref] }
    }
    $nome = "$($x.nome)".Trim(); $link = "$($x.link)".Trim()
    if ($nome -and $link -match '^https?://') {
      $out.Add([pscustomobject]@{ tipo = "p"; nome = $nome; preco = "$($x.preco)".Trim(); link = $link; rev = "$($x.rev)".Trim();
        painel = "$($x.painel)".Trim(); res = "$($x.res)".Trim(); ansi = "$($x.ansi)".Trim(); tr = "$($x.tr)".Trim(); d3 = "$($x.d3)".Trim();
        lag = "$($x.lag)".Trim(); sistema = "$($x.sistema)".Trim(); selada = "$($x.selada)".Trim(); luz = "$($x.luz)".Trim() })
    } elseif (-not $nome -and $link) {
      $out.Add([pscustomobject]@{ tipo = "aviso"; nome = $link; preco = ""; link = ""; rev = ""; painel = ""; res = ""; ansi = ""; tr = ""; d3 = ""; lag = ""; sistema = ""; selada = ""; luz = "" })
    }
  }
  $lines = $out | ConvertTo-Csv -NoTypeInformation
  [IO.File]::WriteAllLines((Join-Path (Get-Location) "loja.csv"), $lines, (New-Object Text.UTF8Encoding $false))
  "loja.csv: $(@($out | Where-Object tipo -eq 'p').Count) projetores à venda, $(@($out | Where-Object tipo -eq 'aviso').Count) avisos ($($hidden.Count) linhas ocultas ignoradas)"
} finally { Remove-Item -Recurse -Force $tmp }
