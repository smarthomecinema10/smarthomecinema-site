# Robô de preços do Mercado Livre – site smart HOME cinema
#
# Lê todos os links do Mercado Livre da planilha (planilha.csv), abre cada um,
# pega nome, preço atual e foto do produto e grava em ml-precos.json,
# guardando o histórico para o site mostrar "caiu de preço" e o menor preço registrado.
#
# Uso (Windows PowerShell 5.1 ou PowerShell 7, também roda no GitHub Actions):
#   powershell -ExecutionPolicy Bypass -File robo\atualizar-precos-ml.ps1
# Rode da pasta do site. Na versão final ele roda sozinho algumas vezes por dia.

param(
  [string]$Planilha = "planilha.csv",
  [string]$Saida    = "ml-precos.json",
  [string]$PastaImg = "ml",
  [int]$MaxHistorico = 120
)

$ErrorActionPreference = "Stop"
$UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36"
$agora = Get-Date -Format "yyyy-MM-dd HH:mm"
New-Item -ItemType Directory -Force $PastaImg | Out-Null

function Get-Numero([string]$t) {
  if ($t -match '(\d{1,3}(?:\.\d{3})+|\d+)(?:,(\d{1,2}))?') {
    $n = $Matches[1] -replace '\.', ''
    if ($Matches[2]) { $n += "." + $Matches[2] }
    return [double]::Parse($n, [Globalization.CultureInfo]::InvariantCulture)
  }
  return $null
}

function Get-Id([string]$s) {
  $md5 = [Security.Cryptography.MD5]::Create()
  ($md5.ComputeHash([Text.Encoding]::UTF8.GetBytes($s)) | ForEach-Object { $_.ToString("x2") }) -join "" | ForEach-Object { $_.Substring(0, 12) }
}

# --- histórico anterior
$antigo = @{}
if (Test-Path $Saida) {
  $j = Get-Content $Saida -Raw -Encoding UTF8 | ConvertFrom-Json
  foreach ($p in $j.itens.PSObject.Properties) { $antigo[$p.Name] = $p.Value }
}

# --- links do ML na planilha (com o nome da linha)
$linhas = Import-Csv $Planilha -Header a, b, c, d, e, f, g -Encoding UTF8
$links = [ordered]@{}
foreach ($l in $linhas) {
  foreach ($col in 'd', 'e') {
    $u = "$($l.$col)".Trim()
    if ($u -match '^https?://(meli\.la|mercadolivre\.com/sec|[\w.]*mercadoli[vb]re\.com\.br)/' -and -not $links.Contains($u)) {
      $links[$u] = @{ nome = "$($l.a)".Trim(); ref = Get-Numero $l.c }
    }
  }
}

$itens = [ordered]@{}
$ok = 0; $falhas = 0
foreach ($u in $links.Keys) {
  $velho = $antigo[$u]
  $item = [ordered]@{
    nome = $links[$u].nome; referencia = $links[$u].ref
    titulo = $null; preco = $null; anterior = $null; minimo = $null; maximo = $null
    imagem = $null; tipo = "produto"; ok = $false; verificado = $agora; historico = @()
  }
  if ($velho) {
    foreach ($k in 'titulo', 'preco', 'imagem', 'tipo') { if ($velho.$k) { $item[$k] = $velho.$k } }
    if ($velho.historico) { $item.historico = @($velho.historico) }
    $item.verificado = $velho.verificado
  }
  try {
    $r = Invoke-WebRequest $u -UseBasicParsing -UserAgent $UA -Headers @{ "Accept-Language" = "pt-BR" } -TimeoutSec 30
    $html = $r.Content
    $og = if ($html -match 'property="og:title"\s+content="([^"]*)"') { [Net.WebUtility]::HtmlDecode($Matches[1]) } else { "" }
    if ($og -match '^(.*?)\s+-\s+R\$\s*([\d.]+(?:,\d{1,2})?)\s*$') {
      $item.titulo = $Matches[1].Trim()
      $novo = Get-Numero $Matches[2]
      $item.tipo = "produto"; $item.ok = $true; $item.verificado = $agora
      if ($item.preco -ne $null -and $item.preco -ne $novo) { $item.anterior = $item.preco }
      elseif ($velho -and $velho.anterior) { $item.anterior = $velho.anterior }
      $item.preco = $novo
      $h = @($item.historico) + @([pscustomobject]@{ d = $agora; p = $novo })
      if ($h.Count -gt $MaxHistorico) { $h = $h[($h.Count - $MaxHistorico)..($h.Count - 1)] }
      $item.historico = $h
      # foto do produto (salva localmente: o site não carrega imagens de fora)
      if ($html -match 'property="og:image"\s+content="([^"]+)"') {
        $img = $Matches[1]; $arq = "$PastaImg/$(Get-Id $u).webp"
        if (-not (Test-Path $arq)) { try { Invoke-WebRequest $img -UseBasicParsing -UserAgent $UA -OutFile $arq -TimeoutSec 30 } catch {} }
        if (Test-Path $arq) { $item.imagem = $arq }
      }
      $ok++
    }
    elseif ($og -match 'listas') { $item.tipo = "lista"; $item.ok = $true; $item.verificado = $agora; $ok++ }
    else { $falhas++; Write-Output "sem leitura: $u (pagina: $og)" }
  } catch { $falhas++; Write-Output "erro: $u - $($_.Exception.Message)" }

  $precos = @($item.historico | Where-Object { $_ } | ForEach-Object { [double]$_.p })
  if ($precos.Count) {
    $item.minimo = ($precos | Measure-Object -Minimum).Minimum
    $item.maximo = ($precos | Measure-Object -Maximum).Maximum
  }
  $itens[$u] = $item
  Start-Sleep -Milliseconds 400
}

# nada lido (bloqueio ou site fora do ar): nao mexe no arquivo, para nao marcar data nova com preco velho
if ($ok -eq 0) { Write-Output "Mercado Livre: nenhum link lido ($falhas falhas). $Saida nao foi alterado."; exit 1 }

$json = [ordered]@{ atualizado = $agora; itens = $itens } | ConvertTo-Json -Depth 6
[IO.File]::WriteAllText((Join-Path (Get-Location) $Saida), $json, (New-Object Text.UTF8Encoding $false))
Write-Output "Mercado Livre: $ok links lidos, $falhas falharam (mantido o último preço conhecido). Gravado em $Saida."
