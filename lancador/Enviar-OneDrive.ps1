# Enviar-OneDrive.ps1 — cópia das planilhas de ensaio e do Resumo para a pasta do mês em "002.3 - LABORATORIO"
# (config "pastaLaboratorio"), pedido do Takashi em 10/12/2026.
# - Pasta do mês: a que já existir começando com "aamm - "; senão cria "aamm - BMxx - RMyy" (2611 = BM09 - RM10, 2612 = BM10 - RM11...).
# - Planilhas de ensaio (CONCRETO.xlsx, DENSIDADE IN SITU.xlsx...): direto na pasta do mês, iguais às da pasta PLANILHAS
#   (aba RESUMO + abas de ensaio), só com as abas de ensaio daquele mês (data aammdd no nome da aba) e a RESUMO até o fim do mês.
# - Resumo: <pasta do mês>\aamm - Resumo Ensaios Trincheira.xlsx, só com as linhas até o fim daquele mês.
# - Se alguém mexeu no arquivo da pasta do mês depois do último envio, a versão dele vai para ANTIGO (nada se perde).
# Usado pelo Lancar-Ensaios.ps1 (dot-source) a cada lançamento. Rodando sozinho com -Tudo: envia tudo (primeira carga).
param([switch]$Tudo, [string]$Config = (Join-Path $PSScriptRoot "config.json"), [string]$Base = "")

function OD-PastaMes($base, $aamm) {
  $ex = Get-ChildItem -LiteralPath $base -Directory | Where-Object { $_.Name -like "$aamm - *" } | Sort-Object Name | Select-Object -First 1
  if ($ex) { return $ex.FullName }
  $k = ([int]$aamm.Substring(0, 2) * 12 + [int]$aamm.Substring(2, 2)) - (26 * 12 + 11)
  $p = Join-Path $base ("$aamm - BM{0:00} - RM{1:00}" -f (9 + $k), (10 + $k))
  New-Item -ItemType Directory $p -Force | Out-Null
  return $p
}
function OD-MesDaAba($aba) { if ($aba -match '-(\d{2})(\d{2})(\d{2})(-|$)') { return $Matches[1] + $Matches[2] } else { return $null } }
function OD-LeRegistro($arq) {
  $h = @{}
  if (Test-Path -LiteralPath $arq) { foreach ($l in Get-Content -LiteralPath $arq -Encoding UTF8) { $p = $l -split ';', 2; if ($p.Count -eq 2) { $h[$p[1]] = $p[0] } } }
  return $h
}
function OD-GravaRegistro($arq, $h) {
  $d = Split-Path $arq; if (-not (Test-Path $d)) { New-Item -ItemType Directory $d -Force | Out-Null }
  Set-Content -LiteralPath $arq -Encoding UTF8 -Value ($h.Keys | Sort-Object | ForEach-Object { "$($h[$_]);$_" })
}
# arquivo já existe: se foi mexido depois do último envio, guarda em ANTIGO; senão só apaga para gravar o novo
function OD-Libera($dest, $reg) {
  if (-not (Test-Path -LiteralPath $dest)) { return }
  $t = "$((Get-Item -LiteralPath $dest).LastWriteTimeUtc.Ticks)"
  if ($reg[$dest] -eq $t) { Remove-Item -LiteralPath $dest -Force; return }
  $ant = Join-Path (Split-Path $dest) "ANTIGO"
  if (-not (Test-Path $ant)) { New-Item -ItemType Directory $ant | Out-Null }
  $n = (Get-Date).ToString("yyMMdd-HHmm") + " - " + [IO.Path]::GetFileNameWithoutExtension($dest) + " (antes da atualizacao)" + [IO.Path]::GetExtension($dest)
  Move-Item -LiteralPath $dest (Join-Path $ant $n) -Force
}
function OD-Marca($dest, $reg) { $reg[$dest] = "$((Get-Item -LiteralPath $dest).LastWriteTimeUtc.Ticks)" }

# grava pelo temporário: o Excel não deixa "Salvar como" com o mesmo nome de uma pasta de trabalho aberta (o Resumo e as fichas do lançador)
function OD-Salva($n, $dest) {
  $tmp = Join-Path $env:TEMP ("od-" + [guid]::NewGuid().ToString("N") + ".xlsx")
  $n.SaveAs($tmp, 51); $n.Close($false)
  Copy-Item -LiteralPath $tmp $dest -Force
  Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
}
function OD-FimMes($mes) { $y = 2000 + [int]$mes.Substring(0, 2); $m = [int]$mes.Substring(2, 2); return (New-Object DateTime $y, $m, 1).AddMonths(1).AddDays(-1).ToOADate() }
# tira de uma aba tipo Resumo (cabeçalho "Registro" na coluna A) as linhas depois do fim do mês
# (linhas sem data seguem a linha de cima, ex. estacas da viga; registro sem data fica)
function OD-Corta($s, $fim) {
  $h = 0
  for ($l = 1; $l -le 30; $l++) { if ("$($s.Cells($l, 1).Value2)".Trim() -eq "Registro") { $h = $l; break } }
  if (-not $h) { return }
  $ult = [math]::Max($s.Cells($s.Rows.Count, 1).End(-4162).Row, $s.Cells($s.Rows.Count, 2).End(-4162).Row)
  if ($ult -le $h) { return }
  $v = $s.Range($s.Cells($h + 1, 1), $s.Cells($ult, 2)).Value2
  $tira = New-Object System.Collections.Generic.List[int]
  $ef = $null
  for ($i = 1; $i -le ($ult - $h); $i++) {
    $d = $v[$i, 2]
    if ($d -is [double]) { $ef = $d }
    elseif ($null -ne $v[$i, 1] -and "$($v[$i, 1])" -ne "") { $ef = $null }
    if ($null -ne $ef -and $ef -gt $fim) { $tira.Add($h + $i) }
  }
  for ($j = $tira.Count - 1; $j -ge 0; $j--) {
    $fimBloco = $tira[$j]; $ini = $fimBloco
    while ($j -gt 0 -and $tira[$j - 1] -eq $ini - 1) { $j--; $ini = $tira[$j] }
    $null = $s.Range("A$($ini):A$($fimBloco)").EntireRow.Delete()
  }
}
function OD-Resumo($xl, $wbR, $base, $mes, $reg) {
  $dest = Join-Path (OD-PastaMes $base $mes) "$mes - Resumo Ensaios Trincheira.xlsx"
  $tmp = Join-Path $env:TEMP ("resumo-od-" + [guid]::NewGuid().ToString("N") + ".xlsx")
  $wbR.SaveCopyAs($tmp)
  $n = $xl.Workbooks.Open($tmp, 0)
  try {
    foreach ($s in @($n.Worksheets)) { OD-Corta $s (OD-FimMes $mes) }
    OD-Libera $dest $reg
    OD-Salva $n $dest; $n = $null
  } finally { if ($n) { $n.Close($false) }; Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
  OD-Marca $dest $reg
}
# planilha de ensaio do mês: cópia da ficha só com as abas de ensaio do mês (RESUMO e MODELO ficam)
function OD-Ficha($xl, $arq, $base, $mes, $reg) {
  $dest = Join-Path (OD-PastaMes $base $mes) (Split-Path $arq -Leaf)
  $tmp = Join-Path $env:TEMP ("ficha-od-" + [guid]::NewGuid().ToString("N") + [IO.Path]::GetExtension($arq))
  Copy-Item -LiteralPath $arq $tmp
  $n = $xl.Workbooks.Open($tmp, 0)
  $k = 0
  try {
    foreach ($s in @($n.Worksheets)) {
      if ($s.Name -eq "RESUMO" -or $s.Name -like "MODELO*") { continue }
      if ((OD-MesDaAba $s.Name) -ne $mes) { $s.Delete() | Out-Null } else { $k++ }
    }
    $r = $null; foreach ($s in $n.Worksheets) { if ($s.Name -eq "RESUMO") { $r = $s } }
    if ($r) {
      OD-Corta $r (OD-FimMes $mes)
      $abas = @{}; foreach ($s in $n.Worksheets) { $abas[$s.Name] = 1 }
      foreach ($h in @($r.Hyperlinks)) { $alvo = ("$($h.SubAddress)" -split '!')[0].Trim("'"); if (-not $abas.ContainsKey($alvo)) { try { $h.Delete() } catch {} } }
      $r.Activate()
    }
    if ($k) { OD-Libera $dest $reg; OD-Salva $n $dest; $n = $null }
  } finally { if ($n) { $n.Close($false) }; Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
  if ($k) { OD-Marca $dest $reg }
  return $k
}

# chamado pelo lançador: $abas = lista de @{ arq = caminho da ficha; aba = nome da aba } (abas novas)
function OD-Envia($xl, $wbR, $base, $abas, $regArq, [scriptblock]$avisa) {
  if (-not $base -or -not (Test-Path -LiteralPath $base)) { & $avisa "   aviso: pasta do laboratório não encontrada ($base): nada enviado para a pasta do mês"; return }
  $reg = OD-LeRegistro $regArq
  $pares = @{}; $meses = @{}
  foreach ($a in @($abas)) {
    $mes = OD-MesDaAba $a.aba
    if (-not $mes) { & $avisa "   aviso: aba '$($a.aba)' sem data no nome: não enviada para a pasta do mês"; continue }
    $pares["$mes|$($a.arq)"] = 1; $meses[$mes] = 1
  }
  foreach ($p in ($pares.Keys | Sort-Object)) {
    $mes, $arq = $p -split '\|', 2
    try { $k = OD-Ficha $xl $arq $base $mes $reg; & $avisa "   pasta do mês $($mes): $(Split-Path $arq -Leaf) ($k aba(s) de ensaio)" }
    catch { & $avisa "   aviso: não consegui enviar '$(Split-Path $arq -Leaf)' para a pasta do mês $mes ($($_.Exception.Message))" }
  }
  if ($wbR) {
    foreach ($mes in ($meses.Keys | Sort-Object)) {
      try { OD-Resumo $xl $wbR $base $mes $reg; & $avisa "   pasta do mês $($mes): Resumo" }
      catch { & $avisa "   aviso: não consegui enviar o Resumo $mes para a pasta do mês ($($_.Exception.Message))" }
    }
  }
  OD-GravaRegistro $regArq $reg
}

if ($Tudo) {
  $ErrorActionPreference = "Stop"
  $cfg = Get-Content -Raw -Encoding UTF8 $Config | ConvertFrom-Json
  if (-not $Base) { $Base = $cfg.pastaLaboratorio }
  $raizCfg = Split-Path $Config -Parent
  $regArq = Join-Path $raizCfg "LOGS\envios-pasta-mes.csv"
  if ($Base -ne $cfg.pastaLaboratorio) { $regArq = Join-Path $Base "envios-pasta-mes (teste).csv" }
  $fichas = @($cfg.fichaDensidade, $cfg.fichaBenkelman, $cfg.fichaBetume, $cfg.fichaConcreto) + @($cfg.fichasTaxa.PSObject.Properties | ForEach-Object { $_.Value })
  $resumo = Get-ChildItem -LiteralPath (Split-Path $cfg.resumo) -File | Where-Object { $_.Name -match '^\d{4} - Resumo Ensaios Trincheira\.xlsx$' } | Sort-Object Name | Select-Object -Last 1
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AskToUpdateLinks = $false
  try {
    $abas = @()
    foreach ($f in $fichas) {
      if (-not $f -or -not (Test-Path -LiteralPath $f)) { continue }
      $w = $xl.Workbooks.Open($f, 0, $true)
      foreach ($s in $w.Worksheets) { if ($s.Name -ne "RESUMO" -and $s.Name -notlike "MODELO*") { $abas += @{ arq = $f; aba = $s.Name } } }
      $w.Close($false)
    }
    $wbR = $xl.Workbooks.Open($resumo.FullName, 0, $true)
    OD-Envia $xl $wbR $Base $abas $regArq { param($m) Write-Output $m }
    $wbR.Close($false)
  } finally { $xl.Quit() | Out-Null; [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
  Write-Output "FIM"
}
