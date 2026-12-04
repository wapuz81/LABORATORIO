# Renomeia as abas de ensaio para TIPO-SÉRIE-MATERIAL-DATA-RUA (pedido do Takashi, 04/12) e refaz a aba RESUMO
# (links do Registro) em cada planilha. Lê série, material, data e rua das células da própria aba.
# Uso: -Pasta <pasta com as fichas e o Resumo>  (altera os arquivos dessa pasta; faça cópia antes)
param([Parameter(Mandatory = $true)][string]$Pasta, [string]$Resumo = "2611 - Resumo Ensaios Trincheira.xlsx")
$ErrorActionPreference = "Stop"
function RuaCurta($r) {
  $t = ("$r" -replace '^\s*(RUA|AVENIDA|AV|R)\b\.?\s*:?\s*', '').Trim().ToUpper()
  $p = @($t -split '\s+' | Where-Object { $_ -and @("DE", "DA", "DO", "DAS", "DOS", "E") -notcontains $_ })
  if ($p.Count -eq 0) { return "" }
  $titulos = @("MARECHAL", "MAL.", "BARÃO", "DR.", "DOUTOR", "PROF.", "PROFESSOR", "GENERAL", "CEL.", "CORONEL", "PADRE", "SANTA", "SANTO", "SÃO", "LINHA", "TRINCHEIRA", "ESTAÇÃO", "ACESSO", "ACESSOS")
  if ($p.Count -gt 1 -and $titulos -contains $p[0]) { return "$($p[0]) $($p[1])" }
  return $p[0]
}
function NomeEnsaio($tipo, $serie, $material, $data, $rua, $suf = "") {
  $d = ""
  if ($data -is [datetime]) { $d = $data.ToString("yyMMdd") }
  elseif ($data -is [double]) { $d = [datetime]::FromOADate($data).ToString("yyMMdd") }
  elseif ("$data" -match '^\d{4}-\d{2}-\d{2}') { $d = ([datetime]::ParseExact("$data".Substring(0, 10), "yyyy-MM-dd", $null)).ToString("yyMMdd") }
  elseif ("$data".Trim() -match '^(\d{1,2})/(\d{1,2})/(\d{2,4})') { try { $a = [int]$matches[3]; if ($a -lt 100) { $a += 2000 }; $d = (New-Object DateTime $a, ([int]$matches[2]), ([int]$matches[1])).ToString("yyMMdd") } catch {} }
  $partes = @("$tipo", "S$("$serie".Trim())", "$material".ToUpper().Trim(), $d) | Where-Object { $_ }
  $ini = ($partes -join '-') -replace '[\\/\?\*\[\]:]', ' '
  $r = (RuaCurta $rua) -replace '[\\/\?\*\[\]:]', ' '
  $max = 31 - $suf.Length
  $n = if ($r) { "$ini-$r" } else { $ini }
  if ($n.Length -gt $max) { $n = $n.Substring(0, $max) }
  return ($n.Trim().TrimEnd('-') + $suf)
}
function AbaDoEnsaio($wb, $serie) {
  if (-not $serie) { return $null }
  foreach ($s in $wb.Worksheets) { if ($s.Name -like "*-S$serie-*") { return $s.Name } }
  foreach ($s in $wb.Worksheets) { if ($s.Name -eq $serie) { return $s.Name } }
  foreach ($s in $wb.Worksheets) { if ($s.Name -eq "SÉRIE $serie" -or $s.Name -like "SÉRIE $serie-*") { return $s.Name } }
  foreach ($s in $wb.Worksheets) { if ($s.Name -like "*-R$serie-*") { return $s.Name } }
  return $null
}
function ResumoNaFicha($wbF, $wsRes) {
  $app = $wbF.Application
  $app.DisplayAlerts = $false
  foreach ($s in @($wbF.Worksheets)) { if ($s.Name -eq "RESUMO") { $s.Delete() | Out-Null } }
  $wsRes.Copy($wbF.Worksheets.Item(1))
  $r = $wbF.Worksheets.Item(1)
  $r.Name = "RESUMO"
  # só valores: nada de fórmula ligada ao arquivo do Resumo
  $u = $r.UsedRange
  $null = $u.Copy(); $null = $u.PasteSpecial(-4163); $app.CutCopyMode = $false
  try { $r.Cells.Validation.Delete() } catch {}
  foreach ($n in @($wbF.Names)) { try { if ("$($n.RefersTo)" -match '\[|\.xls') { $n.Delete() } } catch {} }
  $links = $wbF.LinkSources(1)
  if ($links) { foreach ($k in @($links)) { try { $wbF.BreakLink([string]$k, 1) } catch {} } }
  # linha do cabeçalho: "Registro" na coluna A
  $h = 0
  for ($l = 1; $l -le 30; $l++) { if ("$($r.Cells($l, 1).Value2)".Trim() -eq "Registro") { $h = $l; break } }
  if (-not $h) { throw "não achei o cabeçalho 'Registro' na aba $($wsRes.Name)" }
  $ult = $r.Cells($r.Rows.Count, 1).End(-4162).Row
  $n = 0
  for ($l = $h + 1; $l -le $ult; $l++) {
    $t = "$($r.Cells($l, 1).Text)".Trim()
    if (-not $t) { continue }
    $aba = AbaDoEnsaio $wbF (($t -split '[.,]')[0].Trim())
    if ($aba) { $null = $r.Hyperlinks.Add($r.Cells($l, 1), "", "'$aba'!A1", "Abrir a aba $aba"); $n++ }
  }
  # em cada aba de ensaio: "← RESUMO" logo depois da área de impressão, na linha 1
  foreach ($s in $wbF.Worksheets) {
    if ($s.Name -eq "RESUMO" -or $s.Name -like "MODELO*") { continue }
    # já tem? deixa só o primeiro (antes cada atualização punha mais um ao lado)
    $tem = $null
    foreach ($c in @($s.Range($s.Cells(1, 1), $s.Cells(1, [math]::Max(60, $s.UsedRange.Column + $s.UsedRange.Columns.Count))).Cells)) {
      if ("$($c.Value2)" -eq "← RESUMO") {
        if ($tem) { try { $c.Hyperlinks.Delete() } catch {}; $c.ClearContents() | Out-Null } else { $tem = $c }
      }
    }
    if ($tem) { continue }
    $col = 0
    $pa = "$($s.PageSetup.PrintArea)"
    if ($pa) { try { $a = $s.Range(($pa -split '[,;]')[0]); $col = $a.Column + $a.Columns.Count } catch {} }
    if (-not $col) { $col = $s.UsedRange.Column + $s.UsedRange.Columns.Count }
    $c = $s.Cells(1, $col)
    if ($null -eq $c.Value2 -or "$($c.Value2)" -eq "← RESUMO") {
      $c.Value2 = "← RESUMO"
      $null = $s.Hyperlinks.Add($c, "", "RESUMO!A1", "Voltar para o resumo")
    }
  }
  $r.Activate()
  $null = $r.Range("A1").Select()
  return $n
}

function V($ws, $end) { $v = $ws.Range($end).Value2; if ($null -eq $v) { return "" }; return $v }
function Num($v) { $t = "$v".Trim(); if ($t -match '^(\d+)') { return $matches[1] }; return "" }
# por planilha: tipo, aba do Resumo e como ler série / material / data / rua
$mapa = [ordered]@{
  "DENSIDADE IN SITU.xlsx" = @{ tipo = "INSITU"; res = "Mat. Granular"; serie = "I2"; mat = { param($w) V $w "I5" }; data = "A10"; rua = "B3" }
  "VIGA BENKELMAN.xlsx"    = @{ tipo = "VIGA"; res = "Viga. Benk"; serie = "M4"; mat = { param($w) V $w "C7" }; data = "H4"; rua = "C5" }
  "TEOR DE BETUME.xlsx"    = @{ tipo = "BETUME"; res = "CBUQ Gl Betume"; serie = "H2"; mat = { param($w) $f = "$(V $w "K12")".Trim(); if ($f) { "CAUQ $f" } else { "" } }; data = "H3"; rua = "C3" }
  "CONCRETO.xlsx"          = @{ tipo = "CONC"; res = "Concreto"; serie = "B12"; mat = { param($w) $f = "$(V $w "AE4")".Trim(); if ($f) { "FCK$f" } else { "" } }; data = "P4"; rua = "C5" }
  "EAI.xlsx"               = @{ tipo = "EAI"; res = "Imprimação"; serie = "G4"; mat = { param($w) "$(V $w "G5")".Replace(' - ', ' ') }; data = "A11"; rua = "B5" }
  "RR1C.xlsx"              = @{ tipo = "RR1C"; res = "P. Ligação"; serie = "G4"; mat = { param($w) "$(V $w "G5")".Replace(' - ', ' ') }; data = "A11"; rua = "B5" }
}
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wbR = $xl.Workbooks.Open((Join-Path $Pasta $Resumo), 0, $true)   # Resumo só leitura
  foreach ($f in $mapa.Keys) {
    $arq = Join-Path $Pasta $f
    if (-not (Test-Path -LiteralPath $arq)) { Write-Host "pulei (não existe): $f"; continue }
    $m = $mapa[$f]
    $wbF = $xl.Workbooks.Open($arq)
    try {
      Write-Host "== $f"
      $usados = @{}
      foreach ($ws in @($wbF.Worksheets)) {
        if ($ws.Name -eq "RESUMO" -or $ws.Name -like "MODELO*") { continue }
        $serie = Num (V $ws $m.serie)
        if (-not $serie -and $ws.Name -match '^\d+$') { $serie = $ws.Name }
        if (-not $serie -and $ws.Name -match 'S[ÉE]RIE (\d+)') { $serie = $matches[1] }
        if (-not $serie) { Write-Host "   sem número de série, mantive: '$($ws.Name)'"; continue }
        $mat = & $m.mat $ws
        $data = $ws.Range($m.data).Value2
        $rua = V $ws $m.rua
        $novo = NomeEnsaio $m.tipo $serie $mat $data $rua
        $k = 2
        while ($usados.ContainsKey($novo.ToUpper())) { $novo = NomeEnsaio $m.tipo $serie $mat $data $rua " ($k)"; $k++ }
        $usados[$novo.ToUpper()] = $true
        if ($ws.Name -ne $novo) {
          # nome temporário para não bater com outra aba que ainda vai ser renomeada
          $outra = $null; foreach ($s2 in $wbF.Worksheets) { if ($s2.Name -eq $novo) { $outra = $s2 } }
          if ($outra) { $outra.Name = "tmp" + [guid]::NewGuid().ToString("N").Substring(0, 20) }
          Write-Host "   '$($ws.Name)' -> '$novo'"
          $ws.Name = $novo
        }
      }
      $qtd = ResumoNaFicha $wbF ($wbR.Worksheets.Item($m.res))
      $wbF.Save()
      $lk = $wbF.LinkSources(1)
      Write-Host ("   RESUMO refeita: {0} registro(s) com link; vínculos externos: {1}" -f $qtd, $(if ($lk) { @($lk).Count } else { 0 }))
    }
    catch { Write-Host "ERRO $f -> $($_.Exception.Message) (linha $($_.InvocationInfo.ScriptLineNumber))" }
    finally { $wbF.Close($false) }
  }
  $wbR.Close($false)
}
finally { $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
