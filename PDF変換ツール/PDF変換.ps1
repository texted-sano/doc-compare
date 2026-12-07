param([Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)][string[]]$Targets)

$ErrorActionPreference = "Stop"
$ppSaveAsPDF = 32
$wdFormatPDF = 17
$msoTrue = -1
$msoFalse = 0

function Get-OutPath([string]$file, [string]$root, [string]$outRoot) {
  $rel = $file.Substring($root.Length).TrimStart('\')
  $pdf = [System.IO.Path]::ChangeExtension((Join-Path $outRoot $rel), ".pdf")
  $dir = Split-Path $pdf -Parent
  if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
  return $pdf
}

function Get-Effects($seq) {
  $list = New-Object System.Collections.ArrayList
  if ($null -eq $seq) { return ,$list }
  $count = $seq.Count
  for ($k = 1; $k -le $count; $k++) { [void]$list.Add($seq.Item($k)) }
  return ,$list
}

function Hide-ExitShapes($pres) {
  $n = 0
  $slideCount = $pres.Slides.Count
  for ($si = 1; $si -le $slideCount; $si++) {
    $slide = $pres.Slides.Item($si)
    $tl = $slide.TimeLine
    $effects = New-Object System.Collections.ArrayList
    $effects.AddRange((Get-Effects $tl.MainSequence))
    $inter = $tl.InteractiveSequences
    for ($q = 1; $q -le $inter.Count; $q++) { $effects.AddRange((Get-Effects $inter.Item($q))) }
    $last = @{}
    $shapes = @{}
    foreach ($e in $effects) {
      try {
        $sh = $e.Shape
        $key = [string]$sh.Id
        $shapes[$key] = $sh
        if ($e.Exit -eq $msoTrue) { $last[$key] = "exit" } elseif (-not $last.ContainsKey($key) -or $last[$key] -eq "exit") { $last[$key] = "show" }
      } catch { }
    }
    foreach ($key in @($last.Keys)) {
      if ($last[$key] -eq "exit") {
        try { $shapes[$key].Visible = $msoFalse; $n++ } catch { Write-Host ("    スライド{0}の図形を外せませんでした：{1}" -f $si, $_.Exception.Message) }
      }
    }
  }
  return $n
}

$jobs = @()
foreach ($t in $Targets) {
  $item = Get-Item -LiteralPath $t
  if ($item.PSIsContainer) {
    $root = $item.FullName.TrimEnd('\')
    $outRoot = $root + "_PDF"
    Get-ChildItem -LiteralPath $root -Recurse -File | Where-Object { $_.Extension -match '^\.(pptx|docx)$' -and $_.Name -notlike '~$*' } | ForEach-Object {
      $jobs += [pscustomobject]@{ Src = $_.FullName; Dst = (Get-OutPath $_.FullName $root $outRoot); Ext = $_.Extension.ToLower() }
    }
  } elseif ($item.Extension -match '^\.(pptx|docx)$') {
    $jobs += [pscustomobject]@{ Src = $item.FullName; Dst = [System.IO.Path]::ChangeExtension($item.FullName, ".pdf"); Ext = $item.Extension.ToLower() }
  }
}

if ($jobs.Count -eq 0) {
  Write-Host "変換できる PowerPoint（.pptx）・Word（.docx）のファイルが見つかりませんでした。"
  exit 0
}

Write-Host ("{0} 件のファイルを PDF に変換します。元のファイルは変更しません。" -f $jobs.Count)
$ppt = $null
$word = $null
$ok = 0
$ng = @()
try {
  $i = 0
  foreach ($j in $jobs) {
    $i++
    Write-Host ("[{0}/{1}] {2}" -f $i, $jobs.Count, $j.Src)
    try {
      if ($j.Ext -eq ".pptx") {
        if (-not $ppt) { $ppt = New-Object -ComObject PowerPoint.Application }
        $p = $ppt.Presentations.Open($j.Src, $msoTrue, $msoFalse, $msoFalse)
        try {
          $hidden = 0
          try { $hidden = Hide-ExitShapes $p } catch { Write-Host ("    付箋などを外す処理でエラーが出ました：{0}" -f $_.Exception.Message) }
          Write-Host ("    クリックで消える図形（付箋など）：{0} 個を外しました" -f $hidden)
          $p.SaveAs($j.Dst, $ppSaveAsPDF)
        } finally { $p.Close() }
      } else {
        if (-not $word) { $word = New-Object -ComObject Word.Application; $word.Visible = $false; $word.DisplayAlerts = 0 }
        $d = $word.Documents.Open($j.Src, $false, $true, $false)
        try { $d.ExportAsFixedFormat($j.Dst, $wdFormatPDF) } finally { $d.Close($false) }
      }
      $ok++
    } catch {
      $ng += ("{0}（{1}）" -f $j.Src, $_.Exception.Message)
    }
  }
} finally {
  if ($ppt) { $ppt.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) }
  if ($word) { $word.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
  [GC]::Collect()
}

Write-Host ""
Write-Host ("完了：{0} 件を PDF にしました。" -f $ok)
foreach ($t in $Targets) {
  if ((Get-Item -LiteralPath $t).PSIsContainer) { Write-Host ("保存先：{0}_PDF" -f (Get-Item -LiteralPath $t).FullName.TrimEnd('\')) }
}
if ($ng.Count -gt 0) {
  Write-Host ("変換できなかったファイル：{0} 件" -f $ng.Count)
  $ng | ForEach-Object { Write-Host ("  " + $_) }
}
