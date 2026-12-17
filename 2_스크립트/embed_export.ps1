<#
  embed_export.ps1 — 운세 PPTX에 글꼴을 임베드하고 슬라이드를 PNG로 내보낸다.
  (PowerPoint COM 사용. 이 PC에 본문 글꼴 "a아시아명조M"이 설치돼 있어야 임베드됨.)

  사용법 (이 폴더에서 실행, 코드는 문자열로 — 앞자리 0 보존):
    powershell -ExecutionPolicy Bypass -File embed_export.ps1 0709 0710 0711
    또는 세션에서:  & .\embed_export.ps1 '0709','0710'

  각 코드에 대해:
    ../4_PPTX/CODE.pptx  → 글꼴 임베드한 사본과 PNG를 모두 확인한 뒤 기존 산출물 교체
    ../5_PNG/CODE_png/slide_01.png ~ slide_13.png  (1500x2362) 로 내보내기

  견고화: COM 호출이 "Call was rejected by callee"(RPC_E_CALL_REJECTED)로 거부되면
  잠시 쉬고 재시도한다. deck별로 try/catch 격리하여 하나가 실패해도 나머지는 계속 처리.
#>
param([Parameter(Mandatory=$true)][string[]]$Codes)

$base    = $PSScriptRoot
$pptxDir = Join-Path $base "..\4_PPTX"
$pngDir  = Join-Path $base "..\5_PNG"

# COM 호출 재시도 (서버가 바쁠 때 RPC_E_CALL_REJECTED 등 대비)
function Invoke-Com {
  param([scriptblock]$Action, [int]$Tries = 8, [int]$DelayMs = 600)
  for ($k = 1; $k -le $Tries; $k++) {
    try { return & $Action }
    catch {
      if ($k -eq $Tries) { throw }
      Start-Sleep -Milliseconds $DelayMs
    }
  }
}


. (Join-Path $base "publish_edition.ps1")

$pp = New-Object -ComObject PowerPoint.Application
$ok = 0; $fail = 0
try {
  $pp.DisplayAlerts = 1
  foreach ($c in $Codes) {
    if ($c -notmatch '^[0-9]{4}$') { Write-Output "$c : 날짜 코드는 숫자 네 자리여야 합니다"; $fail++; continue }
    $path = (Resolve-Path -LiteralPath (Join-Path $pptxDir "$c.pptx") -ErrorAction SilentlyContinue)
    if (-not $path) { Write-Output "$c : ../4_PPTX/$c.pptx 없음 — 건너뜀"; $fail++; continue }
    $path = $path.Path
    $pres = $null
    $stage = $null
    $deckStage = $null
    $mutex = $null
    $locked = $false
    try {
      $out = [IO.Path]::GetFullPath((Join-Path $pngDir "${c}_png"))
      $mutex = New-EditionMutex $out
      try { $locked = $mutex.WaitOne(0) }
      catch [Threading.AbandonedMutexException] { $locked = $true }
      if (-not $locked) { throw "같은 날짜의 PPTX·PNG를 만드는 중입니다: $c" }
      $beforeHash = (Get-FileHash -LiteralPath $path -Algorithm SHA256 -ErrorAction Stop).Hash
      $token = [Guid]::NewGuid().ToString('N')
      $stage = "$out.stage-$token"
      $backup = "$out.backup-$token"
      $deckStage = Join-Path ([IO.Path]::GetDirectoryName($path)) ".$c.stage-$token.pptx"
      $deckBackup = "$path.backup-$token"

      # Read-only original: font embedding must not change either published output yet.
      $pres = Invoke-Com { $pp.Presentations.Open($path, $true, $false, $false) }
      $n = Invoke-Com { $pres.Slides.Count }
      if ($n -ne 13) { throw "슬라이드 $n 장: 표지와 12띠를 포함해 13장이 필요합니다" }
      Invoke-Com { $pres.SaveCopyAs($deckStage, 24, -1) }
      Invoke-Com { $pres.Close() }
      $pres = $null
      if ((Get-Item -LiteralPath $deckStage -ErrorAction Stop).Length -le 0) { throw "빈 PPTX 사본" }

      # Export from the same embedded bytes that will become the published PPTX.
      $pres = Invoke-Com { $pp.Presentations.Open($deckStage, $true, $false, $false) }
      $n = Invoke-Com { $pres.Slides.Count }
      if ($n -ne 13) { throw "임베드 사본 슬라이드 $n 장: 13장이 필요합니다" }
      [IO.Directory]::CreateDirectory($stage) | Out-Null
      for ($i = 1; $i -le $n; $i++) {
        $f = Join-Path $stage ("slide_{0:D2}.png" -f $i)
        Invoke-Com { $pres.Slides.Item($i).Export($f, "PNG", 1500, 2362) }
        $png = Get-Item -LiteralPath $f -ErrorAction Stop
        if ($png.PSIsContainer -or $png.Length -le 0) { throw "빈 PNG: $($png.Name)" }
      }
      Invoke-Com { $pres.Close() }
      $pres = $null
      if ((Get-FileHash -LiteralPath $path -Algorithm SHA256 -ErrorAction Stop).Hash -ne $beforeHash) {
        throw "내보내는 동안 원본 PPTX가 변경되어 교체하지 않았습니다: $c"
      }
      Publish-EditionSet $path $deckStage $deckBackup $out $stage $backup $beforeHash
      Start-Sleep -Milliseconds 300
      Write-Output "$c : 글꼴 임베드 + PNG ${n}장 완료"
      $ok++
    } catch {
      Write-Output "$c : 실패 — $($_.Exception.Message)"
      $fail++
    } finally {
      if ($null -ne $pres) { try { Invoke-Com { $pres.Close() } -Tries 3 } catch {} }
      # Stage paths are unique generated siblings; never remove a recovery backup here.
      if ($stage -and [IO.Path]::GetDirectoryName($stage) -eq [IO.Path]::GetFullPath($pngDir) -and [IO.Directory]::Exists($stage)) {
        try { Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction Stop }
        catch { Write-Warning "PNG 임시 폴더를 정리하지 못했습니다: $stage" }
      }
      if ($deckStage -and [IO.File]::Exists($deckStage)) {
        try { [IO.File]::Delete($deckStage) }
        catch { Write-Warning "PPTX 임시 파일을 정리하지 못했습니다: $deckStage" }
      }
      if ($null -ne $mutex) {
        try { if ($locked) { $mutex.ReleaseMutex() } }
        finally { $mutex.Dispose() }
      }
    }
  }
} finally {
  try { Invoke-Com { $pp.Quit() } } catch {}
  if ([System.Runtime.InteropServices.Marshal]::IsComObject($pp)) {
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null
  }
}
Write-Output "=== 완료 $ok / 실패 $fail ==="
if ($fail -gt 0) { exit 1 }
