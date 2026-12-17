# Common, PowerPoint-free helper for publishing one staged edition.
function New-EditionMutex([string]$Out) {
  $hasher = [Security.Cryptography.SHA256]::Create()
  try {
    $key = [BitConverter]::ToString($hasher.ComputeHash([Text.Encoding]::UTF8.GetBytes($Out.ToUpperInvariant())))
  } finally { $hasher.Dispose() }
  return [Threading.Mutex]::new($false, "ddibyeol-png-$key")
}

function Move-EditionDirectory([string]$From, [string]$To) {
  [IO.Directory]::Move($From, $To)
}

function Move-EditionFile([string]$From, [string]$To) {
  [IO.File]::Move($From, $To)
}

function Replace-EditionFile([string]$From, [string]$To, [string]$Backup) {
  [IO.File]::Replace($From, $To, $Backup)
}

function Copy-EditionExtras([string]$Out, [string]$Stage) {
  Get-ChildItem -LiteralPath $Out -Force -ErrorAction Stop |
    Where-Object { $_.PSIsContainer -or $_.Name -notlike 'slide_*.png' } |
    ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $Stage -Recurse -Force -ErrorAction Stop }
}

function Remove-EditionBackup([string]$LiteralPath, [switch]$Directory) {
  if ($Directory) {
    Remove-Item -LiteralPath $LiteralPath -Recurse -Force -ErrorAction Stop
  } else {
    [IO.File]::Delete($LiteralPath)
  }
}

function Publish-EditionSet(
    [string]$Deck, [string]$DeckStage, [string]$DeckBackup,
    [string]$Out, [string]$Stage, [string]$Backup, [string]$BeforeHash) {
  # Caller holds the per-edition mutex over staging and publish. The destinations
  # are separate paths: a process crash or concurrent reader is not transactional.
  if (-not (Test-Path -LiteralPath $Deck -PathType Leaf) -or
      -not (Test-Path -LiteralPath $DeckStage -PathType Leaf) -or
      -not (Test-Path -LiteralPath $Stage -PathType Container)) {
    throw "교체에 필요한 PPTX 또는 임시 산출물 없음"
  }
  $stagedDeckHash = (Get-FileHash -LiteralPath $DeckStage -Algorithm SHA256 -ErrorAction Stop).Hash
  $hadOldImages = Test-Path -LiteralPath $Out -PathType Container
  $movedOldImages = $false
  $deckReplaced = $false
  try {
    if ($hadOldImages) {
      Copy-EditionExtras $Out $Stage
      Move-EditionDirectory $Out $Backup
      $movedOldImages = $true
    }
    Replace-EditionFile $DeckStage $Deck $DeckBackup
    $deckReplaced = $true
    # Check the file actually displaced by Replace, even if it changed after the caller's check.
    if ((Get-FileHash -LiteralPath $DeckBackup -Algorithm SHA256 -ErrorAction Stop).Hash -ne $BeforeHash) {
      throw "내보내는 동안 원본 PPTX가 변경되어 교체를 취소합니다: $Deck"
    }
    Move-EditionDirectory $Stage $Out
  } catch {
    $failure = $_
    $rollbackErrors = @()
    if ($deckReplaced -or (Test-Path -LiteralPath $DeckBackup -PathType Leaf)) {
      try {
        if (Test-Path -LiteralPath $Deck -PathType Leaf) {
          $failedDeck = "$DeckBackup.failed"
          Replace-EditionFile $DeckBackup $Deck $failedDeck
          # Compare the file actually displaced by rollback, even if a build saved after publish.
          try {
            if ((Get-FileHash -LiteralPath $failedDeck -Algorithm SHA256 -ErrorAction Stop).Hash -eq $stagedDeckHash) {
              Remove-EditionBackup $failedDeck
            } else {
              Write-Warning "복구 중 밀어낸 PPTX를 보존했습니다: $failedDeck"
            }
          } catch { Write-Warning "복구 중 밀어낸 PPTX를 정리하지 못했습니다: $failedDeck" }
        } else {
          # Replace can move the original to its backup before failing (Windows error 1177).
          Move-EditionFile $DeckBackup $Deck
        }
      }
      catch { $rollbackErrors += "PPTX 복구 실패, 백업 경로: $DeckBackup" }
    }
    if ($movedOldImages -or (Test-Path -LiteralPath $Backup -PathType Container)) {
      try { Move-EditionDirectory $Backup $Out }
      catch { $rollbackErrors += "PNG 복구 실패, 백업 경로: $Backup" }
    }
    if ($rollbackErrors.Count -gt 0) {
      throw "$($failure.Exception.Message); $($rollbackErrors -join '; ')"
    }
    throw $failure
  }
  try { Remove-EditionBackup $DeckBackup }
  catch { Write-Warning "PPTX 백업을 정리하지 못했습니다: $DeckBackup" }
  if ($movedOldImages) {
    try { Remove-EditionBackup $Backup -Directory }
    catch { Write-Warning "PNG 백업을 정리하지 못했습니다: $Backup" }
  }
}
