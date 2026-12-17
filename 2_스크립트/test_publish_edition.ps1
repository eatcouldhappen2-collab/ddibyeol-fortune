# Run with PowerShell; all operations below are in-memory test doubles, not real files or COM.
. (Join-Path $PSScriptRoot "publish_edition.ps1")

function Reset-Fixture([switch]$NoOldImages) {
  $script:files = @{ deck = "old-pptx"; deckStage = "new-pptx" }
  $script:folders = @{ pngStage = "new-png" }
  if (-not $NoOldImages) { $script:folders.png = "old-png" }
  $script:failMove = ""
  $script:failReplace = ""
  $script:failAfterBackup = $false
  $script:saveBeforeReplace = $false
  $script:saveAfterReplace = $false
  $script:failExtras = $false
}
function Test-Path([string]$LiteralPath, [string]$PathType) {
  if ($PathType -eq "Leaf") { return $script:files.ContainsKey($LiteralPath) }
  if ($PathType -eq "Container") { return $script:folders.ContainsKey($LiteralPath) }
  throw "unhandled Test-Path case: $PathType"
}
function Move-EditionDirectory([string]$From, [string]$To) {
  if ($From -eq $script:failMove) { throw "synthetic PNG move failure" }
  if (-not $script:folders.ContainsKey($From) -or $script:folders.ContainsKey($To)) {
    throw "unexpected move: $From -> $To"
  }
  $script:folders[$To] = $script:folders[$From]
  $script:folders.Remove($From)
}
function Replace-EditionFile([string]$From, [string]$To, [string]$Backup) {
  if ($From -eq $script:failReplace) { throw "synthetic replace failure" }
  if (-not $script:files.ContainsKey($From) -or -not $script:files.ContainsKey($To)) {
    throw "unexpected replace: $From -> $To"
  }
  if ($From -eq "deckStage" -and $script:saveBeforeReplace) {
    $script:files[$To] = "latest-pptx"
  }
  $script:files[$Backup] = $script:files[$To]
  if ($From -eq "deckStage" -and $script:failAfterBackup) {
    $script:files.Remove($To)
    throw "synthetic Windows error 1177"
  }
  $script:files[$To] = $script:files[$From]
  $script:files.Remove($From)
  if ($From -eq "deckStage" -and $script:saveAfterReplace) {
    $script:files[$To] = "latest-pptx"
  }
}
function Move-EditionFile([string]$From, [string]$To) {
  if (-not $script:files.ContainsKey($From) -or $script:files.ContainsKey($To)) {
    throw "unexpected move: $From -> $To"
  }
  $script:files[$To] = $script:files[$From]
  $script:files.Remove($From)
}
function Get-FileHash([string]$LiteralPath, [string]$Algorithm, [string]$ErrorAction) {
  if (-not $script:files.ContainsKey($LiteralPath)) { throw "missing file: $LiteralPath" }
  return @{ Hash = $script:files[$LiteralPath] }
}
function Copy-EditionExtras([string]$Out, [string]$Stage) {
  if ($script:failExtras) { throw "synthetic sidecar copy failure" }
}
function Remove-EditionBackup([string]$LiteralPath, [switch]$Directory) {
  if ($Directory) { $script:folders.Remove($LiteralPath) }
  else { $script:files.Remove($LiteralPath) }
}
function Assert-Equal($Actual, $Expected, [string]$Message) {
  if ($Actual -ne $Expected) { throw "$Message (actual=$Actual; expected=$Expected)" }
}
function Publish-Fixture {
  Publish-EditionSet deck deckStage deckBackup png pngStage pngBackup "old-pptx"
}
function Expect-Failure([string]$Pattern) {
  $message = ""
  try { Publish-Fixture }
  catch { $message = $_.Exception.Message }
  if ($message -notlike $Pattern) { throw "Expected $Pattern; observed $message" }
}

Reset-Fixture
Publish-Fixture
Assert-Equal $script:files.deck "new-pptx" "valid staged PPTX replaces old"
Assert-Equal $script:folders.png "new-png" "valid staged PNG replaces old"
Assert-Equal ($script:files.ContainsKey("deckBackup")) $false "backups removed after success"

Reset-Fixture
$script:failMove = "pngStage"
Expect-Failure "*synthetic PNG move failure*"
Assert-Equal $script:files.deck "old-pptx" "PNG publish failure restores PPTX"
Assert-Equal $script:folders.png "old-png" "PNG publish failure restores PNG"
Assert-Equal ($script:files.ContainsKey("deckBackup.failed")) $false "rollback removes staged PPTX"

Reset-Fixture
$script:failReplace = "deckStage"
Expect-Failure "*synthetic replace failure*"
Assert-Equal $script:files.deck "old-pptx" "PPTX publish failure leaves original PPTX"
Assert-Equal $script:folders.png "old-png" "PPTX publish failure restores PNG"

Reset-Fixture -NoOldImages
$script:failMove = "pngStage"
Expect-Failure "*synthetic PNG move failure*"
Assert-Equal $script:files.deck "old-pptx" "first PNG publish failure restores PPTX"
Assert-Equal ($script:folders.ContainsKey("png")) $false "first publish failure leaves PNG absent"

Reset-Fixture
$script:failMove = "pngStage"
$script:failReplace = "deckBackup"
Expect-Failure "*PPTX 복구 실패, 백업 경로: deckBackup*"
Assert-Equal $script:files.deckBackup "old-pptx" "rollback failure preserves recovery backup"
Assert-Equal $script:folders.png "old-png" "PPTX rollback failure does not prevent PNG rollback"

Reset-Fixture
$script:failExtras = $true
Expect-Failure "*synthetic sidecar copy failure*"
Assert-Equal $script:files.deck "old-pptx" "sidecar copy failure leaves PPTX untouched"
Assert-Equal $script:folders.png "old-png" "sidecar copy failure leaves PNG untouched"

function Test-SaveBeforeReplace {
  Reset-Fixture
  $script:saveBeforeReplace = $true
  Expect-Failure "*원본 PPTX가 변경*"
  Assert-Equal $script:files.deck "latest-pptx" "late save is restored at the original path"
  Assert-Equal $script:folders.png "old-png" "late save restores old PNG"
}

function Test-ReplaceFailureAfterBackup {
  Reset-Fixture
  $script:failAfterBackup = $true
  Expect-Failure "synthetic Windows error 1177"
  Assert-Equal $script:files.deck "old-pptx" "error 1177 restores PPTX at the original path"
  Assert-Equal $script:folders.png "old-png" "error 1177 restores PNG"
}

function Test-SaveAfterReplace {
  Reset-Fixture
  $script:saveAfterReplace = $true
  $script:failMove = "pngStage"
  $warnings = Expect-Failure "*synthetic PNG move failure*" 3>&1
  Assert-Equal $script:files.deck "old-pptx" "PNG publish failure restores PPTX"
  Assert-Equal $script:folders.png "old-png" "PNG publish failure restores PNG"
  Assert-Equal $script:files['deckBackup.failed'] "latest-pptx" "rollback preserves the latest save"
  Assert-Equal ([string]$warnings -like '*deckBackup.failed*') $true "warning reports the preserved path"
}

Test-SaveBeforeReplace
Test-ReplaceFailureAfterBackup
Test-SaveAfterReplace
Write-Output "PASS: nine synthetic edition publish/rollback cases"
