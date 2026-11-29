# `bun run check:powerpoint`: opens every .pptx in a folder (default:
# __tests__/pptx-output) in the installed PowerPoint and fails if one is refused.
# Windows only. Catches what PowerPoint cannot open, not every schema error
# (that is `validate:pptx`).
param([string]$Path = "$PSScriptRoot\..\..\__tests__\pptx-output")

# Their test fixture embeds placeholder text as OLE/xlsx data, so the input
# template is refused as well.
$fixtureBroken = 'embeddings-notes-addslide.test.pptx', 'embeddings-notes-flow.test.pptx'

$files = @(Get-ChildItem -Path $Path -Filter *.pptx -ErrorAction Stop)
if (!$files) { Write-Host "No .pptx files in $Path (run the tests first)"; exit 1 }

$app = New-Object -ComObject PowerPoint.Application
$app.DisplayAlerts = 1 # ppAlertsNone
# COM hands out the running instance: don't close the user's PowerPoint
$wasInUse = $app.Presentations.Count -gt 0
$failed = 0
try {
  foreach ($file in $files) {
    if ($fixtureBroken -contains $file.Name) { continue }
    try {
      # ReadOnly, not Untitled, no window
      $app.Presentations.Open($file.FullName, -1, 0, 0).Close()
    } catch {
      Write-Host "FAIL $($file.Name): $($_.Exception.Message)"
      $failed++
    }
  }
} finally {
  if (!$wasInUse) { $app.Quit() }
}
Write-Host "check-powerpoint: $($files.Count) files, $failed refused"
if ($failed) { exit 1 }
