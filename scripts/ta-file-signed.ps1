# CloudLedger - file the SIGNED Time Allocation report back into the folder.
#
# Scans Jimmy's Outlook Inbox (desktop COM) for a reply from Ben or Dianne (incl.
# the DocuSign "Completed" envelope) that carries the signed Time Allocation PDF,
# and saves it as "<Month> <Year> Portfolio Company Time Allocation - Jimmy Yun -
# signed.pdf". When it files a month, it also removes that month's unsigned
# generated PDF ("<stem>.pdf"), so the signed copy replaces it; the .xlsx source
# is left in place. Idempotent: skips any month whose "- signed" file already
# exists. It never sends, deletes, or marks any mail; it only reads mail and
# saves/removes files in the report folder.
#
# Usage: powershell -NoProfile -ExecutionPolicy Bypass -File ta-file-signed.ps1 [-DaysBack 45] [-WhatIf]
param(
  [int]$DaysBack = 45,
  [switch]$WhatIf
)
$ErrorActionPreference = 'Stop'

# Report root from the runner config
$cfgPath = Join-Path $env:USERPROFILE '.cloudledger\runner.json'
if (-not (Test-Path $cfgPath)) { Write-Output 'ERROR runner.json missing'; exit 2 }
$root = (Get-Content $cfgPath -Raw | ConvertFrom-Json).local_root
$taBase = Join-Path $root 'Accounting - Documents\General\2. Monthly Time Allocation'

function SenderSmtp($mail) {
  try {
    if ($mail.SenderEmailType -eq 'EX') { return $mail.Sender.GetExchangeUser().PrimarySmtpAddress }
    return $mail.SenderEmailAddress
  } catch { return $mail.SenderEmailAddress }
}

$wanted = @('bbrosseau@banyanres.com', 'Dianne@banyanres.com')
$cutoff = (Get-Date).AddDays(-$DaysBack)

$ol = New-Object -ComObject Outlook.Application
$ns = $ol.GetNamespace('MAPI')
$inbox = $ns.GetDefaultFolder(6)   # olFolderInbox
$items = $inbox.Items
$items.Sort('[ReceivedTime]', $true)   # newest first

$checked = 0; $filed = 0; $skipped = 0
foreach ($m in $items) {
  if ($checked -ge 1500) { break }
  $checked++
  try {
    if ($m.Class -ne 43) { continue }   # olMail
    if ($m.ReceivedTime -lt $cutoff) { break }   # sorted newest-first, so stop
    if ($m.Subject -notmatch 'Time Allocation') { continue }
    if (-not $m.Attachments -or $m.Attachments.Count -eq 0) { continue }
    $smtp = SenderSmtp $m
    if (-not ($wanted | Where-Object { $_ -ieq $smtp })) {
      # fall back to display-name match (EX senders without SMTP resolve)
      if ($m.SenderName -notmatch 'Brosseau|Dumalaoco') { continue }
    }
    foreach ($att in $m.Attachments) {
      $name = $att.FileName
      if ($name -notmatch '(?i)Portfolio Company Time Allocation - Jimmy Yun') { continue }
      if ($name -notmatch '(?i)\.pdf$') { continue }
      $ym = [regex]::Match($name, '(?i)([A-Za-z]+)\s+(\d{4})')
      if (-not $ym.Success) { continue }
      $monthFull = $ym.Groups[1].Value
      $year = $ym.Groups[2].Value
      $destDir = Join-Path $taBase $year
      if (-not (Test-Path -LiteralPath $destDir)) { New-Item -ItemType Directory -Force -Path $destDir | Out-Null }
      $stem = "$monthFull $year Portfolio Company Time Allocation - Jimmy Yun"
      $dest = Join-Path $destDir ($stem + ' - signed.pdf')
      $unsigned = Join-Path $destDir ($stem + '.pdf')   # the generated (unsigned) PDF the signed copy replaces
      if (Test-Path -LiteralPath $dest) { $skipped++; continue }
      if ($WhatIf) {
        Write-Output ("WOULD-FILE | " + $m.ReceivedTime.ToString('yyyy-MM-dd') + " | from=" + $smtp + " | -> " + $dest)
        if (Test-Path -LiteralPath $unsigned) { Write-Output ("WOULD-REPLACE | removes unsigned -> " + $unsigned) }
      } else {
        $att.SaveAsFile($dest)
        Write-Output ("FILED | " + $monthFull + " " + $year + " | from=" + $smtp + " | -> " + $dest)
        if (Test-Path -LiteralPath $unsigned) {
          try { Remove-Item -LiteralPath $unsigned -ErrorAction Stop; Write-Output ("REPLACED | removed unsigned -> " + $unsigned) }
          catch { Write-Output ("WARN could not remove unsigned (" + $unsigned + "): " + $_.Exception.Message) }
        }
      }
      $filed++
    }
  } catch { Write-Output ('WARN ' + $_.Exception.Message) }
}
Write-Output ("DONE checked=$checked filed=$filed skipped(existing)=$skipped")
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ol) | Out-Null } catch { }
exit 0
