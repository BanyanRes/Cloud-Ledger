# CloudLedger - send (or draft) an email with a PDF attachment via Outlook desktop COM.
#
# The Microsoft 365 connector's send tools cannot attach files, so the monthly
# Time Allocation "please sign" email goes out through the locally installed
# Outlook, using the signed-in profile. Sending happens entirely on this PC.
#
# Usage:
#   powershell -NoProfile -ExecutionPolicy Bypass -File ta-outlook-send.ps1 `
#     -To 'a@x.com' -Cc 'b@x.com;c@x.com' -Subject 'Dec 2026 Time Allocation' `
#     -BodyFile <txt> -Attachment <pdf> [-FromSmtp 'JYun@banyanres.com'] [-DraftOnly]
#
# Prints 'SENT ...' or 'DRAFT-SAVED ...' on success; exits non-zero on failure.

param(
  [Parameter(Mandatory = $true)][string]$To,
  [string]$Cc = '',
  [Parameter(Mandatory = $true)][string]$Subject,
  [Parameter(Mandatory = $true)][string]$BodyFile,
  [Parameter(Mandatory = $true)][string]$Attachment,
  [string]$FromSmtp = 'JYun@banyanres.com',
  [switch]$DraftOnly
)
$ErrorActionPreference = 'Stop'

if (-not (Test-Path -LiteralPath $Attachment)) { Write-Error "attachment not found: $Attachment"; exit 2 }
if (-not (Test-Path -LiteralPath $BodyFile))   { Write-Error "body file not found: $BodyFile"; exit 2 }
$body = Get-Content -LiteralPath $BodyFile -Raw

$ol = New-Object -ComObject Outlook.Application
$mail = $ol.CreateItem(0)   # olMailItem
$mail.To = $To
if ($Cc) { $mail.CC = $Cc }
$mail.Subject = $Subject
$mail.Body = $body
$mail.Attachments.Add($Attachment) | Out-Null

# Send from the intended account (this profile also has clrail / turnkeyrail).
$acct = $null
foreach ($a in $ol.Session.Accounts) { if ($a.SmtpAddress -ieq $FromSmtp) { $acct = $a } }
if ($acct) {
  try { $mail.GetType().InvokeMember('SendUsingAccount', [System.Reflection.BindingFlags]::SetProperty, $null, $mail, @($acct)) | Out-Null }
  catch { try { $mail.SentOnBehalfOfName = $FromSmtp } catch { } }
}

if ($DraftOnly) {
  $mail.Save()
  Write-Output ("DRAFT-SAVED | from=" + $FromSmtp + " | to=" + $To + " | cc=" + $Cc + " | subject=" + $Subject + " | file=" + (Split-Path -Leaf $Attachment))
} else {
  $mail.Send()
  Write-Output ("SENT | from=" + $FromSmtp + " | to=" + $To + " | cc=" + $Cc + " | subject=" + $Subject + " | file=" + (Split-Path -Leaf $Attachment))
}
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($mail) | Out-Null } catch { }
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ol)   | Out-Null } catch { }
exit 0
