# CloudLedger - register the Time Allocation signature-automation scheduled tasks.
#
# Creates two per-user scheduled tasks on this PC (run only while Jimmy is logged
# on, so Outlook COM is available; catch up if the PC was off at the scheduled time):
#
#   "CloudLedger - Time Allocation AutoSend"  - daily 09:12; the Node script no-ops
#        except on the first business day, when it generates the just-closed month's
#        report and emails it to Dianne (cc Ben + Jimmy) for signature.
#   "CloudLedger - Time Allocation File Signed" - daily 14:00; scans the inbox and
#        files any signed reply into the 2026 folder.
#
# Re-runnable (uses -Force). Remove with:
#   Unregister-ScheduledTask -TaskName '<name>' -Confirm:$false
#
# No admin rights needed (per-user, interactive logon).

$ErrorActionPreference = 'Stop'
$node = 'C:\nvm4w\nodejs\node.exe'
$repo = 'C:\Users\JimmyYun\Cloud-Ledger'
$me   = "$env:USERDOMAIN\$env:USERNAME"

$common = @{
  User      = $me
  RunLevel  = 'Limited'
}
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries `
  -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 30) `
  -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId $me -LogonType Interactive -RunLevel Limited

# 1) AutoSend (daily; script gates to first business day)
$sendAction  = New-ScheduledTaskAction -Execute $node `
  -Argument ('"' + (Join-Path $repo 'scripts\time-allocation-autosend.js') + '"') `
  -WorkingDirectory $repo
$sendTrigger = New-ScheduledTaskTrigger -Daily -At 9:12AM
Register-ScheduledTask -TaskName 'CloudLedger - Time Allocation AutoSend' `
  -Action $sendAction -Trigger $sendTrigger -Settings $settings -Principal $principal `
  -Description 'First business day of each month: generate Jimmy''s Time Allocation report and email it to Dianne (cc Ben + Jimmy) for signature.' -Force | Out-Null

# 2) File signed replies (daily)
$fileAction  = New-ScheduledTaskAction -Execute 'powershell.exe' `
  -Argument ('-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $repo 'scripts\ta-file-signed.ps1') + '"') `
  -WorkingDirectory $repo
$fileTrigger = New-ScheduledTaskTrigger -Daily -At 2:00PM
Register-ScheduledTask -TaskName 'CloudLedger - Time Allocation File Signed' `
  -Action $fileAction -Trigger $fileTrigger -Settings $settings -Principal $principal `
  -Description 'Daily: file any signed Time Allocation reply from Ben/Dianne into the 2026 folder.' -Force | Out-Null

Get-ScheduledTask -TaskName 'CloudLedger - Time Allocation*' |
  Select-Object TaskName, State,
    @{n='NextRun';e={ (Get-ScheduledTaskInfo -TaskName $_.TaskName).NextRunTime }} |
  Format-Table -AutoSize | Out-String -Width 200
Write-Output 'INSTALLED'
