# =====================================================================
#  CG HUBS - CG Time "Paid By": SharePoint set-up (run once).
#
#  On the CG_Time site this adds one column to CG_Employees:
#    PaidBy - a Choice column: Hours (the default) or Salary.
#
#  Salaried Employees still have their time recorded for attendance, but
#  their hours are left out of the Payroll CSV and the payroll approval.
#  Every existing Employee stays on Hours until you change them on
#  CG Time -> Employees.
#
#  Nothing existing is changed or deleted.
#  SAFE TO RE-RUN: if the column already exists it is skipped.
#  NEEDS: PowerShell 7 and PnP.PowerShell (the same set-up as before).
#  If a step shows red text, stop and send Claude a screenshot.
# =====================================================================
$ErrorActionPreference = "Stop"

$SiteUrl  = "https://conceptcompg.sharepoint.com/sites/CG_Time"
$ClientId = "38ab6537-f037-49a3-9837-af7aab9b5ca1"   # your PnP app registration
$L        = "CG_Employees"

function Ok($text)   { Write-Host "  OK  $text" -ForegroundColor Green }
function Skip($text) { Write-Host "  --  $text (already there)" -ForegroundColor DarkYellow }

Import-Module PnP.PowerShell
Read-Host "This adds the PaidBy column to $L on $SiteUrl. Press Enter to sign in (or Ctrl+C to stop)" | Out-Null
Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId

$f = $null; try { $f = Get-PnPField -List $L -Identity "PaidBy" -ErrorAction Stop } catch { $f = $null }
if ($f) { Skip "$L column PaidBy" }
else {
    # No apostrophes inside the XML below - they break it.
    Add-PnPFieldFromXml -List $L -FieldXml "<Field Type='Choice' Name='PaidBy' StaticName='PaidBy' DisplayName='PaidBy' Format='Dropdown' FillInChoice='FALSE' Description='Hours = paid from their hours. Salary = a straight salary: hours are for attendance only and are left out of the Payroll CSV.'><Default>Hours</Default><CHOICES><CHOICE>Hours</CHOICE><CHOICE>Salary</CHOICE></CHOICES></Field>" | Out-Null
    Ok "$L column PaidBy"
}

Write-Host ""
Write-Host "ALL DONE. Next: in CG Time -> Employees, click each salaried Employee and set Paid By to Salary." -ForegroundColor Green
