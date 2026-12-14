# =====================================================================
#  CG HUBS - CG Time payroll approval: SharePoint set-up (run once).
#
#  On the CG_Time site this:
#    1. adds an "Approvers" column to CG_PayGroups (who may approve
#       each Pay Group's timesheets - email addresses), and
#    2. creates the CG_PayrollApprovals list: one row per Pay Period +
#       Pay Group recording who approved it, who downloaded the Payroll
#       CSV, and who closed the Pay Period.
#
#  Nothing existing is changed or deleted.
#  SAFE TO RE-RUN: anything that already exists is skipped.
#  NEEDS: PowerShell 7 and PnP.PowerShell (the same set-up as before).
#  If a step shows red text, stop and send Claude a screenshot.
# =====================================================================
$ErrorActionPreference = "Stop"

$SiteUrl  = "https://conceptcompg.sharepoint.com/sites/CG_Time"
$ClientId = "38ab6537-f037-49a3-9837-af7aab9b5ca1"   # your PnP app registration
$PG       = "CG_PayGroups"
$L        = "CG_PayrollApprovals"

function Ok($text)   { Write-Host "  OK  $text" -ForegroundColor Green }
function Skip($text) { Write-Host "  --  $text (already there)" -ForegroundColor DarkYellow }

Import-Module PnP.PowerShell
Read-Host "This sets up payroll approval on $SiteUrl. Press Enter to sign in (or Ctrl+C to stop)" | Out-Null
Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId

# ---- 1. Approvers column on CG_PayGroups ----------------------------
$f = $null; try { $f = Get-PnPField -List $PG -Identity "Approvers" -ErrorAction Stop } catch { $f = $null }
if ($f) { Skip "$PG column Approvers" }
else {
    Add-PnPFieldFromXml -List $PG -FieldXml "<Field Type='Note' Name='Approvers' StaticName='Approvers' DisplayName='Approvers' RichText='FALSE' NumLines='3' Description='Email addresses of the people who may approve the timesheets of this Pay Group, download its Payroll CSV and close its Pay Period. Separate with ;' />" | Out-Null
    Ok "$PG column Approvers"
}

# ---- 2. CG_PayrollApprovals list --------------------------------------
$found = $null; try { $found = Get-PnPList -Identity $L -ErrorAction Stop } catch { $found = $null }
if ($found) { Skip "List $L" }
else {
    New-PnPList -Title $L -Template GenericList -OnQuickLaunch:$false | Out-Null
    Set-PnPList -Identity $L -Description "CG Time payroll approval: one row per Pay Period + Pay Group (Title e.g. 2026-25|CS). Written by CG Time's Payroll tab - don't edit by hand." | Out-Null
    Ok "List $L"
}

$fields = [ordered]@{
    PayPeriodKey    = "<Field Type='Text' Name='PayPeriodKey' StaticName='PayPeriodKey' DisplayName='PayPeriodKey' MaxLength='50' />"
    PayGroup        = "<Field Type='Text' Name='PayGroup' StaticName='PayGroup' DisplayName='PayGroup' MaxLength='50' />"
    Status          = "<Field Type='Text' Name='Status' StaticName='Status' DisplayName='Status' MaxLength='20' />"
    ApprovedBy      = "<Field Type='Text' Name='ApprovedBy' StaticName='ApprovedBy' DisplayName='ApprovedBy' MaxLength='255' />"
    ApprovedByEmail = "<Field Type='Text' Name='ApprovedByEmail' StaticName='ApprovedByEmail' DisplayName='ApprovedByEmail' MaxLength='255' />"
    ApprovedOn      = "<Field Type='Text' Name='ApprovedOn' StaticName='ApprovedOn' DisplayName='ApprovedOn' MaxLength='20' />"
    ApprovedHours   = "<Field Type='Number' Name='ApprovedHours' StaticName='ApprovedHours' DisplayName='ApprovedHours' Decimals='2' />"
    Fingerprint     = "<Field Type='Text' Name='Fingerprint' StaticName='Fingerprint' DisplayName='Fingerprint' MaxLength='64' />"
    Employees       = "<Field Type='Note' Name='Employees' StaticName='Employees' DisplayName='Employees' RichText='FALSE' NumLines='4' />"
    DownloadedBy    = "<Field Type='Text' Name='DownloadedBy' StaticName='DownloadedBy' DisplayName='DownloadedBy' MaxLength='255' />"
    DownloadedOn    = "<Field Type='Text' Name='DownloadedOn' StaticName='DownloadedOn' DisplayName='DownloadedOn' MaxLength='20' />"
    LastBatch       = "<Field Type='Text' Name='LastBatch' StaticName='LastBatch' DisplayName='LastBatch' MaxLength='50' />"
    ClosedBy        = "<Field Type='Text' Name='ClosedBy' StaticName='ClosedBy' DisplayName='ClosedBy' MaxLength='255' />"
    ClosedByEmail   = "<Field Type='Text' Name='ClosedByEmail' StaticName='ClosedByEmail' DisplayName='ClosedByEmail' MaxLength='255' />"
    ClosedOn        = "<Field Type='Text' Name='ClosedOn' StaticName='ClosedOn' DisplayName='ClosedOn' MaxLength='20' />"
}
foreach ($name in $fields.Keys) {
    $f = $null; try { $f = Get-PnPField -List $L -Identity $name -ErrorAction Stop } catch { $f = $null }
    if ($f) { Skip "  column $name" }
    else { Add-PnPFieldFromXml -List $L -FieldXml $fields[$name] | Out-Null; Ok "  column $name" }
}

# Useful columns in the list's default view, for anyone looking in SharePoint.
$view = Get-PnPView -List $L -Identity "All Items"
Set-PnPView -List $L -Identity $view.Id -Fields "Title","PayGroup","Status","ApprovedBy","ApprovedOn","ApprovedHours","DownloadedOn","ClosedBy","ClosedOn" | Out-Null
Ok "$L default view"

Write-Host ""
Write-Host "ALL DONE. Next: in CG Time -> Employees -> Pay Groups, enter each Pay Group's payroll approvers." -ForegroundColor Green
