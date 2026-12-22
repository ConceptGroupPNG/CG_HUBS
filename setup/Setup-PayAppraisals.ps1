# =====================================================================
#  CG HUBS - CG Time timesheet appraisals: SharePoint set-up (run once).
#
#  On the CG_Time site this creates the CG_PayAppraisals list: one row
#  each time an approver runs "Appraise timesheets" on Payroll -> Hours,
#  keeping what was found and Claude's written appraisal.
#
#  Nothing existing is changed or deleted.
#  SAFE TO RE-RUN: anything that already exists is skipped.
#  NEEDS: PowerShell 7 and PnP.PowerShell (the same set-up as before).
#  If a step shows red text, stop and send Claude a screenshot.
# =====================================================================
$ErrorActionPreference = "Stop"

$SiteUrl  = "https://conceptcompg.sharepoint.com/sites/CG_Time"
$ClientId = "38ab6537-f037-49a3-9837-af7aab9b5ca1"   # your PnP app registration
$L        = "CG_PayAppraisals"

function Ok($text)   { Write-Host "  OK  $text" -ForegroundColor Green }
function Skip($text) { Write-Host "  --  $text (already there)" -ForegroundColor DarkYellow }

Import-Module PnP.PowerShell
Read-Host "This sets up timesheet appraisals on $SiteUrl. Press Enter to sign in (or Ctrl+C to stop)" | Out-Null
Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId

$found = $null; try { $found = Get-PnPList -Identity $L -ErrorAction Stop } catch { $found = $null }
if ($found) { Skip "List $L" }
else {
    New-PnPList -Title $L -Template GenericList -OnQuickLaunch:$false | Out-Null
    Set-PnPList -Identity $L -Description "CG Time timesheet appraisals: one row per run of Appraise timesheets (Title e.g. 2026-26|DRW). Written by CG Time's Payroll -> Hours tab - don't edit by hand." | Out-Null
    Ok "List $L"
}

$fields = [ordered]@{
    PayPeriodKey = "<Field Type='Text' Name='PayPeriodKey' StaticName='PayPeriodKey' DisplayName='PayPeriodKey' MaxLength='50' />"
    PayGroup     = "<Field Type='Text' Name='PayGroup' StaticName='PayGroup' DisplayName='PayGroup' MaxLength='50' />"
    RunBy        = "<Field Type='Text' Name='RunBy' StaticName='RunBy' DisplayName='RunBy' MaxLength='255' />"
    RunByEmail   = "<Field Type='Text' Name='RunByEmail' StaticName='RunByEmail' DisplayName='RunByEmail' MaxLength='255' />"
    RunOn        = "<Field Type='Text' Name='RunOn' StaticName='RunOn' DisplayName='RunOn' MaxLength='20' />"
    Hours        = "<Field Type='Number' Name='Hours' StaticName='Hours' DisplayName='Hours' Decimals='2' />"
    Fingerprint  = "<Field Type='Text' Name='Fingerprint' StaticName='Fingerprint' DisplayName='Fingerprint' MaxLength='64' />"
    High         = "<Field Type='Number' Name='High' StaticName='High' DisplayName='High' Decimals='0' />"
    Medium       = "<Field Type='Number' Name='Medium' StaticName='Medium' DisplayName='Medium' Decimals='0' />"
    Low          = "<Field Type='Number' Name='Low' StaticName='Low' DisplayName='Low' Decimals='0' />"
    Findings     = "<Field Type='Note' Name='Findings' StaticName='Findings' DisplayName='Findings' RichText='FALSE' NumLines='6' UnlimitedLengthInDocumentLibrary='TRUE' />"
    Appraisal    = "<Field Type='Note' Name='Appraisal' StaticName='Appraisal' DisplayName='Appraisal' RichText='FALSE' NumLines='6' UnlimitedLengthInDocumentLibrary='TRUE' />"
    Model        = "<Field Type='Text' Name='Model' StaticName='Model' DisplayName='Model' MaxLength='100' />"
}
foreach ($name in $fields.Keys) {
    $f = $null; try { $f = Get-PnPField -List $L -Identity $name -ErrorAction Stop } catch { $f = $null }
    if ($f) { Skip "  column $name" }
    else { Add-PnPFieldFromXml -List $L -FieldXml $fields[$name] | Out-Null; Ok "  column $name" }
}

$view = Get-PnPView -List $L -Identity "All Items"
Set-PnPView -List $L -Identity $view.Id -Fields "Title","PayGroup","RunBy","RunOn","Hours","High","Medium","Low" | Out-Null
Ok "$L default view"

Write-Host ""
Write-Host "ALL DONE. CG Time can now keep each timesheet appraisal." -ForegroundColor Green
