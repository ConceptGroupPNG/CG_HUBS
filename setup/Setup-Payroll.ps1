# =====================================================================
#  CG HUBS - CG Time payroll: SharePoint set-up.
#
#  On the CG_Time site this:
#    1. creates CG_PayCodes (the pay codes: SAL, HSE, SLOAN, TAX, ...) and
#       fills it with the aPay / Alesco codes, if it is empty,
#    2. adds an Overtime column and the Westpac bank-file details to
#       CG_PayGroups,
#    3. creates the SharePoint group "CG Time Payroll Admins" and adds the
#       people you name (they can see and change every Pay Group's pay),
#    4. for EVERY active Pay Group in CG_PayGroups, creates its pay lists -
#       CG_Pay_<code>_Employees, _Items, _Loans, _Entries and _Leave -
#       and the SharePoint group "CG Time <code> Payroll", and LOCKS the
#       lists so that only these can open them:
#         - the CG Time Payroll Admins group (Full Control)
#         - the "CG Time <code> Payroll" group (Contribute): the Pay
#           Group's Pay Master, Payroll Officers and Approvers, as
#           entered on CG Time -> Setup -> Pay Groups.
#       The Pay Group's group is owned by CG Time Payroll Admins, so from
#       then on CG Time itself keeps its members in step whenever a
#       Payroll Admin changes those people - no need to run this again.
#
#  RUN IT AGAIN whenever you ADD a Pay Group: it creates anything missing
#  and resets each Pay Group's group to exactly the people listed.
#  Nothing is ever deleted.
#
#  NEEDS: PowerShell 7 and PnP.PowerShell (the same set-up as before).
#  If a step shows red text, stop and send Claude a screenshot.
# =====================================================================
$ErrorActionPreference = "Stop"

$SiteUrl    = "https://conceptcompg.sharepoint.com/sites/CG_Time"
$ClientId   = "38ab6537-f037-49a3-9837-af7aab9b5ca1"   # your PnP app registration
$AdminGroup = "CG Time Payroll Admins"

function Ok($text)   { Write-Host "  OK  $text" -ForegroundColor Green }
function Skip($text) { Write-Host "  --  $text (already there)" -ForegroundColor DarkYellow }
function Note($text) { Write-Host "      $text" -ForegroundColor Gray }

function Ensure-List($name, $description) {
    $found = $null; try { $found = Get-PnPList -Identity $name -ErrorAction Stop } catch { $found = $null }
    if ($found) { Skip "List $name" }
    else {
        New-PnPList -Title $name -Template GenericList -OnQuickLaunch:$false | Out-Null
        Set-PnPList -Identity $name -Description $description | Out-Null
        Ok "List $name"
    }
}
function Ensure-Fields($list, $fields) {
    foreach ($name in $fields.Keys) {
        $f = $null; try { $f = Get-PnPField -List $list -Identity $name -ErrorAction Stop } catch { $f = $null }
        if ($f) { Skip "  column $name" }
        else { Add-PnPFieldFromXml -List $list -FieldXml $fields[$name] | Out-Null; Ok "  column $name" }
    }
}
# Column XML. No apostrophes inside these - they break the XML.
function Txt($n)   { "<Field Type='Text' Name='$n' StaticName='$n' DisplayName='$n' MaxLength='255' />" }
function Num($n)   { "<Field Type='Number' Name='$n' StaticName='$n' DisplayName='$n' Decimals='2' />" }
function Note2($n) { "<Field Type='Note' Name='$n' StaticName='$n' DisplayName='$n' RichText='FALSE' NumLines='3' />" }
function YesNo($n, $default) { "<Field Type='Boolean' Name='$n' StaticName='$n' DisplayName='$n'><Default>$default</Default></Field>" }
function Pick($n, $choices, $default) {
    $c = ($choices | ForEach-Object { "<CHOICE>$_</CHOICE>" }) -join ""
    "<Field Type='Choice' Name='$n' StaticName='$n' DisplayName='$n' Format='Dropdown' FillInChoice='FALSE'><Default>$default</Default><CHOICES>$c</CHOICES></Field>"
}

Import-Module PnP.PowerShell
Read-Host "This sets up payroll on $SiteUrl. Press Enter to sign in (or Ctrl+C to stop)" | Out-Null
Connect-PnPOnline -Url $SiteUrl -Interactive -ClientId $ClientId

# ---- 1. CG_PayCodes -------------------------------------------------
Write-Host ""; Write-Host "1. Pay codes" -ForegroundColor Cyan
Ensure-List "CG_PayCodes" "CG Time pay codes (Title = code, e.g. SAL, HSE, SLOAN). Edited on CG Time -> Setup -> Pay Codes."
Ensure-Fields "CG_PayCodes" ([ordered]@{
    Description   = Txt "Description"
    CodeType      = Pick "CodeType" @("Salary","Allowance","Deduction","Benefit","Tax") "Deduction"
    Taxable       = YesNo "Taxable" 1
    Cash          = YesNo "Cash" 1
    Superable     = YesNo "Superable" 0
    InLeavePay    = YesNo "InLeavePay" 0
    DeductionKind = Pick "DeductionKind" @("Internal","External","Loan","Sacrifice") "Internal"
    PayeeName     = Txt "PayeeName"
    PayeeBank     = Txt "PayeeBank"
    PayeeAccount  = Txt "PayeeAccount"
    PayeeBranch   = Txt "PayeeBranch"
    PayeeReference = Txt "PayeeReference"
    IsActive      = YesNo "IsActive" 1
})
$existing = @(Get-PnPListItem -List "CG_PayCodes" -PageSize 500)
if ($existing.Count -gt 0) { Skip "Pay codes ($($existing.Count) on file - left as they are)" }
else {
    # Code, Description, Type, Taxable, Cash, InLeavePay, DeductionKind
    $seed = @(
        @("SAL","Base Salary","Salary",1,1,0,""), @("REC","Recreation Leave","Salary",1,1,0,""), @("SLFP","Sick Leave Full Pay","Salary",1,1,0,""),
        @("HSE","Housing Allowance","Allowance",1,1,1,""), @("HSEB","Housing Benefit (non-cash)","Allowance",1,0,1,""),
        @("HSENT","Housing Allowance (non-taxable)","Allowance",0,1,1,""), @("ATRAV","Travel Allowance","Allowance",1,1,1,""),
        @("ATRAI","Training Allowance","Allowance",1,1,0,""), @("ACALL","Call-out Allowance","Allowance",1,1,0,""), @("EGP","Ex Gratia Pay","Allowance",1,1,0,""),
        @("SLOAN","Staff Loan","Deduction",1,1,0,"Loan"), @("DMED","Medical Loan","Deduction",1,1,0,"Loan"), @("RCASH","Recovery Cash Loan","Deduction",1,1,0,"Loan"),
        @("SALES","Staff Sales","Deduction",1,1,0,"Internal"), @("OTHER","Other Deduction","Deduction",1,1,0,"Internal"),
        @("S1","General Savings - TISA","Deduction",1,1,0,"External"), @("S2","Xmas Club - TISA","Deduction",1,1,0,"External"),
        @("TISA-L","TISA Loan","Deduction",1,1,0,"External"), @("DNSLS","Nambawan Super Savings and Loans","Deduction",1,1,0,"External"),
        @("AFSAC","Salary Sacrifice (AF)","Deduction",1,1,0,"Sacrifice"), @("ASSAC","Salary Sacrifice (AS)","Deduction",1,1,0,"Sacrifice"),
        @("AASAC","Salary Sacrifice (AA)","Deduction",1,1,0,"Sacrifice"), @("BNASF","Nasfund Super","Benefit",1,1,0,""), @("TAX","Salary or Wages Tax","Tax",1,1,0,"")
    )
    foreach ($c in $seed) {
        $v = @{ Title = $c[0]; Description = $c[1]; CodeType = $c[2]; Taxable = [bool]$c[3]; Cash = [bool]$c[4]; InLeavePay = [bool]$c[5]; IsActive = $true }
        if ($c[6]) { $v.DeductionKind = $c[6] }
        Add-PnPListItem -List "CG_PayCodes" -Values $v | Out-Null
    }
    Ok "Pay codes: $($seed.Count) added"
}

# ---- 2. Overtime column on CG_PayGroups -------------------------------
Write-Host ""; Write-Host "2. Overtime setting on Pay Groups" -ForegroundColor Cyan
Ensure-Fields "CG_PayGroups" ([ordered]@{ Overtime = Pick "Overtime" @("Approved only","Not paid") "Approved only" })
# Payroll Officers: prepare the pay with the Pay Master (email addresses)
Ensure-Fields "CG_PayGroups" ([ordered]@{ PayrollOfficers = Note2 "PayrollOfficers" })
# Westpac QuickPay details for the bank file (Payroll -> Bank File)
Ensure-Fields "CG_PayGroups" ([ordered]@{
    BankUserName = Txt "BankUserName"; BankUserId = Txt "BankUserId"; BankDescription = Txt "BankDescription"
    DebitBranch = Txt "DebitBranch"; DebitAccount = Txt "DebitAccount"; DebitAccountName = Txt "DebitAccountName"; RemitterName = Txt "RemitterName"
})

# ---- 3. Payroll admins group ------------------------------------------
Write-Host ""; Write-Host "3. $AdminGroup" -ForegroundColor Cyan
$g = $null; try { $g = Get-PnPGroup -Identity $AdminGroup -ErrorAction Stop } catch { $g = $null }
if ($g) { Skip "SharePoint group $AdminGroup" }
else { $g = New-PnPGroup -Title $AdminGroup -Description "Can see and change every Pay Group's pay in CG Time"; Ok "SharePoint group $AdminGroup" }
Note "Include YOURSELF - once a Pay Group's lists are locked, only these people, its Pay Master and approvers can open them."
$admins = Read-Host "Email addresses to ADD to $AdminGroup, separated by ; (or just press Enter to skip)"
foreach ($e in ($admins -split "[;, ]+" | Where-Object { $_ -match "@" })) {
    # By sign-in name: -EmailAddress fails for some accounts with
    # "The type of data at position ... is different than the one expected".
    # The same error comes when the person has never been on this site, so
    # make SharePoint look them up first (New-PnPUser = "ensure user").
    try { $u = New-PnPUser -LoginName $e.Trim().ToLower(); Add-PnPGroupMember -Group $AdminGroup -LoginName $u.LoginName | Out-Null; Ok "  $e" }
    catch { Write-Host "  !!  Couldn't add $e - $($_.Exception.Message)" -ForegroundColor Red }
}
$g = Get-PnPGroup -Identity $AdminGroup

# ---- 4. Each Pay Group's pay lists, locked --------------------------
Write-Host ""; Write-Host "4. Pay lists for each Pay Group" -ForegroundColor Cyan
$empFields = [ordered]@{
    AnnualSalary = Num "AnnualSalary"; HourlyRate = Num "HourlyRate"
    EmploymentStatus = Pick "EmploymentStatus" @("Permanent","Casual","Part-Time") "Permanent"
    StartDate = Txt "StartDate"; DateOfBirth = Txt "DateOfBirth"
    Resident = YesNo "Resident" 1; DeclarationLodged = YesNo "DeclarationLodged" 1; Dependants = Num "Dependants"
    SuperMember = YesNo "SuperMember" 1; SuperFund = Txt "SuperFund"; SuperMemberNo = Txt "SuperMemberNo"
    SuperExtraPct = Num "SuperExtraPct"; SuperExtraFixed = Num "SuperExtraFixed"
    PayMethod = Pick "PayMethod" @("Bank","Cash") "Bank"
    RestDay = Pick "RestDay" @("Sunday","Saturday") "Sunday"
    Bank1 = Txt "Bank1"; Branch1 = Txt "Branch1"; Account1 = Txt "Account1"; AccountName1 = Txt "AccountName1"
    Bank2 = Txt "Bank2"; Branch2 = Txt "Branch2"; Account2 = Txt "Account2"; AccountName2 = Txt "AccountName2"; Amount2 = Num "Amount2"
    Bank3 = Txt "Bank3"; Branch3 = Txt "Branch3"; Account3 = Txt "Account3"; AccountName3 = Txt "AccountName3"; Amount3 = Num "Amount3"
    Notes = Note2 "Notes"
}
$itemFields = [ordered]@{
    Code = Txt "Code"; Amount = Num "Amount"; StartDate = Txt "StartDate"; EndDate = Txt "EndDate"
    IsActive = YesNo "IsActive" 1; Note = Txt "Note"
}
$loanFields = [ordered]@{
    Code = Txt "Code"; Principal = Num "Principal"; Repayment = Num "Repayment"
    DateTaken = Txt "DateTaken"; FirstDeductionDate = Txt "FirstDeductionDate"
    Status = Pick "Status" @("Active","Paid off","Written off","Recovered") "Active"; Note = Note2 "Note"
}

$entryFields = [ordered]@{
    PayPeriodKey = Txt "PayPeriodKey"
    EntryType = Pick "EntryType" @("Overtime","Allowance","Deduction","Leave") "Allowance"
    Code = Txt "Code"; Hours = Num "Hours"; Amount = Num "Amount"
    FromDate = Txt "FromDate"; ToDate = Txt "ToDate"; Days = Num "Days"
    Treatment = Pick "Treatment" @("Pay","TOIL") "Pay"
    Note = Txt "Note"; EnteredBy = Txt "EnteredBy"
}
$leaveFields = [ordered]@{
    LeaveType = Pick "LeaveType" @("REC","SLFP","LSL","TOIL") "REC"
    Opening = Num "Opening"; AsAt = Txt "AsAt"; Note = Txt "Note"
}

# The Pay Group's own SharePoint group, owned by the Payroll Admins (so
# CG Time can change its members when a Payroll Admin is signed in), with
# exactly the people listed on the Pay Group.
function Ensure-PayGroupGroup($code, $people) {
    $name = "CG Time $code Payroll"
    $pgGroup = $null; try { $pgGroup = Get-PnPGroup -Identity $name -ErrorAction Stop } catch { $pgGroup = $null }
    if ($pgGroup) { Skip "  SharePoint group $name" }
    else { $pgGroup = New-PnPGroup -Title $name -Description "Can open and change $code's pay in CG Time. Members are kept in step by CG Time (Setup -> Pay Groups)."; Ok "  SharePoint group $name" }
    Set-PnPGroup -Identity $name -Owner $AdminGroup | Out-Null
    $have = @(Get-PnPGroupMember -Group $name | Where-Object { $_.LoginName -match "\|membership\|" })
    foreach ($m in $have) {
        $e = ($m.LoginName -split "\|")[-1].ToLower()
        if ($people -notcontains $e) { Remove-PnPGroupMember -Group $name -LoginName $m.LoginName | Out-Null; Note "  removed $e" }
    }
    foreach ($e in $people) {
        if (@($have | Where-Object { $_.LoginName.ToLower().EndsWith("|$e") }).Count) { continue }
        try { $u = New-PnPUser -LoginName $e; Add-PnPGroupMember -Group $name -LoginName $u.LoginName | Out-Null; Note "  $e" }
        catch { Write-Host "  !!  Couldn't add $e to $name - $($_.Exception.Message)" -ForegroundColor Red }
    }
    return $name
}

function Lock-List($listName, $pgGroupName) {
    $list = Get-PnPList -Identity $listName -Includes HasUniqueRoleAssignments
    if (-not $list.HasUniqueRoleAssignments) {
        Set-PnPList -Identity $listName -BreakRoleInheritance -CopyRoleAssignments:$false | Out-Null
    }
    Set-PnPListPermission -Identity $listName -Group $AdminGroup -AddRole "Full Control" | Out-Null
    Set-PnPListPermission -Identity $listName -Group $pgGroupName -AddRole "Contribute" | Out-Null
    # Remove everyone else (including people given access one by one before).
    $keep = @($g.Id, (Get-PnPGroup -Identity $pgGroupName).Id)
    $ctx = Get-PnPContext
    $list = Get-PnPList -Identity $listName
    $ras = $list.RoleAssignments; $ctx.Load($ras); $ctx.ExecuteQuery()
    $others = @($ras | Where-Object { $keep -notcontains $_.PrincipalId } | ForEach-Object { $_.PrincipalId })
    foreach ($id in $others) { $list.RoleAssignments.GetByPrincipalId($id).DeleteObject() }
    if ($others.Count) { $ctx.ExecuteQuery() }
}

$groups = @(Get-PnPListItem -List "CG_PayGroups" -PageSize 500 | Where-Object { $_["IsActive"] -ne $false })
foreach ($pg in $groups) {
    $code = ("" + $pg["Title"]).Trim().ToUpper() -replace "[^A-Z0-9]", ""
    if (-not $code) { continue }
    Write-Host ""; Write-Host "  Pay Group $code" -ForegroundColor Cyan
    $people = @((("" + $pg["PayMaster"]) + ";" + ("" + $pg["PayrollOfficers"]) + ";" + ("" + $pg["Approvers"])) -split "[;, \r\n]+" |
        Where-Object { $_ -match "@" } | ForEach-Object { $_.Trim().ToLower() } | Select-Object -Unique)
    if (-not $people.Count) { Note "  No Pay Master, Payroll Officers or approvers set for $code yet - only $AdminGroup will have access." }
    $pgGroupName = Ensure-PayGroupGroup $code $people
    foreach ($part in @(@("Employees", $empFields, "pay details: rate, tax, super, payment"),
                        @("Items", $itemFields, "recurring allowances and deductions"),
                        @("Loans", $loanFields, "staff loans being repaid"),
                        @("Entries", $entryFields, "one-off pay entries: overtime approved, one-off allowances and deductions, leave taken"),
                        @("Leave", $leaveFields, "opening leave balances"))) {
        $name = "CG_Pay_${code}_$($part[0])"
        Ensure-List $name "CG Time payroll - $code $($part[2]) (Title = Employee number). Locked to $AdminGroup and $pgGroupName."
        Ensure-Fields $name $part[1]
        Lock-List $name $pgGroupName
        Ok "  $name locked to $AdminGroup + $pgGroupName"
    }
}

Write-Host ""
Write-Host "ALL DONE. Next: in CG Time -> Payroll -> Employee Pay, enter each Employee's pay details." -ForegroundColor Green
Write-Host "From now on CG Time keeps each Pay Group's access in step. Run this again only when you add a Pay Group." -ForegroundColor Green
