# ==========================================================
# SAP Lookup Tool
#
# Version 1.0.0
#
# Requires:
#  - SAP GUI open
#  - Logged into VISION
#  - SAP GUI Scripting enabled
#
# ==========================================================

$ErrorActionPreference = "Stop"

function New-SapTempScript {

    param([string]$Content)

    $file = Join-Path $env:TEMP ("SAP_" + [guid]::NewGuid().ToString() + ".vbs")

    Set-Content -Path $file -Value $Content -Encoding ASCII

    return $file
}
function Invoke-SapVbs {

    param([string]$Script)

    $file = New-SapTempScript $Script

    try {

        $output = cscript.exe //nologo $file

        return $output
    }
    finally {

        Remove-Item $file -Force -ErrorAction SilentlyContinue
    }
}
function Get-SU01User {

    param([string]$UserID)

$vbs = @"
Set SapGuiAuto = GetObject("SAPGUI")
Set application = SapGuiAuto.GetScriptingEngine
Set connection = application.Children(0)
Set session = connection.Children(0)

session.StartTransaction "SU01"

session.findById("wnd[0]/usr/ctxtSUID_ST_BNAME-BNAME").Text = "$UserID"
session.findById("wnd[0]").sendVKey 0
session.findById("wnd[0]/tbar[1]/btn[7]").press

fname = session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpADDR/ssubMAINAREA:SAPLSUID_MAINTENANCE:1900/txtSUID_ST_NODE_PERSON_NAME-NAME_FIRST").Text
lname = session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpADDR/ssubMAINAREA:SAPLSUID_MAINTENANCE:1900/txtSUID_ST_NODE_PERSON_NAME-NAME_LAST").Text
email = session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpADDR/ssubMAINAREA:SAPLSUID_MAINTENANCE:1900/txtSUID_ST_NODE_COMM_DATA-SMTP_ADDR").Text

WScript.Echo "USERID=$UserID"
WScript.Echo "FIRSTNAME=" & fname
WScript.Echo "LASTNAME=" & lname
WScript.Echo "EMAIL=" & email

session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpACTG").Select()

On Error Resume Next

Set grid = session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpACTG/ssubMAINAREA:SAPLSUID_MAINTENANCE:1106/cntlG_ROLES_CONTAINER/shellcont/shell")

If Err.Number = 0 Then

    rows = grid.RowCount

    For i = 0 To rows - 1

        roleName = ""
        roleText = ""
        roleFrom = ""
        roleTo   = ""

        roleName = grid.GetCellValue(i,"AGR_NAME")
        roleText = grid.GetCellValue(i,"AGR_TEXT")
        roleFrom = grid.GetCellValue(i,"UPDATE_FROM_DAT")
        roleTo   = grid.GetCellValue(i,"UPDATE_TO_DAT")

        If roleName <> "" Then
            WScript.Echo "ROLE=" & roleName & "|" & roleText & "|" & roleFrom & "|" & roleTo
        End If

    Next

End If

session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpLOGO").Select()

lockStatus = ""
userGroup = ""
accountNumber = ""

On Error Resume Next

lockStatus = session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpLOGO/ssubMAINAREA:SAPLSUID_MAINTENANCE:1101/txtPASSWORD_EXT_PWD_STATE").Text

userGroup = session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpLOGO/ssubMAINAREA:SAPLSUID_MAINTENANCE:1101/ctxtSUID_ST_NODE_LOGONDATA-CLASS").Text

accountNumber = session.findById("wnd[0]/usr/tabsTABSTRIP1/tabpLOGO/ssubMAINAREA:SAPLSUID_MAINTENANCE:1101/txtSUID_ST_NODE_LOGONDATA-ACCNT").Text

WScript.Echo "LOCKSTATUS=" & lockStatus
WScript.Echo "USERGROUP=" & userGroup
WScript.Echo "ACCOUNTNUMBER=" & accountNumber

"@

    $output = Invoke-SapVbs $vbs

    $roles = @()
    $user = @{}

    foreach ($line in $output) {

        if ($line -like "ROLE=*") {

            $data = $line.Substring(5).Split("|")

            $roles += [PSCustomObject]@{
                Role        = $data[0]
                Description = if ($data.Count -gt 1) { $data[1] } else { "" }
                ValidFrom   = if ($data.Count -gt 2) { $data[2] } else { "" }
                ValidTo     = if ($data.Count -gt 3) { $data[3] } else { "" }
            }
        }

        elseif ($line -match "^([^=]+)=(.*)$") {

            $user[$Matches[1]] = $Matches[2]
        }
    }

    [PSCustomObject]@{
        UserID        = $user.USERID
        FirstName     = $user.FIRSTNAME
        LastName      = $user.LASTNAME
        Email         = $user.EMAIL

        AccountNumber = $user.ACCOUNTNUMBER
        UserGroup     = $user.USERGROUP
        LockStatus    = $user.LOCKSTATUS

        Roles         = $roles
    }
}
function Get-PA20Employee {

    param([string]$PersonnelNumber)

$vbs = @"
Set SapGuiAuto = GetObject("SAPGUI")
Set application = SapGuiAuto.GetScriptingEngine
Set connection = application.Children(0)
Set session = connection.Children(0)

session.StartTransaction "PA20"

session.findById("wnd[0]/usr/ctxtRP50G-PERNR").Text = "$PersonnelNumber"
session.findById("wnd[0]").sendVKey 0

session.findById("wnd[0]/usr/tabsMENU_TABSTRIP/tabpTAB02").Select()

Set menu = session.findById("wnd[0]/usr/tabsMENU_TABSTRIP/tabpTAB02/ssubSUBSCR_MENU:SAPMP50A:0400/subSUBSCR_ITMENU:SAPMP50A:0310/tblSAPMP50ATC_MENU")

' ===========================
' IT0001 ORGANIZATIONAL ASSIGNMENT
' ===========================

menu.getAbsoluteRow(0).selected = True

session.findById("wnd[0]/tbar[1]/btn[20]").press

Set tbl = session.findById("wnd[0]/usr/tblMP000100TC3000")

tbl.getAbsoluteRow(0).selected = True

session.findById("wnd[0]/tbar[1]/btn[2]").press

werks = session.findById("wnd[0]/usr/ctxtP0001-WERKS").Text
plans = session.findById("wnd[0]/usr/ctxtP0001-PLANS").Text
gsber = session.findById("wnd[0]/usr/ctxtP0001-GSBER").Text

session.findById("wnd[0]/tbar[0]/btn[3]").press
session.findById("wnd[0]/tbar[0]/btn[3]").press

' ===========================
' IT0016 CONTRACT ELEMENTS
' ===========================

Set menu = session.findById("wnd[0]/usr/tabsMENU_TABSTRIP/tabpTAB02/ssubSUBSCR_MENU:SAPMP50A:0400/subSUBSCR_ITMENU:SAPMP50A:0310/tblSAPMP50ATC_MENU")

menu.getAbsoluteRow(1).selected = True

session.findById("wnd[0]/tbar[1]/btn[20]").press

Set tbl = session.findById("wnd[0]/usr/tblMP001600TC3000")

tbl.getAbsoluteRow(0).selected = True

session.findById("wnd[0]/tbar[1]/btn[2]").press

ctedt = session.findById("wnd[0]/usr/ctxtP0016-CTEDT").Text

' ===========================
' IT0964 INDEX NUMBER
' ===========================

session.findById("wnd[0]/tbar[0]/btn[3]").press
session.findById("wnd[0]/tbar[0]/btn[3]").press

session.findById("wnd[0]/usr/tabsMENU_TABSTRIP/tabpTAB01").Select()

Set idxMenu = session.findById("wnd[0]/usr/tabsMENU_TABSTRIP/tabpTAB01/ssubSUBSCR_MENU:SAPMP50A:0400/subSUBSCR_ITMENU:SAPMP50A:0310/tblSAPMP50ATC_MENU")

idxMenu.getAbsoluteRow(5).selected = True

session.findById("wnd[0]/tbar[1]/btn[20]").press

indexnum = session.findById("wnd[0]/usr/tblMP096400TC3000/txtP0964-IDNUM[3,0]").Text
session.findById("wnd[0]/tbar[0]/btn[3]").press

' ===========================
' IT0105 COMMUNICATION
' ===========================

session.findById("wnd[0]/usr/tabsMENU_TABSTRIP/tabpTAB01").Select()

Set commMenu = session.findById("wnd[0]/usr/tabsMENU_TABSTRIP/tabpTAB01/ssubSUBSCR_MENU:SAPMP50A:0400/subSUBSCR_ITMENU:SAPMP50A:0310/tblSAPMP50ATC_MENU")

commMenu.getAbsoluteRow(4).selected = True

session.findById("wnd[0]/tbar[1]/btn[20]").press

Set tbl = session.findById("wnd[0]/usr/tblMP010500TC3000")

tbl.getAbsoluteRow(0).selected = True

session.findById("wnd[0]/tbar[1]/btn[2]").press

sapuserid = session.findById("wnd[0]/usr/txtP0105-USRID").Text

session.findById("wnd[0]/tbar[0]/btn[3]").press

Set tbl = session.findById("wnd[0]/usr/tblMP010500TC3000")

tbl.getAbsoluteRow(1).selected = True

session.findById("wnd[0]/tbar[1]/btn[2]").press

emailaddr = session.findById("wnd[0]/usr/txtP0105-USRID_LONG").Text

' OUTPUT

WScript.Echo "PERNR=$PersonnelNumber"
WScript.Echo "WERKS=" & werks
WScript.Echo "PLANS=" & plans
WScript.Echo "GSBER=" & gsber
WScript.Echo "CTEDT=" & ctedt
WScript.Echo "SAPUSER=" & sapuserid
WScript.Echo "EMAIL=" & emailaddr
WScript.Echo "COMM_SCREEN=" & session.findById("wnd[0]").Text
WScript.Echo "SAPUSER=" & sapuserid
WScript.Echo "EMAIL=" & emailaddr
WScript.Echo "INDEXNUM=" & indexnum
"@

    $output = Invoke-SapVbs $vbs
    $output | ForEach-Object {
    Write-Host $_
}

    $emp = @{}

    foreach ($line in $output) {

        if ($line -match "^([^=]+)=(.*)$") {

            $emp[$Matches[1]] = $Matches[2]
        }
    }

    [PSCustomObject]@{
        PersonnelNumber = $emp.PERNR
        IndexNumber     = $emp.INDEXNUM
        PersonnelArea   = $emp.WERKS
        Position        = $emp.PLANS
        BusinessArea    = $emp.GSBER
        ContractEndDate = $emp.CTEDT
        SAPUserID       = $emp.SAPUSER
        Email           = $emp.EMAIL
    }
}
function Export-SU01 {

    param($Result)

    $file = Join-Path $env:USERPROFILE `
        ("Desktop\SU01_" + (Get-Date -Format "yyyyMMdd_HHmmss") + ".csv")

    $Result.Roles |
        Export-Csv $file -NoTypeInformation -Encoding UTF8

    Write-Host ""
    Write-Host "Exported to:"
    Write-Host $file
}
function Get-PO13DPosition {

    param([string]$PositionNumber)

$vbs = @"
Set SapGuiAuto = GetObject("SAPGUI")
Set application = SapGuiAuto.GetScriptingEngine
Set connection = application.Children(0)
Set session = connection.Children(0)

On Error Resume Next

session.StartTransaction "PO13D"

session.findById("wnd[0]/usr/ctxtPM0D1-SEARK").Text = "$PositionNumber"
session.findById("wnd[0]").sendVKey 0

session.findById("wnd[0]/usr/tabsTABSTRIP/tabpTAB01/ssubSUB1:SAPMH5A0:5005/radPM0D1-TIMR1").Select()

session.findById("wnd[0]/usr/tabsTABSTRIP/tabpTAB01/ssubSUB1:SAPMH5A0:5005/tblSAPMH5A0INFO_CONTROL").getAbsoluteRow(1).selected = True

session.findById("wnd[0]/tbar[1]/btn[7]").press

session.findById("wnd[0]/usr/tblMP100100TC3000/txtP1001-SOBID[6,2]").setFocus
session.findById("wnd[0]/usr/tblMP100100TC3000/txtP1001-SOBID[6,2]").caretPosition = 5

session.findById("wnd[0]").sendVKey 2

' Record 1 = Reports To
reportsToId = session.findById("wnd[0]/usr/ctxtP1001-SOBID").Text
reportsToName = session.findById("wnd[0]/usr/txtQ1001-P1001STEXT").Text

session.findById("wnd[0]/tbar[1]/btn[19]").press

' Record 2 = Belongs To
orgUnitId = session.findById("wnd[0]/usr/ctxtP1001-SOBID").Text
orgUnitName = session.findById("wnd[0]/usr/txtQ1001-P1001STEXT").Text

session.findById("wnd[0]/tbar[1]/btn[19]").press

' Record 3 = Holder
holderPernr = session.findById("wnd[0]/usr/ctxtP1001-SOBID").Text
holderName = session.findById("wnd[0]/usr/txtQ1001-P1001STEXT").Text

WScript.Echo "POSITION=" & "$PositionNumber"

WScript.Echo "REPORTS_TO_ID=" & reportsToId
WScript.Echo "REPORTS_TO_NAME=" & reportsToName

WScript.Echo "ORGUNIT_ID=" & orgUnitId
WScript.Echo "ORGUNIT_NAME=" & orgUnitName

WScript.Echo "HOLDER_PERNR=" & holderPernr
WScript.Echo "HOLDER_NAME=" & holderName

' Role-ok Record4+
lastRole = ""

    For i = 4 To 50

        session.findById("wnd[0]/tbar[1]/btn[19]").press

        roleId = session.findById("wnd[0]/usr/ctxtP1001-SOBID").Text
        roleName = session.findById("wnd[0]/usr/txtQ1001-P1001STEXT").Text

        currentRole = roleId & "|" & roleName

        If currentRole = lastRole Then
            Exit For
        End If

        lastRole = currentRole

        If roleId <> "" Then
            WScript.Echo "ROLE=" & currentRole
        End If

    Next

"@

    $output = Invoke-SapVbs $vbs

    $result = [ordered]@{
        PositionNumber = $PositionNumber
        ReportsToId    = ""
        ReportsToName  = ""
        OrgUnitId      = ""
        OrgUnitName    = ""
        HolderPernr    = ""
        HolderName     = ""
        Relationships  = @()
    }

    foreach ($line in $output) {

        if ($line -match "^REPORTS_TO_ID=(.*)$") {
            $result.ReportsToId = $Matches[1]
        }

        elseif ($line -match "^REPORTS_TO_NAME=(.*)$") {
            $result.ReportsToName = $Matches[1]
        }

        elseif ($line -match "^ORGUNIT_ID=(.*)$") {
            $result.OrgUnitId = $Matches[1]
        }

        elseif ($line -match "^ORGUNIT_NAME=(.*)$") {
            $result.OrgUnitName = $Matches[1]
        }

        elseif ($line -match "^HOLDER_PERNR=(.*)$") {
            $result.HolderPernr = $Matches[1]
        }

        elseif ($line -match "^HOLDER_NAME=(.*)$") {
            $result.HolderName = $Matches[1]
        }

        elseif ($line -match "^ROLE=(.*)$") {
            $result.Relationships += $Matches[1]
        }
    }

    [PSCustomObject]$result
}
do {

    Clear-Host

    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "         SAP Account Lookup Tool"
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Requires:
                - SAP GUI open
                - Logged into VISION
                - SAP GUI Scripting enabled"
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "Enter SAP User ID, Personnel Number or Position Number"
    Write-Host ""
    Write-Host "Press Q to Quit"
    Write-Host ""

    $search = (Read-Host "Search").Trim()

    if ($search -match '^[Qq]$') {
        break
    }

    #
    # Position Number (always 8 digits and starts with 0)
    #
    if ($search -match '^0\d{7}$') {

        $result = Get-PO13DPosition $search

        Clear-Host

        Write-Host ""
        Write-Host "POSITION DETAILS" -ForegroundColor Green
        Write-Host "----------------"
        Write-Host ""

        Write-Host "Position Number :" $result.PositionNumber
        Write-Host ""

        Write-Host "Holder"
        Write-Host "------"
        Write-Host "Personnel Number :" $result.HolderPernr
        Write-Host "Name             :" $result.HolderName
        Write-Host ""

        Write-Host "Reports To"
        Write-Host "----------"
        Write-Host "Position ID      :" $result.ReportsToId
        Write-Host "Position Name    :" $result.ReportsToName
        Write-Host ""

        Write-Host "Organization"
        Write-Host "------------"
        Write-Host "Org Unit ID      :" $result.OrgUnitId
        Write-Host "Org Unit Name    :" $result.OrgUnitName
        Write-Host ""

        $relationships = $result.Relationships | Where-Object {
    $_ -match '^\d'
}

$roles = $result.Relationships | Where-Object {
    $_ -match '^Z'
}

        Write-Host "Direct Reports"
        Write-Host "-------------"

        $relationships | ForEach-Object {
            Write-Host $_
        }

        Write-Host ""
        Write-Host "Roles"
        Write-Host "-----"

        $roles | ForEach-Object {
            Write-Host $_
        }

        Pause
        continue
    }

    #
    # Personnel Number
    #
    if ($search -match '^\d+$') {

        $result = Get-PA20Employee $search

        Clear-Host

        Write-Host ""
        Write-Host "PA20 DETAILS" -ForegroundColor Green
        Write-Host "------------"
        Write-Host ""

        Write-Host "Communication Details"
        Write-Host "---------------------"

        Write-Host "SY-UNAME         :" $result.SAPUserID
        Write-Host "E-Mail           :" $result.Email

        Write-Host ""
        Write-Host "Personal Details"
        Write-Host "----------------"

        Write-Host "Personnel Number :" $result.PersonnelNumber
        Write-Host "Index Number     :" $result.IndexNumber
        Write-Host "Contract End     :" $result.ContractEndDate

        Write-Host ""
        Write-Host "Organizational Details"
        Write-Host "----------------------"

        Write-Host "Position         :" $result.Position
        Write-Host "Business Area    :" $result.BusinessArea
        Write-Host "Personnel Area   :" $result.PersonnelArea

        $clip = @"
Personnel Number : $($result.PersonnelNumber)
Personnel Area   : $($result.PersonnelArea)
Position         : $($result.Position)
Business Area    : $($result.BusinessArea)
Contract End     : $($result.ContractEndDate)
"@

        Set-Clipboard $clip

        Write-Host ""
        Write-Host "Copied to clipboard." -ForegroundColor Green

        Pause
        continue
    }

    #
    # SAP User ID
    #

    $result = Get-SU01User $search

    Clear-Host

    Write-Host ""
    Write-Host "USER DETAILS" -ForegroundColor Green
    Write-Host "------------"
    Write-Host ""

    Write-Host "ADDRESS"
    Write-Host "-------"

    $fullName = ($result.FirstName + " " + $result.LastName).Trim()

    Write-Host "First Name     :" $result.FirstName
    Write-Host "Last Name      :" $result.LastName
    Write-Host "Full Name      :" $fullName
    Write-Host "Email Address  :" $result.Email
    Write-Host "User ID        :" $result.UserID

    Write-Host ""
    Write-Host "LOGON DATA"
    Write-Host "----------"

    Write-Host "Account Number :" $result.AccountNumber
    Write-Host "User Group     :" $result.UserGroup
    Write-Host "Lock Status    :" $result.LockStatus

    if ($result.UserType) {
        Write-Host "User Type      :" $result.UserType
    }

    if ($result.ValidFrom) {
        Write-Host "Valid From     :" $result.ValidFrom
    }

    if ($result.ValidTo) {
        Write-Host "Valid To       :" $result.ValidTo
    }

    Write-Host ""
    Write-Host "ROLES"
    Write-Host "-----"

    $result.Roles |
        Sort-Object Role |
        Format-Table Role, Description, ValidFrom, ValidTo -AutoSize

    $clip = @"
User ID    : $($result.UserID)
First Name : $($result.FirstName)
Last Name  : $($result.LastName)
Email      : $($result.Email)
"@

    Set-Clipboard $clip

    Write-Host ""
    Write-Host "Copied to clipboard." -ForegroundColor Green

    $showRoles = Read-Host "Open roles in GridView? (Y/N)"

    if ($showRoles -match '^[Yy]$') {

        $result.Roles |
            Sort-Object Role |
            Out-GridView -Title "SAP Roles"
    }

    Pause

}
while ($true)

