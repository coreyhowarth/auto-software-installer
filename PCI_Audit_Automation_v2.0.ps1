# PCI Audit Automation
#
# Author: Corey Howarth + Copilot
#
# PURPOSE:
# - Opens PCI workbook
# - Creates current week sheet if missing
# - Lets user verify device information
# - Allows editing device information
# - Fills audit responses
# - Saves workbook
# - Creates Outlook email
# - Attaches workbook

# LOAD REQUIRED .NET COMPONENTS
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic

# ==========================================================
# SETTINGS - change these if locations or emails change
# ==========================================================

# NOTE: Points at the test copy. Change when testing is done (and for 2027).
$WorkbookPath      = "S:\Technology\Data Privacy and Security\PCI Compliance - Weekly\2026\PCI Audit Log 2026 - Copy.xlsx"
$EmailTo           = "ClerkandRecorderAccounting@denvergov.org"
$TemplateSheetName = "Template"   # Hidden sheet copied for each new week

# Business information (editable with the EDIT META INFORMATION button)
$script:Reviewer      = "Corey Howarth"
$script:BusinessName  = "C&R OD RPC Recording Public Trustee & City Clerk"
$script:DeviceAddress = "200 W 14th Ave Ste 100, Denver, CO 80204"
$script:Devices = @(
    "MAC:C8:40:52:56:25:B5 \ 2290187695",
    "MAC:C8:40:52:56:26:7A \ 290187709",
    "MAC:C8:40:52:56:25:85 \ 2290187705",
    "",
    "",
    ""
)

# Default issue values (used when no issue exists)
$script:AffectedDevice   = "None"
$script:IssueDescription = "No issues found."

# ==========================================================
# DATE / TIME / WEEK
# ==========================================================

$Today              = Get-Date
$script:DateString  = $Today.ToString("MM/dd/yyyy")
$script:TimeString  = $Today.ToString("h:mm tt")

# Monday-Friday of current week, e.g. "Nov 30 - Dec 4"
$DaysToMonday = ([int]$Today.DayOfWeek + 6) % 7
$WeekStart    = $Today.AddDays(-$DaysToMonday)
$WeekEnd      = $WeekStart.AddDays(4)
$script:WeekSheetName = "$($WeekStart.ToString('MMM d')) - $($WeekEnd.ToString('MMM d'))"
$script:WeekSheet     = $null

# ==========================================================
# EXCEL HANDLING
# ==========================================================
# Excel is only opened while the script is writing, then fully closed.
# That way you can open/close the workbook yourself at any time
# without breaking the script.

$script:Excel    = $null
$script:Workbook = $null

if (-not (Test-Path $WorkbookPath)) {
    [void][System.Windows.Forms.MessageBox]::Show(
        "Workbook not found:`r`n$WorkbookPath`r`n`r`nIs the S: drive mapped?",
        "Workbook Missing")
    exit 1
}

# ==========================================================
# FUNCTIONS
# ==========================================================

# Start a hidden Excel and open the workbook for writing.
function Open-AuditWorkbook
{
    Write-Host "[Excel] Opening workbook..."
    try {
        $script:Excel = New-Object -ComObject Excel.Application -ErrorAction Stop
    }
    catch {
        throw "Could not start Excel: $($_.Exception.Message)`r`n`r`nRun PowerShell NOT as administrator and close any stuck Excel."
    }
    $script:Excel.Visible = $false
    $script:Excel.DisplayAlerts = $false

    $script:Workbook = $script:Excel.Workbooks.Open($WorkbookPath)

    if ($script:Workbook.ReadOnly) {
        Close-AuditWorkbook
        throw "The workbook is open in Excel (by you or someone else), so it can't be saved.`r`n`r`nClose it in Excel and try again."
    }

    $Names = @(foreach ($ws in $script:Workbook.Worksheets) { $ws.Name })
    if ($Names -notcontains $TemplateSheetName) {
        Close-AuditWorkbook
        throw "Template sheet [$TemplateSheetName] not found in the workbook."
    }
}

# Close the workbook and fully shut down the hidden Excel.
function Close-AuditWorkbook
{
    try { if ($script:Workbook) { $script:Workbook.Close($false) } } catch {}
    try { if ($script:Excel)    { $script:Excel.Quit() } } catch {}
    try { if ($script:WeekSheet) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:WeekSheet) } } catch {}
    try { if ($script:Workbook) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:Workbook) } } catch {}
    try { if ($script:Excel)    { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:Excel) } } catch {}
    $script:WeekSheet = $null
    $script:Workbook  = $null
    $script:Excel     = $null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    Write-Host "[Excel] Workbook closed."
}

# Write business/device info next to its label (column A label -> column B value).
function Write-MetaInfo($Sheet)
{
    $Map = [ordered]@{
        "Department/Business Name" = $script:BusinessName
        "Device Location Address"  = $script:DeviceAddress
    }
    for ($i = 1; $i -le 6; $i++) {
        $Map["Serial Number - Device $($i):"] = $script:Devices[$i - 1]
    }

    foreach ($Key in $Map.Keys) {
        $Found = $false
        for ($r = 1; $r -le 20; $r++) {
            if ($Sheet.Range("A$r").Text -like "*$Key*") {
                $Sheet.Range("B$r").Value2 = [string]$Map[$Key]
                $Found = $true
                break
            }
        }
        if (-not $Found) { Write-Host "WARNING: Label '$Key' not found on [$($Sheet.Name)]" }
    }
}

# Find the week sheet, or create it from the template if missing.
function Get-WeekSheet([string]$Name)
{
    foreach ($s in $script:Workbook.Worksheets) {
        if ($s.Name -eq $Name) {
            $s.Visible = -1   # Unhide if an earlier run left it hidden
            Write-MetaInfo $s  # Refresh business/device info
            return $s
        }
    }

    $Template  = $script:Workbook.Worksheets.Item($TemplateSheetName)
    $LastSheet = $script:Workbook.Worksheets.Item($script:Workbook.Worksheets.Count)
    $Template.Copy([System.Type]::Missing, $LastSheet)

    $s = $script:Workbook.Worksheets.Item($script:Workbook.Worksheets.Count)
    $s.Name    = $Name
    $s.Visible = -1   # xlSheetVisible (template is hidden, so copy is too)

    Write-MetaInfo $s
    return $s
}

# Find the header row ("Name of Device Reviewer" in column A).
function Get-HeaderRow($Sheet)
{
    $LastRow = $Sheet.UsedRange.Row + $Sheet.UsedRange.Rows.Count - 1
    for ($r = 1; $r -le $LastRow; $r++) {
        if ($Sheet.Range("A$r").Text -like "*Device Reviewer*") { return $r }
    }
    return $null
}

# Next empty log row below the header (column A blank).
function Get-NextEmptyRow($Sheet, $HeaderRow)
{
    $r = $HeaderRow + 1
    while (-not [string]::IsNullOrWhiteSpace($Sheet.Range("A$r").Text)) { $r++ }
    return $r
}

# Append one log row per configured device. Blank devices are skipped.
# Issue device gets the user's answers; all others get normal values.
function Write-AllDevices($IssueData)
{
    $Sheet = $script:WeekSheet
    $HeaderRow = Get-HeaderRow $Sheet
    if ($null -eq $HeaderRow) {
        throw "Could not find the 'Name of Device Reviewer' header on [$($Sheet.Name)]."
    }
    # OVERWRITE MODE: clear any old log rows (values only, formatting kept),
    # then write starting at the first row under the header.
    $FirstRow = $HeaderRow + 1
    $LastUsed = (Get-NextEmptyRow $Sheet $HeaderRow) - 1
    if ($LastUsed -ge $FirstRow) {
        [void]$Sheet.Range("A$($FirstRow):J$($LastUsed)").ClearContents()
        Write-Host "Cleared old rows $FirstRow-$LastUsed on [$($Sheet.Name)]"
    }
    $Row = $FirstRow

    for ($d = 1; $d -le 6; $d++)
    {
        if ([string]::IsNullOrWhiteSpace($script:Devices[$d - 1])) { continue }

        if ($IssueData -and "$d" -eq "$($IssueData.Device)") {
            $Answers = $IssueData.ModelMatch, $IssueData.SerialMatch, $IssueData.Stickers,
                       $IssueData.ForeignObject, $IssueData.PryMarks, $IssueData.AnythingUnusual
        }
        else {
            $Answers = "Y", "Y", "Y", "N", "N", "N"
        }

        # Use "A12"-style addresses (avoids PowerShell 7 Int32/String COM cast errors)
        $Sheet.Range("A$Row").Value2 = [string]$script:Reviewer
        $Sheet.Range("B$Row").Value2 = [string]$script:DateString
        $Sheet.Range("C$Row").Value2 = [string]$script:TimeString
        $Sheet.Range("C$Row").NumberFormat = "h:mm AM/PM"   # Prevents ###### in narrow column
        $Sheet.Range("D$Row").Value2 = [string]$d
        $AnswerCols = "E", "F", "G", "H", "I", "J"
        for ($i = 0; $i -lt 6; $i++) {
            $Sheet.Range("$($AnswerCols[$i])$Row").Value2 = [string]$Answers[$i]
        }
        Write-Host "Wrote device $d to row $Row on [$($Sheet.Name)]"
        $Row++
    }
}

# Read date/time/week from the form and get the week sheet.
function Start-Audit
{
    Open-AuditWorkbook
    $script:DateString    = $DateTextBox.Text.Trim()
    $script:TimeString    = $TimeTextBox.Text.Trim()
    $script:WeekSheetName = $WeekTextBox.Text.Trim()
    $script:WeekSheet     = Get-WeekSheet $script:WeekSheetName
}

# Save the workbook, close Excel, and enable the email button.
function Finish-Audit
{
    try {
        $script:WeekSheet.Activate()   # This tab shows first when the workbook is opened
        $script:Workbook.Save()
    }
    catch {
        Close-AuditWorkbook
        [void][System.Windows.Forms.MessageBox]::Show($Form,
            "The workbook could not be saved.`r`n$($_.Exception.Message)", "Save Failed")
        return
    }
    Close-AuditWorkbook
    $CreateEmailButton.Enabled = $true
    [void][System.Windows.Forms.MessageBox]::Show($Form,
        "Audit saved to [$script:WeekSheetName].`r`nClick CREATE EMAIL to send it.", "Audit Saved")
}

# Issue details dialog. Returns $null if closed without saving.
function Show-IssueForm
{
    $IssueForm = New-Object System.Windows.Forms.Form
    $IssueForm.Text = "Issue Details"
    $IssueForm.Size = New-Object System.Drawing.Size(500, 470)
    $IssueForm.StartPosition = "CenterParent"
    $IssueForm.Tag = $null

    $DeviceLabel = New-Object System.Windows.Forms.Label
    $DeviceLabel.Text = "Affected Device:"
    $DeviceLabel.Location = "20,20"
    $DeviceLabel.AutoSize = $true
    $IssueForm.Controls.Add($DeviceLabel)

    $DeviceCombo = New-Object System.Windows.Forms.ComboBox
    $DeviceCombo.Location = "180,20"
    $DeviceCombo.DropDownStyle = "DropDownList"
    for ($i = 1; $i -le 6; $i++) {
        if (-not [string]::IsNullOrWhiteSpace($script:Devices[$i - 1])) {
            [void]$DeviceCombo.Items.Add("$i")
        }
    }
    if ($DeviceCombo.Items.Count -gt 0) { $DeviceCombo.SelectedIndex = 0 }
    $IssueForm.Controls.Add($DeviceCombo)

    # Label text, default answer
    $Questions = @(
        @("Model Match?",      "Y"),
        @("Serial Match?",     "Y"),
        @("Stickers Intact?",  "Y"),
        @("Foreign Object?",   "N"),
        @("Pry Marks?",        "N"),
        @("Anything Unusual?", "N")
    )

    $Combos = New-Object System.Collections.ArrayList
    $Top = 60
    foreach ($q in $Questions)
    {
        $Label = New-Object System.Windows.Forms.Label
        $Label.Text = $q[0]
        $Label.Location = New-Object System.Drawing.Point(20, $Top)
        $Label.AutoSize = $true
        $IssueForm.Controls.Add($Label)

        $Combo = New-Object System.Windows.Forms.ComboBox
        $Combo.Location = New-Object System.Drawing.Point(180, $Top)
        $Combo.Width = 60
        $Combo.DropDownStyle = "DropDownList"
        $Combo.Items.AddRange(@("Y", "N"))
        $Combo.SelectedItem = $q[1]
        $IssueForm.Controls.Add($Combo)
        [void]$Combos.Add($Combo)

        $Top += 35
    }

    $DescriptionLabel = New-Object System.Windows.Forms.Label
    $DescriptionLabel.Text = "Issue Description:"
    $DescriptionLabel.Location = "20,280"
    $DescriptionLabel.AutoSize = $true
    $IssueForm.Controls.Add($DescriptionLabel)

    $DescriptionTextBox = New-Object System.Windows.Forms.TextBox
    $DescriptionTextBox.Location = "20,305"
    $DescriptionTextBox.Size = New-Object System.Drawing.Size(430, 60)
    $DescriptionTextBox.Multiline = $true
    $IssueForm.Controls.Add($DescriptionTextBox)

    $SaveButton = New-Object System.Windows.Forms.Button
    $SaveButton.Text = "Save"
    $SaveButton.Location = "180,380"
    $SaveButton.Add_Click({
        if ([string]::IsNullOrWhiteSpace($DescriptionTextBox.Text)) {
            [void][System.Windows.Forms.MessageBox]::Show($IssueForm,
                "Please enter an issue description.", "Missing Description")
            return
        }
        $IssueForm.Tag = @{
            Device          = $DeviceCombo.Text
            ModelMatch      = $Combos[0].Text
            SerialMatch     = $Combos[1].Text
            Stickers        = $Combos[2].Text
            ForeignObject   = $Combos[3].Text
            PryMarks        = $Combos[4].Text
            AnythingUnusual = $Combos[5].Text
            Description     = $DescriptionTextBox.Text.Trim()
        }
        $IssueForm.Close()
    })
    $IssueForm.Controls.Add($SaveButton)

    [void]$IssueForm.ShowDialog($Form)
    return $IssueForm.Tag
}

# Build the Outlook email with the workbook attached.
function New-AuditEmail
{
    Write-Host "[Email] Button clicked - starting Outlook..."
    $Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

    # Start Outlook (classic Outlook only - "New Outlook" has no COM support)
    try {
        $Outlook = New-Object -ComObject Outlook.Application -ErrorAction Stop
    }
    catch {
        [void][System.Windows.Forms.MessageBox]::Show($Form,
            "Could not start Outlook.`r`n$($_.Exception.Message)`r`n`r`n" +
            "- Make sure you're using CLASSIC Outlook (turn off the 'New Outlook' toggle).`r`n" +
            "- Run PowerShell NOT as administrator.`r`n" +
            "- Make sure Outlook isn't stuck on a sign-in or profile prompt.",
            "Outlook Failed to Start")
        $Form.Cursor = [System.Windows.Forms.Cursors]::Default
        return
    }

    try {
        Write-Host "[Email] Outlook started. Creating message..."
        $Mail = $Outlook.CreateItem(0)

        # Loading the inspector inserts the default signature without showing the window yet
        Write-Host "[Email] Loading signature..."
        $Inspector = $Mail.GetInspector
        $Signature = $Mail.HTMLBody

        $Mail.To      = $EmailTo
        $Mail.Subject = "PCI Device Inspection Completed - $script:DateString"

        $Mail.HTMLBody = @"
<html>
<body>
<p>PCI Device Inspection Completed</p>
<p>PCI Audit Log Workbook for $(Get-Date -Format 'yyyy') has been updated.</p>
<p><b>Reviewer:</b> $script:Reviewer</p>
<p><b>Date:</b> $script:DateString</p>
<p><b>Time:</b> $script:TimeString</p>
<p><b>Worksheet:</b> $script:WeekSheetName</p>
<p><b>Affected Device:</b> $script:AffectedDevice</p>
<p><b>Issue Description:</b> $script:IssueDescription</p>
<p>Thank You,</p>
$Signature
</body>
</html>
"@

        Write-Host "[Email] Attaching workbook..."
        [void]$Mail.Attachments.Add($WorkbookPath)
        Write-Host "[Email] Displaying..."

        # Show it and bring it in front of the audit window
        $Mail.Display($false)
        $Inspector.Activate()
        $Form.TopMost = $false
        $Form.SendToBack()

        Write-Host "[Email] Email displayed."
    }
    catch {
        Write-Host "[Email] FAILED: $($_.Exception.Message)"
        [void][System.Windows.Forms.MessageBox]::Show($Form,
            "Unable to create the email.`r`n$($_.Exception.Message)", "Email Failed")
    }
    finally {
        $Form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}

# Refresh the info labels after edits.
function Update-InfoLabels
{
    $ReviewerLabel.Text = "Reviewer: $script:Reviewer"
    $BusinessLabel.Text = "Business Name: $script:BusinessName"
    $AddressLabel.Text  = "Address: $script:DeviceAddress"
    for ($i = 0; $i -lt 6; $i++) {
        $script:DeviceLabels[$i].Text = "Device $($i + 1): $($script:Devices[$i])"
    }
}

# InputBox that keeps the old value if the user cancels / leaves blank.
function Read-Value($Prompt, $Current)
{
    $v = [Microsoft.VisualBasic.Interaction]::InputBox($Prompt, "Edit Information", $Current)
    if ($v -eq '') { return $Current }
    return $v
}

# ==========================================================
# MAIN WINDOW
# ==========================================================

$Form = New-Object System.Windows.Forms.Form
$Form.Text = "PCI Device Audit"
$Form.ClientSize = New-Object System.Drawing.Size(1000, 550)
$Form.AutoScroll = $true
$Form.StartPosition = "CenterScreen"

function Add-Label($Text, $X, $Y, $Width = 0)
{
    $l = New-Object System.Windows.Forms.Label
    $l.UseMnemonic = $false   # show "&" instead of treating it as a shortcut key
    $l.Text = $Text
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    if ($Width -gt 0) { $l.AutoSize = $false; $l.Width = $Width } else { $l.AutoSize = $true }
    $Form.Controls.Add($l)
    return $l
}

function Add-TextBox($Text, $X, $Y, $Width)
{
    $t = New-Object System.Windows.Forms.TextBox
    $t.Text = $Text
    $t.Location = New-Object System.Drawing.Point($X, $Y)
    $t.Width = $Width
    $Form.Controls.Add($t)
    return $t
}

function Add-Button($Text, $X, $Y, $Width)
{
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Width = $Width
    $b.Height = 40
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $Form.Controls.Add($b)
    return $b
}

# Date / time / week (editable for back-dated audits)
[void](Add-Label "Audit Date:" 20 20)
$DateTextBox = Add-TextBox $script:DateString 150 18 120
[void](Add-Label "Audit Time:" 20 50)
$TimeTextBox = Add-TextBox $script:TimeString 150 48 120
[void](Add-Label "Week Sheet:" 20 80)
$WeekTextBox = Add-TextBox $script:WeekSheetName 150 78 175

# Business info
$ReviewerLabel = Add-Label "" 20 120 800
$BusinessLabel = Add-Label "" 20 150 800
$AddressLabel  = Add-Label "" 20 180 800
$script:DeviceLabels = @()
for ($i = 0; $i -lt 6; $i++) {
    $script:DeviceLabels += Add-Label "" 20 (210 + 30 * $i) 550
}
Update-InfoLabels

# Buttons
$NormalButton       = Add-Button "ALL DEVICES NORMAL"    20  400 300
$IssueButton        = Add-Button "ISSUES FOUND"          20  445 300
$CreateEmailButton  = Add-Button "CREATE EMAIL"          20  490 300
$ExitButton         = Add-Button "EXIT"                  600 400 250
$OpenWorkbookButton = Add-Button "OPEN WORKBOOK"         600 445 250
$EditButton         = Add-Button "EDIT META INFORMATION" 600 490 250
$CreateEmailButton.Enabled = $false

# ==========================================================
# BUTTON LOGIC
# ==========================================================

$CreateEmailButton.Add_Click({
    try { New-AuditEmail }
    catch {
        Write-Host "[Email] Handler error: $($_.Exception.Message)"
        [void][System.Windows.Forms.MessageBox]::Show($Form, $_.Exception.Message, "Email Failed")
    }
})

$EditButton.Add_Click({
    $script:Reviewer      = Read-Value "Reviewer Name" $script:Reviewer
    $script:BusinessName  = Read-Value "Business Name" $script:BusinessName
    $script:DeviceAddress = Read-Value "Address"       $script:DeviceAddress
    for ($i = 0; $i -lt 6; $i++) {
        $script:Devices[$i] = Read-Value "Device $($i + 1)" $script:Devices[$i]
    }
    Update-InfoLabels
})

$OpenWorkbookButton.Add_Click({
    try {
        # Opens the saved file in your normal Excel. Close it before running another audit.
        Invoke-Item -LiteralPath $WorkbookPath -ErrorAction Stop
    }
    catch {
        [void][System.Windows.Forms.MessageBox]::Show($Form,
            "Unable to open workbook.`r`n$($_.Exception.Message)", "Open Workbook Failed")
    }
})

$ExitButton.Add_Click({
    $Result = [System.Windows.Forms.MessageBox]::Show(
        "Exit PCI Audit Automation?", "Confirm Exit",
        [System.Windows.Forms.MessageBoxButtons]::YesNo)
    if ($Result -eq [System.Windows.Forms.DialogResult]::Yes) { $Form.Close() }
})

$NormalButton.Add_Click({
    $CreateEmailButton.Enabled = $false
    $script:AffectedDevice   = "None"
    $script:IssueDescription = "No issues found."

    try {
        Start-Audit
        Write-AllDevices $null
    }
    catch {
        Close-AuditWorkbook
        [void][System.Windows.Forms.MessageBox]::Show($Form, $_.Exception.Message, "Write Failed")
        return
    }
    Finish-Audit
})

$IssueButton.Add_Click({
    $CreateEmailButton.Enabled = $false

    $IssueData = Show-IssueForm
    if ($null -eq $IssueData) { return }   # Closed without saving

    $script:AffectedDevice   = $IssueData.Device
    $script:IssueDescription = $IssueData.Description

    try {
        Start-Audit
        Write-AllDevices $IssueData
    }
    catch {
        Close-AuditWorkbook
        [void][System.Windows.Forms.MessageBox]::Show($Form, $_.Exception.Message, "Write Failed")
        return
    }
    Finish-Audit
})

# ==========================================================
# SHOW WINDOW / CLEAN UP
# ==========================================================

try {
    [void]$Form.ShowDialog()
}
finally {
    # Make sure no hidden Excel is left running.
    Close-AuditWorkbook
}







