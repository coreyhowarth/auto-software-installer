# Source Repository
$sourcePath = "S:\Nick's Stuff\Automation\Software Repo"

try {
    $source = Get-Item -LiteralPath $sourcePath -ErrorAction Stop
    if ($source -isnot [System.IO.DirectoryInfo]) { throw "Source path must be a folder." }

    $desktopPath = [Environment]::GetFolderPath("DesktopDirectory")
    if (-not (Test-Path -LiteralPath $desktopPath)) { throw "Desktop not found." }
}
catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    Read-Host "Press Enter to exit"
    return
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$appTitle = "Denver Clerk & Recorder Software Menu"

# Form
$form = New-Object System.Windows.Forms.Form
$form.Text = $appTitle
$form.Size = New-Object System.Drawing.Size(700,550)
$form.MinimumSize = New-Object System.Drawing.Size(600,400)
$form.StartPosition = "CenterScreen"

# TreeView (with checkboxes)
$treeView = New-Object System.Windows.Forms.TreeView
$treeView.Location = New-Object System.Drawing.Point(10,10)
$treeView.Size = New-Object System.Drawing.Size(660,400)
$treeView.HideSelection = $false
$treeView.CheckBoxes = $true
$treeView.Anchor = 'Top,Bottom,Left,Right'
$form.Controls.Add($treeView)

# Status Label
$pathLabel = New-Object System.Windows.Forms.Label
$pathLabel.Location = New-Object System.Drawing.Point(10,420)
$pathLabel.Size = New-Object System.Drawing.Size(660,20)
$pathLabel.Text = "Checked: 0"
$pathLabel.AutoEllipsis = $true
$pathLabel.Anchor = 'Bottom,Left,Right'
$form.Controls.Add($pathLabel)

function New-Button($text, $x, $width, $anchor) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text
    $b.Location = New-Object System.Drawing.Point($x,450)
    $b.Size = New-Object System.Drawing.Size($width,35)
    $b.Anchor = $anchor
    $form.Controls.Add($b)
    return $b
}

$installButton  = New-Button "Install Checked" 10  130 'Bottom,Left'
$clearButton    = New-Button "Clear Checks"    150 100 'Bottom,Left'
$expandButton   = New-Button "Expand All"      260 100 'Bottom,Left'
$collapseButton = New-Button "Collapse All"    370 100 'Bottom,Left'
$exitButton     = New-Button "Exit"            570 100 'Bottom,Right'
$form.CancelButton = $exitButton

# Load one folder level at a time
function Add-ChildNodes {
    param([System.Windows.Forms.TreeNode]$ParentNode)
    $ParentNode.Nodes.Clear()
    try {
        Get-ChildItem -LiteralPath $ParentNode.Tag -Force -ErrorAction Stop |
            Sort-Object @{Expression='PSIsContainer';Descending=$true}, Name |
            ForEach-Object {
                $node = New-Object System.Windows.Forms.TreeNode($_.Name)
                $node.Tag = $_.FullName
                $node.Checked = $ParentNode.Checked   # inherit parent's check
                if ($_.PSIsContainer) { [void]$node.Nodes.Add("Loading...") }
                [void]$ParentNode.Nodes.Add($node)
            }
    }
    catch {
        [void]$ParentNode.Nodes.Add("(Access denied)")
    }
}

# Expand only already-loaded folders
function Expand-Loaded {
    param($Nodes)
    foreach ($n in $Nodes) {
        $isPlaceholder = $n.Nodes.Count -eq 1 -and $n.Nodes[0].Text -eq "Loading..."
        if ($n.Nodes.Count -gt 0 -and -not $isPlaceholder) {
            $n.Expand()
            Expand-Loaded -Nodes $n.Nodes
        }
    }
}

# Top-most checked nodes (skips children of a checked folder to avoid double copies)
function Get-CheckedNodes {
    param($Nodes)
    foreach ($n in $Nodes) {
        if ($n.Checked -and $n.Tag) { $n }
        elseif ($n.Nodes.Count -gt 0) { Get-CheckedNodes -Nodes $n.Nodes }
    }
}

function Set-ChildChecks {
    param($Nodes, [bool]$State)
    foreach ($n in $Nodes) {
        $n.Checked = $State
        if ($n.Nodes.Count -gt 0) { Set-ChildChecks -Nodes $n.Nodes -State $State }
    }
}

function Update-CheckCount {
    $count = @(Get-CheckedNodes -Nodes $treeView.Nodes).Count
    $pathLabel.Text = "Checked: $count"
}

# Lazy-load on expand
$treeView.Add_BeforeExpand({
    param($s, $e)
    if ($e.Node.Nodes.Count -eq 1 -and $e.Node.Nodes[0].Text -eq "Loading...") {
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $treeView.BeginUpdate()
        Add-ChildNodes -ParentNode $e.Node
        $treeView.EndUpdate()
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
})

# Check handling
$treeView.Add_AfterCheck({
    param($s, $e)
    if ($e.Action -eq [System.Windows.Forms.TreeViewAction]::Unknown) { return }  # ignore code-driven changes

    # Placeholder / access-denied nodes can't be checked
    if (-not $e.Node.Tag) { $e.Node.Checked = $false; return }

    $treeView.BeginUpdate()
    Set-ChildChecks -Nodes $e.Node.Nodes -State $e.Node.Checked
    $treeView.EndUpdate()
    Update-CheckCount
})

# Show full path of the highlighted item
$treeView.Add_AfterSelect({
    $p = $treeView.SelectedNode.Tag
    if ($p) { $pathLabel.Text = "Selected: $p   |   Checked: $(@(Get-CheckedNodes -Nodes $treeView.Nodes).Count)" }
})

# Root Node
$rootNode = New-Object System.Windows.Forms.TreeNode($source.Name)
$rootNode.Tag = $source.FullName
[void]$treeView.Nodes.Add($rootNode)
Add-ChildNodes -ParentNode $rootNode
$rootNode.Expand()

# Buttons
$expandButton.Add_Click({
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $treeView.BeginUpdate()
    Expand-Loaded -Nodes $treeView.Nodes
    $treeView.EndUpdate()
    $form.Cursor = [System.Windows.Forms.Cursors]::Default
})

$collapseButton.Add_Click({
    $treeView.CollapseAll()
    $rootNode.Expand()
})

$clearButton.Add_Click({
    $treeView.BeginUpdate()
    Set-ChildChecks -Nodes $treeView.Nodes -State $false
    $treeView.EndUpdate()
    Update-CheckCount
})

$exitButton.Add_Click({ $form.Close() })

# Install Checked
$installButton.Add_Click({
    $checked = @(Get-CheckedNodes -Nodes $treeView.Nodes)
    if ($checked.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Please check at least one app.")
        return
    }

    $copied = @(); $skipped = @(); $failed = @(); $installers = @()
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

    $i = 0
    foreach ($node in $checked) {
        $i++
        try {
            $item = Get-Item -LiteralPath $node.Tag -ErrorAction Stop
            $destination = Join-Path $desktopPath $item.Name

            $form.Text = "Copying $i of $($checked.Count): $($item.Name)..."
            $form.Refresh()

            if (Test-Path -LiteralPath $destination) {
                $skipped += $item.Name
            }
            else {
                Copy-Item -LiteralPath $item.FullName -Destination $destination -Recurse -ErrorAction Stop
                $copied += $item.Name
            }

            if (-not $item.PSIsContainer -and $item.Extension -match '^\.(exe|msi|bat)$') {
                $installers += [pscustomobject]@{ Name = $item.Name; Path = $destination; Ext = $item.Extension.ToLower() }
            }
        }
        catch {
            $failed += "$($node.Text): $($_.Exception.Message)"
        }
    }

    $form.Cursor = [System.Windows.Forms.Cursors]::Default
    $form.Text = $appTitle

    # Summary
    $msg = ""
    if ($copied)  { $msg += "Copied:`n  " + ($copied -join "`n  ") + "`n`n" }
    if ($skipped) { $msg += "Already on Desktop (skipped):`n  " + ($skipped -join "`n  ") + "`n`n" }
    if ($failed)  { $msg += "Failed:`n  " + ($failed -join "`n  ") + "`n`n" }

    if ($installers.Count -gt 0) {
        $msg += "Run these installers now (one at a time)?`n  " + (($installers | ForEach-Object Name) -join "`n  ")
        $ans = [System.Windows.Forms.MessageBox]::Show($msg, "Install", 'YesNo', 'Question')

        if ($ans -eq 'Yes') {
            $n = 0
            foreach ($inst in $installers) {
                $n++
                $form.Text = "Installing $n of $($installers.Count): $($inst.Name)..."
                $form.Refresh()
                try {
                    switch ($inst.Ext) {
                        ".exe" { Start-Process -FilePath $inst.Path -WorkingDirectory $desktopPath -Wait }
                        ".msi" { Start-Process -FilePath "msiexec.exe" -ArgumentList "/i `"$($inst.Path)`"" -Wait }
                        ".bat" { Start-Process -FilePath $env:ComSpec -ArgumentList "/c `"$($inst.Path)`"" -Wait }
                    }
                }
                catch {
                    [System.Windows.Forms.MessageBox]::Show("Failed to start $($inst.Name):`n`n$($_.Exception.Message)")
                }
            }
            $form.Text = $appTitle
            [System.Windows.Forms.MessageBox]::Show("All selected installers have finished.")
        }
    }
    else {
        [System.Windows.Forms.MessageBox]::Show($msg.Trim(), "Done")
    }
})

# Bring window to the front
$form.TopMost = $true
$form.Add_Shown({
    $form.Activate()
    $form.TopMost = $false
})

[void]$form.ShowDialog()
$form.Dispose()