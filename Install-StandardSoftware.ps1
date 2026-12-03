# Source Repository
$sourcePath = "\\Server\path-to-file\"

try {
    $source = Get-Item -LiteralPath $sourcePath -ErrorAction Stop

    if ($source -isnot [System.IO.DirectoryInfo]) {
        throw "Source path must be a folder."
    }

    $desktopPath = [Environment]::GetFolderPath("DesktopDirectory")

    if (-not (Test-Path -LiteralPath $desktopPath)) {
        throw "Desktop not found."
    }
}
catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    Read-Host "Press Enter to exit"
    return
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# Form
$form = New-Object System.Windows.Forms.Form
$form.Text = "Denver Clerk & Recorder Software Menu"
$form.Size = New-Object System.Drawing.Size(700,550)
$form.MinimumSize = New-Object System.Drawing.Size(500,400)
$form.StartPosition = "CenterScreen"

# TreeView
$treeView = New-Object System.Windows.Forms.TreeView
$treeView.Location = New-Object System.Drawing.Point(10,10)
$treeView.Size = New-Object System.Drawing.Size(660,400)
$treeView.HideSelection = $false
$treeView.Anchor = 'Top,Bottom,Left,Right'
$form.Controls.Add($treeView)

# Selected Path Label
$pathLabel = New-Object System.Windows.Forms.Label
$pathLabel.Location = New-Object System.Drawing.Point(10,420)
$pathLabel.Size = New-Object System.Drawing.Size(660,20)
$pathLabel.Text = "Selected:"
$pathLabel.AutoEllipsis = $true
$pathLabel.Anchor = 'Bottom,Left,Right'
$form.Controls.Add($pathLabel)

# Copy Button
$copyButton = New-Object System.Windows.Forms.Button
$copyButton.Text = "Copy To Desktop"
$copyButton.Location = New-Object System.Drawing.Point(10,450)
$copyButton.Size = New-Object System.Drawing.Size(150,35)
$copyButton.Anchor = 'Bottom,Left'
$form.Controls.Add($copyButton)

# Expand Button
$expandButton = New-Object System.Windows.Forms.Button
$expandButton.Text = "Expand All"
$expandButton.Location = New-Object System.Drawing.Point(170,450)
$expandButton.Size = New-Object System.Drawing.Size(120,35)
$expandButton.Anchor = 'Bottom,Left'
$form.Controls.Add($expandButton)

# Collapse Button
$collapseButton = New-Object System.Windows.Forms.Button
$collapseButton.Text = "Collapse All"
$collapseButton.Location = New-Object System.Drawing.Point(300,450)
$collapseButton.Size = New-Object System.Drawing.Size(120,35)
$collapseButton.Anchor = 'Bottom,Left'
$form.Controls.Add($collapseButton)

# Exit Button
$exitButton = New-Object System.Windows.Forms.Button
$exitButton.Text = "Exit"
$exitButton.Location = New-Object System.Drawing.Point(550,450)
$exitButton.Size = New-Object System.Drawing.Size(120,35)
$exitButton.Anchor = 'Bottom,Right'
$form.Controls.Add($exitButton)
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

                if ($_.PSIsContainer) {
                    # Placeholder so the expand (+) arrow shows
                    [void]$node.Nodes.Add("Loading...")
                }

                [void]$ParentNode.Nodes.Add($node)
            }
    }
    catch {
        [void]$ParentNode.Nodes.Add("(Access denied)")
    }
}

# Expand only folders that are already loaded (avoids crawling the whole share)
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

# Lazy-load folder contents when expanded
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

# Root Node
$rootNode = New-Object System.Windows.Forms.TreeNode($source.Name)
$rootNode.Tag = $source.FullName
[void]$treeView.Nodes.Add($rootNode)
Add-ChildNodes -ParentNode $rootNode
$rootNode.Expand()

# Selection Event (ignores placeholder nodes)
$treeView.Add_AfterSelect({
    $p = $treeView.SelectedNode.Tag
    $pathLabel.Text = if ($p) { "Selected: $p" } else { "Selected:" }
})

# Double-click a file to copy it
$treeView.Add_NodeMouseDoubleClick({
    param($s, $e)
    if ($e.Node.Tag -and -not (Test-Path -LiteralPath $e.Node.Tag -PathType Container)) {
        $copyButton.PerformClick()
    }
})

# Expand
$expandButton.Add_Click({
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $treeView.BeginUpdate()
    Expand-Loaded -Nodes $treeView.Nodes
    $treeView.EndUpdate()
    $form.Cursor = [System.Windows.Forms.Cursors]::Default
})

# Collapse
$collapseButton.Add_Click({
    $treeView.CollapseAll()
    $rootNode.Expand()
})

# Exit
$exitButton.Add_Click({
    $form.Close()
})

# Copy Function
$copyButton.Add_Click({

    if (-not $treeView.SelectedNode -or -not $treeView.SelectedNode.Tag) {
        [System.Windows.Forms.MessageBox]::Show("Please select a file or folder.")
        return
    }

    try {
        $sourceItem = Get-Item -LiteralPath $treeView.SelectedNode.Tag -ErrorAction Stop
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Error:`n`n$($_.Exception.Message)")
        return
    }

    $destination = Join-Path $desktopPath $sourceItem.Name

    if (Test-Path -LiteralPath $destination) {
        [System.Windows.Forms.MessageBox]::Show("Already exists on Desktop.`n`n$destination")
        return
    }

    try {
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $form.Text = "Copying $($sourceItem.Name)..."
        $form.Refresh()

        Copy-Item `
            -LiteralPath $sourceItem.FullName `
            -Destination $destination `
            -Recurse `
            -ErrorAction Stop

        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $form.Text = "Denver Clerk & Recorder Software Menu"

        # Offer to launch installers
        if (-not $sourceItem.PSIsContainer -and $sourceItem.Extension -match '^\.(exe|msi|bat)$') {
            $ans = [System.Windows.Forms.MessageBox]::Show(
                "Copied Successfully:`n`n$destination`n`nRun $($sourceItem.Name) now?",
                "Launch", 'YesNo', 'Question')

            if ($ans -eq 'Yes') {
                switch ($sourceItem.Extension.ToLower()) {
                    ".exe" { Start-Process -FilePath $destination -WorkingDirectory $desktopPath }
                    ".msi" { Start-Process -FilePath "msiexec.exe" -ArgumentList "/i `"$destination`"" }
                    ".bat" { Start-Process -FilePath $env:ComSpec -ArgumentList "/c `"$destination`"" }
                }
            }
        }
        else {
            [System.Windows.Forms.MessageBox]::Show("Copied Successfully:`n`n$destination")
        }
    }
    catch {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $form.Text = "Denver Clerk & Recorder Software Menu"
        [System.Windows.Forms.MessageBox]::Show("Error:`n`n$($_.Exception.Message)")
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
