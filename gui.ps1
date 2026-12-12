Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# -----------------------------
# Paths (works as .ps1 AND as a PS2EXE .exe)
# -----------------------------
# $PSScriptRoot is filled when running the .ps1; inside a PS2EXE exe it is empty,
# so fall back to the folder that contains the exe.
if ($PSScriptRoot) {
    $scriptRoot = $PSScriptRoot
} else {
    $scriptRoot = Split-Path -Parent ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)
}
$setupExe      = Join-Path $scriptRoot "setup.exe"
$configsFolder = Join-Path $scriptRoot "configs"

# Office 2024 volume settings
$channel  = "PerpetualVL2024"
$mainId   = "ProPlus2024Volume"
$mainKey  = "XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB"

# -----------------------------
# General helpers
# -----------------------------
function Show-Message {
    param(
        [string]$Text,
        [string]$Title = "Office 2024 Deployment",
        [string]$Icon  = "Information"
    )
    [void][System.Windows.Forms.MessageBox]::Show($Text, $Title, "OK", $Icon)
}

function Save-TextFile {
    # UTF-8 without BOM, creates the folder if needed
    param([string]$Path, [string]$Text)
    $folder = Split-Path -Parent $Path
    if (-not (Test-Path $folder)) { [void](New-Item -ItemType Directory -Path $folder) }
    [System.IO.File]::WriteAllText($Path, $Text, (New-Object System.Text.UTF8Encoding($false)))
}

function Test-SetupExe {
    if (-not (Test-Path $setupExe)) {
        Show-Message "setup.exe was not found next to this program:`n$setupExe" "Office 2024 Deployment" "Error"
        return $false
    }
    return $true
}

function Invoke-Setup {
    # Mode = "download" or "configure". Returns the exit code of setup.exe.
    param([string]$Mode, [string]$XmlPath)
    $p = Start-Process -FilePath $setupExe `
            -ArgumentList "/$Mode `"$XmlPath`"" `
            -WorkingDirectory $scriptRoot `
            -Verb RunAs -Wait -PassThru
    return $p.ExitCode
}

# -----------------------------
# Config XML builder
# -----------------------------
# Apps that can be removed from ProPlus with <ExcludeApp>
$excludableApps = @("Word","Excel","PowerPoint","Outlook","Access","Publisher","OneNote","Lync","OneDrive","Teams")

# Visio / Project are NOT apps of ProPlus: they are separate products
$extraProducts = @{
    "Visio"   = "VisioPro2024Volume"
    "Project" = "ProjectPro2024Volume"
}

function New-OfficeConfigXml {
    param(
        [Parameter(Mandatory)][string]$Language,
        [string[]]$ExcludeApps = @(),
        [string[]]$AddProducts = @()
    )

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<Configuration>')
    [void]$sb.AppendLine("  <Add OfficeClientEdition=`"64`" Channel=`"$channel`">")
    [void]$sb.AppendLine("    <Product ID=`"$mainId`" PIDKEY=`"$mainKey`">")
    [void]$sb.AppendLine("      <Language ID=`"$Language`" />")
    foreach ($app in $ExcludeApps) {
        [void]$sb.AppendLine("      <ExcludeApp ID=`"$app`" />")
    }
    [void]$sb.AppendLine('    </Product>')
    foreach ($name in $AddProducts) {
        [void]$sb.AppendLine("    <Product ID=`"$($extraProducts[$name])`">")
        [void]$sb.AppendLine("      <Language ID=`"$Language`" />")
        [void]$sb.AppendLine('    </Product>')
    }
    [void]$sb.AppendLine('  </Add>')
    [void]$sb.AppendLine('</Configuration>')
    return $sb.ToString()
}

# -----------------------------
# Uninstall helpers
# -----------------------------
function Get-OfficeC2RConfig {
    $key = "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
    if (Test-Path $key) { return Get-ItemProperty $key }
    return $null
}

function Get-OfficeExcludedApps {
    $cfg = Get-OfficeC2RConfig
    if ($cfg -and $cfg.ExcludedApps) {
        return @($cfg.ExcludedApps -split '[,;]' | Where-Object { $_ } | ForEach-Object { $_.Trim().ToLower() })
    }
    return @()
}

function Uninstall-OfficeComponents {
    <#
      Removes individual Office apps (e.g. Lync, Access) without touching the rest.
      It re-runs setup.exe /configure with the apps added to <ExcludeApp>, and keeps
      every app that is already excluded so nothing gets re-installed by accident.
    #>
    param(
        [Parameter(Mandatory)][string[]]$Apps,
        [string]$Language
    )

    $cfg = Get-OfficeC2RConfig
    if (-not $cfg) { throw "No Click-to-Run Office installation found." }
    if (-not (Test-Path $setupExe)) { throw "setup.exe not found: $setupExe" }

    # Product ID, language and bitness taken from the existing install
    $productId = ($cfg.ProductReleaseIds -split ',' | Where-Object { $_ -match '2024' } | Select-Object -First 1)
    if (-not $productId) { $productId = $mainId }
    if (-not $Language)  { $Language = $cfg.ClientCulture }
    if (-not $Language)  { $Language = "en-us" }
    $edition = if ($cfg.Platform -eq "x86") { "32" } else { "64" }

    # Already excluded + newly removed (case-insensitive, no duplicates)
    $exclude = @(Get-OfficeExcludedApps) + @($Apps | ForEach-Object { $_.ToLower() })
    $exclude = $exclude | Sort-Object -Unique

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<Configuration>')
    [void]$sb.AppendLine("  <Add OfficeClientEdition=`"$edition`" Channel=`"$channel`">")
    [void]$sb.AppendLine("    <Product ID=`"$productId`">")
    [void]$sb.AppendLine("      <Language ID=`"$Language`" />")
    foreach ($app in $exclude) {
        [void]$sb.AppendLine("      <ExcludeApp ID=`"$app`" />")
    }
    [void]$sb.AppendLine('    </Product>')
    [void]$sb.AppendLine('  </Add>')
    [void]$sb.AppendLine('  <Display Level="Full" AcceptEULA="TRUE" />')
    [void]$sb.AppendLine('</Configuration>')

    $xmlPath = Join-Path $configsFolder "uninstall.xml"
    Save-TextFile $xmlPath $sb.ToString()

    return (Invoke-Setup -Mode "configure" -XmlPath $xmlPath)
}

function Show-UninstallDialog {
    if (-not (Get-OfficeC2RConfig)) {
        Show-Message "No Office Click-to-Run installation detected."
        return
    }

    $excluded  = Get-OfficeExcludedApps
    $installed = @($excludableApps | Where-Object { $excluded -notcontains $_.ToLower() })

    if ($installed.Count -eq 0) {
        Show-Message "Nothing left to remove."
        return
    }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Uninstall Office components"
    $dlg.Size = New-Object System.Drawing.Size(320,420)
    $dlg.StartPosition = "CenterParent"
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "Tick the components to REMOVE:"
    $lbl.Location = New-Object System.Drawing.Point(20,15)
    $lbl.Size = New-Object System.Drawing.Size(260,20)
    $dlg.Controls.Add($lbl)

    $boxes = @{}
    $y = 45
    foreach ($app in $installed) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = if ($app -eq "Lync") { "Lync (Skype for Business)" } else { $app }
        $cb.Location = New-Object System.Drawing.Point(25,$y)
        $cb.Size = New-Object System.Drawing.Size(240,25)
        $dlg.Controls.Add($cb)
        $boxes[$app] = $cb
        $y += 28
    }

    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = "Uninstall"
    $ok.Size = New-Object System.Drawing.Size(120,35)
    $ok.Location = New-Object System.Drawing.Point(20,340)
    $dlg.Controls.Add($ok)

    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = "Cancel"
    $cancel.Size = New-Object System.Drawing.Size(120,35)
    $cancel.Location = New-Object System.Drawing.Point(160,340)
    $cancel.Add_Click({ $dlg.Close() })
    $dlg.Controls.Add($cancel)

    $ok.Add_Click({
        $selected = @($boxes.Keys | Where-Object { $boxes[$_].Checked })
        if ($selected.Count -eq 0) { return }

        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Remove: $($selected -join ', ')?`nClose all Office apps first.",
            "Confirm", "YesNo", "Warning")
        if ($answer -ne "Yes") { return }

        try {
            $dlg.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            $code = Uninstall-OfficeComponents -Apps $selected
            $dlg.Cursor = [System.Windows.Forms.Cursors]::Default
            Show-Message "Done (exit code $code)."
            $dlg.Close()
        } catch {
            $dlg.Cursor = [System.Windows.Forms.Cursors]::Default
            Show-Message "Error: $($_.Exception.Message)" "Office 2024 Deployment" "Error"
        }
    })

    [void]$dlg.ShowDialog()
}

# -----------------------------
# Main form
# -----------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = "Office 2024 Installer"
$form.Size = New-Object System.Drawing.Size(420,700)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false

# Language dropdown
$langLabel = New-Object System.Windows.Forms.Label
$langLabel.Text = "Choose Language:"
$langLabel.Location = New-Object System.Drawing.Point(20,20)
$langLabel.Size = New-Object System.Drawing.Size(200,20)
$form.Controls.Add($langLabel)

$langDropdown = New-Object System.Windows.Forms.ComboBox
$langDropdown.Location = New-Object System.Drawing.Point(20,45)
$langDropdown.Size = New-Object System.Drawing.Size(200,25)
$langDropdown.DropDownStyle = "DropDownList"
[void]$langDropdown.Items.Add("fr-fr")   # [void] stops the "0" / "1" popups
[void]$langDropdown.Items.Add("en-us")
$langDropdown.SelectedIndex = 0
$form.Controls.Add($langDropdown)

# Scrollable panel for checkboxes
$panel = New-Object System.Windows.Forms.Panel
$panel.Location = New-Object System.Drawing.Point(20,90)
$panel.Size = New-Object System.Drawing.Size(360,380)
$panel.AutoScroll = $true
$form.Controls.Add($panel)

# App checkboxes ([ordered] keeps the display order)
$apps = [ordered]@{
    "Word"       = $true
    "Excel"      = $true
    "PowerPoint" = $true
    "Outlook"    = $true
    "Access"     = $false
    "Publisher"  = $false
    "OneNote"    = $false
    "Lync"       = $false
    "OneDrive"   = $false
    "Teams"      = $false
    "Visio"      = $false
    "Project"    = $false
}

$checkboxes = @{}
$y = 10
foreach ($app in $apps.Keys) {
    $cb = New-Object System.Windows.Forms.CheckBox
    $cb.Text = $app
    $cb.Checked = $apps[$app]
    $cb.Location = New-Object System.Drawing.Point(10,$y)
    $cb.Size = New-Object System.Drawing.Size(200,25)
    $panel.Controls.Add($cb)
    $checkboxes[$app] = $cb
    $y += 30
}

# Reads the checkboxes: returns the apps to exclude and the extra products to add
function Get-Selection {
    $exclude = @()
    $extras  = @()
    foreach ($app in $apps.Keys) {
        $checked = $checkboxes[$app].Checked
        if ($extraProducts.ContainsKey($app)) {
            if ($checked) { $extras += $app }
        } elseif (-not $checked) {
            $exclude += $app
        }
    }
    return @{ Exclude = $exclude; Extras = $extras }
}

# Download button
$downloadBtn = New-Object System.Windows.Forms.Button
$downloadBtn.Text = "Download"
$downloadBtn.Size = New-Object System.Drawing.Size(150,40)
$downloadBtn.Location = New-Object System.Drawing.Point(20, 500)
$form.Controls.Add($downloadBtn)

$downloadBtn.Add_Click({
    if (-not (Test-SetupExe)) { return }
    try {
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $sel = Get-Selection
        # Download everything for the language (no ExcludeApp), so any later selection works
        $xml = New-OfficeConfigXml -Language $langDropdown.SelectedItem -AddProducts $sel.Extras
        $downloadPath = Join-Path $configsFolder "download.xml"
        Save-TextFile $downloadPath $xml

        $code = Invoke-Setup -Mode "download" -XmlPath $downloadPath
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        Show-Message "Download finished (exit code $code)."
    } catch {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        Show-Message "Error: $($_.Exception.Message)" "Office 2024 Deployment" "Error"
    }
})

# Install button
$installBtn = New-Object System.Windows.Forms.Button
$installBtn.Text = "Install"
$installBtn.Size = New-Object System.Drawing.Size(150,40)
$installBtn.Location = New-Object System.Drawing.Point(200, 500)
$form.Controls.Add($installBtn)

$installBtn.Add_Click({
    if (-not (Test-SetupExe)) { return }
    try {
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $sel = Get-Selection
        $xml = New-OfficeConfigXml -Language $langDropdown.SelectedItem -ExcludeApps $sel.Exclude -AddProducts $sel.Extras
        $configPath = Join-Path $configsFolder "generated.xml"
        Save-TextFile $configPath $xml

        $code = Invoke-Setup -Mode "configure" -XmlPath $configPath
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        Show-Message "Installation finished (exit code $code)."
    } catch {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        Show-Message "Error: $($_.Exception.Message)" "Office 2024 Deployment" "Error"
    }
})

# Generate XML only button
$generateBtn = New-Object System.Windows.Forms.Button
$generateBtn.Text = "Generate XML Only"
$generateBtn.Size = New-Object System.Drawing.Size(330,40)
$generateBtn.Location = New-Object System.Drawing.Point(20, 550)
$form.Controls.Add($generateBtn)

$generateBtn.Add_Click({
    try {
        $sel = Get-Selection
        $xml = New-OfficeConfigXml -Language $langDropdown.SelectedItem -ExcludeApps $sel.Exclude -AddProducts $sel.Extras
        $xmlPath = Join-Path $configsFolder "generated.xml"
        Save-TextFile $xmlPath $xml
        Show-Message "XML generated:`n$xmlPath"
    } catch {
        Show-Message "Error: $($_.Exception.Message)" "Office 2024 Deployment" "Error"
    }
})

# Uninstall components button
$uninstallBtn = New-Object System.Windows.Forms.Button
$uninstallBtn.Text = "Uninstall Components"
$uninstallBtn.Size = New-Object System.Drawing.Size(150,40)
$uninstallBtn.Location = New-Object System.Drawing.Point(200, 600)
$form.Controls.Add($uninstallBtn)

$uninstallBtn.Add_Click({ Show-UninstallDialog })

# Cancel button
$cancelBtn = New-Object System.Windows.Forms.Button
$cancelBtn.Text = "Cancel"
$cancelBtn.Size = New-Object System.Drawing.Size(150,40)
$cancelBtn.Location = New-Object System.Drawing.Point(20, 600)
$form.Controls.Add($cancelBtn)

$cancelBtn.Add_Click({ $form.Close() })

# [void] stops the DialogResult being shown as a popup in the exe
[void]$form.ShowDialog()