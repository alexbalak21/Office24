Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Root folder of the script (where setup.exe is located)
$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Definition
$setupExe   = Join-Path $scriptRoot "setup.exe"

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
        [string]$Language,
        [string]$SetupExe = $script:setupExe,
        [string]$ConfigsFolder = (Join-Path $script:scriptRoot "configs")
    )

    $cfg = Get-OfficeC2RConfig
    if (-not $cfg) { throw "No Click-to-Run Office installation found." }
    if (-not (Test-Path $SetupExe)) { throw "setup.exe not found: $SetupExe" }

    # Product ID, language and bitness taken from the existing install
    $productId = ($cfg.ProductReleaseIds -split ',' | Where-Object { $_ -match '2024' } | Select-Object -First 1)
    if (-not $productId) { $productId = "ProPlus2024Volume" }
    if (-not $Language)  { $Language = $cfg.ClientCulture }
    if (-not $Language)  { $Language = "en-us" }
    $edition = if ($cfg.Platform -eq "x86") { "32" } else { "64" }

    # Already excluded + newly removed (case-insensitive, no duplicates)
    $exclude = @(Get-OfficeExcludedApps) + @($Apps | ForEach-Object { $_.ToLower() })
    $exclude = $exclude | Sort-Object -Unique

    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('<Configuration>')
    $null = $sb.AppendLine("  <Add OfficeClientEdition=`"$edition`" Channel=`"PerpetualVL2024`">")
    $null = $sb.AppendLine("    <Product ID=`"$productId`">")
    $null = $sb.AppendLine("      <Language ID=`"$Language`" />")
    foreach ($app in $exclude) {
        $null = $sb.AppendLine("      <ExcludeApp ID=`"$app`" />")
    }
    $null = $sb.AppendLine('    </Product>')
    $null = $sb.AppendLine('  </Add>')
    $null = $sb.AppendLine('  <Display Level="Full" AcceptEULA="TRUE" />')
    $null = $sb.AppendLine('</Configuration>')

    if (!(Test-Path $ConfigsFolder)) { New-Item -ItemType Directory -Path $ConfigsFolder | Out-Null }
    $xmlPath = Join-Path $ConfigsFolder "uninstall.xml"
    $sb.ToString() | Out-File -Encoding utf8 $xmlPath

    $p = Start-Process $SetupExe `
            -ArgumentList "/configure `"$xmlPath`"" `
            -WorkingDirectory (Split-Path $SetupExe) `
            -Verb RunAs -Wait -PassThru
    return $p.ExitCode
}

function Show-UninstallDialog {
    $removable = @("Word","Excel","PowerPoint","Outlook","Access","Publisher","OneNote","Lync","OneDrive","Teams")
    $excluded  = Get-OfficeExcludedApps
    $installed = $removable | Where-Object { $excluded -notcontains $_.ToLower() }

    if (-not (Get-OfficeC2RConfig)) {
        [System.Windows.Forms.MessageBox]::Show("No Office Click-to-Run installation detected.") | Out-Null
        return
    }
    if (-not $installed) {
        [System.Windows.Forms.MessageBox]::Show("Nothing left to remove.") | Out-Null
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
        if (-not $selected) { return }
        $answer = [System.Windows.Forms.MessageBox]::Show(
            "Remove: $($selected -join ', ')?`nClose all Office apps first.",
            "Confirm", "YesNo", "Warning")
        if ($answer -ne "Yes") { return }
        try {
            $code = Uninstall-OfficeComponents -Apps $selected
            [System.Windows.Forms.MessageBox]::Show("Done (exit code $code).") | Out-Null
            $dlg.Close()
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error: $($_.Exception.Message)") | Out-Null
        }
    })

    $dlg.ShowDialog() | Out-Null
}

$form = New-Object System.Windows.Forms.Form
$form.Text = "Office 2024 Installer"
$form.Size = New-Object System.Drawing.Size(420,700)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false

# -----------------------------
# Language Dropdown
# -----------------------------
$langLabel = New-Object System.Windows.Forms.Label
$langLabel.Text = "Choose Language:"
$langLabel.Location = New-Object System.Drawing.Point(20,20)
$langLabel.Size = New-Object System.Drawing.Size(200,20)
$form.Controls.Add($langLabel)

$langDropdown = New-Object System.Windows.Forms.ComboBox
$langDropdown.Location = New-Object System.Drawing.Point(20,45)
$langDropdown.Size = New-Object System.Drawing.Size(200,25)
$langDropdown.DropDownStyle = "DropDownList"
$langDropdown.Items.Add("fr-fr")
$langDropdown.Items.Add("en-us")
$langDropdown.SelectedIndex = 0
$form.Controls.Add($langDropdown)

# -----------------------------
# Scrollable Panel for Checkboxes
# -----------------------------
$panel = New-Object System.Windows.Forms.Panel
$panel.Location = New-Object System.Drawing.Point(20,90)
$panel.Size = New-Object System.Drawing.Size(360,380)
$panel.AutoScroll = $true
$form.Controls.Add($panel)

# -----------------------------
# App Checkboxes
# -----------------------------
$apps = @{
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

# -----------------------------
# Download Button
# -----------------------------
$downloadBtn = New-Object System.Windows.Forms.Button
$downloadBtn.Text = "Download"
$downloadBtn.Size = New-Object System.Drawing.Size(150,40)
$downloadBtn.Location = New-Object System.Drawing.Point(20, 500)
$form.Controls.Add($downloadBtn)

$downloadBtn.Add_Click({
    $selectedLang = $langDropdown.SelectedItem

    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('<Configuration>')
    $null = $sb.AppendLine('  <Add OfficeClientEdition="64" Channel="PerpetualVL2024">')
    $null = $sb.AppendLine('    <Product ID="ProPlus2024Volume" PIDKEY="XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB">')
    $null = $sb.AppendLine("      <Language ID=""$selectedLang"" />")
    $null = $sb.AppendLine('    </Product>')
    $null = $sb.AppendLine('  </Add>')
    $null = $sb.AppendLine('</Configuration>')

    $configsFolder = Join-Path $scriptRoot "configs"
    if (!(Test-Path $configsFolder)) { New-Item -ItemType Directory -Path $configsFolder | Out-Null }

    $downloadPath = Join-Path $configsFolder "download.xml"
    $sb.ToString() | Out-File -Encoding utf8 $downloadPath

    $absoluteDownload = (Resolve-Path $downloadPath).Path

    Start-Process $setupExe `
        -ArgumentList "/download `"$absoluteDownload`"" `
        -WorkingDirectory $scriptRoot `
        -Wait

    [System.Windows.Forms.MessageBox]::Show("Download started.")
})

# -----------------------------
# Install Button
# -----------------------------
$installBtn = New-Object System.Windows.Forms.Button
$installBtn.Text = "Install"
$installBtn.Size = New-Object System.Drawing.Size(150,40)
$installBtn.Location = New-Object System.Drawing.Point(200, 500)
$form.Controls.Add($installBtn)

$installBtn.Add_Click({
    $selectedLang = $langDropdown.SelectedItem

    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('<Configuration>')
    $null = $sb.AppendLine('  <Add OfficeClientEdition="64" Channel="PerpetualVL2024">')
    $null = $sb.AppendLine('    <Product ID="ProPlus2024Volume" PIDKEY="XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB">')
    $null = $sb.AppendLine("      <Language ID=""$selectedLang"" />")

    foreach ($app in $apps.Keys) {
        if (-not $checkboxes[$app].Checked) {
            $null = $sb.AppendLine("      <ExcludeApp ID=""$app"" />")
        }
    }

    $null = $sb.AppendLine('    </Product>')
    $null = $sb.AppendLine('  </Add>')
    $null = $sb.AppendLine('</Configuration>')

    $configsFolder = Join-Path $scriptRoot "configs"
    if (!(Test-Path $configsFolder)) { New-Item -ItemType Directory -Path $configsFolder | Out-Null }

    $configPath = Join-Path $configsFolder "generated.xml"
    $sb.ToString() | Out-File -Encoding utf8 $configPath

    $absoluteConfig = (Resolve-Path $configPath).Path

    Start-Process $setupExe `
        -ArgumentList "/configure `"$absoluteConfig`"" `
        -WorkingDirectory $scriptRoot `
        -Wait

    [System.Windows.Forms.MessageBox]::Show("Installation started.")
})

# -----------------------------
# Generate XML Only Button
# -----------------------------
$generateBtn = New-Object System.Windows.Forms.Button
$generateBtn.Text = "Generate XML Only"
$generateBtn.Size = New-Object System.Drawing.Size(330,40)
$generateBtn.Location = New-Object System.Drawing.Point(20, 550)
$form.Controls.Add($generateBtn)

$generateBtn.Add_Click({
    $selectedLang = $langDropdown.SelectedItem

    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('<Configuration>')
    $null = $sb.AppendLine('  <Add OfficeClientEdition="64" Channel="PerpetualVL2024">')
    $null = $sb.AppendLine('    <Product ID="ProPlus2024Volume" PIDKEY="XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB">')
    $null = $sb.AppendLine("      <Language ID=""$selectedLang"" />")

    foreach ($app in $apps.Keys) {
        if (-not $checkboxes[$app].Checked) {
            $null = $sb.AppendLine("      <ExcludeApp ID=""$app"" />")
        }
    }

    $null = $sb.AppendLine('    </Product>')
    $null = $sb.AppendLine('  </Add>')
    $null = $sb.AppendLine('</Configuration>')

    $configsFolder = Join-Path $scriptRoot "configs"
    if (!(Test-Path $configsFolder)) { New-Item -ItemType Directory -Path $configsFolder | Out-Null }

    $xmlPath = Join-Path $configsFolder "generated.xml"
    $sb.ToString() | Out-File -Encoding utf8 $xmlPath

    [System.Windows.Forms.MessageBox]::Show("XML generated:`n$xmlPath")
})

# -----------------------------
# Uninstall Components Button
# -----------------------------
$uninstallBtn = New-Object System.Windows.Forms.Button
$uninstallBtn.Text = "Uninstall Components"
$uninstallBtn.Size = New-Object System.Drawing.Size(150,40)
$uninstallBtn.Location = New-Object System.Drawing.Point(200, 600)
$form.Controls.Add($uninstallBtn)

$uninstallBtn.Add_Click({ Show-UninstallDialog })

# -----------------------------
# Cancel Button
# -----------------------------
$cancelBtn = New-Object System.Windows.Forms.Button
$cancelBtn.Text = "Cancel"
$cancelBtn.Size = New-Object System.Drawing.Size(150,40)
$cancelBtn.Location = New-Object System.Drawing.Point(20, 600)
$form.Controls.Add($cancelBtn)

$cancelBtn.Add_Click({
    $form.Close()
})

$form.ShowDialog()