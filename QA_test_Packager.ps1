#Requires -Version 5.1
<#
.SYNOPSIS
    PSADT Application Packaging Wizard - A WinForms GUI tool for automating PSAppDeployToolkit workflows.
.DESCRIPTION
    Provides a step-by-step wizard to Install, Uninstall, Upgrade, and Copy packages using
    PsExec (SYSTEM context), with integrated log parsing.
.NOTES
    Author        : Praveer Aditya Eswaran
    Version       : 1.0
    Environment   : Windows 10/11, PowerShell 5.1+
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
$Script:PSEXEC_PATH    = 'C:\temp\psexec.exe'
$Script:LOG_ROOT       = "$env:WINDIR\Logs\Software"
$Script:TOOL_VERSION   = '1.0'
$Script:TOOL_TITLE     = "PSADT Package Testing & Deployment Wizard"

# ─────────────────────────────────────────────────────────────────────────────
# THEME ENGINE (PROFESSIONAL FLAT DESIGN)
# ─────────────────────────────────────────────────────────────────────────────
$Script:Themes = @{
    Light = @{
        BG          = [System.Drawing.Color]::FromArgb(243, 244, 246) # Slate 100
        CARD        = [System.Drawing.Color]::FromArgb(255, 255, 255) # Pure White
        LOG_BG      = [System.Drawing.Color]::FromArgb(249, 250, 251) # Slate 50
        BORDER      = [System.Drawing.Color]::FromArgb(209, 213, 219) # Slate 300
        
        TITLE       = [System.Drawing.Color]::White 
        ACCENT      = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Professional Blue
        YELLOW      = [System.Drawing.Color]::FromArgb(255, 193,   7) # Amber Yellow
        SUCCESS     = [System.Drawing.Color]::FromArgb( 16, 185, 129) # Modern Success Green
        WARNING     = [System.Drawing.Color]::FromArgb(245, 158,  11) # Modern Warning Amber
        DANGER      = [System.Drawing.Color]::FromArgb(220,  38,  38) # Modern Danger Red
        
        FG          = [System.Drawing.Color]::FromArgb( 17,  24,  39) # Slate 900
        FG_DIM      = [System.Drawing.Color]::FromArgb(107, 114, 128) # Slate 500
        
        BTN_INSTALL = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
        BTN_UNINST  = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
        BTN_UPGRADE = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
        BTN_COPY    = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
    }
    Dark = @{
        BG          = [System.Drawing.Color]::FromArgb(  9,  13,  24) # Extra Deep Slate
        CARD        = [System.Drawing.Color]::FromArgb( 30,  41,  59) # Slate 800
        LOG_BG      = [System.Drawing.Color]::FromArgb( 15,  23,  42) # Slate 900
        BORDER      = [System.Drawing.Color]::FromArgb( 71,  85, 105) # Slate 600
        
        TITLE       = [System.Drawing.Color]::White 
        ACCENT      = [System.Drawing.Color]::FromArgb( 51, 153, 255) # Bright Blue Accent
        YELLOW      = [System.Drawing.Color]::FromArgb(250, 204,  21) # Amber Yellow
        SUCCESS     = [System.Drawing.Color]::FromArgb( 52, 211, 153) # Light Success Green
        WARNING     = [System.Drawing.Color]::FromArgb(251, 191,  36) # Light Warning Amber
        DANGER      = [System.Drawing.Color]::FromArgb(248, 113, 113) # Light Danger Red
        
        FG          = [System.Drawing.Color]::FromArgb(248, 250, 252) # Slate 50
        FG_DIM      = [System.Drawing.Color]::FromArgb(148, 163, 184) # Slate 400
        
        BTN_INSTALL = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
        BTN_UNINST  = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
        BTN_UPGRADE = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
        BTN_COPY    = [System.Drawing.Color]::FromArgb(  0, 102, 204) # Action Blue
    }
}

$Script:CLR = $Script:Themes.Light

# ─────────────────────────────────────────────────────────────────────────────
# ASSEMBLIES
# ─────────────────────────────────────────────────────────────────────────────
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# ─────────────────────────────────────────────────────────────────────────────
# STATE
# ─────────────────────────────────────────────────────────────────────────────
$Script:State = @{
    AppFolder      = ''
    DeployExePath  = ''
    LogLines       = [System.Collections.Generic.List[string]]::new()
    UpgradeOldPath = ''
    UpgradeNewPath = ''
    Theme          = 'Light'
    CopySuccess    = $false 
}

# ─────────────────────────────────────────────────────────────────────────────
# HELPER FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────
function Invoke-ThemeToggle {
    if ($Script:State.Theme -eq 'Light') {
        $Script:State.Theme = 'Dark'
        $Script:CLR = $Script:Themes.Dark
        $Script:UI.BtnTheme.Text = '☀️ Light Theme'
    } else {
        $Script:State.Theme = 'Light'
        $Script:CLR = $Script:Themes.Light
        $Script:UI.BtnTheme.Text = '🌙 Dark Theme'
    }

    $Script:UI.Form.BackColor   = $Script:CLR.BG
    $Script:UI.Header.BackColor = $Script:CLR.ACCENT 
    $Script:UI.Footer.BackColor = $Script:CLR.CARD
    
    $Script:UI.LblTitle.ForeColor        = $Script:CLR.TITLE
    $Script:UI.LblSubtitle.ForeColor     = [System.Drawing.Color]::White 
    $Script:UI.LblSelectTitle.ForeColor  = $Script:CLR.ACCENT
    $Script:UI.LblActionsTitle.ForeColor = $Script:CLR.ACCENT
    $Script:UI.LblInfoTitle.ForeColor    = $Script:CLR.FG_DIM
    $Script:UI.LblLogTitle.ForeColor     = $Script:CLR.FG_DIM
    $Script:UI.LblDeployExe.ForeColor    = $Script:CLR.FG_DIM
    $Script:UI.LblPsExecPath.ForeColor   = if (Test-Path $Script:PSEXEC_PATH) { $Script:CLR.SUCCESS } else { $Script:CLR.DANGER }

    if ($Script:UI.LblValidation.Text -match 'No folder selected') {
        $Script:UI.LblValidation.ForeColor = $Script:CLR.FG_DIM
    }

    $Script:UI.BtnBrowse.BackColor = $Script:CLR.CARD
    $Script:UI.BtnBrowse.ForeColor = $Script:CLR.FG
    $Script:UI.BtnTheme.BackColor  = $Script:CLR.CARD
    $Script:UI.BtnTheme.ForeColor  = $Script:CLR.FG
    
    $Script:UI.TbAppFolder.BackColor = $Script:CLR.LOG_BG
    $Script:UI.TbAppFolder.ForeColor = $Script:CLR.FG
    
    $Script:UI.LogBox.BackColor = $Script:CLR.LOG_BG
    $Script:UI.LogBox.ForeColor = $Script:CLR.FG
    
    $Script:UI.BtnClearLog.BackColor = $Script:CLR.CARD
    $Script:UI.BtnClearLog.ForeColor = $Script:CLR.FG_DIM

    foreach ($card in $Script:UI.Cards) {
        $card.BackColor = $Script:CLR.CARD
        $card.Invalidate()
    }
    $Script:UI.Header.Invalidate()
    $Script:UI.Footer.Invalidate()
}

function Write-WizardLog {
    param([string]$Message, [string]$Level = 'INFO')
    $ts   = Get-Date -Format 'HH:mm:ss'
    $line = "[$ts][$Level] $Message"
    $Script:State.LogLines.Add($line)
    
    if ($Script:UI -and $Script:UI.LogBox) {
        $updateLog = [Action]{
            $Script:UI.LogBox.AppendText("$line`r`n")
            $Script:UI.LogBox.ScrollToCaret()
        }
        if ($Script:UI.LogBox.IsHandleCreated -and $Script:UI.LogBox.InvokeRequired) {
            $Script:UI.LogBox.Invoke($updateLog)
        } else {
            $updateLog.Invoke()
        }
    }
}

function Set-Status {
    param([string]$Text, [string]$Level = 'INFO')
    if (-not $Script:UI) { return }
    
    $color = switch ($Level) {
        'OK'      { $Script:CLR.SUCCESS }
        'WARN'    { $Script:CLR.WARNING }
        'ERROR'   { $Script:CLR.DANGER  }
        default   { $Script:CLR.ACCENT  }
    }
    
    $updateStatus = [Action]{
        $Script:UI.StatusLabel.Text      = "  ●  $Text"
        $Script:UI.StatusLabel.ForeColor = $color
    }

    if ($Script:UI.StatusLabel.IsHandleCreated -and $Script:UI.StatusLabel.InvokeRequired) {
        $Script:UI.StatusLabel.Invoke($updateStatus)
    } else {
        $updateStatus.Invoke()
    }
    
    Write-WizardLog -Message $Text -Level $Level
}

function Confirm-Step {
    param([string]$Title, [string]$Message)
    $result = [System.Windows.Forms.MessageBox]::Show(
        $Message, $Title,
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    return ($result -eq [System.Windows.Forms.DialogResult]::Yes)
}

# ─────────────────────────────────────────────────────────────────────────────
# BUG FIX: Wrapping variables in subexpressions `$($T)` to prevent parser errors
# ─────────────────────────────────────────────────────────────────────────────
function Show-Info  { param([string]$T,[string]$M) Write-WizardLog "$($T): $M" 'INFO'; [void][System.Windows.Forms.MessageBox]::Show($M,$T,[System.Windows.Forms.MessageBoxButtons]::OK,[System.Windows.Forms.MessageBoxIcon]::Information) }
function Show-Error { param([string]$T,[string]$M) Write-WizardLog "$($T): $M" 'ERROR'; [void][System.Windows.Forms.MessageBox]::Show($M,$T,[System.Windows.Forms.MessageBoxButtons]::OK,[System.Windows.Forms.MessageBoxIcon]::Error) }
function Show-Warn  { param([string]$T,[string]$M) Write-WizardLog "$($T): $M" 'WARN'; [void][System.Windows.Forms.MessageBox]::Show($M,$T,[System.Windows.Forms.MessageBoxButtons]::OK,[System.Windows.Forms.MessageBoxIcon]::Warning) }

function Test-PackageFolder {
    param([string]$FolderPath)
    if ([string]::IsNullOrWhiteSpace($FolderPath)) { return $false }
    $exe = Join-Path $FolderPath 'Deploy-Application.exe'
    return (Test-Path $exe -PathType Leaf)
}

function Start-PsExecAsync {
    param(
        [string]$DeployExe,
        [string]$DeploymentType = 'Install',
        [scriptblock]$OnComplete
    )

    Set-Status "Launching $DeploymentType via PsExec (SYSTEM context)…"
    $Script:UI.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee

    if ($DeploymentType -eq 'Uninstall') {
        $argList = @("-accepteula", "-i", "-s", "`"$DeployExe`"", "-DeploymentType", "Uninstall")
    } else {
        $argList = @("-accepteula", "-i", "-s", "`"$DeployExe`"")
    }

    $tmpOut = [System.IO.Path]::GetTempFileName()
    $tmpErr = [System.IO.Path]::GetTempFileName()

    try {
        $proc = Start-Process -FilePath $Script:PSEXEC_PATH -ArgumentList $argList -NoNewWindow -PassThru -RedirectStandardOutput $tmpOut -RedirectStandardError $tmpErr

        while (-not $proc.HasExited) {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 50
        }

        $Script:UI.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        $Script:UI.ProgressBar.Value = 0

        $exitCode = $proc.ExitCode
        $proc.Dispose()

        $stdout = Get-Content $tmpOut -Raw -ErrorAction SilentlyContinue
        $stderr = Get-Content $tmpErr -Raw -ErrorAction SilentlyContinue
        Remove-Item $tmpOut, $tmpErr -Force -ErrorAction SilentlyContinue

        if ($null -eq $exitCode -or $exitCode -eq '') {
            if ($stdout -match 'error code (\d+)') {
                $exitCode = [int]$matches[1]
            } elseif ($stderr -match 'error code (\d+)') {
                $exitCode = [int]$matches[1]
            } else {
                $exitCode = -1 
            }
        }

        Write-WizardLog "PsExec ExitCode: $exitCode"
        if ($stdout) { Write-WizardLog "STDOUT: $stdout" }
        if ($stderr) { Write-WizardLog "STDERR: $stderr" 'ERROR' }

        if ($exitCode -ne 0) {
            Set-Status "PsExec exited with code $exitCode" 'ERROR'
            Show-Error "Failed to $DeploymentType" "Failed to install/execute. The package returned exit code: $exitCode`n`nThe next stage will not proceed."
        } else {
            Set-Status 'PsExec completed successfully.' 'OK'
            $result = @{ ExitCode = $exitCode; StdOut = $stdout; StdErr = $stderr }
            & $OnComplete $result
        }

    } catch {
        $Script:UI.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        Set-Status "PsExec launch failed: $($_.Exception.Message)" 'ERROR'
        Show-Error 'PsExec Error' "Failed to start PsExec:`n$($_.Exception.Message)"
    }
}

function Invoke-CopyOperation {
    param([string]$Source, [string]$Destination, [scriptblock]$OnComplete)

    Set-Status "Copying package to: $Destination"
    $Script:UI.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee

    $tmpLog = "$env:TEMP\wizard_robocopy.log"
    Remove-Item $tmpLog -Force -ErrorAction SilentlyContinue

    try {
        $argList = @("`"$Source`"", "`"$Destination`"", "/E", "/R:3", "/W:5", "/NP", "/LOG+:`"$tmpLog`"")
        $proc = Start-Process -FilePath 'robocopy.exe' -ArgumentList $argList -WindowStyle Hidden -PassThru

        while (-not $proc.HasExited) {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 50
        }

        $Script:UI.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        
        $exitCode = $proc.ExitCode
        $proc.Dispose()

        if ($exitCode -le 7) {
            Set-Status 'Copy completed successfully!' 'OK'
            & $OnComplete $true
        } else {
            Set-Status "Robocopy failed with exit code $exitCode" 'ERROR'
            & $OnComplete $false
        }
    } catch {
        $Script:UI.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        Set-Status "Robocopy launch failed: $($_.Exception.Message)" 'ERROR'
        & $OnComplete $false
    }
}

function Invoke-LogParser {
    param([string]$AppFolder)

    Set-Status 'Parsing PSADT and MSI logs…'
    $errors   = [System.Collections.Generic.List[string]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()

    $psadtLogDir = $Script:LOG_ROOT
    $appName     = Split-Path $AppFolder -Leaf
    $psadtLogs   = Get-ChildItem -Path $psadtLogDir -Filter "$appName*.log" -ErrorAction SilentlyContinue

    $msiLogs = Get-ChildItem -Path $AppFolder -Recurse -Filter '*.log' -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -match 'msi|install|setup' }

    $allLogs = @($psadtLogs) + @($msiLogs)

    if ($allLogs.Count -eq 0) {
        Write-WizardLog "No PSADT/MSI logs found in $psadtLogDir or $AppFolder" 'WARN'
    }

    $errorPatterns = @(
        'Return code \[1603\]',
        'Return code \[1619\]',
        'Return code \[1625\]',
        '\[Error\]',
        'ERROR:',
        'Installation failed',
        'Uninstallation failed',
        'Exit Code: 1603',
        'MSI.*failed',
        'FATAL'
    )

    $warnPatterns = @(
        'WARNING:',
        '\[Warning\]',
        'Return code \[3010\]',
        'reboot required',
        'pending reboot'
    )

    foreach ($log in $allLogs) {
        Write-WizardLog "Scanning log: $($log.FullName)"
        try {
            $content = Get-Content $log.FullName -ErrorAction Stop
            foreach ($line in $content) {
                foreach ($pat in $errorPatterns) {
                    if ($line -match $pat) {
                        $errors.Add("[$($log.Name)] $line")
                        break
                    }
                }
                foreach ($pat in $warnPatterns) {
                    if ($line -match $pat) {
                        $warnings.Add("[$($log.Name)] $line")
                        break
                    }
                }
            }
        } catch {
            Write-WizardLog "Could not read log $($log.FullName): $($_.Exception.Message)" 'WARN'
        }
    }

    return @{
        Errors   = $errors
        Warnings = $warnings
        LogCount = $allLogs.Count
    }
}

function Start-PostDeployWorkflow {
    param([string]$AppFolder, [string]$StageLabel, [scriptblock]$OnSuccess)

    Set-Status "Post-deploy workflow: $StageLabel – Parsing logs…"

    $parseResult = Invoke-LogParser -AppFolder $AppFolder

    if ($parseResult.Errors.Count -gt 0) {
        foreach ($e in $parseResult.Errors) { Write-WizardLog "Log Parser: $e" 'ERROR' }
        $errSummary = ($parseResult.Errors | Select-Object -First 10) -join "`n"
        Show-Error 'Log Errors Detected' "❌ $($parseResult.Errors.Count) error(s) found in logs:`n`n$errSummary`n`nPlease investigate before continuing."
        Set-Status 'Workflow halted – log errors found.' 'ERROR'
        return
    }

    if ($parseResult.Warnings.Count -gt 0) {
        foreach ($w in $parseResult.Warnings) { Write-WizardLog "Log Parser: $w" 'WARN' }
        $warnSummary = ($parseResult.Warnings | Select-Object -First 5) -join "`n"
        $proceed = Confirm-Step 'Log Warnings Found' "⚠️ $($parseResult.Warnings.Count) warning(s) found:`n`n$warnSummary`n`nDo you wish to continue?"
        if (-not $proceed) {
            Set-Status 'Workflow cancelled by user (warnings).' 'WARN'
            return
        }
    }

    Set-Status 'Logs clean. Proceeding to Post-execution verification…' 'OK'

    if ($StageLabel -ne 'UNINSTALL') {
        $funcOk = Confirm-Step 'Functional Test Required' `
            ("✅ Logs are clean for: $StageLabel`n`n" +
            "Please perform your functional test now:`n" +
            "  • Launch the application manually`n" +
            "  • Verify core features work`n" +
            "  • Check shortcuts, registry entries, services`n`n" +
            "Did the functional test PASS?")

        if (-not $funcOk) {
            Set-Status 'Workflow halted – functional test failed.' 'ERROR'
            return
        }
    }

    # --- INTERACTIVE VERIFICATION CHECKLIST ---
    $vDlg = New-Object System.Windows.Forms.Form
    $vDlg.Text            = 'Verification Step'
    $vDlg.Size            = New-Object System.Drawing.Size(460, 340)
    $vDlg.StartPosition   = 'CenterParent'
    $vDlg.BackColor       = $Script:CLR.BG
    $vDlg.ForeColor       = $Script:CLR.FG
    $vDlg.FormBorderStyle = 'FixedDialog'
    $vDlg.ControlBox      = $false # FORCED COMPLETION
    $vDlg.MaximizeBox     = $false
    $vDlg.MinimizeBox     = $false

    $lblVHeader = New-Object System.Windows.Forms.Label
    $lblVHeader.Text      = "🔍 VERIFICATION CHECKLIST`n`nBefore proceeding, please verify:"
    $lblVHeader.Location  = New-Object System.Drawing.Point(20, 20)
    $lblVHeader.AutoSize  = $true
    $lblVHeader.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
    $lblVHeader.ForeColor = $Script:CLR.ACCENT

    $vDlg.Controls.Add($lblVHeader)

    if ($StageLabel -eq 'UNINSTALL') {
        $checks = @(
            "Check if Registry is removed",
            "Check respective path for any leftover files",
            "Check ARP entry for clean uninstall",
            "Check there is no services running",
            "No unexpected leftover active background processes"
        )
    } else {
        $checks = @(
            "Registry entries are correct",
            "Install location is correct",
            "Add/Remove Programs entry status matched",
            "Services stopped/started cleanly (if applicable)",
            "No unexpected leftover active background processes"
        )
    }

    $checkBoxes = [System.Collections.Generic.List[System.Windows.Forms.CheckBox]]::new()
    $yPos = 100
    foreach ($txt in $checks) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Text = $txt
        $cb.Location = New-Object System.Drawing.Point(30, $yPos)
        $cb.Size = New-Object System.Drawing.Size(400, 24)
        $cb.Font = New-Object System.Drawing.Font('Segoe UI', 9)
        $cb.ForeColor = $Script:CLR.FG
        $checkBoxes.Add($cb)
        $vDlg.Controls.Add($cb)
        $yPos += 26
    }

    $btnVOk = New-Object System.Windows.Forms.Button
    $btnVOk.Text = 'OK'
    $btnVOk.Location = New-Object System.Drawing.Point(320, ($yPos + 10))
    $btnVOk.Size = New-Object System.Drawing.Size(100, 32)
    $btnVOk.Enabled = $false
    $btnVOk.BackColor = $Script:CLR.BORDER
    $btnVOk.ForeColor = $Script:CLR.FG_DIM
    $btnVOk.FlatStyle = 'Flat'
    $btnVOk.FlatAppearance.BorderSize = 0
    $btnVOk.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
    Add-RoundedCorners -Control $btnVOk -Radius 4

    $btnVOk.Add_Click({
        $vDlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $vDlg.Close()
    })

    $checkStateBlock = {
        $allChecked = $true
        foreach ($c in $checkBoxes) {
            if (-not $c.Checked) {
                $allChecked = $false
                break
            }
        }
        
        $btnVOk.Enabled = $allChecked
        if ($allChecked) {
            $btnVOk.BackColor = $Script:CLR.BTN_INSTALL
            $btnVOk.ForeColor = [System.Drawing.Color]::White
        } else {
            $btnVOk.BackColor = $Script:CLR.BORDER
            $btnVOk.ForeColor = $Script:CLR.FG_DIM
        }
    }

    foreach ($cb in $checkBoxes) {
        $cb.Add_CheckedChanged($checkStateBlock)
    }

    $vDlg.Controls.Add($btnVOk)
    if ($vDlg.ShowDialog() -eq 'OK') {
        & $OnSuccess
    }
    # ------------------------------------------

    # Next steps execute immediately without WDAC prompts
    if ($StageLabel -eq 'INSTALL') {
        Set-Status "Workflow complete. (Copy step bypassed for INSTALL)" 'OK'
    } else {
        $Script:State.CopySuccess = $false
        Show-CopyDialog -AppFolder $AppFolder
    }
}

function Show-CopyDialog {
    param([string]$AppFolder)

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = 'Copy Package to QA Folder'
    $dlg.Size            = New-Object System.Drawing.Size(560, 260)
    $dlg.StartPosition   = 'CenterParent'
    $dlg.BackColor        = $Script:CLR.BG
    $dlg.ForeColor        = $Script:CLR.FG
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox      = $false

    $makeLabel = {
        param($txt,$x,$y)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $txt; $l.ForeColor = $Script:CLR.FG_DIM
        $l.Location = New-Object System.Drawing.Point($x,$y)
        $l.AutoSize = $true
        $l.BackColor = [System.Drawing.Color]::Transparent
        $l.Font = New-Object System.Drawing.Font('Segoe UI',9)
        $l
    }
    $makeTextBox = {
        param($text,$x,$y,$w)
        $tb = New-Object System.Windows.Forms.TextBox
        $tb.Text = $text; $tb.Location = New-Object System.Drawing.Point($x,$y)
        $tb.Size = New-Object System.Drawing.Size($w,26)
        $tb.BackColor = $Script:CLR.CARD; $tb.ForeColor = $Script:CLR.FG
        $tb.BorderStyle = 'FixedSingle'
        $tb.Font = New-Object System.Drawing.Font('Consolas',9)
        $tb
    }

    $lblSrc = & $makeLabel 'Source Folder:' 20 20
    $tbSrc  = & $makeTextBox $AppFolder 20 42 440
    $btnBrowseSrc = New-Object System.Windows.Forms.Button
    $btnBrowseSrc.Text = '…'; $btnBrowseSrc.Location = New-Object System.Drawing.Point(470,41)
    $btnBrowseSrc.Size = New-Object System.Drawing.Size(60,28); $btnBrowseSrc.BackColor = $Script:CLR.CARD
    $btnBrowseSrc.ForeColor = $Script:CLR.FG; $btnBrowseSrc.FlatStyle = 'Flat'
    $btnBrowseSrc.FlatAppearance.BorderColor = $Script:CLR.BORDER

    $lblDst = & $makeLabel 'Destination Folder:' 20 82
    $tbDst  = & $makeTextBox '' 20 104 440
    $btnBrowseDst = New-Object System.Windows.Forms.Button
    $btnBrowseDst.Text = '…'; $btnBrowseDst.Location = New-Object System.Drawing.Point(470,103)
    $btnBrowseDst.Size = New-Object System.Drawing.Size(60,28); $btnBrowseDst.BackColor = $Script:CLR.CARD
    $btnBrowseDst.ForeColor = $Script:CLR.FG; $btnBrowseDst.FlatStyle = 'Flat'
    $btnBrowseDst.FlatAppearance.BorderColor = $Script:CLR.BORDER

    $btnCopy = New-Object System.Windows.Forms.Button
    $btnCopy.Text = '▶  Copy Now'; $btnCopy.Location = New-Object System.Drawing.Point(20,160)
    $btnCopy.Size = New-Object System.Drawing.Size(510,40); $btnCopy.BackColor = $Script:CLR.BTN_COPY
    $btnCopy.ForeColor = [System.Drawing.Color]::White; $btnCopy.FlatStyle = 'Flat'
    $btnCopy.FlatAppearance.BorderSize = 0
    $btnCopy.Font = New-Object System.Drawing.Font('Segoe UI Semibold',10)

    Add-RoundedCorners -Control $btnBrowseSrc -Radius 4
    Add-RoundedCorners -Control $btnBrowseDst -Radius 4
    Add-RoundedCorners -Control $btnCopy -Radius 6

    $btnBrowseSrc.Add_Click({
        $fb = New-Object System.Windows.Forms.FolderBrowserDialog
        $fb.SelectedPath = $tbSrc.Text
        if ($fb.ShowDialog() -eq 'OK') { $tbSrc.Text = $fb.SelectedPath }
    })
    $btnBrowseDst.Add_Click({
        $fb = New-Object System.Windows.Forms.FolderBrowserDialog
        if ($fb.ShowDialog() -eq 'OK') { $tbDst.Text = $fb.SelectedPath }
    })
    $btnCopy.Add_Click({
        if ([string]::IsNullOrWhiteSpace($tbSrc.Text) -or [string]::IsNullOrWhiteSpace($tbDst.Text)) {
            Show-Warn 'Missing Paths' 'Please provide both Source and Destination paths.'
            return
        }

        Set-Status "Calculating source folder size..." 'INFO'
        $srcSize = 0
        if (Test-Path $tbSrc.Text) {
            $srcSize = (Get-ChildItem -Path $tbSrc.Text -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
        }
        $srcSizeMB = [math]::Round($srcSize / 1MB, 2)

        $proceed = Confirm-Step 'Confirm Copy Size' "The total size of the source folder is $srcSizeMB MB.`n`nDo you want to proceed with the copy?"
        if (-not $proceed) { 
            Set-Status 'Copy cancelled by user.' 'WARN'
            return 
        }

        $dlg.Hide()
        Invoke-CopyOperation -Source $tbSrc.Text -Destination $tbDst.Text -OnComplete {
            param($ok)
            if ($ok) {
                
                $Script:State.CopySuccess = $true 

                Set-Status "Verifying destination folder size..." 'INFO'
                $dstSize = 0
                if (Test-Path $tbDst.Text) {
                    $dstSize = (Get-ChildItem -Path $tbDst.Text -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
                }
                $dstSizeMB = [math]::Round($dstSize / 1MB, 2)

                if ($srcSizeMB -eq $dstSizeMB) {
                    Show-Info 'Copy Successful' "✅ Package copied successfully to:`n$($tbDst.Text)`n`nSize Verified: Both folders match perfectly at $srcSizeMB MB."
                    Set-Status "Copy verified. Source and Destination are both $srcSizeMB MB." 'OK'
                } else {
                    Show-Warn 'Size Mismatch' "⚠️ Copy finished, but size mismatch detected!`n`nSource: $srcSizeMB MB`nDestination: $dstSizeMB MB`n`nPlease verify the destination folder."
                    Set-Status "Size mismatch! Src: $srcSizeMB MB, Dst: $dstSizeMB MB." 'WARN'
                }
            } else {
                Show-Error 'Copy Failed' "❌ Robocopy reported errors. Check the wizard log for details."
            }
            $dlg.Close()
        }
    })

    foreach ($ctrl in @($lblSrc,$tbSrc,$btnBrowseSrc,$lblDst,$tbDst,$btnBrowseDst,$btnCopy)) {
        $dlg.Controls.Add($ctrl)
    }
    [void]$dlg.ShowDialog()
}

function Invoke-Install {
    param([string]$AppFolder)
    if (-not (Test-PackageFolder $AppFolder)) {
        Show-Error 'Invalid Package' "Deploy-Application.exe not found in:`n$AppFolder"
        return
    }
    $exe = Join-Path $AppFolder 'Deploy-Application.exe'
    $confirm = Confirm-Step 'Confirm Install' "Install package from:`n$AppFolder`n`nThis will run as SYSTEM via PsExec. Continue?"
    if (-not $confirm) { Set-Status 'Install cancelled.' 'WARN'; return }

    Start-PsExecAsync -DeployExe $exe -DeploymentType 'Install' -OnComplete {
        param($result)
        Start-PostDeployWorkflow -AppFolder $AppFolder -StageLabel 'INSTALL' -OnSuccess {
            # Unlock UNINSTALL after successful INSTALL
            $Script:UI.BtnUninstall.Enabled = $true
            Set-Status "Installation complete. Uninstall button now enabled." 'OK'
        }
    }
}

function Invoke-Uninstall {
    param([string]$AppFolder)
    if (-not (Test-PackageFolder $AppFolder)) {
        Show-Error 'Invalid Package' "Deploy-Application.exe not found in:`n$AppFolder"
        return
    }
    $exe = Join-Path $AppFolder 'Deploy-Application.exe'
    $confirm = Confirm-Step 'Confirm Uninstall' "⚠️ UNINSTALL package from:`n$AppFolder`n`nThis will run as SYSTEM via PsExec. Continue?"
    if (-not $confirm) { Set-Status 'Uninstall cancelled.' 'WARN'; return }

    Start-PsExecAsync -DeployExe $exe -DeploymentType 'Uninstall' -OnComplete {
        param($result)
        Start-PostDeployWorkflow -AppFolder $AppFolder -StageLabel 'UNINSTALL' -OnSuccess {
            # Unlock UPGRADE after successful UNINSTALL
            $Script:UI.BtnUpgrade.Enabled = $true
            Set-Status "Uninstallation complete. Upgrade button now enabled." 'OK'
        }
    }
}

function Invoke-UpgradeWizard {
    # The BASE package is the one already selected in the main UI
    $baseFolder = $Script:State.AppFolder

    if (-not (Test-PackageFolder $baseFolder)) {
        Show-Error 'Invalid Package' "Deploy-Application.exe not found in:`n$baseFolder"
        return
    }

    $confirm = Confirm-Step 'Confirm Upgrade Start' "UPGRADE Step 1: Install BASE package from:`n$baseFolder`n`nThis will run as SYSTEM via PsExec. Continue?"
    if (-not $confirm) { Set-Status 'Upgrade cancelled.' 'WARN'; return }

    $Script:State.UpgradeOldPath = $baseFolder
    $oldExe = Join-Path $Script:State.UpgradeOldPath 'Deploy-Application.exe'
    
    Set-Status "UPGRADE Step 1: Installing BASE package…"

    Start-PsExecAsync -DeployExe $oldExe -DeploymentType 'Install' -OnComplete {
        param($result)
        $parseResult = Invoke-LogParser -AppFolder $Script:State.UpgradeOldPath
        if ($parseResult.Errors.Count -gt 0) {
            $errSummary = ($parseResult.Errors | Select-Object -First 5) -join "`n"
            Show-Error 'Install Errors' "❌ Errors found in BASE install logs:`n$errSummary`n`nUpgrade halted."
            Set-Status 'Upgrade halted – install errors.' 'ERROR'; return
        }

        Show-Info 'Step 1 Complete' "✅ BASE package install logs are clean.`n`nProceeding to Step 2: Select NEW package (Upgrade)."

        $dlg2 = New-Object System.Windows.Forms.Form
        $dlg2.Text            = 'Upgrade Wizard – Select NEW Package'
        $dlg2.Size            = New-Object System.Drawing.Size(560, 200)
        $dlg2.StartPosition   = 'CenterScreen'
        $dlg2.BackColor        = $Script:CLR.BG
        $dlg2.ForeColor        = $Script:CLR.FG
        $dlg2.FormBorderStyle = 'FixedDialog'
        $dlg2.MaximizeBox      = $false

        $lbl2 = New-Object System.Windows.Forms.Label
        $lbl2.Text = '  STEP 2  —  Select the NEW package folder to INSTALL (Upgrade).'
        $lbl2.Location = New-Object System.Drawing.Point(10,15)
        $lbl2.Size = New-Object System.Drawing.Size(530,40)
        $lbl2.ForeColor = $Script:CLR.SUCCESS
        $lbl2.BackColor = [System.Drawing.Color]::Transparent
        $lbl2.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)

        $tb2 = New-Object System.Windows.Forms.TextBox
        $tb2.Location = New-Object System.Drawing.Point(10,60); $tb2.Size = New-Object System.Drawing.Size(450,26)
        $tb2.BackColor = $Script:CLR.CARD; $tb2.ForeColor = $Script:CLR.FG; $tb2.BorderStyle = 'FixedSingle'
        $tb2.Font = New-Object System.Drawing.Font('Consolas',9)

        $btnBrowse2 = New-Object System.Windows.Forms.Button
        $btnBrowse2.Text = '…'; $btnBrowse2.Location = New-Object System.Drawing.Point(470,59)
        $btnBrowse2.Size = New-Object System.Drawing.Size(60,28); $btnBrowse2.BackColor = $Script:CLR.CARD
        $btnBrowse2.ForeColor = $Script:CLR.FG; $btnBrowse2.FlatStyle = 'Flat'
        $btnBrowse2.FlatAppearance.BorderColor = $Script:CLR.BORDER

        $btnInstall2 = New-Object System.Windows.Forms.Button
        $btnInstall2.Text = '▶  Install NEW Package'; $btnInstall2.Location = New-Object System.Drawing.Point(10,106)
        $btnInstall2.Size = New-Object System.Drawing.Size(520,40); $btnInstall2.BackColor = $Script:CLR.BTN_INSTALL
        $btnInstall2.ForeColor = [System.Drawing.Color]::White; $btnInstall2.FlatStyle = 'Flat'
        $btnInstall2.FlatAppearance.BorderSize = 0
        $btnInstall2.Font = New-Object System.Drawing.Font('Segoe UI Semibold',10)

        Add-RoundedCorners -Control $btnBrowse2 -Radius 4
        Add-RoundedCorners -Control $btnInstall2 -Radius 6

        $btnBrowse2.Add_Click({
            $fb = New-Object System.Windows.Forms.FolderBrowserDialog
            if ($fb.ShowDialog() -eq 'OK') { $tb2.Text = $fb.SelectedPath }
        })
        $btnInstall2.Add_Click({
            if (-not (Test-PackageFolder $tb2.Text)) {
                Show-Error 'Invalid Package' "Deploy-Application.exe not found in:`n$($tb2.Text)"
                return
            }
            $Script:State.UpgradeNewPath = $tb2.Text
            $dlg2.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dlg2.Close()
        })

        foreach ($c in @($lbl2,$tb2,$btnBrowse2,$btnInstall2)) { $dlg2.Controls.Add($c) }

        if ($dlg2.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
            Set-Status 'Upgrade cancelled at Step 2.' 'WARN'; return
        }

        $newExe = Join-Path $Script:State.UpgradeNewPath 'Deploy-Application.exe'
        Set-Status "UPGRADE Step 2: Installing NEW package…"

        Start-PsExecAsync -DeployExe $newExe -DeploymentType 'Install' -OnComplete {
            param($r)
            Start-PostDeployWorkflow -AppFolder $Script:State.UpgradeNewPath -StageLabel 'UPGRADE (NEW INSTALL)' -OnSuccess {
                Set-Status "Upgrade Complete!" 'OK'
            }
        }
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# HELPER: BULLETPROOF FLAT CARD THEME
# ─────────────────────────────────────────────────────────────────────────────
function Add-CardStyle {
    param([System.Windows.Forms.Panel]$Panel)
    $Panel.BorderStyle = 'None'
    $Panel.BackColor = $Script:CLR.CARD 
    
    $Panel.Add_Paint({
        param($sender, $e)
        try {
            $pen = New-Object System.Drawing.Pen($Script:CLR.BORDER, 1)
            $e.Graphics.DrawRectangle($pen, 0, 0, ($sender.Width - 1), ($sender.Height - 1))
            $pen.Dispose()
        } catch { }
    }.GetNewClosure())
}

# ─────────────────────────────────────────────────────────────────────────────
# HELPER: ROUNDED CORNERS
# ─────────────────────────────────────────────────────────────────────────────
function Add-RoundedCorners {
    param(
        [System.Windows.Forms.Control]$Control,
        [int]$Radius = 5
    )
    
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $Radius * 2
    $path.AddArc(0, 0, $d, $d, 180, 90)
    $path.AddArc($Control.Width - $d, 0, $d, $d, 270, 90)
    $path.AddArc($Control.Width - $d, $Control.Height - $d, $d, $d, 0, 90)
    $path.AddArc(0, $Control.Height - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    
    $Control.Region = New-Object System.Drawing.Region($path)
}

# ─────────────────────────────────────────────────────────────────────────────
# HELPER: CREATE STYLED BUTTON
# ─────────────────────────────────────────────────────────────────────────────
function New-ActionButton {
    param(
        [string]$Text,
        [System.Drawing.Color]$BgColor,
        [System.Drawing.Point]$Location,
        [System.Drawing.Size]$Size,
        [scriptblock]$OnClick
    )
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text      = $Text
    $btn.Location  = $Location
    $btn.Size      = $Size
    $btn.BackColor = $BgColor
    
    $btn.ForeColor = [System.Drawing.Color]::White

    $btn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btn.FlatAppearance.BorderSize = 0
    $btn.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
    $btn.Cursor    = [System.Windows.Forms.Cursors]::Hand
    $btn.Add_Click($OnClick)

    $btn.Tag = $BgColor

    $btn.Add_MouseEnter({
        if ($this.Enabled) {
            $this.BackColor = [System.Drawing.Color]::FromArgb(
                [Math]::Min(255,$this.BackColor.R + 20),
                [Math]::Min(255,$this.BackColor.G + 20),
                [Math]::Min(255,$this.BackColor.B + 20)
            )
        }
    })
    $btn.Add_MouseLeave({ 
        if ($this.Enabled) { $this.BackColor = $this.Tag }
    })

    Add-RoundedCorners -Control $btn -Radius 6

    return $btn
}

# ─────────────────────────────────────────────────────────────────────────────
# MAIN FORM BUILDER
# ─────────────────────────────────────────────────────────────────────────────
function New-MainForm {

    $Script:UI = @{}

    # ── Form ──────────────────────────────────────────────────────────────────
    $form = New-Object System.Windows.Forms.Form
    $form.Text            = $Script:TOOL_TITLE
    $form.Size            = New-Object System.Drawing.Size(900, 780)
    $form.MinimumSize      = New-Object System.Drawing.Size(900, 780)
    $form.StartPosition   = 'CenterScreen'
    $form.BackColor        = $Script:CLR.BG
    $form.ForeColor        = $Script:CLR.FG
    $form.FormBorderStyle = 'Sizable'
    $form.Font            = New-Object System.Drawing.Font('Segoe UI', 9)
    $Script:UI.Form        = $form

    try {
        $iconPath = Join-Path $env:SystemRoot 'System32\imageres.dll'
        if (Test-Path $iconPath) { $form.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon($iconPath) }
    } catch {}

    # ── Header panel ──────────────────────────────────────────────────────────
    $header = New-Object System.Windows.Forms.Panel
    $header.Dock      = 'Top'
    $header.Height    = 72
    $header.BackColor = $Script:CLR.ACCENT 
    $Script:UI.Header = $header

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text      = "  📦  $Script:TOOL_TITLE"
    $lblTitle.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 14)
    $lblTitle.ForeColor = $Script:CLR.TITLE 
    $lblTitle.Location  = New-Object System.Drawing.Point(10, 10)
    $lblTitle.AutoSize  = $true
    $lblTitle.BackColor = [System.Drawing.Color]::Transparent
    $Script:UI.LblTitle = $lblTitle

    $lblSubtitle = New-Object System.Windows.Forms.Label
    $lblSubtitle.Text      = '  PSAppDeployToolkit · PsExec Integration · Packaging Wizard'
    $lblSubtitle.Font      = New-Object System.Drawing.Font('Segoe UI', 9)
    $lblSubtitle.ForeColor = [System.Drawing.Color]::White 
    $lblSubtitle.Location  = New-Object System.Drawing.Point(10, 42)
    $lblSubtitle.AutoSize  = $true
    $lblSubtitle.BackColor = [System.Drawing.Color]::Transparent
    $Script:UI.LblSubtitle = $lblSubtitle

    $btnTheme = New-Object System.Windows.Forms.Button
    $btnTheme.Text = '🌙 Dark Theme'
    $btnTheme.Location = New-Object System.Drawing.Point(746, 22)
    $btnTheme.Size = New-Object System.Drawing.Size(120, 28)
    $btnTheme.BackColor = $Script:CLR.CARD
    $btnTheme.ForeColor = $Script:CLR.FG
    $btnTheme.FlatStyle = 'Flat'
    $btnTheme.FlatAppearance.BorderColor = $Script:CLR.BORDER
    $btnTheme.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
    $btnTheme.Cursor = [System.Windows.Forms.Cursors]::Hand
    
    Add-RoundedCorners -Control $btnTheme -Radius 4

    $btnTheme.Add_Click({ Invoke-ThemeToggle })
    $Script:UI.BtnTheme = $btnTheme

    $header.Controls.AddRange(@($lblTitle, $lblSubtitle, $btnTheme))

    $header.Add_Paint({
        param($s, $e)
        try {
            $pen = New-Object System.Drawing.Pen($Script:CLR.BORDER, 1)
            $e.Graphics.DrawLine($pen, 0, ($s.Height - 1), $s.Width, ($s.Height - 1))
            $pen.Dispose()
        } catch {}
    })

    # ── Package Selection Card ─────────────────────────────────────────────────
    $cardSelect = New-Object System.Windows.Forms.Panel
    $cardSelect.Location  = New-Object System.Drawing.Point(16, 88)
    $cardSelect.Size      = New-Object System.Drawing.Size(850, 100)
    Add-CardStyle -Panel $cardSelect

    $lblSelectTitle = New-Object System.Windows.Forms.Label
    $lblSelectTitle.Text      = 'Step 1  —  Select Application Package Folder'
    $lblSelectTitle.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
    $lblSelectTitle.ForeColor = $Script:CLR.ACCENT
    $lblSelectTitle.Location  = New-Object System.Drawing.Point(16, 12)
    $lblSelectTitle.AutoSize  = $true
    $lblSelectTitle.BackColor = [System.Drawing.Color]::Transparent
    $Script:UI.LblSelectTitle = $lblSelectTitle

    $tbAppFolder = New-Object System.Windows.Forms.TextBox
    $tbAppFolder.Location    = New-Object System.Drawing.Point(16, 42)
    $tbAppFolder.Size        = New-Object System.Drawing.Size(720, 28)
    $tbAppFolder.BackColor    = $Script:CLR.LOG_BG
    $tbAppFolder.ForeColor    = $Script:CLR.FG
    $tbAppFolder.BorderStyle = 'FixedSingle'
    $tbAppFolder.Font        = New-Object System.Drawing.Font('Consolas', 9)
    $tbAppFolder.Text        = 'Browse to [AppName] root folder…'
    $Script:UI.TbAppFolder   = $tbAppFolder

    $btnBrowse = New-Object System.Windows.Forms.Button
    $btnBrowse.Text      = 'Browse…'
    $btnBrowse.Location  = New-Object System.Drawing.Point(746, 41)
    $btnBrowse.Size      = New-Object System.Drawing.Size(86, 28)
    $btnBrowse.BackColor = $Script:CLR.CARD
    $btnBrowse.ForeColor = $Script:CLR.FG
    $btnBrowse.FlatStyle = 'Flat'
    $btnBrowse.FlatAppearance.BorderColor = $Script:CLR.BORDER
    $btnBrowse.Font      = New-Object System.Drawing.Font('Segoe UI', 9)
    $btnBrowse.Cursor    = [System.Windows.Forms.Cursors]::Hand
    
    Add-RoundedCorners -Control $btnBrowse -Radius 4

    $Script:UI.BtnBrowse = $btnBrowse

    $lblValidation = New-Object System.Windows.Forms.Label
    $lblValidation.Text      = '⚠ No folder selected'
    $lblValidation.ForeColor = $Script:CLR.FG_DIM
    $lblValidation.Location  = New-Object System.Drawing.Point(14, 74)
    $lblValidation.AutoSize  = $true
    $lblValidation.BackColor = [System.Drawing.Color]::Transparent
    $lblValidation.Font      = New-Object System.Drawing.Font('Segoe UI', 8)
    $Script:UI.LblValidation = $lblValidation

    $cardSelect.Controls.AddRange(@($lblSelectTitle, $tbAppFolder, $btnBrowse, $lblValidation))

    # ── Action Buttons Card ────────────────────────────────────────────────────
    $cardActions = New-Object System.Windows.Forms.Panel
    $cardActions.Location   = New-Object System.Drawing.Point(16, 204)
    $cardActions.Size       = New-Object System.Drawing.Size(850, 120)
    Add-CardStyle -Panel $cardActions

    $lblActionsTitle = New-Object System.Windows.Forms.Label
    $lblActionsTitle.Text      = 'Step 2  —  Choose an Action'
    $lblActionsTitle.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 10)
    $lblActionsTitle.ForeColor = $Script:CLR.ACCENT
    $lblActionsTitle.Location  = New-Object System.Drawing.Point(16, 12)
    $lblActionsTitle.AutoSize  = $true
    $lblActionsTitle.BackColor = [System.Drawing.Color]::Transparent
    $Script:UI.LblActionsTitle = $lblActionsTitle

    $btnInstall = New-ActionButton '✅  INSTALL' $Script:CLR.BTN_INSTALL `
        (New-Object System.Drawing.Point(16,44)) `
        (New-Object System.Drawing.Size(194,56)) {
            Invoke-Install -AppFolder $Script:State.AppFolder
        }

    $btnUninstall = New-ActionButton '❌  UNINSTALL' $Script:CLR.BTN_UNINST `
        (New-Object System.Drawing.Point(220,44)) `
        (New-Object System.Drawing.Size(194,56)) {
            Invoke-Uninstall -AppFolder $Script:State.AppFolder
        }

    $btnUpgrade = New-ActionButton '🔄  UPGRADE' $Script:CLR.BTN_UPGRADE `
        (New-Object System.Drawing.Point(424,44)) `
        (New-Object System.Drawing.Size(194,56)) {
            Invoke-UpgradeWizard
        }

    $btnCopyQA = New-ActionButton '📋  COPY FILES TO FOLDER' $Script:CLR.BTN_COPY `
        (New-Object System.Drawing.Point(628,44)) `
        (New-Object System.Drawing.Size(204,56)) {
            Show-CopyDialog -AppFolder $Script:State.AppFolder
        }

    $cardActions.Controls.AddRange(@(
        $lblActionsTitle, $btnInstall, $btnUninstall, $btnUpgrade, $btnCopyQA
    ))

    $Script:UI.BtnInstall   = $btnInstall
    $Script:UI.BtnUninstall = $btnUninstall
    $Script:UI.BtnUpgrade   = $btnUpgrade
    $Script:UI.BtnCopyQA    = $btnCopyQA

    $Script:UI.BtnInstall.Enabled   = $false
    $Script:UI.BtnUninstall.Enabled = $false
    $Script:UI.BtnUpgrade.Enabled   = $false
    $Script:UI.BtnCopyQA.Enabled    = $false

    # ── Package Info Card ──────────────────────────────────────────────────────
    $cardInfo = New-Object System.Windows.Forms.Panel
    $cardInfo.Location   = New-Object System.Drawing.Point(16, 340)
    $cardInfo.Size       = New-Object System.Drawing.Size(850, 80)
    Add-CardStyle -Panel $cardInfo

    $lblInfoTitle = New-Object System.Windows.Forms.Label
    $lblInfoTitle.Text      = 'Package Details'
    $lblInfoTitle.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
    $lblInfoTitle.ForeColor = $Script:CLR.FG_DIM
    $lblInfoTitle.Location  = New-Object System.Drawing.Point(16, 10)
    $lblInfoTitle.AutoSize  = $true
    $lblInfoTitle.BackColor = [System.Drawing.Color]::Transparent
    $Script:UI.LblInfoTitle = $lblInfoTitle

    $lblPsExecPath = New-Object System.Windows.Forms.Label
    $lblPsExecPath.Text      = "PsExec: $Script:PSEXEC_PATH"
    $lblPsExecPath.ForeColor = if (Test-Path $Script:PSEXEC_PATH) { $Script:CLR.SUCCESS } else { $Script:CLR.DANGER }
    $lblPsExecPath.Location  = New-Object System.Drawing.Point(16, 32)
    $lblPsExecPath.AutoSize  = $true
    $lblPsExecPath.BackColor = [System.Drawing.Color]::Transparent
    $lblPsExecPath.Font      = New-Object System.Drawing.Font('Consolas', 8)
    $Script:UI.LblPsExecPath = $lblPsExecPath

    $lblDeployExe = New-Object System.Windows.Forms.Label
    $lblDeployExe.Text      = 'Deploy-Application.exe:  (select folder above)'
    $lblDeployExe.ForeColor = $Script:CLR.FG_DIM
    $lblDeployExe.Location  = New-Object System.Drawing.Point(440, 32)
    $lblDeployExe.AutoSize  = $true
    $lblDeployExe.BackColor = [System.Drawing.Color]::Transparent
    $lblDeployExe.Font      = New-Object System.Drawing.Font('Consolas', 8)
    $Script:UI.LblDeployExe = $lblDeployExe

    $cardInfo.Controls.AddRange(@($lblInfoTitle, $lblPsExecPath, $lblDeployExe))

    # ── Log Panel ──────────────────────────────────────────────────────────────
    $cardLog = New-Object System.Windows.Forms.Panel
    $cardLog.Location   = New-Object System.Drawing.Point(16, 436)
    $cardLog.Size       = New-Object System.Drawing.Size(850, 260)
    $cardLog.Anchor     = 'Top,Left,Right,Bottom'
    Add-CardStyle -Panel $cardLog

    $lblLogTitle = New-Object System.Windows.Forms.Label
    $lblLogTitle.Text      = 'Wizard Log'
    $lblLogTitle.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
    $lblLogTitle.ForeColor = $Script:CLR.FG_DIM
    $lblLogTitle.Location  = New-Object System.Drawing.Point(16, 10)
    $lblLogTitle.AutoSize  = $true
    $lblLogTitle.BackColor = [System.Drawing.Color]::Transparent
    $Script:UI.LblLogTitle = $lblLogTitle

    $btnClearLog = New-Object System.Windows.Forms.Button
    $btnClearLog.Text      = 'Clear'
    $btnClearLog.Location  = New-Object System.Drawing.Point(786, 8)
    $btnClearLog.Size      = New-Object System.Drawing.Size(46, 20)
    $btnClearLog.BackColor = $Script:CLR.CARD
    $btnClearLog.ForeColor = $Script:CLR.FG_DIM
    $btnClearLog.FlatStyle = 'Flat'
    $btnClearLog.FlatAppearance.BorderColor = $Script:CLR.BORDER
    $btnClearLog.Font      = New-Object System.Drawing.Font('Segoe UI', 7)
    
    Add-RoundedCorners -Control $btnClearLog -Radius 4

    $Script:UI.BtnClearLog = $btnClearLog

    $logBox = New-Object System.Windows.Forms.RichTextBox
    $logBox.Location     = New-Object System.Drawing.Point(16, 36)
    $logBox.Size         = New-Object System.Drawing.Size(816, 208)
    $logBox.BackColor    = $Script:CLR.LOG_BG  
    $logBox.ForeColor    = $Script:CLR.FG    
    $logBox.Font         = New-Object System.Drawing.Font('Consolas', 8)
    $logBox.ReadOnly     = $true
    $logBox.ScrollBars   = 'Vertical'
    $logBox.BorderStyle  = 'None'
    $logBox.WordWrap     = $false
    $Script:UI.LogBox    = $logBox

    $btnClearLog.Add_Click({ $Script:UI.LogBox.Clear(); $Script:State.LogLines.Clear() })
    $cardLog.Controls.AddRange(@($lblLogTitle, $btnClearLog, $logBox))

    # ── Status Strip ──────────────────────────────────────────────────────────
    $statusPanel = New-Object System.Windows.Forms.Panel
    $statusPanel.Dock      = 'Bottom'
    $statusPanel.Height    = 48
    $statusPanel.BackColor = $Script:CLR.CARD 
    $Script:UI.Footer      = $statusPanel
    
    $statusPanel.Add_Paint({
        param($s, $e)
        try {
            $pen = New-Object System.Drawing.Pen($Script:CLR.BORDER, 1)
            $e.Graphics.DrawLine($pen, 0, 0, $s.Width, 0)
            $pen.Dispose()
        } catch {}
    })

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Location = New-Object System.Drawing.Point(16, 16)
    $progressBar.Size     = New-Object System.Drawing.Size(180, 14)
    $progressBar.Style    = [System.Windows.Forms.ProgressBarStyle]::Blocks
    $progressBar.Value    = 0
    $progressBar.Maximum  = 100
    $Script:UI.ProgressBar = $progressBar

    $statusLabel = New-Object System.Windows.Forms.Label
    $statusLabel.Text         = '● Ready — Select a package folder to begin.'
    $statusLabel.Font         = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $statusLabel.ForeColor    = $Script:CLR.FG_DIM
    $statusLabel.Location     = New-Object System.Drawing.Point(206, 14)
    $statusLabel.AutoSize     = $false
    $statusLabel.Size         = New-Object System.Drawing.Size(650, 20)
    $statusLabel.AutoEllipsis = $true
    $statusLabel.BackColor    = [System.Drawing.Color]::Transparent
    $Script:UI.StatusLabel    = $statusLabel

    $statusPanel.Controls.AddRange(@($progressBar, $statusLabel))

    $Script:UI.Cards = @($cardSelect, $cardActions, $cardInfo, $cardLog)
    $Script:UI.CardLabels = @($lblSelectTitle, $lblValidation, $lblActionsTitle, $lblInfoTitle, $lblPsExecPath, $lblDeployExe, $lblLogTitle)

    # ── Wire up Browse ─────────────────────────────────────────────────────────
    $btnBrowse.Tag = @{
        tbAppFolder   = $tbAppFolder
        lblValidation = $lblValidation
        lblDeployExe  = $lblDeployExe
        cardActions   = $cardActions
    }

    $btnBrowse.Add_Click({
        $refs = $this.Tag 
        
        $fb = New-Object System.Windows.Forms.FolderBrowserDialog
        $fb.Description  = 'Select the [AppName] root folder (must contain Deploy-Application.exe)'
        $fb.ShowNewFolderButton = $false
        
        if (-not [string]::IsNullOrWhiteSpace($Script:State.AppFolder)) {
            $fb.SelectedPath = $Script:State.AppFolder
        }
        
        if ($fb.ShowDialog() -eq 'OK') {
            $selected = $fb.SelectedPath
            $Script:UI.TbAppFolder.Text = $selected

            if (Test-PackageFolder $selected) {
                $Script:State.AppFolder     = $selected
                $Script:State.DeployExePath = Join-Path $selected 'Deploy-Application.exe'
                $appName = Split-Path $selected -Leaf

                $Script:UI.LblValidation.Text      = "✅ Valid: $appName  |  Deploy-Application.exe found"
                $Script:UI.LblValidation.ForeColor = $Script:CLR.SUCCESS
                $Script:UI.LblDeployExe.Text       = "Deploy-Application.exe: $($Script:State.DeployExePath)"
                $Script:UI.LblDeployExe.ForeColor  = $Script:CLR.SUCCESS
                
                $Script:UI.BtnInstall.Enabled   = $true
                $Script:UI.BtnUninstall.Enabled = $false
                $Script:UI.BtnUpgrade.Enabled   = $false
                $Script:UI.BtnCopyQA.Enabled    = $true

                Set-Status "Package loaded: $appName" 'OK'
            } else {
                $Script:State.AppFolder     = ''
                $Script:State.DeployExePath = ''
                $Script:UI.LblValidation.Text      = "❌ Invalid: Deploy-Application.exe not found in selected folder"
                $Script:UI.LblValidation.ForeColor = $Script:CLR.DANGER
                $Script:UI.LblDeployExe.Text       = 'Deploy-Application.exe: NOT FOUND'
                $Script:UI.LblDeployExe.ForeColor  = $Script:CLR.DANGER
                
                $Script:UI.BtnInstall.Enabled   = $false
                $Script:UI.BtnUninstall.Enabled = $false
                $Script:UI.BtnUpgrade.Enabled   = $false
                $Script:UI.BtnCopyQA.Enabled    = $false

                Set-Status 'Invalid package folder – Deploy-Application.exe missing.' 'ERROR'
            }
        }
    })

    $form.Controls.AddRange(@(
        $header, $cardSelect, $cardActions, $cardInfo, $cardLog, $statusPanel
    ))

    Write-WizardLog "PSADT Packaging Wizard started."
    return $form
}

# ─────────────────────────────────────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────
$Script:UI = $null

try {
    $mainForm = New-MainForm
    [void]$mainForm.ShowDialog()
} catch {
    [System.Windows.Forms.MessageBox]::Show(
        ("A fatal error occurred:`n`n$($_.Exception.Message)`n`nAt: $($_.InvocationInfo.PositionMessage)"),
        'Fatal Error',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
    exit 1
} finally {
    if ($Script:UI -and $Script:UI.Form) {
        $Script:UI.Form.Dispose()
    }
}
