#Requires -Version 5.1
<#
.SYNOPSIS
    CITS Self-Service Department Printer Installer (Windows 10/11 64-bit).
.DESCRIPTION
    Reads printers.json from $PSScriptRoot and installs selected network printers
    using native PrintManagement cmdlets and pnputil.exe. Runs safely from a
    read-only CD-ROM without writing any files or logs to $PSScriptRoot.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$Script:ScriptRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Script:ScriptRoot)) {
    $Script:ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
}

$Script:LogFilePath = Join-Path $env:TEMP 'CITS_PrinterSetup.log'
$Script:LogTextBox = $null
$Script:PendingLogLines = New-Object System.Collections.Generic.List[string]
$Script:IsInstalling = $false
$Script:IsCheckingOnlineStatus = $false
$Script:DetailsExpanded = $false
$Script:PendingDefaultPrinterName = $null
$Script:CollapsedClientHeight = 628
$Script:ExpandedClientHeight = 828

function Write-SetupLog {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')]
        [string]$Level = 'INFO'
    )

    $timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $entry = "[$timestamp] [$Level] $Message"

    try {
        [System.IO.File]::AppendAllText(
            $Script:LogFilePath,
            ($entry + [Environment]::NewLine),
            (New-Object System.Text.UTF8Encoding($false))
        )
    }
    catch {
        # Ignore disk log failures to keep setup resilient
    }

    if ($null -ne $Script:LogTextBox -and -not $Script:LogTextBox.IsDisposed) {
        try {
            $Script:LogTextBox.AppendText($entry + [Environment]::NewLine)
        }
        catch {
            # Ignore UI append failures
        }
    }
    else {
        $Script:PendingLogLines.Add($entry)
    }
}

function Load-BitmapNoLock {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ImagePath
    )

    if (-not (Test-Path -LiteralPath $ImagePath -PathType Leaf)) {
        return $null
    }

    $bytes = [System.IO.File]::ReadAllBytes($ImagePath)
    $ms = New-Object System.IO.MemoryStream(, $bytes)
    try {
        $tempBmp = New-Object System.Drawing.Bitmap($ms)
        try {
            return (New-Object System.Drawing.Bitmap($tempBmp))
        }
        finally {
            $tempBmp.Dispose()
        }
    }
    finally {
        $ms.Dispose()
    }
}

function New-PrinterIconBitmap {
    param(
        [int]$Size = 48
    )

    $bmp = New-Object System.Drawing.Bitmap($Size, $Size)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $g.Clear([System.Drawing.Color]::Transparent)

        $s = $Size / 48.0

        # Top paper input sheet
        $paperBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(248, 250, 252))
        $outlinePen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(51, 65, 85), [float][Math]::Max(1.2, 2.0 * $s))
        $topRect = New-Object System.Drawing.RectangleF([float](12 * $s), [float](4 * $s), [float](24 * $s), [float](13 * $s))
        $g.FillRectangle($paperBrush, $topRect)
        $g.DrawRectangle($outlinePen, $topRect.X, $topRect.Y, $topRect.Width, $topRect.Height)

        # Printer main chassis
        $bodyBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(37, 99, 235))
        $bodyDarkBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(30, 64, 175))
        $bodyRect = New-Object System.Drawing.RectangleF([float](5 * $s), [float](16 * $s), [float](38 * $s), [float](19 * $s))
        $g.FillRectangle($bodyBrush, $bodyRect)
        $g.FillRectangle($bodyDarkBrush, [float](5 * $s), [float](29 * $s), [float](38 * $s), [float](6 * $s))
        $g.DrawRectangle($outlinePen, $bodyRect.X, $bodyRect.Y, $bodyRect.Width, $bodyRect.Height)

        # Green ready LED dot on top-right of body
        $ledBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(74, 222, 128))
        $g.FillEllipse($ledBrush, [float](35 * $s), [float](20 * $s), [float](4.5 * $s), [float](4.5 * $s))

        # Front output paper tray & printed page
        $trayRect = New-Object System.Drawing.RectangleF([float](11 * $s), [float](28 * $s), [float](26 * $s), [float](16 * $s))
        $g.FillRectangle($paperBrush, $trayRect)
        $g.DrawRectangle($outlinePen, $trayRect.X, $trayRect.Y, $trayRect.Width, $trayRect.Height)

        $linePen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(148, 163, 184), [float][Math]::Max(1.0, 1.8 * $s))
        $g.DrawLine($linePen, [float](15 * $s), [float](33 * $s), [float](33 * $s), [float](33 * $s))
        $g.DrawLine($linePen, [float](15 * $s), [float](38 * $s), [float](28 * $s), [float](38 * $s))

        $linePen.Dispose()
        $ledBrush.Dispose()
        $bodyDarkBrush.Dispose()
        $bodyBrush.Dispose()
        $outlinePen.Dispose()
        $paperBrush.Dispose()
    }
    finally {
        $g.Dispose()
    }
    return $bmp
}

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-ActiveDefaultPrinterName {
    try {
        $def = Get-CimInstance -ClassName Win32_Printer -Filter 'Default = True' -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($null -ne $def -and -not [string]::IsNullOrWhiteSpace([string]$def.Name)) {
            return [string]$def.Name
        }
    }
    catch {
        # Ignore CIM query failures
    }
    return ''
}

function Get-PrinterInstallStatus {
    param(
        [Parameter(Mandatory = $true)]
        $PrinterConfig,
        [string]$ActiveDefaultName = ''
    )

    $result = [PSCustomObject]@{
        Status = 'Not Installed'
        Detail = 'Printer is not installed on this computer.'
    }

    try {
        $targetName = [string]$PrinterConfig.displayName
        $existingPrinter = Get-Printer -Name $targetName -ErrorAction SilentlyContinue
        if ($null -eq $existingPrinter) {
            return $result
        }

        $port = $null
        if (-not [string]::IsNullOrWhiteSpace($existingPrinter.PortName)) {
            $port = Get-PrinterPort -Name $existingPrinter.PortName -ErrorAction SilentlyContinue
        }

        if ($null -ne $port -and $port.PSObject.Properties['PrinterHostAddress']) {
            $hostAddr = [string]$port.PrinterHostAddress
            if (-not [string]::IsNullOrWhiteSpace($hostAddr) -and $hostAddr.Trim() -eq ([string]$PrinterConfig.ipAddress).Trim()) {
                if (-not [string]::IsNullOrWhiteSpace($ActiveDefaultName) -and $ActiveDefaultName.Equals($targetName, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $result.Status = 'Installed (Default)'
                    $result.Detail = 'Installed and currently set as your Windows default printer.'
                    return $result
                }
                $result.Status = 'Installed'
                $result.Detail = 'Installed and ready to print.'
                return $result
            }
            $result.Status = 'Needs Repair'
            $result.Detail = "Printer queue exists but points to port '$($existingPrinter.PortName)' instead of $($PrinterConfig.ipAddress)."
            return $result
        }

        $result.Status = 'Needs Repair'
        $result.Detail = "Printer queue exists on non-TCP/IP or missing port '$($existingPrinter.PortName)'."
        return $result
    }
    catch {
        $result.Status = 'Not Installed'
        $result.Detail = "Unable to query printer status: $($_.Exception.Message)"
        return $result
    }
}

function Apply-StatusBadgeStyle {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Label]$BadgeLabel,
        [Parameter(Mandatory = $true)]
        [string]$StatusText
    )

    switch ($StatusText) {
        'Installed (Default)' {
            $BadgeLabel.Text = ([char]0x2713 + ' Installed (Default)')
            $BadgeLabel.BackColor = [System.Drawing.Color]::FromArgb(220, 245, 229)
            $BadgeLabel.ForeColor = [System.Drawing.Color]::FromArgb(18, 105, 62)
        }
        'Installed' {
            $BadgeLabel.Text = ([char]0x2713 + ' Installed')
            $BadgeLabel.BackColor = [System.Drawing.Color]::FromArgb(228, 246, 234)
            $BadgeLabel.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
        }
        'Needs Repair' {
            $BadgeLabel.Text = 'Needs Repair'
            $BadgeLabel.BackColor = [System.Drawing.Color]::FromArgb(255, 243, 205)
            $BadgeLabel.ForeColor = [System.Drawing.Color]::FromArgb(148, 92, 0)
        }
        default {
            $BadgeLabel.Text = 'Not Installed'
            $BadgeLabel.BackColor = [System.Drawing.Color]::FromArgb(241, 243, 245)
            $BadgeLabel.ForeColor = [System.Drawing.Color]::FromArgb(88, 96, 104)
        }
    }
}

function Apply-MakeDefaultButtonStyle {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Button]$Button,
        [Parameter(Mandatory = $true)]
        [ValidateSet('Neutral', 'Pending', 'Active')]
        [string]$Mode
    )

    switch ($Mode) {
        'Active' {
            $Button.BackColor = [System.Drawing.Color]::FromArgb(25, 135, 84)
            $Button.ForeColor = [System.Drawing.Color]::White
            $Button.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(20, 108, 67)
            $Button.FlatAppearance.BorderSize = 1
            $Button.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        }
        'Pending' {
            $Button.BackColor = [System.Drawing.Color]::FromArgb(25, 135, 84)
            $Button.ForeColor = [System.Drawing.Color]::White
            $Button.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(20, 108, 67)
            $Button.FlatAppearance.BorderSize = 1
            $Button.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        }
        default {
            $Button.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 250)
            $Button.ForeColor = [System.Drawing.Color]::FromArgb(33, 37, 41)
            $Button.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(196, 202, 210)
            $Button.FlatAppearance.BorderSize = 1
            $Button.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
        }
    }
}

function Apply-OnlineStatusStyle {
    param(
        [Parameter(Mandatory = $true)]
        [System.Windows.Forms.Label]$Label,
        [Parameter(Mandatory = $true)]
        [ValidateSet('Checking', 'Online', 'Offline')]
        [string]$State
    )

    switch ($State) {
        'Online' {
            $Label.Text = ([char]0x25CF + ' Online')
            $Label.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
        }
        'Offline' {
            $Label.Text = ([char]0x25CF + ' Offline')
            $Label.ForeColor = [System.Drawing.Color]::FromArgb(180, 35, 45)
        }
        default {
            $Label.Text = 'Checking...'
            $Label.ForeColor = [System.Drawing.Color]::FromArgb(108, 117, 125)
        }
    }
}

function Test-WiredEthernetConnected {
    try {
        $wiredAdapters = @(Get-NetAdapter -Physical -ErrorAction SilentlyContinue | Where-Object {
            ([string]$_.Status -eq 'Up') -and ([int]$_.NdisPhysicalMedium -eq 14)
        })

        if ($wiredAdapters.Count -eq 0) {
            Write-SetupLog -Message 'Wired Ethernet check: no active physical adapter with NdisPhysicalMedium=14 found.' -Level 'WARN'
            return $false
        }

        foreach ($adapter in $wiredAdapters) {
            $ipv4Addrs = @(Get-NetIPAddress -InterfaceIndex $adapter.ifIndex -AddressFamily IPv4 -ErrorAction SilentlyContinue)
            foreach ($addr in $ipv4Addrs) {
                $ip = [string]$addr.IPAddress
                if (-not [string]::IsNullOrWhiteSpace($ip) -and
                    -not $ip.StartsWith('169.254.') -and
                    $ip -ne '0.0.0.0' -and
                    -not $ip.StartsWith('127.')) {
                    Write-SetupLog -Message "Wired Ethernet check passed: adapter '$($adapter.Name)' has IPv4 $ip."
                    return $true
                }
            }
        }

        Write-SetupLog -Message 'Wired Ethernet check: adapter is Up (medium 14) but lacks a valid non-APIPA IPv4 address.' -Level 'WARN'
        return $false
    }
    catch {
        Write-SetupLog -Message "Wired Ethernet check failed with error: $($_.Exception.Message)" -Level 'WARN'
        return $false
    }
}

function Invoke-StageDriverWithPnpUtil {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InfFullPath
    )

    $guid = [Guid]::NewGuid().ToString('N')
    $stdOutFile = Join-Path $env:TEMP ("cits_pnputil_out_$guid.txt")
    $stdErrFile = Join-Path $env:TEMP ("cits_pnputil_err_$guid.txt")
    $pnputilExe = Join-Path $env:SystemRoot 'System32\pnputil.exe'
    if (-not (Test-Path -LiteralPath $pnputilExe -PathType Leaf)) {
        $pnputilExe = 'pnputil.exe'
    }

    try {
        $quotedInf = '"' + $InfFullPath + '"'
        Write-SetupLog -Message "Executing: pnputil.exe /add-driver $quotedInf"
        $proc = Start-Process -FilePath $pnputilExe `
            -ArgumentList @('/add-driver', $quotedInf) `
            -NoNewWindow `
            -PassThru `
            -RedirectStandardOutput $stdOutFile `
            -RedirectStandardError $stdErrFile

        while (-not $proc.HasExited) {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 100
        }
        $proc.WaitForExit()
        $exitCode = [int]$proc.ExitCode

        if (Test-Path -LiteralPath $stdOutFile -PathType Leaf) {
            $outText = [System.IO.File]::ReadAllText($stdOutFile)
            foreach ($line in ($outText -split "`r?`n")) {
                if (-not [string]::IsNullOrWhiteSpace($line)) {
                    Write-SetupLog -Message ("  [pnputil stdout] " + $line.Trim())
                }
            }
        }

        if (Test-Path -LiteralPath $stdErrFile -PathType Leaf) {
            $errText = [System.IO.File]::ReadAllText($stdErrFile)
            foreach ($line in ($errText -split "`r?`n")) {
                if (-not [string]::IsNullOrWhiteSpace($line)) {
                    Write-SetupLog -Message ("  [pnputil stderr] " + $line.Trim()) -Level 'WARN'
                }
            }
        }

        Write-SetupLog -Message "pnputil.exe exited with code $exitCode."
        if ($exitCode -notin @(0, 259, 3010)) {
            throw "pnputil.exe failed with exit code $exitCode."
        }
    }
    finally {
        foreach ($tmp in @($stdOutFile, $stdErrFile)) {
            if (Test-Path -LiteralPath $tmp -PathType Leaf) {
                Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

function Set-LegacyDefaultPrinter {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PrinterName
    )

    $regPath = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows'
    if (-not (Test-Path -LiteralPath $regPath)) {
        New-Item -Path $regPath -Force | Out-Null
    }
    Set-ItemProperty -Path $regPath -Name 'LegacyDefaultPrinterMode' -Value 1 -Type DWord -Force
    Write-SetupLog -Message 'Disabled Windows auto-managed default printer (LegacyDefaultPrinterMode=1).'

    $wshNetwork = New-Object -ComObject WScript.Network
    try {
        $wshNetwork.SetDefaultPrinter($PrinterName)
    }
    finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshNetwork)
    }
    Write-SetupLog -Message "Set '$PrinterName' as the Windows default printer."
}

function Clear-LegacyDefaultPrinter {
    $regPath = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows'
    if (Test-Path -LiteralPath $regPath) {
        Remove-ItemProperty -Path $regPath -Name 'Device' -ErrorAction SilentlyContinue
        Set-ItemProperty -Path $regPath -Name 'LegacyDefaultPrinterMode' -Value 0 -Type DWord -Force
    }
    Write-SetupLog -Message 'Cleared Windows default printer assignment (Device removed, LegacyDefaultPrinterMode=0).'
}

# -------------------------------------------------------------------------
# Top-Level Protected Startup (Never exit silently when launched hidden)
# -------------------------------------------------------------------------
try {
    Write-SetupLog -Message '=== CITS Self-Service Printer Installer Started ==='
    Write-SetupLog -Message "Script root: $Script:ScriptRoot"

    if (-not (Test-IsAdministrator)) {
        Write-SetupLog -Message 'Installer launched without Administrator privileges.' -Level 'ERROR'
        [System.Windows.Forms.MessageBox]::Show(
            "Administrator privileges are required to install printer drivers.`r`n`r`nPlease close this message and double-click 'Double_Click_To_Install_Printers.cmd' on the CD.",
            'CITS Printer Setup - Administrator Required',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        exit 1
    }

    $configPath = Join-Path $Script:ScriptRoot 'printers.json'
    if (-not (Test-Path -LiteralPath $configPath -PathType Leaf)) {
        Write-SetupLog -Message "Configuration file missing: $configPath" -Level 'ERROR'
        [System.Windows.Forms.MessageBox]::Show(
            "Required setup file 'printers.json' was not found on this CD.`r`nPlease contact CITS for assistance.",
            'CITS Printer Setup - Missing Files',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
        exit 1
    }

    $jsonRaw = [System.IO.File]::ReadAllText($configPath, [System.Text.Encoding]::UTF8)
    $Config = $jsonRaw | ConvertFrom-Json

    $Printers = @()
    if ($null -ne $Config -and $Config.PSObject.Properties['printers']) {
        $Printers = @($Config.printers | Where-Object { $null -ne $_ })
    }

    if ($Printers.Count -eq 0) {
        Write-SetupLog -Message 'No printers are defined in printers.json.' -Level 'ERROR'
        [System.Windows.Forms.MessageBox]::Show(
            "No printers are listed in this CD's configuration. Please contact CITS.",
            'CITS Printer Setup - No Printers Configured',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        exit 1
    }

    $ItUnitTitle = if ($Config.PSObject.Properties['itUnitTitle'] -and -not [string]::IsNullOrWhiteSpace([string]$Config.itUnitTitle)) {
        [string]$Config.itUnitTitle
    }
    else {
        'Centre for IT Services (CITS) - University of Sri Jayewardenepura'
    }

    $DepartmentName = if ($Config.PSObject.Properties['department'] -and -not [string]::IsNullOrWhiteSpace([string]$Config.department)) {
        [string]$Config.department
    }
    else {
        'Department Printer Setup'
    }

    Write-SetupLog -Message "Loaded configuration for '$DepartmentName' ($($Printers.Count) printer(s))."

    # ---------------------------------------------------------------------
    # Build Senior-Friendly WinForms GUI
    # ---------------------------------------------------------------------
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "CITS Printer Setup - $DepartmentName"
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $form.BackColor = [System.Drawing.Color]::White
    $form.ForeColor = [System.Drawing.Color]::FromArgb(26, 30, 36)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedSingle
    $form.MaximizeBox = $false
    $form.ClientSize = New-Object System.Drawing.Size(880, $Script:CollapsedClientHeight)

    $printerIconBmp = New-PrinterIconBitmap -Size 32
    $printerFormIcon = [System.Drawing.Icon]::FromHandle($printerIconBmp.GetHicon())
    $form.Icon = $printerFormIcon
    $printerCardBitmap = New-PrinterIconBitmap -Size 48
    $printerHeaderBitmap = $null
    $headerIconPath = Join-Path $Script:ScriptRoot 'printer_icon.png'
    try {
        $printerHeaderBitmap = Load-BitmapNoLock -ImagePath $headerIconPath
    }
    catch {
        Write-SetupLog -Message "Failed to load printer_icon.png: $($_.Exception.Message)" -Level 'WARN'
    }
    if ($null -eq $printerHeaderBitmap) {
        $printerHeaderBitmap = New-PrinterIconBitmap -Size 64
    }

    $toolTip = New-Object System.Windows.Forms.ToolTip
    $toolTip.AutoPopDelay = 8000
    $toolTip.InitialDelay = 300

    # Header Banner
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Location = New-Object System.Drawing.Point(0, 0)
    $pnlHeader.Size = New-Object System.Drawing.Size(880, 96)
    $pnlHeader.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 251)
    $pnlHeader.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlHeader.Add_Paint({
        param($s, $e)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(222, 226, 232), 1)
        try {
            $e.Graphics.DrawLine($pen, 0, $s.Height - 1, $s.Width, $s.Height - 1)
        }
        finally {
            $pen.Dispose()
        }
    })
    $form.Controls.Add($pnlHeader)

    $picLogo = New-Object System.Windows.Forms.PictureBox
    $picLogo.Location = New-Object System.Drawing.Point(22, 20)
    $picLogo.Size = New-Object System.Drawing.Size(56, 56)
    $picLogo.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $picLogo.BackColor = [System.Drawing.Color]::Transparent
    $pnlHeader.Controls.Add($picLogo)

    $logoBitmap = $null
    $logoPath = Join-Path $Script:ScriptRoot 'logo.png'
    try {
        $logoBitmap = Load-BitmapNoLock -ImagePath $logoPath
    }
    catch {
        Write-SetupLog -Message "Failed to load logo.png: $($_.Exception.Message)" -Level 'WARN'
    }

    $titleLeft = 92
    if ($null -ne $logoBitmap) {
        $picLogo.Image = $logoBitmap
        $picLogo.Visible = $true
    }
    else {
        $picLogo.Visible = $false
        $titleLeft = 22
    }

    $titleMaxWidth = 788 - $titleLeft
    $picHeaderPrinter = New-Object System.Windows.Forms.PictureBox
    $picHeaderPrinter.Location = New-Object System.Drawing.Point(802, 20)
    $picHeaderPrinter.Size = New-Object System.Drawing.Size(56, 56)
    $picHeaderPrinter.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $picHeaderPrinter.BackColor = [System.Drawing.Color]::Transparent
    $picHeaderPrinter.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $picHeaderPrinter.Image = $printerHeaderBitmap
    $pnlHeader.Controls.Add($picHeaderPrinter)
    $lblItUnit = New-Object System.Windows.Forms.Label
    $lblItUnit.Location = New-Object System.Drawing.Point($titleLeft, 16)
    $lblItUnit.Size = New-Object System.Drawing.Size($titleMaxWidth, 24)
    $lblItUnit.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $lblItUnit.Text = $ItUnitTitle
    $lblItUnit.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblItUnit.ForeColor = [System.Drawing.Color]::FromArgb(90, 98, 106)
    $lblItUnit.AutoEllipsis = $true
    $pnlHeader.Controls.Add($lblItUnit)

    $lblDepartment = New-Object System.Windows.Forms.Label
    $lblDepartment.Location = New-Object System.Drawing.Point($titleLeft, 42)
    $lblDepartment.Size = New-Object System.Drawing.Size($titleMaxWidth, 38)
    $lblDepartment.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $lblDepartment.Text = $DepartmentName
    $lblDepartment.Font = New-Object System.Drawing.Font('Segoe UI', 15, [System.Drawing.FontStyle]::Bold)
    $lblDepartment.ForeColor = [System.Drawing.Color]::FromArgb(20, 24, 30)
    $lblDepartment.AutoEllipsis = $true
    $pnlHeader.Controls.Add($lblDepartment)

    # Instruction Line
    $lblInstruction = New-Object System.Windows.Forms.Label
    $lblInstruction.Location = New-Object System.Drawing.Point(22, 110)
    $lblInstruction.Size = New-Object System.Drawing.Size(836, 26)
    $lblInstruction.Text = "Click 'Install' next to the printer you want to set up on this computer."
    $lblInstruction.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $lblInstruction.ForeColor = [System.Drawing.Color]::FromArgb(45, 52, 62)
    $form.Controls.Add($lblInstruction)

    # Scrollable Printer Cards Container
    $pnlPrinterList = New-Object System.Windows.Forms.Panel
    $pnlPrinterList.Location = New-Object System.Drawing.Point(22, 144)
    $pnlPrinterList.Size = New-Object System.Drawing.Size(836, 304)
    $pnlPrinterList.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
    $pnlPrinterList.AutoScroll = $true
    $pnlPrinterList.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $form.Controls.Add($pnlPrinterList)

    $Script:PrinterRows = New-Object System.Collections.Generic.List[PSCustomObject]
    $cardWidth = 812
    if ($Printers.Count -gt 3) {
        $cardWidth = 794
    }

    function Refresh-AllPrinterRows {
        $activeDefault = Get-ActiveDefaultPrinterName
        foreach ($row in $Script:PrinterRows) {
            $pName = [string]$row.Config.displayName
            $st = Get-PrinterInstallStatus -PrinterConfig $row.Config -ActiveDefaultName $activeDefault
            $row.CurrentStatus = $st.Status

            Apply-StatusBadgeStyle -BadgeLabel $row.StatusBadge -StatusText $st.Status
            $toolTip.SetToolTip($row.StatusBadge, $st.Detail)

            switch ($st.Status) {
                'Installed (Default)' {
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)
                    Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Active'
                    $row.InstallButton.Text = 'Repair'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
                'Installed' {
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)
                    Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Neutral'
                    $row.InstallButton.Text = 'Repair'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
                'Needs Repair' {
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                        $Script:PendingDefaultPrinterName.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Pending'
                    }
                    else {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Neutral'
                    }
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)
                    $row.InstallButton.Text = 'Repair'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
                default {
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                        $Script:PendingDefaultPrinterName.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Pending'
                    }
                    else {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Neutral'
                    }
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)
                    $row.InstallButton.Text = 'Install'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
            }
        }
    }

    $yCursor = 12
    foreach ($printer in $Printers) {
        $card = New-Object System.Windows.Forms.Panel
        $card.Location = New-Object System.Drawing.Point(12, $yCursor)
        $card.Size = New-Object System.Drawing.Size($cardWidth, 96)
        $card.BackColor = [System.Drawing.Color]::White
        $card.Add_Paint({
            param($s, $e)
            $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(218, 223, 230), 1)
            try {
                $e.Graphics.DrawRectangle($pen, 0, 0, $s.Width - 1, $s.Height - 1)
            }
            finally {
                $pen.Dispose()
            }
        })

        $picPrinter = New-Object System.Windows.Forms.PictureBox
        $picPrinter.Location = New-Object System.Drawing.Point(18, 31)
        $picPrinter.Size = New-Object System.Drawing.Size(34, 34)
        $picPrinter.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
        $picPrinter.BackColor = [System.Drawing.Color]::Transparent
        $picPrinter.Image = $printerCardBitmap
        $card.Controls.Add($picPrinter)

        $lblName = New-Object System.Windows.Forms.Label
        $lblName.Location = New-Object System.Drawing.Point(64, 10)
        $lblName.Size = New-Object System.Drawing.Size(($cardWidth - 504), 28)
        $lblName.Text = [string]$printer.displayName
        $lblName.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
        $lblName.ForeColor = [System.Drawing.Color]::FromArgb(20, 24, 30)
        $lblName.BackColor = [System.Drawing.Color]::Transparent
        $lblName.AutoEllipsis = $true
        $card.Controls.Add($lblName)

        $lblSub = New-Object System.Windows.Forms.Label
        $lblSub.Location = New-Object System.Drawing.Point(64, 40)
        $lblSub.Size = New-Object System.Drawing.Size(($cardWidth - 504), 22)
        $lblSub.Text = [string]$printer.modelLabel
        $lblSub.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
        $lblSub.ForeColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
        $lblSub.BackColor = [System.Drawing.Color]::Transparent
        $lblSub.AutoEllipsis = $true
        $card.Controls.Add($lblSub)

        $lblIp = New-Object System.Windows.Forms.Label
        $lblIp.Location = New-Object System.Drawing.Point(64, 64)
        $lblIp.Size = New-Object System.Drawing.Size(155, 22)
        $lblIp.Text = "IP: $($printer.ipAddress)"
        $lblIp.Font = New-Object System.Drawing.Font('Segoe UI', 9)
        $lblIp.ForeColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
        $lblIp.BackColor = [System.Drawing.Color]::Transparent
        $lblIp.AutoEllipsis = $true
        $card.Controls.Add($lblIp)

        $lblOnline = New-Object System.Windows.Forms.Label
        $lblOnline.Location = New-Object System.Drawing.Point(224, 63)
        $lblOnline.Size = New-Object System.Drawing.Size(106, 24)
        $lblOnline.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        $lblOnline.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
        $lblOnline.BackColor = [System.Drawing.Color]::Transparent
        $lblOnline.Cursor = [System.Windows.Forms.Cursors]::Hand
        Apply-OnlineStatusStyle -Label $lblOnline -State 'Checking'
        $toolTip.SetToolTip($lblOnline, 'Shows whether this printer is reachable on the network. Click to refresh.')
        $card.Controls.Add($lblOnline)

        $lblStatus = New-Object System.Windows.Forms.Label
        $lblStatus.Location = New-Object System.Drawing.Point(($cardWidth - 430), 30)
        $lblStatus.Size = New-Object System.Drawing.Size(164, 36)
        $lblStatus.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        $lblStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        $card.Controls.Add($lblStatus)

        $btnMakeDefault = New-Object System.Windows.Forms.Button
        $btnMakeDefault.Location = New-Object System.Drawing.Point(($cardWidth - 256), 30)
        $btnMakeDefault.Size = New-Object System.Drawing.Size(136, 36)
        $btnMakeDefault.Text = 'Default Printer'
        $btnMakeDefault.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnMakeDefault.Cursor = [System.Windows.Forms.Cursors]::Hand
        Apply-MakeDefaultButtonStyle -Button $btnMakeDefault -Mode 'Neutral'
        $btnMakeDefault.Add_Paint({
            param($s, $e)
            if (-not $s.Enabled -and $s.BackColor.R -eq 25 -and $s.BackColor.G -eq 135) {
                $bgBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(25, 135, 84))
                $borderPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(20, 108, 67), 1)
                try {
                    $e.Graphics.FillRectangle($bgBrush, $s.ClientRectangle)
                    $e.Graphics.DrawRectangle($borderPen, 0, 0, $s.Width - 1, $s.Height - 1)
                    $flags = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter
                    [System.Windows.Forms.TextRenderer]::DrawText($e.Graphics, $s.Text, $s.Font, $s.ClientRectangle, [System.Drawing.Color]::White, $flags)
                }
                finally {
                    $borderPen.Dispose()
                    $bgBrush.Dispose()
                }
            }
        })
        $card.Controls.Add($btnMakeDefault)

        $btnCardInstall = New-Object System.Windows.Forms.Button
        $btnCardInstall.Location = New-Object System.Drawing.Point(($cardWidth - 112), 30)
        $btnCardInstall.Size = New-Object System.Drawing.Size(100, 36)
        $btnCardInstall.Text = 'Install'
        $btnCardInstall.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        $btnCardInstall.BackColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
        $btnCardInstall.ForeColor = [System.Drawing.Color]::White
        $btnCardInstall.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnCardInstall.FlatAppearance.BorderSize = 0
        $btnCardInstall.Cursor = [System.Windows.Forms.Cursors]::Hand
        $card.Controls.Add($btnCardInstall)

        $rowObj = [PSCustomObject]@{
            Config            = $printer
            Card              = $card
            StatusBadge       = $lblStatus
            OnlineLabel       = $lblOnline
            MakeDefaultButton = $btnMakeDefault
            InstallButton     = $btnCardInstall
            CurrentStatus     = 'Not Installed'
        }

        $card.Tag = $rowObj
        $lblOnline.Tag = $rowObj
        $btnMakeDefault.Tag = $rowObj
        $btnCardInstall.Tag = $rowObj

        $lblOnline.Add_Click({
            Refresh-AllPrintersOnlineStatus
        })

        # Default Printer toggle button handler
        $btnMakeDefault.Add_Click({
            param($sender, $e)
            if ($Script:IsInstalling) { return }
            $r = $sender.Tag
            if ($null -eq $r) { return }
            $pName = [string]$r.Config.displayName

            if ($r.CurrentStatus -eq 'Installed (Default)') {
                try {
                    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
                    $Script:PendingDefaultPrinterName = $null
                    Clear-LegacyDefaultPrinter
                    Refresh-AllPrinterRows
                    $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
                    $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
                    $lblProgressStatus.Text = "$pName is no longer set as your default printer."
                }
                catch {
                    Write-SetupLog -Message "Failed to clear default printer '$pName': $($_.Exception.Message)" -Level 'ERROR'
                    [System.Windows.Forms.MessageBox]::Show(
                        "Could not clear default printer setting:`r`n$($_.Exception.Message)",
                        'Default Printer Error',
                        [System.Windows.Forms.MessageBoxButtons]::OK,
                        [System.Windows.Forms.MessageBoxIcon]::Error
                    ) | Out-Null
                }
                finally {
                    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
                }
            }
            elseif ($r.CurrentStatus -eq 'Installed') {
                try {
                    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
                    $Script:PendingDefaultPrinterName = $null
                    Set-LegacyDefaultPrinter -PrinterName $pName
                    Refresh-AllPrinterRows
                    $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(228, 246, 234)
                    $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
                    $lblProgressStatus.Text = "$pName is now set as your default printer."
                }
                catch {
                    Write-SetupLog -Message "Failed to set '$pName' as default: $($_.Exception.Message)" -Level 'ERROR'
                    [System.Windows.Forms.MessageBox]::Show(
                        "Could not set '$pName' as your default printer:`r`n$($_.Exception.Message)",
                        'Default Printer Error',
                        [System.Windows.Forms.MessageBoxButtons]::OK,
                        [System.Windows.Forms.MessageBoxIcon]::Error
                    ) | Out-Null
                }
                finally {
                    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
                }
            }
            elseif ($r.CurrentStatus -in @('Not Installed', 'Needs Repair')) {
                if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                    $Script:PendingDefaultPrinterName.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $Script:PendingDefaultPrinterName = $null
                }
                else {
                    $Script:PendingDefaultPrinterName = $pName
                }
                Refresh-AllPrinterRows
            }
        })

        # Per-card Install button handler
        $btnCardInstall.Add_Click({
            param($sender, $e)
            if ($Script:IsInstalling) { return }
            $r = $sender.Tag
            if ($null -ne $r) {
                Invoke-InstallSinglePrinter -Row $r
            }
        })

        $pnlPrinterList.Controls.Add($card)
        $Script:PrinterRows.Add($rowObj)
        $yCursor += 106
    }

    Refresh-AllPrinterRows

    function Refresh-AllPrintersOnlineStatus {
        if ($Script:IsCheckingOnlineStatus -or $form.IsDisposed) {
            return
        }
        $Script:IsCheckingOnlineStatus = $true
        try {
            foreach ($row in $Script:PrinterRows) {
                Apply-OnlineStatusStyle -Label $row.OnlineLabel -State 'Checking'
            }
            [System.Windows.Forms.Application]::DoEvents()

            $ipStatusMap = New-Object 'System.Collections.Generic.Dictionary[string, bool]' ([System.StringComparer]::OrdinalIgnoreCase)
            $probes = New-Object System.Collections.Generic.List[PSCustomObject]

            foreach ($row in $Script:PrinterRows) {
                $ip = ([string]$row.Config.ipAddress).Trim()
                if (-not [string]::IsNullOrWhiteSpace($ip) -and -not $ipStatusMap.ContainsKey($ip)) {
                    $ipStatusMap[$ip] = $false
                    $client = New-Object System.Net.Sockets.TcpClient
                    $async = $null
                    try {
                        $async = $client.BeginConnect($ip, 9100, $null, $null)
                    }
                    catch {
                        $async = $null
                    }
                    $probes.Add([PSCustomObject]@{
                        IP     = $ip
                        Client = $client
                        Async  = $async
                    })
                }
            }

            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            while ($sw.ElapsedMilliseconds -lt 800) {
                $allDone = $true
                foreach ($probe in $probes) {
                    if ($null -ne $probe.Async -and -not $probe.Async.IsCompleted) {
                        $allDone = $false
                        break
                    }
                }
                if ($allDone) { break }
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 25
            }
            $sw.Stop()

            foreach ($probe in $probes) {
                $isUp = $false
                try {
                    if ($null -ne $probe.Async -and $probe.Async.IsCompleted) {
                        $probe.Client.EndConnect($probe.Async)
                        $isUp = [bool]$probe.Client.Connected
                    }
                }
                catch {
                    $isUp = $false
                }
                finally {
                    try { $probe.Client.Close() } catch {}
                    try { $probe.Client.Dispose() } catch {}
                }
                $ipStatusMap[$probe.IP] = $isUp
            }

            foreach ($row in $Script:PrinterRows) {
                $ip = ([string]$row.Config.ipAddress).Trim()
                $online = ($ipStatusMap.ContainsKey($ip) -and $ipStatusMap[$ip])
                $stateName = if ($online) { 'Online' } else { 'Offline' }
                Apply-OnlineStatusStyle -Label $row.OnlineLabel -State $stateName
                Write-SetupLog -Message "Printer status [$($row.Config.displayName)]: $stateName"
            }
        }
        finally {
            $Script:IsCheckingOnlineStatus = $false
        }
    }

    $form.Add_Shown({
        Refresh-AllPrintersOnlineStatus
    })

    # Status Banner & Progress Bar
    $pnlStatus = New-Object System.Windows.Forms.Panel
    $pnlStatus.Location = New-Object System.Drawing.Point(22, 460)
    $pnlStatus.Size = New-Object System.Drawing.Size(836, 90)
    $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
    $pnlStatus.Add_Paint({
        param($s, $e)
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(218, 223, 230), 1)
        try {
            $e.Graphics.DrawRectangle($pen, 0, 0, $s.Width - 1, $s.Height - 1)
        }
        finally {
            $pen.Dispose()
        }
    })
    $form.Controls.Add($pnlStatus)

    $lblProgressStatus = New-Object System.Windows.Forms.Label
    $lblProgressStatus.Location = New-Object System.Drawing.Point(16, 10)
    $lblProgressStatus.Size = New-Object System.Drawing.Size(804, 44)
    $lblProgressStatus.Text = "Ready. Click 'Install' on a printer above to begin."
    $lblProgressStatus.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
    $pnlStatus.Controls.Add($lblProgressStatus)

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Location = New-Object System.Drawing.Point(16, 60)
    $progressBar.Size = New-Object System.Drawing.Size(804, 16)
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $progressBar.Value = 0
    $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $pnlStatus.Controls.Add($progressBar)

    # Bottom Bar
    $lnkTechnicianLog = New-Object System.Windows.Forms.LinkLabel
    $lnkTechnicianLog.Location = New-Object System.Drawing.Point(22, 574)
    $lnkTechnicianLog.Size = New-Object System.Drawing.Size(160, 24)
    $lnkTechnicianLog.Text = 'Technician Log'
    $lnkTechnicianLog.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
    $lnkTechnicianLog.LinkColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
    $lnkTechnicianLog.ActiveLinkColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
    $form.Controls.Add($lnkTechnicianLog)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Location = New-Object System.Drawing.Point(748, 564)
    $btnClose.Size = New-Object System.Drawing.Size(110, 42)
    $btnClose.Text = 'Close'
    $btnClose.Font = New-Object System.Drawing.Font('Segoe UI', 11)
    $btnClose.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $btnClose.Add_Click({ $form.Close() })
    $form.Controls.Add($btnClose)

    # Collapsible Technician Log Panel
    $pnlDetails = New-Object System.Windows.Forms.Panel
    $pnlDetails.Location = New-Object System.Drawing.Point(22, 624)
    $pnlDetails.Size = New-Object System.Drawing.Size(836, 192)
    $pnlDetails.Visible = $false
    $form.Controls.Add($pnlDetails)

    $lblLogTitle = New-Object System.Windows.Forms.Label
    $lblLogTitle.Location = New-Object System.Drawing.Point(0, 4)
    $lblLogTitle.Size = New-Object System.Drawing.Size(660, 22)
    $lblLogTitle.Text = "Technician Log (Saved to $Script:LogFilePath)"
    $lblLogTitle.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $lblLogTitle.ForeColor = [System.Drawing.Color]::FromArgb(80, 88, 98)
    $lblLogTitle.AutoEllipsis = $true
    $pnlDetails.Controls.Add($lblLogTitle)

    $btnCopyLog = New-Object System.Windows.Forms.Button
    $btnCopyLog.Location = New-Object System.Drawing.Point(716, 0)
    $btnCopyLog.Size = New-Object System.Drawing.Size(120, 28)
    $btnCopyLog.Text = 'Copy Log'
    $btnCopyLog.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $btnCopyLog.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $pnlDetails.Controls.Add($btnCopyLog)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Location = New-Object System.Drawing.Point(0, 34)
    $txtLog.Size = New-Object System.Drawing.Size(836, 156)
    $txtLog.Multiline = $true
    $txtLog.ReadOnly = $true
    $txtLog.ScrollBars = [System.Windows.Forms.ScrollBars]::Both
    $txtLog.WordWrap = $false
    $txtLog.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 250)
    $txtLog.ForeColor = [System.Drawing.Color]::FromArgb(33, 37, 41)
    $txtLog.Font = New-Object System.Drawing.Font('Consolas', 8.5)
    $pnlDetails.Controls.Add($txtLog)

    $Script:LogTextBox = $txtLog
    if ($Script:PendingLogLines.Count -gt 0) {
        $txtLog.AppendText(($Script:PendingLogLines -join [Environment]::NewLine) + [Environment]::NewLine)
        $Script:PendingLogLines.Clear()
    }

    $btnCopyLog.Add_Click({
        try {
            if (-not [string]::IsNullOrEmpty($txtLog.Text)) {
                [System.Windows.Forms.Clipboard]::SetText($txtLog.Text)
                $btnCopyLog.Text = 'Copied!'
                $timer = New-Object System.Windows.Forms.Timer
                $timer.Interval = 1500
                $timer.Add_Tick({
                    param($t, $args)
                    $t.Stop()
                    $t.Dispose()
                    if (-not $btnCopyLog.IsDisposed) {
                        $btnCopyLog.Text = 'Copy Log'
                    }
                })
                $timer.Start()
            }
        }
        catch {
            Write-SetupLog -Message "Failed to copy log to clipboard: $($_.Exception.Message)" -Level 'WARN'
        }
    })

    $lnkTechnicianLog.Add_LinkClicked({
        $scaleFactor = 1.0
        if ($form.CurrentAutoScaleDimensions.Height -gt 0 -and $form.AutoScaleDimensions.Height -gt 0) {
            $scaleFactor = $form.CurrentAutoScaleDimensions.Height / $form.AutoScaleDimensions.Height
        }

        if (-not $Script:DetailsExpanded) {
            $Script:DetailsExpanded = $true
            $pnlDetails.Visible = $true
            $targetHeight = [int][Math]::Round($Script:ExpandedClientHeight * $scaleFactor)
            $maxHeight = [System.Windows.Forms.Screen]::FromControl($form).WorkingArea.Height - 40
            if ($targetHeight -gt $maxHeight) { $targetHeight = $maxHeight }
            $form.ClientSize = New-Object System.Drawing.Size($form.ClientSize.Width, $targetHeight)
            $lnkTechnicianLog.Text = 'Hide Technician Log'
        }
        else {
            $Script:DetailsExpanded = $false
            $pnlDetails.Visible = $false
            $targetHeight = [int][Math]::Round($Script:CollapsedClientHeight * $scaleFactor)
            $form.ClientSize = New-Object System.Drawing.Size($form.ClientSize.Width, $targetHeight)
            $lnkTechnicianLog.Text = 'Technician Log'
        }
    })

    function Set-ControlsEnabledDuringInstall {
        param([bool]$Enabled)

        $btnClose.Enabled = $Enabled
        foreach ($row in $Script:PrinterRows) {
            if (-not $Enabled) {
                $row.MakeDefaultButton.Enabled = $false
                $row.InstallButton.Enabled = $false
            }
        }
        if ($Enabled) {
            Refresh-AllPrinterRows
        }
    }

    # ---------------------------------------------------------------------
    # Installation Engine (Single Printer)
    # ---------------------------------------------------------------------
    function Invoke-InstallSinglePrinter {
        param(
            [Parameter(Mandatory = $true)]
            $Row
        )

        if ($Script:IsInstalling) { return }

        # Wired Ethernet check (warning prompt, not hard block)
        if (-not (Test-WiredEthernetConnected)) {
            $lanAnswer = [System.Windows.Forms.MessageBox]::Show(
                "No active wired Ethernet (LAN) connection was detected on this computer. Department printers normally require a wired LAN cable to print.`r`n`r`nDo you still want to proceed with the installation anyway?",
                'Wired Network Not Detected',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            if ($lanAnswer -ne [System.Windows.Forms.DialogResult]::Yes) {
                Write-SetupLog -Message 'User cancelled installation after wired Ethernet warning.'
                return
            }
            Write-SetupLog -Message 'User chose to proceed without an active wired Ethernet connection.' -Level 'WARN'
        }

        $Script:IsInstalling = $true
        Set-ControlsEnabledDuringInstall -Enabled $false
        $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
        $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
        $progressBar.Value = 0

        $p = $Row.Config
        $pName = [string]$p.displayName
        $pIp = ([string]$p.ipAddress).Trim()
        $pDriver = [string]$p.driverName
        $a4Applied = $true
        $installSucceeded = $false

        try {
            # Ensure Print Spooler service is running
            $lblProgressStatus.Text = 'Checking Windows Print Spooler service...'
            [System.Windows.Forms.Application]::DoEvents()

            $spooler = Get-Service -Name 'Spooler' -ErrorAction Stop
            if ($spooler.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                Write-SetupLog -Message "Print Spooler service is '$($spooler.Status)'. Starting Spooler..."
                $lblProgressStatus.Text = 'Starting Windows Print Spooler service...'
                [System.Windows.Forms.Application]::DoEvents()
                Start-Service -Name 'Spooler' -ErrorAction Stop
                $spooler.WaitForStatus([System.ServiceProcess.ServiceControllerStatus]::Running, [TimeSpan]::FromSeconds(15))
            }
            Write-SetupLog -Message 'Print Spooler service is Running.'

            Write-SetupLog -Message '------------------------------------------------------------'
            Write-SetupLog -Message "Installing: $pName ($($p.modelLabel), IP: $pIp)"

            # 1. Verify INF file relative to $PSScriptRoot
            $infRelative = ([string]$p.infRelativePath).TrimStart('\', '/')
            $infFullPath = Join-Path $Script:ScriptRoot $infRelative
            if (-not (Test-Path -LiteralPath $infFullPath -PathType Leaf)) {
                throw "Driver INF file not found: $infFullPath"
            }

            # 2. Stage driver with pnputil.exe
            $lblProgressStatus.Text = "Step 1 of 4: Staging driver files for $pName..."
            $progressBar.Value = 20
            [System.Windows.Forms.Application]::DoEvents()
            Invoke-StageDriverWithPnpUtil -InfFullPath $infFullPath

            # 3. Register printer driver
            $lblProgressStatus.Text = "Step 2 of 4: Registering driver for $pName..."
            $progressBar.Value = 42
            [System.Windows.Forms.Application]::DoEvents()
            Write-SetupLog -Message "Registering printer driver '$pDriver'..."
            Add-PrinterDriver -Name $pDriver -ErrorAction Stop

            # 4. Configure Static TCP/IP Port (SNMP disabled by omission)
            $portName = "IP_$pIp"
            $lblProgressStatus.Text = "Step 3 of 4: Configuring network port for $pName..."
            $progressBar.Value = 62
            [System.Windows.Forms.Application]::DoEvents()

            $existingPort = Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue
            if ($null -eq $existingPort) {
                Write-SetupLog -Message "Creating TCP/IP port '$portName' -> ${pIp}:9100 (SNMP disabled by omission)..."
                Add-PrinterPort -Name $portName -PrinterHostAddress $pIp -PortNumber 9100 -ErrorAction Stop
            }
            else {
                Write-SetupLog -Message "Port '$portName' already exists."
            }

            # 5. Replace/Create queue safely (exact-name isolation + pending-deletion poll)
            $lblProgressStatus.Text = "Step 4 of 4: Setting up $pName..."
            $progressBar.Value = 80
            [System.Windows.Forms.Application]::DoEvents()

            $existingQueue = Get-Printer -Name $pName -ErrorAction SilentlyContinue
            if ($null -ne $existingQueue) {
                Write-SetupLog -Message "Existing queue '$pName' found. Clearing jobs ONLY for '$pName' and removing queue..."
                Get-PrintJob -PrinterName $pName -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
                Remove-Printer -Name $pName -ErrorAction Stop

                $delSw = [System.Diagnostics.Stopwatch]::StartNew()
                while ($delSw.ElapsedMilliseconds -lt 5000) {
                    $checkQueue = Get-Printer -Name $pName -ErrorAction SilentlyContinue
                    if ($null -eq $checkQueue) {
                        break
                    }
                    [System.Windows.Forms.Application]::DoEvents()
                    Start-Sleep -Milliseconds 250
                }
                $delSw.Stop()
                if ($null -ne (Get-Printer -Name $pName -ErrorAction SilentlyContinue)) {
                    Write-SetupLog -Message "Timed out waiting for Spooler to clear '$pName'; attempting Add-Printer anyway." -Level 'WARN'
                }
            }

            Write-SetupLog -Message "Adding printer queue '$pName' (Driver='$pDriver', Port='$portName')..."
            Add-Printer -Name $pName -DriverName $pDriver -PortName $portName -ErrorAction Stop

            # 6. Force A4 paper size as default (truthful reporting)
            try {
                Set-PrintConfiguration -PrinterName $pName -PaperSize A4 -ErrorAction Stop
                Write-SetupLog -Message "Configured default paper size to A4 for '$pName'."
            }
            catch {
                $a4Applied = $false
                Write-SetupLog -Message "Could not force A4 paper size on '$pName' (driver may use custom forms): $($_.Exception.Message)" -Level 'WARN'
            }

            # 7. Apply pending default if requested for this printer
            if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                $Script:PendingDefaultPrinterName.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
                Set-LegacyDefaultPrinter -PrinterName $pName
                $Script:PendingDefaultPrinterName = $null
            }

            # 8. Re-verify
            $activeDef = Get-ActiveDefaultPrinterName
            $verified = Get-PrinterInstallStatus -PrinterConfig $p -ActiveDefaultName $activeDef
            Write-SetupLog -Message "Verification for '$pName': $($verified.Status) - $($verified.Detail)"

            $progressBar.Value = 100
            if ($verified.Status -in @('Installed', 'Installed (Default)')) {
                $installSucceeded = $true
                $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(228, 246, 234)
                $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
                if ($a4Applied) {
                    $lblProgressStatus.Text = "All Done! $pName is ready (A4 paper configured). You can click 'Default Printer' above, install another printer, or click 'Close'."
                }
                else {
                    $lblProgressStatus.Text = "All Done! $pName is ready. You can click 'Default Printer' above, install another printer, or click 'Close'."
                }
            }
            else {
                throw "Verification returned '$($verified.Status)'."
            }
        }
        catch {
            $errMsg = $_.Exception.Message
            Write-SetupLog -Message "Failed installing '$pName': $errMsg" -Level 'ERROR'
            $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(253, 232, 234)
            $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(165, 28, 42)
            $lblProgressStatus.Text = "Installation did not complete for $pName. Click 'Technician Log' below for details or contact CITS."
        }
        finally {
            $Script:IsInstalling = $false
            Set-ControlsEnabledDuringInstall -Enabled $true
        }

        if ($installSucceeded) {
            $readyNote = if ($a4Applied) {
                "$pName is installed and ready (A4 paper configured)."
            }
            else {
                "$pName is installed and ready."
            }
            $closeAns = [System.Windows.Forms.MessageBox]::Show(
                "$readyNote`r`n`r`nDo you want to close this window now?`r`n(Click 'No' if you want to install another printer or change the default printer.)",
                'Installation Complete',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
            if ($closeAns -eq [System.Windows.Forms.DialogResult]::Yes) {
                $form.Close()
            }
        }
    }

    $form.Add_FormClosed({
        if ($null -ne $logoBitmap) {
            $logoBitmap.Dispose()
        }
        if ($null -ne $printerCardBitmap) {
            $printerCardBitmap.Dispose()
        }
        if ($null -ne $printerHeaderBitmap) {
            $printerHeaderBitmap.Dispose()
        }
        if ($null -ne $printerFormIcon) {
            $printerFormIcon.Dispose()
        }
        if ($null -ne $printerIconBmp) {
            $printerIconBmp.Dispose()
        }
    })

    [void]$form.ShowDialog()
}
catch {
    $fatalMsg = $_.Exception.Message
    Write-SetupLog -Message "Fatal startup error: $fatalMsg" -Level 'ERROR'
    [System.Windows.Forms.MessageBox]::Show(
        "CITS Printer Setup encountered an unexpected error while starting:`r`n`r`n$fatalMsg`r`n`r`nPlease contact CITS.",
        'CITS Printer Setup - Startup Error',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
}
