#Requires -Version 5.1
<#
.SYNOPSIS
    CITS Self-Service Department Printer Installer (Windows 10/11 64-bit).
.DESCRIPTION
    Reads printers.json from $PSScriptRoot and installs selected network printers
    using native PrintManagement cmdlets and pnputil.exe. Runs safely from a
    read-only DVD without writing any files or logs to $PSScriptRoot.
#>

param(
    [string]$ReadySignalFile = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$Script:ScriptRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Script:ScriptRoot)) {
    $Script:ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
}

function Get-SafeTempDirectory {
    $candidates = New-Object System.Collections.Generic.List[string]
    try {
        $rawTemp = [System.IO.Path]::GetTempPath().TrimEnd('\', '/')
        if (-not [string]::IsNullOrWhiteSpace($rawTemp)) {
            $expanded = $rawTemp
            try {
                $fso = New-Object -ComObject Scripting.FileSystemObject
                try {
                    $expanded = $fso.GetFolder($rawTemp).Path
                }
                finally {
                    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($fso)
                }
            }
            catch {
                $expanded = $rawTemp
            }
            $candidates.Add($expanded)
            $candidates.Add($rawTemp)
        }
    }
    catch {
        # Ignore GetTempPath errors
    }

    if (-not [string]::IsNullOrWhiteSpace($env:SystemRoot)) {
        $candidates.Add((Join-Path $env:SystemRoot 'Temp'))
    }

    foreach ($cand in $candidates) {
        if ([string]::IsNullOrWhiteSpace($cand) -or -not [System.IO.Directory]::Exists($cand)) {
            continue
        }
        $probeFile = Join-Path $cand ('cits_probe_' + [Guid]::NewGuid().ToString('N') + '.tmp')
        try {
            [System.IO.File]::WriteAllText($probeFile, 'ok', (New-Object System.Text.UTF8Encoding($false)))
            [System.IO.File]::Delete($probeFile)
            return $cand
        }
        catch {
            try {
                if ([System.IO.File]::Exists($probeFile)) {
                    [System.IO.File]::Delete($probeFile)
                }
            }
            catch {}
        }
    }

    return ([System.IO.Path]::GetTempPath().TrimEnd('\', '/'))
}

$Script:ReadySignalFile = $ReadySignalFile
$Script:SafeTempDir = Get-SafeTempDirectory
$Script:LogFilePath = Join-Path $Script:SafeTempDir 'CITS_PrinterSetup.log'
$Script:LogTextBox = $null
$Script:PendingLogLines = New-Object System.Collections.Generic.List[string]
$Script:IsInstalling = $false
$Script:IsCheckingOnlineStatus = $false
$Script:AutoRecheckTimer = $null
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

function Clear-ReadySignalFile {
    if (-not [string]::IsNullOrWhiteSpace($Script:ReadySignalFile)) {
        try {
            if ([System.IO.File]::Exists($Script:ReadySignalFile)) {
                [System.IO.File]::Delete($Script:ReadySignalFile)
            }
        }
        catch {
            # Ignore ready flag cleanup failures
        }
    }
}

function Load-BitmapNoLock {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ImagePath
    )

    if (-not [System.IO.File]::Exists($ImagePath)) {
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
        $regWin = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows' -Name 'Device' -ErrorAction SilentlyContinue
        if ($null -ne $regWin -and $regWin.PSObject.Properties['Device']) {
            $devRaw = [string]$regWin.Device
            if (-not [string]::IsNullOrWhiteSpace($devRaw)) {
                $defName = ($devRaw -split ',')[0].Trim()
                if (-not [string]::IsNullOrWhiteSpace($defName)) {
                    return $defName
                }
            }
        }
    }
    catch {
        # Ignore registry default printer read errors
    }
    return ''
}

function Get-InstalledPrintersSnapshot {
    $printersByName = New-Object 'System.Collections.Generic.Dictionary[string, object]' ([System.StringComparer]::OrdinalIgnoreCase)
    $allPrinters = New-Object System.Collections.Generic.List[object]
    $portsByName = New-Object 'System.Collections.Generic.Dictionary[string, object]' ([System.StringComparer]::OrdinalIgnoreCase)

    try {
        foreach ($rk in @(Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Print\Printers' -ErrorAction SilentlyContinue)) {
            if ($null -eq $rk -or [string]$rk.PSChildName -match '^S-1-5-') { continue }
            $props = Get-ItemProperty -LiteralPath $rk.PSPath -ErrorAction SilentlyContinue
            if ($null -eq $props -or -not $props.PSObject.Properties['Name']) { continue }
            $rName = ([string]$props.Name).Trim()
            if ([string]::IsNullOrWhiteSpace($rName) -or $rName -match '^S-1-5-') { continue }
            $rPort = if ($props.PSObject.Properties['Port']) { [string]$props.Port } else { '' }
            $rDrv = if ($props.PSObject.Properties['Printer Driver']) { [string]$props.'Printer Driver' } else { '' }
            $pObj = [PSCustomObject]@{
                Name       = $rName
                PortName   = $rPort
                DriverName = $rDrv
            }
            $printersByName[$rName] = $pObj
            $allPrinters.Add($pObj)
        }
    }
    catch {
        # Ignore registry printer enumeration errors
    }

    try {
        foreach ($pk in @(Get-ChildItem 'HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\Standard TCP/IP Port\Ports' -ErrorAction SilentlyContinue)) {
            if ($null -eq $pk -or [string]::IsNullOrWhiteSpace([string]$pk.PSChildName)) { continue }
            $pProps = Get-ItemProperty -LiteralPath $pk.PSPath -ErrorAction SilentlyContinue
            if ($null -eq $pProps) { continue }
            $rHost = if ($pProps.PSObject.Properties['HostName']) { ([string]$pProps.HostName).Trim() } else { '' }
            $rIp = if ($pProps.PSObject.Properties['IPAddress']) { ([string]$pProps.IPAddress).Trim() } else { '' }
            $hostAddr = if (-not [string]::IsNullOrWhiteSpace($rHost)) { $rHost } else { $rIp }
            $rPortNum = 9100
            if ($pProps.PSObject.Properties['PortNumber']) {
                $pnParsed = 0
                if ([int]::TryParse([string]$pProps.PortNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
                    $rPortNum = $pnParsed
                }
            }
            $portsByName[[string]$pk.PSChildName] = [PSCustomObject]@{
                Name               = [string]$pk.PSChildName
                PrinterHostAddress = $hostAddr
                PortNumber         = $rPortNum
            }
        }
    }
    catch {
        # Ignore registry port enumeration errors
    }

    return [PSCustomObject]@{
        PrintersByName = $printersByName
        AllPrinters    = @($allPrinters.ToArray())
        PortsByName    = $portsByName
    }
}

function Get-PrinterDefaultPaperSize {
    param(
        [string]$PrinterName = ''
    )

    if ([string]::IsNullOrWhiteSpace($PrinterName)) {
        return ''
    }

    try {
        $ps = New-Object System.Drawing.Printing.PrinterSettings
        $ps.PrinterName = $PrinterName
        if ($ps.IsValid -and $null -ne $ps.DefaultPageSettings -and $null -ne $ps.DefaultPageSettings.PaperSize) {
            $paper = $ps.DefaultPageSettings.PaperSize
            $kindStr = [string]$paper.Kind
            if (-not [string]::IsNullOrWhiteSpace($kindStr) -and -not $kindStr.Equals('Custom', [System.StringComparison]::OrdinalIgnoreCase)) {
                return $kindStr
            }
            $nameStr = ([string]$paper.PaperName).Trim()
            if (-not [string]::IsNullOrWhiteSpace($nameStr)) {
                return $nameStr
            }
        }
    }
    catch {
        # Ignore GDI printer settings lookup failures
    }

    try {
        $cfg = Get-PrintConfiguration -PrinterName $PrinterName -ErrorAction SilentlyContinue
        if ($null -ne $cfg -and $cfg.PSObject.Properties['PaperSize'] -and -not [string]::IsNullOrWhiteSpace([string]$cfg.PaperSize)) {
            return [string]$cfg.PaperSize
        }
    }
    catch {
        # Ignore CIM configuration lookup failures
    }

    return ''
}

function Get-PrinterPortNumber {
    param(
        [Parameter(Mandatory = $true)]
        $PrinterConfig
    )

    $portNumber = 9100
    if ($null -ne $PrinterConfig -and $PrinterConfig.PSObject.Properties['portNumber']) {
        $parsed = 0
        if ([int]::TryParse([string]$PrinterConfig.portNumber, [ref]$parsed) -and $parsed -ge 1 -and $parsed -le 65535) {
            $portNumber = $parsed
        }
    }
    return $portNumber
}

function Test-IsBuiltInDriverConfig {
    param(
        [Parameter(Mandatory = $true)]
        $PrinterConfig
    )

    if ($null -ne $PrinterConfig -and $PrinterConfig.PSObject.Properties['isBuiltIn'] -and [bool]$PrinterConfig.isBuiltIn) {
        return $true
    }
    if ($null -ne $PrinterConfig -and $PrinterConfig.PSObject.Properties['infRelativePath']) {
        $rel = ([string]$PrinterConfig.infRelativePath).Trim()
        if ($rel.Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase)) {
            return $true
        }
    }
    return $false
}

function Get-PrinterInstallStatus {
    param(
        [Parameter(Mandatory = $true)]
        $PrinterConfig,
        [string]$ActiveDefaultName = '',
        $Snapshot = $null,
        [switch]$AllowCimFallback
    )

    $result = [PSCustomObject]@{
        Status             = 'Not Installed'
        Detail             = 'Printer is not installed on this computer.'
        EffectiveQueueName = ''
    }

    try {
        if ($null -eq $Snapshot) {
            $Snapshot = Get-InstalledPrintersSnapshot
        }

        $targetName = [string]$PrinterConfig.displayName
        $targetIp = ([string]$PrinterConfig.ipAddress).Trim()
        $targetPort = Get-PrinterPortNumber -PrinterConfig $PrinterConfig

        $existingPrinter = $null
        if ($Snapshot.PrintersByName.ContainsKey($targetName)) {
            $existingPrinter = $Snapshot.PrintersByName[$targetName]
        }
        elseif ($AllowCimFallback -or @($Snapshot.AllPrinters).Count -eq 0) {
            try {
                $existingPrinter = Get-Printer -Name $targetName -ErrorAction SilentlyContinue
            }
            catch {
                $existingPrinter = $null
            }
        }

        if ($null -ne $existingPrinter) {
            $result.EffectiveQueueName = [string]$existingPrinter.Name
            $port = $null
            if (-not [string]::IsNullOrWhiteSpace([string]$existingPrinter.PortName)) {
                $pNameKey = [string]$existingPrinter.PortName
                if ($Snapshot.PortsByName.ContainsKey($pNameKey)) {
                    $port = $Snapshot.PortsByName[$pNameKey]
                }
                else {
                    try {
                        $port = Get-PrinterPort -Name $pNameKey -ErrorAction SilentlyContinue
                    }
                    catch {
                        $port = $null
                    }
                }
            }

            if ($null -ne $port -and $port.PSObject.Properties['PrinterHostAddress']) {
                $hostAddr = [string]$port.PrinterHostAddress
                $portMatch = $true
                if ($targetPort -ne 9100 -and $port.PSObject.Properties['PortNumber']) {
                    $portMatch = ([int]$port.PortNumber -eq $targetPort)
                }
                if (-not [string]::IsNullOrWhiteSpace($hostAddr) -and $hostAddr.Trim() -eq $targetIp -and $portMatch) {
                    if (-not [string]::IsNullOrWhiteSpace($ActiveDefaultName) -and $ActiveDefaultName.Equals([string]$existingPrinter.Name, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $result.Status = 'Installed (Default)'
                        $result.Detail = 'Installed and currently set as your Windows default printer.'
                        return $result
                    }
                    $result.Status = 'Installed'
                    $result.Detail = 'Installed and ready to print.'
                    return $result
                }
                $result.Status = 'Needs Repair'
                $result.Detail = "Printer queue exists but points to port '$($existingPrinter.PortName)' instead of $targetIp."
                return $result
            }

            $result.Status = 'Needs Repair'
            $result.Detail = "Printer queue exists on non-TCP/IP or missing port '$($existingPrinter.PortName)'."
            return $result
        }

        # Fallback: match any already-installed printer on this PC pointing to the same IP (and port)
        $matchingPortNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($pt in $Snapshot.PortsByName.Values) {
            if ($null -ne $pt -and $pt.PSObject.Properties['PrinterHostAddress']) {
                $pHost = ([string]$pt.PrinterHostAddress).Trim()
                if ($pHost -eq $targetIp) {
                    $pNumMatch = $true
                    if ($targetPort -ne 9100 -and $pt.PSObject.Properties['PortNumber']) {
                        $pNumMatch = ([int]$pt.PortNumber -eq $targetPort)
                    }
                    if ($pNumMatch -and -not [string]::IsNullOrWhiteSpace([string]$pt.Name)) {
                        [void]$matchingPortNames.Add([string]$pt.Name)
                    }
                }
            }
        }

        if ($matchingPortNames.Count -gt 0) {
            foreach ($pr in @($Snapshot.AllPrinters)) {
                if ($null -ne $pr -and -not [string]::IsNullOrWhiteSpace([string]$pr.PortName) -and $matchingPortNames.Contains([string]$pr.PortName)) {
                    $matchedQueueName = [string]$pr.Name
                    $result.EffectiveQueueName = $matchedQueueName
                    if (-not [string]::IsNullOrWhiteSpace($ActiveDefaultName) -and $ActiveDefaultName.Equals($matchedQueueName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $result.Status = 'Installed (Default)'
                        $result.Detail = "Installed as '$matchedQueueName' ($targetIp) and currently set as default."
                        return $result
                    }
                    $result.Status = 'Installed'
                    $result.Detail = "Installed on this PC as '$matchedQueueName' ($targetIp)."
                    return $result
                }
            }
        }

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
            $Label.Text = 'Online'
            $Label.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
        }
        'Offline' {
            $Label.Text = 'Offline'
            $Label.ForeColor = [System.Drawing.Color]::FromArgb(180, 35, 45)
        }
        default {
            $Label.Text = 'Checking...'
            $Label.ForeColor = [System.Drawing.Color]::FromArgb(108, 117, 125)
        }
    }
    $Label.Invalidate()
}

function Test-WiredEthernetConnected {
    try {
        $virtualPattern = 'Virtual|Hyper-V|VMware|VirtualBox|Loopback|Bluetooth|TAP-|TUN\b|WireGuard|ZeroTier|Tailscale|VPN|Pseudo|Npcap|WAN Miniport|vEthernet|WSL|Docker|AnyConnect|Fortinet|OpenVPN'
        $ethernetTypes = @(
            [System.Net.NetworkInformation.NetworkInterfaceType]::Ethernet,
            [System.Net.NetworkInformation.NetworkInterfaceType]::GigabitEthernet,
            [System.Net.NetworkInformation.NetworkInterfaceType]::FastEthernetT,
            [System.Net.NetworkInformation.NetworkInterfaceType]::FastEthernetFx
        )

        $allNics = [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()
        $foundWiredUp = $false
        foreach ($nic in $allNics) {
            if ($nic.OperationalStatus -ne [System.Net.NetworkInformation.OperationalStatus]::Up) {
                continue
            }
            if ($ethernetTypes -notcontains $nic.NetworkInterfaceType) {
                continue
            }
            if ($nic.Description -match $virtualPattern -or $nic.Name -match $virtualPattern) {
                continue
            }
            $foundWiredUp = $true
            $ipProps = $nic.GetIPProperties()
            foreach ($uni in $ipProps.UnicastAddresses) {
                if ($null -eq $uni -or $null -eq $uni.Address) { continue }
                if ($uni.Address.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork) { continue }
                $ip = $uni.Address.IPAddressToString
                if (-not [string]::IsNullOrWhiteSpace($ip) -and
                    -not $ip.StartsWith('169.254.') -and
                    $ip -ne '0.0.0.0' -and
                    -not $ip.StartsWith('127.')) {
                    Write-SetupLog -Message "Wired Ethernet check passed: adapter '$($nic.Name)' ($($nic.Description)) has IPv4 $ip."
                    return $true
                }
            }
        }

        if (-not $foundWiredUp) {
            Write-SetupLog -Message 'Wired Ethernet check: no active physical Ethernet adapter found.' -Level 'WARN'
        }
        else {
            Write-SetupLog -Message 'Wired Ethernet check: Ethernet adapter is Up but lacks a valid non-APIPA IPv4 address.' -Level 'WARN'
        }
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

    $pnputilExe = Join-Path $env:SystemRoot 'System32\pnputil.exe'
    if (-not [System.IO.File]::Exists($pnputilExe)) {
        $pnputilExe = 'pnputil.exe'
    }

    $proc = $null
    try {
        $quotedInf = '"' + $InfFullPath + '"'
        Write-SetupLog -Message "Executing: pnputil.exe /add-driver $quotedInf"

        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $pnputilExe
        $psi.Arguments = "/add-driver $quotedInf"
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true

        $proc = New-Object System.Diagnostics.Process
        $proc.StartInfo = $psi
        [void]$proc.Start()

        $outTask = $proc.StandardOutput.ReadToEndAsync()
        $errTask = $proc.StandardError.ReadToEndAsync()

        while (-not $proc.HasExited) {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 100
        }
        $proc.WaitForExit()
        $exitCode = [int]$proc.ExitCode

        $outText = $outTask.GetAwaiter().GetResult()
        if (-not [string]::IsNullOrWhiteSpace($outText)) {
            foreach ($line in ($outText -split "`r?`n")) {
                if (-not [string]::IsNullOrWhiteSpace($line)) {
                    Write-SetupLog -Message ("  [pnputil stdout] " + $line.Trim())
                }
            }
        }

        $errText = $errTask.GetAwaiter().GetResult()
        if (-not [string]::IsNullOrWhiteSpace($errText)) {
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
        if ($null -ne $proc) {
            try { $proc.Dispose() } catch {}
        }
    }
}

function Set-LegacyDefaultPrinter {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PrinterName
    )

    $regPath = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows'
    try {
        if (-not (Test-Path -LiteralPath $regPath)) {
            New-Item -Path $regPath -Force | Out-Null
        }
        Set-ItemProperty -Path $regPath -Name 'LegacyDefaultPrinterMode' -Value 1 -Type DWord -Force
        Write-SetupLog -Message 'Disabled Windows auto-managed default printer (LegacyDefaultPrinterMode=1).'
    }
    catch {
        Write-SetupLog -Message "Could not set LegacyDefaultPrinterMode=1: $($_.Exception.Message)" -Level 'WARN'
    }

    $wshDone = $false
    try {
        $wshNetwork = New-Object -ComObject WScript.Network
        try {
            $wshNetwork.SetDefaultPrinter($PrinterName)
            $wshDone = $true
        }
        finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshNetwork)
        }
    }
    catch {
        Write-SetupLog -Message "WScript.Network SetDefaultPrinter failed ($($_.Exception.Message)); falling back to printui.dll." -Level 'WARN'
    }

    if (-not $wshDone) {
        $rundll = Join-Path $env:SystemRoot 'System32\rundll32.exe'
        $puiArg = 'printui.dll,PrintUIEntry /y /n "' + $PrinterName + '"'
        $puiProc = Start-Process -FilePath $rundll -ArgumentList $puiArg -Wait -NoNewWindow -PassThru
        if ($puiProc.ExitCode -ne 0) {
            throw "printui.dll failed setting default printer '$PrinterName' (exit code $($puiProc.ExitCode))."
        }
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

function Test-PrinterPortReachable {
    param(
        [Parameter(Mandatory = $true)]
        [string]$IpAddress,
        [int]$PortNumber = 9100,
        [int]$TimeoutMs = 800
    )

    $trimmedIp = $IpAddress.Trim()
    if ([string]::IsNullOrWhiteSpace($trimmedIp)) {
        return $false
    }

    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $async = $client.BeginConnect($trimmedIp, $PortNumber, $null, $null)
        if ($async.AsyncWaitHandle.WaitOne($TimeoutMs, $false)) {
            $client.EndConnect($async)
            return [bool]$client.Connected
        }
        return $false
    }
    catch {
        return $false
    }
    finally {
        try { $client.Close() } catch {}
        try { $client.Dispose() } catch {}
    }
}

function Invoke-PrinterTestPage {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PrinterName,
        [string]$IpAddress = '',
        [int]$PortNumber = 9100,
        [switch]$SkipReachabilityCheck
    )

    if (-not $SkipReachabilityCheck -and -not [string]::IsNullOrWhiteSpace($IpAddress)) {
        $reachable = Test-PrinterPortReachable -IpAddress $IpAddress -PortNumber $PortNumber -TimeoutMs 800
        if (-not $reachable) {
            return [PSCustomObject]@{
                Success = $false
                Offline = $true
                Message = "Printer '$PrinterName' ($IpAddress`:$PortNumber) did not respond on the network."
            }
        }
    }

    try {
        $escapedName = $PrinterName.Replace('\', '\\').Replace("'", "\'")
        $cimPrinter = Get-CimInstance -ClassName Win32_Printer -Filter "Name = '$escapedName'" -ErrorAction Stop | Select-Object -First 1
        if ($null -eq $cimPrinter) {
            throw "Printer queue '$PrinterName' could not be found via WMI."
        }

        $res = Invoke-CimMethod -InputObject $cimPrinter -MethodName PrintTestPage -ErrorAction Stop
        $retVal = 0
        if ($null -ne $res -and $res.PSObject.Properties['ReturnValue']) {
            $retVal = [int]$res.ReturnValue
        }
        if ($retVal -ne 0) {
            throw "Windows returned error code $retVal while sending the test page."
        }

        Write-SetupLog -Message "Sent Windows test page to '$PrinterName'."
        return [PSCustomObject]@{
            Success = $true
            Offline = $false
            Message = "Test page sent to '$PrinterName'."
        }
    }
    catch {
        $cimErr = $_.Exception.Message
        Write-SetupLog -Message "CIM PrintTestPage failed for '$PrinterName' ($cimErr); trying printui.dll fallback." -Level 'WARN'
        try {
            $rundll = Join-Path $env:SystemRoot 'System32\rundll32.exe'
            $puiArg = 'printui.dll,PrintUIEntry /k /n "' + $PrinterName + '"'
            $puiProc = Start-Process -FilePath $rundll -ArgumentList $puiArg -Wait -NoNewWindow -PassThru
            if ($puiProc.ExitCode -eq 0) {
                Write-SetupLog -Message "Sent Windows test page to '$PrinterName' via printui.dll fallback."
                return [PSCustomObject]@{
                    Success = $true
                    Offline = $false
                    Message = "Test page sent to '$PrinterName'."
                }
            }
            $cimErr = "printui.dll exited with code $($puiProc.ExitCode)"
        }
        catch {
            $cimErr = $_.Exception.Message
        }

        Write-SetupLog -Message "Failed to send test page to '$PrinterName': $cimErr" -Level 'ERROR'
        return [PSCustomObject]@{
            Success = $false
            Offline = $false
            Message = $cimErr
        }
    }
}

function Test-IsVirtualPrinterItem {
    param(
        [string]$PrinterName = '',
        [string]$PortName = '',
        [string]$DriverName = ''
    )

    $nameCheck = $PrinterName.Trim()
    $portCheck = $PortName.Trim()
    $drvCheck = $DriverName.Trim()

    if ($portCheck -match '^(PORTPROMPT:|FILE:|SHRFAX:|NUL:|AD_Port)' -or $portCheck -like '*OneNote*') {
        return $true
    }
    if ($nameCheck -match '^(Microsoft Print to PDF|Microsoft XPS Document Writer|Fax|OneNote|Send To OneNote|AnyDesk|Adobe PDF|Foxit.*PDF|CutePDF|Bullzip|S-1-5-)' ) {
        return $true
    }
    if ($drvCheck -match '(Microsoft Print To PDF|Microsoft XPS Document Writer|Microsoft Shared Fax|OneNote|AnyDesk)') {
        return $true
    }
    return $false
}

function Test-ValidIPv4 {
    param(
        [AllowEmptyString()]
        [string]$IpAddress = ''
    )

    if ([string]::IsNullOrWhiteSpace($IpAddress)) {
        return $false
    }
    $trimmed = $IpAddress.Trim()
    $octetPattern = '^(?:(?:25[0-5]|2[0-4][0-9]|1[0-9]{2}|[1-9]?[0-9])\.){3}(?:25[0-5]|2[0-4][0-9]|1[0-9]{2}|[1-9]?[0-9])$'
    if ($trimmed -notmatch $octetPattern) {
        return $false
    }
    $parsed = $null
    if (-not [System.Net.IPAddress]::TryParse($trimmed, [ref]$parsed)) {
        return $false
    }
    return ($parsed.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork)
}

function Get-ShortDriverFolderName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name,
        [string]$Fallback = 'Driver',
        [int]$MaxLength = 32
    )

    $stripped = [System.Text.RegularExpressions.Regex]::Replace(
        $Name.Trim(),
        '(?i)\.inf_(amd64|x86|arm64)_[0-9a-f]+$',
        ''
    )
    $stripped = [System.Text.RegularExpressions.Regex]::Replace($stripped, '(?i)\.inf$', '')
    $clean = [System.Text.RegularExpressions.Regex]::Replace($stripped.Trim(), '[^A-Za-z0-9._-]+', '_').Trim('_', '.')
    if ([string]::IsNullOrWhiteSpace($clean)) {
        return $Fallback
    }
    if ($clean.Length -gt $MaxLength) {
        $clean = $clean.Substring(0, $MaxLength).Trim('_', '.')
        if ([string]::IsNullOrWhiteSpace($clean)) {
            return $Fallback
        }
    }
    return $clean
}

function Test-DirectoryWritable {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DirectoryPath
    )

    if ([string]::IsNullOrWhiteSpace($DirectoryPath) -or -not [System.IO.Directory]::Exists($DirectoryPath)) {
        return $false
    }
    $probe = Join-Path $DirectoryPath ('cits_wtest_' + [Guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [System.IO.File]::WriteAllText($probe, 'ok', (New-Object System.Text.UTF8Encoding($false)))
        [System.IO.File]::Delete($probe)
        return $true
    }
    catch {
        try {
            if ([System.IO.File]::Exists($probe)) {
                [System.IO.File]::Delete($probe)
            }
        }
        catch {}
        return $false
    }
}

function Copy-DirectoryRecursiveSafe {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceDir,
        [Parameter(Mandatory = $true)]
        [string]$DestinationDir
    )

    $fullSrc = [System.IO.Path]::GetFullPath($SourceDir).TrimEnd('\', '/')
    $fullDst = [System.IO.Path]::GetFullPath($DestinationDir).TrimEnd('\', '/')
    if ($fullSrc.Equals($fullDst, [System.StringComparison]::OrdinalIgnoreCase)) {
        return
    }

    [void][System.IO.Directory]::CreateDirectory($fullDst)
    $srcPrefixLen = $fullSrc.Length + 1

    foreach ($subDir in [System.IO.Directory]::EnumerateDirectories($fullSrc, '*', [System.IO.SearchOption]::AllDirectories)) {
        $relDir = $subDir.Substring($srcPrefixLen)
        [void][System.IO.Directory]::CreateDirectory((Join-Path $fullDst $relDir))
    }

    foreach ($srcFile in [System.IO.Directory]::EnumerateFiles($fullSrc, '*', [System.IO.SearchOption]::AllDirectories)) {
        $relFile = $srcFile.Substring($srcPrefixLen)
        $targetFile = Join-Path $fullDst $relFile
        $targetParent = Split-Path -Parent $targetFile
        if (-not [string]::IsNullOrWhiteSpace($targetParent)) {
            [void][System.IO.Directory]::CreateDirectory($targetParent)
        }
        if ([System.IO.File]::Exists($targetFile)) {
            $attrs = [System.IO.File]::GetAttributes($targetFile)
            $cleaned = $attrs -band (-bnot ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::ReadOnly))
            if ($cleaned -eq [System.IO.FileAttributes]0) { $cleaned = [System.IO.FileAttributes]::Normal }
            [System.IO.File]::SetAttributes($targetFile, $cleaned)
        }
        [System.IO.File]::Copy($srcFile, $targetFile, $true)
        $dstAttrs = [System.IO.File]::GetAttributes($targetFile)
        $dstCleaned = $dstAttrs -band (-bnot ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::ReadOnly))
        if ($dstCleaned -eq [System.IO.FileAttributes]0) { $dstCleaned = [System.IO.FileAttributes]::Normal }
        [System.IO.File]::SetAttributes($targetFile, $dstCleaned)
    }
}

function Get-LocalDriverPackageInfo {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DriverName
    )

    $rawInf = ''
    $drvMfg = ''

    try {
        $drvObj = Get-PrinterDriver -Name $DriverName -ErrorAction SilentlyContinue
        if ($null -ne $drvObj) {
            if ($drvObj.PSObject.Properties['InfPath']) { $rawInf = ([string]$drvObj.InfPath).Trim() }
            if ($drvObj.PSObject.Properties['Manufacturer']) { $drvMfg = ([string]$drvObj.Manufacturer).Trim() }
        }
    }
    catch {
        # Fall back to registry below
    }

    if ([string]::IsNullOrWhiteSpace($rawInf)) {
        foreach ($drvVer in @('Version-3', 'Version-4')) {
            $regKey = "HKLM:\SYSTEM\CurrentControlSet\Control\Print\Environments\Windows x64\Drivers\$drvVer\$DriverName"
            try {
                $dProps = Get-ItemProperty -LiteralPath $regKey -ErrorAction SilentlyContinue
                if ($null -ne $dProps) {
                    if ($dProps.PSObject.Properties['InfPath'] -and -not [string]::IsNullOrWhiteSpace([string]$dProps.InfPath)) {
                        $rawInf = ([string]$dProps.InfPath).Trim()
                    }
                    if ($dProps.PSObject.Properties['Manufacturer'] -and -not [string]::IsNullOrWhiteSpace([string]$dProps.Manufacturer)) {
                        $drvMfg = ([string]$dProps.Manufacturer).Trim()
                    }
                    if (-not [string]::IsNullOrWhiteSpace($rawInf)) { break }
                }
            }
            catch {}
        }
    }

    $infLeaf = if (-not [string]::IsNullOrWhiteSpace($rawInf)) { [System.IO.Path]::GetFileName($rawInf) } else { '' }
    $looksInbox = ($infLeaf -match '^(ntprint|prnms[0-9]{3})\.inf$' -or
        $rawInf -match '(?i)\\Windows\\INF\\ntprint\.inf$' -or
        ($drvMfg -eq 'Microsoft' -and $DriverName -match '(Class Driver|Generic / Text Only)'))

    if ($looksInbox) {
        return [PSCustomObject]@{
            Success        = $true
            IsBuiltIn      = $true
            InfFullPath    = 'BUILTIN'
            DriverRootPath = ''
            ErrorReason    = ''
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($rawInf) -and [System.IO.File]::Exists($rawInf)) {
        $fullInf = [System.IO.Path]::GetFullPath($rawInf)
        $candRoot = Split-Path -Parent $fullInf
        $walk = $candRoot
        for ($d = 0; $d -lt 4; $d++) {
            $parent = Split-Path -Parent $walk
            if ([string]::IsNullOrWhiteSpace($parent)) { break }
            if ((Split-Path -Leaf $parent).Equals('FileRepository', [System.StringComparison]::OrdinalIgnoreCase)) {
                $candRoot = $walk
                break
            }
            $walk = $parent
        }
        return [PSCustomObject]@{
            Success        = $true
            IsBuiltIn      = $false
            InfFullPath    = $fullInf
            DriverRootPath = $candRoot
            ErrorReason    = ''
        }
    }

    return [PSCustomObject]@{
        Success        = $false
        IsBuiltIn      = $false
        InfFullPath    = ''
        DriverRootPath = ''
        ErrorReason    = "Driver '$DriverName' has no DriverStore .INF package on disk (legacy .exe installer)."
    }
}

function Save-PackagePrintersJson {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath,
        [Parameter(Mandatory = $true)]
        [string]$ItUnitTitle,
        [Parameter(Mandatory = $true)]
        [string]$DepartmentName,
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$PrintersList
    )

    $outList = New-Object System.Collections.Generic.List[object]
    foreach ($p in $PrintersList) {
        if ($null -eq $p) { continue }
        $isBuiltIn = Test-IsBuiltInDriverConfig -PrinterConfig $p
        $itemHash = [ordered]@{
            displayName     = [string]$p.displayName
            modelLabel      = [string]$p.modelLabel
            ipAddress       = [string]$p.ipAddress
            driverName      = [string]$p.driverName
            infRelativePath = $(if ($isBuiltIn) { 'BUILTIN' } else { [string]$p.infRelativePath })
        }
        if ($isBuiltIn) {
            $itemHash['isBuiltIn'] = $true
        }
        $pNum = Get-PrinterPortNumber -PrinterConfig $p
        if ($pNum -ne 9100) {
            $itemHash['portNumber'] = $pNum
        }
        $outList.Add($itemHash)
    }

    $payload = [ordered]@{
        itUnitTitle = $ItUnitTitle
        department  = $DepartmentName
        printers    = $outList
    }

    $jsonText = (($payload | ConvertTo-Json -Depth 5) -replace "`r?`n", "`r`n")
    if ([System.IO.File]::Exists($ConfigPath)) {
        $attrs = [System.IO.File]::GetAttributes($ConfigPath)
        $cleaned = $attrs -band (-bnot ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::ReadOnly))
        if ($cleaned -eq [System.IO.FileAttributes]0) { $cleaned = [System.IO.FileAttributes]::Normal }
        [System.IO.File]::SetAttributes($ConfigPath, $cleaned)
    }
    [System.IO.File]::WriteAllText($ConfigPath, $jsonText, (New-Object System.Text.UTF8Encoding($false)))
}

function Add-LocalPrinterToPackage {
    param(
        [Parameter(Mandatory = $true)]
        $PrinterInfo,
        [Parameter(Mandatory = $true)]
        [string]$ItUnitTitle,
        [Parameter(Mandatory = $true)]
        [string]$DepartmentName,
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$PrintersList,
        [Parameter(Mandatory = $true)]
        [string]$ConfigPath,
        [string]$PackageRoot = '',
        [switch]$OverwriteExisting
    )

    $rootDir = if (-not [string]::IsNullOrWhiteSpace($PackageRoot)) { $PackageRoot } else { $Script:ScriptRoot }
    if (-not (Test-DirectoryWritable -DirectoryPath $rootDir)) {
        return [PSCustomObject]@{
            Success     = $false
            IsDuplicate = $false
            Message     = 'This setup folder is read-only. Copy the package to a writable folder or USB drive to add printers.'
        }
    }

    $pName = ([string]$PrinterInfo.Name).Trim()
    $pDriver = ([string]$PrinterInfo.DriverName).Trim()
    $rawIp = ([string]$PrinterInfo.IpAddress).Trim()
    $portNum = 9100
    if ($PrinterInfo.PSObject.Properties['PortNumber']) {
        $pnParsed = 0
        if ([int]::TryParse([string]$PrinterInfo.PortNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
            $portNum = $pnParsed
        }
    }

    $resolvedIp = ''
    if (Test-ValidIPv4 -IpAddress $rawIp) {
        $resolvedIp = $rawIp
    }
    elseif (-not [string]::IsNullOrWhiteSpace($rawIp)) {
        try {
            $dnsAddrs = @([System.Net.Dns]::GetHostAddresses($rawIp) | Where-Object {
                $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork
            })
            if ($dnsAddrs.Count -gt 0 -and (Test-ValidIPv4 -IpAddress $dnsAddrs[0].IPAddressToString)) {
                $resolvedIp = $dnsAddrs[0].IPAddressToString
            }
        }
        catch {}
    }

    if ([string]::IsNullOrWhiteSpace($resolvedIp)) {
        return [PSCustomObject]@{
            Success     = $false
            IsDuplicate = $false
            Message     = "Printer '$pName' does not have a valid static IPv4 address (WSD/USB/local ports cannot be added automatically)."
        }
    }

    $dupIdx = -1
    for ($i = 0; $i -lt $PrintersList.Count; $i++) {
        $existing = $PrintersList[$i]
        if (([string]$existing.displayName).Trim().Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
            $dupIdx = $i
            break
        }
    }

    if ($dupIdx -ge 0 -and -not $OverwriteExisting) {
        return [PSCustomObject]@{
            Success     = $false
            IsDuplicate = $true
            Message     = "'$pName' is already in the main menu."
        }
    }

    $drvInfo = Get-LocalDriverPackageInfo -DriverName $pDriver
    if (-not $drvInfo.Success) {
        return [PSCustomObject]@{
            Success     = $false
            IsDuplicate = $false
            Message     = $drvInfo.ErrorReason
        }
    }

    $infRelPath = 'BUILTIN'
    if (-not $drvInfo.IsBuiltIn) {
        $driversBase = Join-Path $rootDir 'Drivers'
        [void][System.IO.Directory]::CreateDirectory($driversBase)

        $baseFolder = Get-ShortDriverFolderName -Name (Split-Path -Leaf $drvInfo.DriverRootPath) -Fallback 'Driver'
        $destDriverDir = Join-Path $driversBase $baseFolder
        Copy-DirectoryRecursiveSafe -SourceDir $drvInfo.DriverRootPath -DestinationDir $destDriverDir

        $fullRoot = [System.IO.Path]::GetFullPath($drvInfo.DriverRootPath).TrimEnd('\', '/')
        $fullInf = [System.IO.Path]::GetFullPath($drvInfo.InfFullPath)
        $relWithinRoot = $fullInf.Substring($fullRoot.Length + 1)
        $infRelPath = "Drivers\$baseFolder\$relWithinRoot"

        $verifyCopied = Join-Path $rootDir $infRelPath
        if (-not [System.IO.File]::Exists($verifyCopied)) {
            return [PSCustomObject]@{
                Success     = $false
                IsDuplicate = $false
                Message     = "Failed to verify copied driver INF at '$verifyCopied'."
            }
        }
    }

    $newEntry = [PSCustomObject]@{
        displayName     = $pName
        modelLabel      = $pDriver
        ipAddress       = $resolvedIp
        portNumber      = $portNum
        driverName      = $pDriver
        infRelativePath = $infRelPath
        isBuiltIn       = [bool]$drvInfo.IsBuiltIn
    }

    if ($dupIdx -ge 0) {
        $PrintersList[$dupIdx] = $newEntry
    }
    else {
        $PrintersList.Add($newEntry)
    }

    Save-PackagePrintersJson -ConfigPath $ConfigPath -ItUnitTitle $ItUnitTitle -DepartmentName $DepartmentName -PrintersList $PrintersList
    Write-SetupLog -Message "Added/saved local printer '$pName' ($resolvedIp`:$portNum, driver='$pDriver', inf='$infRelPath') to $ConfigPath."

    return [PSCustomObject]@{
        Success     = $true
        IsDuplicate = ($dupIdx -ge 0)
        Message     = "'$pName' ($resolvedIp) and its driver have been added and saved to the main menu."
    }
}

function Show-RenamePrinterDialog {
    param(
        [System.Windows.Forms.Form]$OwnerForm,
        [Parameter(Mandatory = $true)]
        [string]$CurrentName
    )

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Edit Printer Location'
    $dlg.Size = New-Object System.Drawing.Size(430, 168)
    $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.BackColor = [System.Drawing.Color]::White
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 16)
    $lbl.Text = 'Enter printer location:'
    $lbl.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
    $lblWidth = ([System.Windows.Forms.TextRenderer]::MeasureText($lbl.Text, $dlg.Font)).Width
    $lbl.Size = New-Object System.Drawing.Size(($lblWidth + 2), 22)
    $dlg.Controls.Add($lbl)

    $lblHint = New-Object System.Windows.Forms.Label
    $lblHint.Location = New-Object System.Drawing.Point((16 + $lblWidth + 4), 17)
    $lblHint.Size = New-Object System.Drawing.Size((382 - $lblWidth - 4), 22)
    $lblHint.Text = '(Ex: Department Office Printer)'
    $lblHint.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(130, 138, 148)
    $lblHint.AutoEllipsis = $true
    $dlg.Controls.Add($lblHint)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Location = New-Object System.Drawing.Point(16, 44)
    $txt.Size = New-Object System.Drawing.Size(382, 26)
    $txt.Text = $CurrentName
    $dlg.Controls.Add($txt)

    $btnSave = New-Object System.Windows.Forms.Button
    $btnSave.Location = New-Object System.Drawing.Point(214, 84)
    $btnSave.Size = New-Object System.Drawing.Size(88, 32)
    $btnSave.Text = 'Save'
    $btnSave.BackColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
    $btnSave.ForeColor = [System.Drawing.Color]::White
    $btnSave.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSave.FlatAppearance.BorderSize = 0
    $btnSave.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $btnSave.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.Controls.Add($btnSave)
    $dlg.AcceptButton = $btnSave

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Location = New-Object System.Drawing.Point(310, 84)
    $btnCancel.Size = New-Object System.Drawing.Size(88, 32)
    $btnCancel.Text = 'Cancel'
    $btnCancel.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnCancel)
    $dlg.CancelButton = $btnCancel

    $dlg.Add_Shown({
        try {
            if (-not ('CitsCueBanner' -as [type])) {
                Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class CitsCueBanner {
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);
}
'@
            }
            [void][CitsCueBanner]::SendMessage($txt.Handle, 0x1501, [IntPtr]1, 'Ex: Department Office Printer')
        }
        catch {
            # Ignore cue banner setup failures
        }
        $txt.Focus()
        $txt.SelectAll()
    })

    $res = $dlg.ShowDialog($OwnerForm)
    $val = $null
    if ($res -eq [System.Windows.Forms.DialogResult]::OK) {
        $val = $txt.Text.Trim()
    }
    $dlg.Dispose()
    return $val
}

function Show-InstalledPrintersDialog {
    param(
        [System.Windows.Forms.Form]$OwnerForm,
        [string]$ItUnitTitle = 'Centre for IT Services (CITS) - University of Sri Jayewardenepura',
        [string]$DepartmentName = 'Department Printer Setup',
        [System.Collections.Generic.List[object]]$PrintersList = $null,
        [string]$ConfigPath = ''
    )

    $dlgState = [PSCustomObject]@{
        MainListChanged = $false
        GlowPhase       = 0
        AddHovered      = $false
    }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Add This PC's Printers"
    $dlg.Size = New-Object System.Drawing.Size(760, 440)
    $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.BackColor = [System.Drawing.Color]::White
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)

    $lblSub = New-Object System.Windows.Forms.Label
    $lblSub.Location = New-Object System.Drawing.Point(16, 14)
    $lblSub.Size = New-Object System.Drawing.Size(712, 22)
    $lblSub.Text = 'Select an installed printer to add it to the main menu, set as default, test, or delete.'
    $lblSub.ForeColor = [System.Drawing.Color]::FromArgb(80, 88, 98)
    $dlg.Controls.Add($lblSub)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.Location = New-Object System.Drawing.Point(16, 44)
    $lv.Size = New-Object System.Drawing.Size(712, 276)
    $lv.View = [System.Windows.Forms.View]::Details
    $lv.FullRowSelect = $true
    $lv.MultiSelect = $false
    $lv.GridLines = $true
    [void]$lv.Columns.Add('Printer Name', 185)
    [void]$lv.Columns.Add('IP / Port', 125)
    [void]$lv.Columns.Add('Paper Size', 85)
    [void]$lv.Columns.Add('Driver', 225)
    [void]$lv.Columns.Add('Default', 68)
    $dlg.Controls.Add($lv)

    $chkVirtual = New-Object System.Windows.Forms.CheckBox
    $chkVirtual.Location = New-Object System.Drawing.Point(16, 330)
    $chkVirtual.Size = New-Object System.Drawing.Size(260, 24)
    $chkVirtual.Text = 'Show virtual && PDF printers'
    $chkVirtual.Checked = $false
    $dlg.Controls.Add($chkVirtual)

    $btnPcAdd = New-Object System.Windows.Forms.Button
    $btnPcAdd.Location = New-Object System.Drawing.Point(16, 358)
    $btnPcAdd.Size = New-Object System.Drawing.Size(108, 38)
    $btnPcAdd.Text = 'Add'
    $btnPcAdd.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $btnPcAdd.BackColor = [System.Drawing.Color]::FromArgb(22, 163, 74)
    $btnPcAdd.ForeColor = [System.Drawing.Color]::White
    $btnPcAdd.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPcAdd.FlatAppearance.BorderSize = 0
    $btnPcAdd.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnPcAdd.Tag = $dlgState
    $btnPcAdd.Add_Paint({
        param($s, $e)
        $st = $s.Tag
        $g = $e.Graphics
        $phase = if ($null -ne $st) { [int]$st.GlowPhase } else { 0 }
        $isHover = ($null -ne $st -and [bool]$st.AddHovered)
        $wave = 0.5 + 0.5 * [Math]::Sin($phase * 0.25)
        $outerAlpha = if ($isHover) { 235 } else { [int](110 + 115 * $wave) }
        $innerAlpha = if ($isHover) { 255 } else { [int](165 + 85 * $wave) }
        $fillColor = if ($isHover) { [System.Drawing.Color]::FromArgb(20, 184, 84) } else { [System.Drawing.Color]::FromArgb(22, 163, 74) }

        $outerBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
        $glowOuterPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb($outerAlpha, 74, 222, 128), 2)
        $glowInnerPen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb($innerAlpha, 134, 239, 172), 1)
        $fillBrush = New-Object System.Drawing.SolidBrush($fillColor)
        try {
            $g.FillRectangle($outerBrush, $s.ClientRectangle)
            $innerRect = New-Object System.Drawing.Rectangle(3, 3, ($s.Width - 6), ($s.Height - 6))
            $g.FillRectangle($fillBrush, $innerRect)
            $g.DrawRectangle($glowOuterPen, 1, 1, ($s.Width - 3), ($s.Height - 3))
            $g.DrawRectangle($glowInnerPen, 3, 3, ($s.Width - 7), ($s.Height - 7))
            $flags = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::SingleLine
            [System.Windows.Forms.TextRenderer]::DrawText($g, $s.Text, $s.Font, $innerRect, [System.Drawing.Color]::White, $flags)
        }
        finally {
            $fillBrush.Dispose()
            $glowInnerPen.Dispose()
            $glowOuterPen.Dispose()
            $outerBrush.Dispose()
        }
    })
    $btnPcAdd.Add_MouseEnter({
        $dlgState.AddHovered = $true
        $btnPcAdd.Invalidate()
    })
    $btnPcAdd.Add_MouseLeave({
        $dlgState.AddHovered = $false
        $btnPcAdd.Invalidate()
    })
    $dlg.Controls.Add($btnPcAdd)

    $glowTimer = New-Object System.Windows.Forms.Timer
    $glowTimer.Interval = 70
    $glowTimer.Add_Tick({
        if (-not $btnPcAdd.IsDisposed) {
            $dlgState.GlowPhase = ($dlgState.GlowPhase + 1) % 250
            $btnPcAdd.Invalidate()
        }
    })
    $glowTimer.Start()

    $btnPcDefault = New-Object System.Windows.Forms.Button
    $btnPcDefault.Location = New-Object System.Drawing.Point(134, 360)
    $btnPcDefault.Size = New-Object System.Drawing.Size(118, 34)
    $btnPcDefault.Text = 'Set as Default'
    $btnPcDefault.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnPcDefault)

    $btnPcTest = New-Object System.Windows.Forms.Button
    $btnPcTest.Location = New-Object System.Drawing.Point(262, 360)
    $btnPcTest.Size = New-Object System.Drawing.Size(96, 34)
    $btnPcTest.Text = 'Test Page'
    $btnPcTest.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnPcTest)

    $btnPcDelete = New-Object System.Windows.Forms.Button
    $btnPcDelete.Location = New-Object System.Drawing.Point(368, 360)
    $btnPcDelete.Size = New-Object System.Drawing.Size(88, 34)
    $btnPcDelete.Text = 'Delete'
    $btnPcDelete.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPcDelete.BackColor = [System.Drawing.Color]::FromArgb(253, 237, 238)
    $btnPcDelete.ForeColor = [System.Drawing.Color]::FromArgb(176, 32, 46)
    $btnPcDelete.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(230, 170, 175)
    $btnPcDelete.FlatAppearance.BorderSize = 1
    $btnPcDelete.Cursor = [System.Windows.Forms.Cursors]::Hand
    $dlg.Controls.Add($btnPcDelete)

    $btnPcRefresh = New-Object System.Windows.Forms.Button
    $btnPcRefresh.Location = New-Object System.Drawing.Point(516, 360)
    $btnPcRefresh.Size = New-Object System.Drawing.Size(100, 34)
    $btnPcRefresh.Text = 'Refresh'
    $btnPcRefresh.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnPcRefresh)

    $btnPcClose = New-Object System.Windows.Forms.Button
    $btnPcClose.Location = New-Object System.Drawing.Point(628, 360)
    $btnPcClose.Size = New-Object System.Drawing.Size(100, 34)
    $btnPcClose.Text = 'Close'
    $btnPcClose.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnPcClose.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnPcClose)
    $dlg.CancelButton = $btnPcClose

    $populateList = {
        $lv.Items.Clear()
        $activeDef = Get-ActiveDefaultPrinterName
        $portsByName = @{}
        try {
            foreach ($pt in @(Get-PrinterPort -ErrorAction SilentlyContinue)) {
                if ($null -ne $pt -and -not [string]::IsNullOrWhiteSpace([string]$pt.Name)) {
                    $portsByName[[string]$pt.Name] = $pt
                }
            }
        }
        catch {
            $portsByName = @{}
        }

        if ($portsByName.Count -eq 0) {
            try {
                foreach ($pk in @(Get-ChildItem 'HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\Standard TCP/IP Port\Ports' -ErrorAction SilentlyContinue)) {
                    if ($null -eq $pk -or [string]::IsNullOrWhiteSpace([string]$pk.PSChildName)) { continue }
                    $pProps = Get-ItemProperty -LiteralPath $pk.PSPath -ErrorAction SilentlyContinue
                    if ($null -eq $pProps) { continue }
                    $rHost = if ($pProps.PSObject.Properties['HostName']) { ([string]$pProps.HostName).Trim() } else { '' }
                    $rIp = if ($pProps.PSObject.Properties['IPAddress']) { ([string]$pProps.IPAddress).Trim() } else { '' }
                    $hostAddr = if (-not [string]::IsNullOrWhiteSpace($rHost)) { $rHost } else { $rIp }
                    $rPortNum = 9100
                    if ($pProps.PSObject.Properties['PortNumber']) {
                        $pnParsed = 0
                        if ([int]::TryParse([string]$pProps.PortNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
                            $rPortNum = $pnParsed
                        }
                    }
                    $portsByName[[string]$pk.PSChildName] = [PSCustomObject]@{
                        Name               = [string]$pk.PSChildName
                        PrinterHostAddress = $hostAddr
                        PortNumber         = $rPortNum
                    }
                }
            }
            catch {
                # Ignore registry port fallback errors
            }
        }

        $allPrinters = @()
        try {
            $allPrinters = @(Get-Printer -ErrorAction SilentlyContinue | Sort-Object Name)
        }
        catch {
            $allPrinters = @()
        }

        if ($allPrinters.Count -eq 0) {
            try {
                $regPrinters = New-Object System.Collections.Generic.List[object]
                foreach ($rk in @(Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Print\Printers' -ErrorAction SilentlyContinue)) {
                    if ($null -eq $rk -or [string]$rk.PSChildName -match '^S-1-5-') { continue }
                    $props = Get-ItemProperty -LiteralPath $rk.PSPath -ErrorAction SilentlyContinue
                    if ($null -eq $props -or -not $props.PSObject.Properties['Name']) { continue }
                    $rName = [string]$props.Name
                    if ([string]::IsNullOrWhiteSpace($rName)) { continue }
                    $rPort = if ($props.PSObject.Properties['Port']) { [string]$props.Port } else { '' }
                    $rDrv = if ($props.PSObject.Properties['Printer Driver']) { [string]$props.'Printer Driver' } else { '' }
                    $regPrinters.Add([PSCustomObject]@{
                        Name       = $rName
                        PortName   = $rPort
                        DriverName = $rDrv
                    })
                }
                $allPrinters = @($regPrinters | Sort-Object Name)
            }
            catch {
                $allPrinters = @()
            }
        }

        foreach ($pr in $allPrinters) {
            if ($null -eq $pr) { continue }
            $pName = [string]$pr.Name
            if ($pName -match '^S-1-5-') { continue }
            $pPortName = [string]$pr.PortName
            $pDriver = [string]$pr.DriverName

            if (-not $chkVirtual.Checked -and (Test-IsVirtualPrinterItem -PrinterName $pName -PortName $pPortName -DriverName $pDriver)) {
                continue
            }

            $ipDisplay = $pPortName
            $hostIp = ''
            $portNum = 9100
            if ($portsByName.ContainsKey($pPortName)) {
                $ptObj = $portsByName[$pPortName]
                if ($ptObj.PSObject.Properties['PrinterHostAddress'] -and -not [string]::IsNullOrWhiteSpace([string]$ptObj.PrinterHostAddress)) {
                    $hostIp = ([string]$ptObj.PrinterHostAddress).Trim()
                    $ipDisplay = $hostIp
                }
                if ($ptObj.PSObject.Properties['PortNumber'] -and [int]$ptObj.PortNumber -gt 0) {
                    $portNum = [int]$ptObj.PortNumber
                }
            }

            $isDefText = ''
            if (-not [string]::IsNullOrWhiteSpace($activeDef) -and $activeDef.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
                $isDefText = 'Yes'
            }

            $paperSize = Get-PrinterDefaultPaperSize -PrinterName $pName
            $paperDisplay = if (-not [string]::IsNullOrWhiteSpace($paperSize)) { $paperSize } else { '-' }

            $lvi = New-Object System.Windows.Forms.ListViewItem($pName)
            [void]$lvi.SubItems.Add($ipDisplay)
            [void]$lvi.SubItems.Add($paperDisplay)
            [void]$lvi.SubItems.Add($pDriver)
            [void]$lvi.SubItems.Add($isDefText)
            $lvi.Tag = [PSCustomObject]@{
                Name       = $pName
                IpAddress  = $hostIp
                PortNumber = $portNum
                PortName   = $pPortName
                DriverName = $pDriver
            }
            [void]$lv.Items.Add($lvi)
        }
    }

    $chkVirtual.Add_CheckedChanged({ & $populateList })
    $btnPcRefresh.Add_Click({ & $populateList })

    $btnPcAdd.Add_Click({
        if ($lv.SelectedItems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Please select a printer first.', 'No Printer Selected', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }
        if ($null -eq $PrintersList -or [string]::IsNullOrWhiteSpace($ConfigPath)) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Package configuration is unavailable.', 'Add Printer Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }

        $info = $lv.SelectedItems[0].Tag
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        $btnPcAdd.Enabled = $false
        try {
            $addRes = Add-LocalPrinterToPackage -PrinterInfo $info -ItUnitTitle $ItUnitTitle -DepartmentName $DepartmentName -PrintersList $PrintersList -ConfigPath $ConfigPath
            if (-not $addRes.Success -and $addRes.IsDuplicate) {
                $ans = [System.Windows.Forms.MessageBox]::Show(
                    $dlg,
                    "$($addRes.Message)`r`n`r`nDo you want to update it with this PC's IP and driver?",
                    'Printer Already Exists',
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Question
                )
                if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
                    $addRes = Add-LocalPrinterToPackage -PrinterInfo $info -ItUnitTitle $ItUnitTitle -DepartmentName $DepartmentName -PrintersList $PrintersList -ConfigPath $ConfigPath -OverwriteExisting
                }
                else {
                    return
                }
            }

            if ($addRes.Success) {
                $dlgState.MainListChanged = $true
                [System.Windows.Forms.MessageBox]::Show($dlg, $addRes.Message, 'Printer Added', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            }
            else {
                [System.Windows.Forms.MessageBox]::Show($dlg, $addRes.Message, 'Cannot Add Printer', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            }
        }
        catch {
            Write-SetupLog -Message "Failed adding local printer '$($info.Name)': $($_.Exception.Message)" -Level 'ERROR'
            [System.Windows.Forms.MessageBox]::Show($dlg, "Could not add printer:`r`n$($_.Exception.Message)", 'Add Printer Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
        finally {
            $btnPcAdd.Enabled = $true
            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
        }
    })

    $btnPcDefault.Add_Click({
        if ($lv.SelectedItems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Please select a printer first.', 'No Printer Selected', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }
        $info = $lv.SelectedItems[0].Tag
        try {
            Set-LegacyDefaultPrinter -PrinterName $info.Name
            & $populateList
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show($dlg, "Could not set default printer:`r`n$($_.Exception.Message)", 'Default Printer Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
    })

    $btnPcTest.Add_Click({
        if ($lv.SelectedItems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Please select a printer first.', 'No Printer Selected', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }
        $info = $lv.SelectedItems[0].Tag
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $tpRes = Invoke-PrinterTestPage -PrinterName $info.Name -IpAddress $info.IpAddress -PortNumber $info.PortNumber
            if (-not $tpRes.Success -and $tpRes.Offline) {
                $ans = [System.Windows.Forms.MessageBox]::Show(
                    $dlg,
                    "$($tpRes.Message)`r`n`r`nPlease check that the printer is powered on and connected. Send the test page anyway?",
                    'Printer Appears Offline',
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                )
                if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
                    $tpRes = Invoke-PrinterTestPage -PrinterName $info.Name -SkipReachabilityCheck
                }
                else {
                    return
                }
            }
            if ($tpRes.Success) {
                [System.Windows.Forms.MessageBox]::Show($dlg, $tpRes.Message, 'Test Page Sent', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            }
            else {
                [System.Windows.Forms.MessageBox]::Show($dlg, $tpRes.Message, 'Test Page Failed', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            }
        }
        finally {
            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
        }
    })

    $btnPcDelete.Add_Click({
        if ($lv.SelectedItems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Please select a printer first.', 'No Printer Selected', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }
        $info = $lv.SelectedItems[0].Tag
        $targetName = [string]$info.Name

        $confirm = [System.Windows.Forms.MessageBox]::Show(
            $dlg,
            "Are you sure you want to delete '$targetName' from this computer?`r`n`r`nAny pending print jobs for this printer will also be cleared.",
            'Delete Printer',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning,
            [System.Windows.Forms.MessageBoxDefaultButton]::Button2
        )
        if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) {
            return
        }

        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            try {
                Get-PrintJob -PrinterName $targetName -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
            }
            catch {
                # Ignore job cleanup errors before printer deletion
            }

            $deleted = $false
            $lastErr = ''
            try {
                Remove-Printer -Name $targetName -ErrorAction Stop
                $deleted = $true
            }
            catch {
                $lastErr = $_.Exception.Message
                Write-SetupLog -Message "Remove-Printer failed for '$targetName' ($lastErr); trying printui.dll fallback." -Level 'WARN'
            }

            if (-not $deleted) {
                $rundll = Join-Path $env:SystemRoot 'System32\rundll32.exe'
                $delFlag = if ($targetName.StartsWith('\\')) { '/dn' } else { '/dl' }
                $puiArg = "printui.dll,PrintUIEntry $delFlag /n `"$targetName`""
                $puiProc = Start-Process -FilePath $rundll -ArgumentList $puiArg -Wait -NoNewWindow -PassThru
                if ($puiProc.ExitCode -eq 0) {
                    $deleted = $true
                }
                else {
                    $lastErr = "printui.dll exited with code $($puiProc.ExitCode)"
                }
            }

            if ($deleted) {
                Write-SetupLog -Message "Deleted printer '$targetName' from this PC."
                $swDel = [System.Diagnostics.Stopwatch]::StartNew()
                while ($swDel.ElapsedMilliseconds -lt 2000) {
                    $regKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Print\Printers\$targetName"
                    if (-not [Microsoft.Win32.Registry]::GetValue("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Print\Printers\$targetName", 'Name', $null)) {
                        break
                    }
                    [System.Windows.Forms.Application]::DoEvents()
                    Start-Sleep -Milliseconds 150
                }
                $swDel.Stop()
                & $populateList
            }
            else {
                Write-SetupLog -Message "Failed to delete printer '$targetName': $lastErr" -Level 'ERROR'
                [System.Windows.Forms.MessageBox]::Show($dlg, "Could not delete '$targetName':`r`n$lastErr", 'Delete Printer Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            }
        }
        catch {
            Write-SetupLog -Message "Failed to delete printer '$targetName': $($_.Exception.Message)" -Level 'ERROR'
            [System.Windows.Forms.MessageBox]::Show($dlg, "Could not delete '$targetName':`r`n$($_.Exception.Message)", 'Delete Printer Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
        finally {
            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
        }
    })

    $dlg.Add_FormClosed({
        if ($null -ne $glowTimer) {
            try { $glowTimer.Stop() } catch {}
            try { $glowTimer.Dispose() } catch {}
        }
    })

    & $populateList
    [void]$dlg.ShowDialog($OwnerForm)
    $dlg.Dispose()
    return [bool]$dlgState.MainListChanged
}

# -------------------------------------------------------------------------
# Top-Level Protected Startup (Never exit silently when launched hidden)
# -------------------------------------------------------------------------
try {
    Write-SetupLog -Message '=== CITS Self-Service Printer Installer Started ==='
    Write-SetupLog -Message "Script root: $Script:ScriptRoot"
    Write-SetupLog -Message "Running as: $([Security.Principal.WindowsIdentity]::GetCurrent().Name)"

    if (-not (Test-IsAdministrator)) {
        Write-SetupLog -Message 'Installer launched without Administrator privileges.' -Level 'ERROR'
        Clear-ReadySignalFile
        [System.Windows.Forms.MessageBox]::Show(
            "Administrator privileges are required to install printer drivers.`r`n`r`nPlease close this message and double-click 'Double_Click_To_Install_Printers.cmd' on the DVD.",
            'CITS Printer Setup - Administrator Required',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        exit 1
    }

    $configPath = Join-Path $Script:ScriptRoot 'printers.json'
    if (-not [System.IO.File]::Exists($configPath)) {
        Write-SetupLog -Message "Configuration file missing: $configPath" -Level 'ERROR'
        Clear-ReadySignalFile
        [System.Windows.Forms.MessageBox]::Show(
            "Required setup file 'printers.json' was not found on this DVD.`r`nPlease contact CITS (chamara@sjp.ac.lk) for assistance.",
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

    $Script:PrintersList = New-Object System.Collections.Generic.List[object]
    foreach ($prItem in $Printers) {
        $Script:PrintersList.Add($prItem)
    }

    if ($Printers.Count -eq 0) {
        Write-SetupLog -Message 'No printers are defined in printers.json.' -Level 'ERROR'
        Clear-ReadySignalFile
        [System.Windows.Forms.MessageBox]::Show(
            "No printers are listed in this DVD's configuration. Please contact CITS (chamara@sjp.ac.lk).",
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
    $form.ClientSize = New-Object System.Drawing.Size(960, $Script:CollapsedClientHeight)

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

    $installedFontNames = @((New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name })
    $editIconFontName = if ($installedFontNames -contains 'Segoe Fluent Icons') { 'Segoe Fluent Icons' } elseif ($installedFontNames -contains 'Segoe MDL2 Assets') { 'Segoe MDL2 Assets' } else { 'Segoe UI Symbol' }
    $editIconFont = New-Object System.Drawing.Font($editIconFontName, 10.5)

    $toolTip = New-Object System.Windows.Forms.ToolTip
    $toolTip.AutoPopDelay = 8000
    $toolTip.InitialDelay = 300

    # Header Banner
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Location = New-Object System.Drawing.Point(0, 0)
    $pnlHeader.Size = New-Object System.Drawing.Size(960, 96)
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

    $titleMaxWidth = 868 - $titleLeft
    $picHeaderPrinter = New-Object System.Windows.Forms.PictureBox
    $picHeaderPrinter.Location = New-Object System.Drawing.Point(882, 20)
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
    $lblInstruction.Size = New-Object System.Drawing.Size(916, 26)
    $lblInstruction.Text = "Click 'Install' next to the printer you want to set up on this computer."
    $lblInstruction.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $lblInstruction.ForeColor = [System.Drawing.Color]::FromArgb(45, 52, 62)
    $form.Controls.Add($lblInstruction)

    # Scrollable Printer Cards Container
    $pnlPrinterList = New-Object System.Windows.Forms.Panel
    $pnlPrinterList.Location = New-Object System.Drawing.Point(22, 144)
    $pnlPrinterList.Size = New-Object System.Drawing.Size(916, 304)
    $pnlPrinterList.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
    $pnlPrinterList.AutoScroll = $true
    $pnlPrinterList.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $form.Controls.Add($pnlPrinterList)

    $Script:PrinterRows = New-Object System.Collections.Generic.List[PSCustomObject]
    $cardWidth = 892
    if ($Printers.Count -gt 3) {
        $cardWidth = 874
    }

    function Refresh-AllPrinterRows {
        $activeDefault = Get-ActiveDefaultPrinterName
        $snapshot = Get-InstalledPrintersSnapshot
        foreach ($row in $Script:PrinterRows) {
            $pName = [string]$row.Config.displayName
            $st = Get-PrinterInstallStatus -PrinterConfig $row.Config -ActiveDefaultName $activeDefault -Snapshot $snapshot
            $row.CurrentStatus = $st.Status
            $row.EffectiveQueueName = $st.EffectiveQueueName

            Apply-StatusBadgeStyle -BadgeLabel $row.StatusBadge -StatusText $st.Status
            $toolTip.SetToolTip($row.StatusBadge, $st.Detail)

            $paperLabel = 'A4'
            if ($row.Config.PSObject.Properties['paperSize'] -and -not [string]::IsNullOrWhiteSpace([string]$row.Config.paperSize)) {
                $paperLabel = ([string]$row.Config.paperSize).Trim()
            }
            if ($st.Status -in @('Installed', 'Installed (Default)', 'Needs Repair') -and
                -not [string]::IsNullOrWhiteSpace($st.EffectiveQueueName)) {
                $livePaper = Get-PrinterDefaultPaperSize -PrinterName $st.EffectiveQueueName
                if (-not [string]::IsNullOrWhiteSpace($livePaper)) {
                    $paperLabel = $livePaper
                }
            }
            $row.IpLabel.Text = "IP: $($row.Config.ipAddress) | Paper: $paperLabel"
            $toolTip.SetToolTip($row.IpLabel, "IP: $($row.Config.ipAddress) | Default Paper Size: $paperLabel")

            $cw = $row.Card.Width
            $row.MenuButton.Location = New-Object System.Drawing.Point(($cw - 32), 30)
            $row.MenuButton.Enabled = (-not $Script:IsInstalling)
            switch ($st.Status) {
                'Installed (Default)' {
                    $row.StatusBadge.Location = New-Object System.Drawing.Point(($cw - 516), 30)
                    $row.StatusBadge.Size = New-Object System.Drawing.Size(156, 36)

                    $row.MakeDefaultButton.Location = New-Object System.Drawing.Point(($cw - 352), 30)
                    $row.MakeDefaultButton.Size = New-Object System.Drawing.Size(128, 36)
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)
                    Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Active'

                    $row.TestPageButton.Location = New-Object System.Drawing.Point(($cw - 216), 30)
                    $row.TestPageButton.Size = New-Object System.Drawing.Size(90, 36)
                    $row.TestPageButton.Visible = $true
                    $row.TestPageButton.Enabled = (-not $Script:IsInstalling)

                    $row.InstallButton.Location = New-Object System.Drawing.Point(($cw - 118), 30)
                    $row.InstallButton.Size = New-Object System.Drawing.Size(80, 36)
                    $row.InstallButton.Text = 'Repair'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
                'Installed' {
                    $row.StatusBadge.Location = New-Object System.Drawing.Point(($cw - 516), 30)
                    $row.StatusBadge.Size = New-Object System.Drawing.Size(156, 36)

                    $row.MakeDefaultButton.Location = New-Object System.Drawing.Point(($cw - 352), 30)
                    $row.MakeDefaultButton.Size = New-Object System.Drawing.Size(128, 36)
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)
                    Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Neutral'

                    $row.TestPageButton.Location = New-Object System.Drawing.Point(($cw - 216), 30)
                    $row.TestPageButton.Size = New-Object System.Drawing.Size(90, 36)
                    $row.TestPageButton.Visible = $true
                    $row.TestPageButton.Enabled = (-not $Script:IsInstalling)

                    $row.InstallButton.Location = New-Object System.Drawing.Point(($cw - 118), 30)
                    $row.InstallButton.Size = New-Object System.Drawing.Size(80, 36)
                    $row.InstallButton.Text = 'Repair'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
                'Needs Repair' {
                    $row.StatusBadge.Location = New-Object System.Drawing.Point(($cw - 456), 30)
                    $row.StatusBadge.Size = New-Object System.Drawing.Size(164, 36)

                    $row.MakeDefaultButton.Location = New-Object System.Drawing.Point(($cw - 282), 30)
                    $row.MakeDefaultButton.Size = New-Object System.Drawing.Size(136, 36)
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                        $Script:PendingDefaultPrinterName.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Pending'
                    }
                    else {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Neutral'
                    }
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)

                    $row.TestPageButton.Visible = $false
                    $row.TestPageButton.Enabled = $false

                    $row.InstallButton.Location = New-Object System.Drawing.Point(($cw - 138), 30)
                    $row.InstallButton.Size = New-Object System.Drawing.Size(100, 36)
                    $row.InstallButton.Text = 'Repair'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
                default {
                    $row.StatusBadge.Location = New-Object System.Drawing.Point(($cw - 456), 30)
                    $row.StatusBadge.Size = New-Object System.Drawing.Size(164, 36)

                    $row.MakeDefaultButton.Location = New-Object System.Drawing.Point(($cw - 282), 30)
                    $row.MakeDefaultButton.Size = New-Object System.Drawing.Size(136, 36)
                    $row.MakeDefaultButton.Text = 'Default Printer'
                    if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                        $Script:PendingDefaultPrinterName.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Pending'
                    }
                    else {
                        Apply-MakeDefaultButtonStyle -Button $row.MakeDefaultButton -Mode 'Neutral'
                    }
                    $row.MakeDefaultButton.Enabled = (-not $Script:IsInstalling)

                    $row.TestPageButton.Visible = $false
                    $row.TestPageButton.Enabled = $false

                    $row.InstallButton.Location = New-Object System.Drawing.Point(($cw - 138), 30)
                    $row.InstallButton.Size = New-Object System.Drawing.Size(100, 36)
                    $row.InstallButton.Text = 'Install'
                    $row.InstallButton.BackColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
                    $row.InstallButton.Enabled = (-not $Script:IsInstalling)
                }
            }
        }
    }

    function Rebuild-PrinterCards {
        $pnlPrinterList.SuspendLayout()
        try {
            $pnlPrinterList.Controls.Clear()
            $Script:PrinterRows.Clear()

            $cw = 892
            if ($Script:PrintersList.Count -ge 3) {
                $cw = 874
            }
            $cardWidth = $cw

            $yCursor = 12
            foreach ($printer in $Script:PrintersList) {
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

        $maxNameWidth = $cardWidth - 616
        $nameFont = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
        $measuredNameW = ([System.Windows.Forms.TextRenderer]::MeasureText([string]$printer.displayName, $nameFont)).Width
        $actualNameW = [Math]::Min($maxNameWidth, ($measuredNameW + 4))

        $lblName = New-Object System.Windows.Forms.Label
        $lblName.Location = New-Object System.Drawing.Point(64, 10)
        $lblName.Size = New-Object System.Drawing.Size($actualNameW, 28)
        $lblName.Text = [string]$printer.displayName
        $lblName.Font = $nameFont
        $lblName.ForeColor = [System.Drawing.Color]::FromArgb(20, 24, 30)
        $lblName.BackColor = [System.Drawing.Color]::Transparent
        $lblName.AutoEllipsis = $true
        $card.Controls.Add($lblName)

        $editBtnX = 64 + $actualNameW + 2

        $btnEditName = New-Object System.Windows.Forms.Label
        $btnEditName.Location = New-Object System.Drawing.Point($editBtnX, 12)
        $btnEditName.Size = New-Object System.Drawing.Size(24, 24)
        $btnEditName.BackColor = [System.Drawing.Color]::White
        $btnEditName.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnEditName.AccessibleDescription = 'normal'
        $btnEditName.Add_Paint({
            param($s, $e)
            $g = $e.Graphics
            $isHover = ($s.AccessibleDescription -eq 'hover')
            $bgColor = if ($isHover) { [System.Drawing.Color]::FromArgb(240, 244, 249) } else { [System.Drawing.Color]::White }
            $iconColor = if ($isHover) { [System.Drawing.Color]::FromArgb(13, 110, 253) } else { [System.Drawing.Color]::FromArgb(108, 117, 125) }
            $bgBrush = New-Object System.Drawing.SolidBrush($bgColor)
            $borderPen = if ($isHover) { New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(210, 218, 228), 1) } else { $null }
            try {
                $g.FillRectangle($bgBrush, $s.ClientRectangle)
                if ($null -ne $borderPen) {
                    $g.DrawRectangle($borderPen, 0, 0, ($s.Width - 1), ($s.Height - 1))
                }
                $glyph = if ($editIconFontName -eq 'Segoe UI Symbol') { [string][char]0x270E } else { [string][char]0xE70F }
                $flags = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::NoPadding
                [System.Windows.Forms.TextRenderer]::DrawText($g, $glyph, $editIconFont, $s.ClientRectangle, $iconColor, $flags)
            }
            finally {
                if ($null -ne $borderPen) { $borderPen.Dispose() }
                $bgBrush.Dispose()
            }
        })
        $btnEditName.Add_MouseEnter({
            param($s, $e)
            $s.AccessibleDescription = 'hover'
            $s.Invalidate()
        })
        $btnEditName.Add_MouseLeave({
            param($s, $e)
            $s.AccessibleDescription = 'normal'
            $s.Invalidate()
        })
        $toolTip.SetToolTip($btnEditName, 'Rename this printer')
        $card.Controls.Add($btnEditName)
        $btnEditName.BringToFront()

        $lblSub = New-Object System.Windows.Forms.Label
        $lblSub.Location = New-Object System.Drawing.Point(64, 40)
        $lblSub.Size = New-Object System.Drawing.Size(($cardWidth - 576), 22)
        $lblSub.Text = [string]$printer.modelLabel
        $lblSub.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
        $lblSub.ForeColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
        $lblSub.BackColor = [System.Drawing.Color]::Transparent
        $lblSub.AutoEllipsis = $true
        $card.Controls.Add($lblSub)

        $lblIp = New-Object System.Windows.Forms.Label
        $lblIp.Location = New-Object System.Drawing.Point(64, 64)
        $lblIp.Size = New-Object System.Drawing.Size(190, 22)
        $lblIp.Text = "IP: $($printer.ipAddress) | Paper: A4"
        $lblIp.Font = New-Object System.Drawing.Font('Segoe UI', 9)
        $lblIp.ForeColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
        $lblIp.BackColor = [System.Drawing.Color]::Transparent
        $lblIp.AutoEllipsis = $true
        $card.Controls.Add($lblIp)

        $lblOnline = New-Object System.Windows.Forms.Label
        $lblOnline.Location = New-Object System.Drawing.Point(258, 62)
        $lblOnline.Size = New-Object System.Drawing.Size(94, 24)
        $lblOnline.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
        $lblOnline.BackColor = [System.Drawing.Color]::White
        $lblOnline.Cursor = [System.Windows.Forms.Cursors]::Hand
        $lblOnline.AccessibleDescription = 'normal'
        $lblOnline.Add_Paint({
            param($s, $e)
            $g = $e.Graphics
            $isHover = ($s.AccessibleDescription -eq 'hover')
            $bgColor = if ($isHover) { [System.Drawing.Color]::FromArgb(240, 244, 249) } else { [System.Drawing.Color]::White }
            $bgBrush = New-Object System.Drawing.SolidBrush($bgColor)
            $borderPen = if ($isHover) { New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(210, 218, 228), 1) } else { $null }
            $pen = New-Object System.Drawing.Pen($s.ForeColor, 1.7)
            $iconBrush = New-Object System.Drawing.SolidBrush($s.ForeColor)
            $prevMode = $g.SmoothingMode
            try {
                $g.FillRectangle($bgBrush, $s.ClientRectangle)
                if ($null -ne $borderPen) {
                    $g.DrawRectangle($borderPen, 0, 0, ($s.Width - 1), ($s.Height - 1))
                }
                $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
                $pen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
                $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
                [float]$ix = 5.0
                [float]$iy = [float](($s.Height - 10) / 2.0)
                $g.DrawArc($pen, $ix, $iy, [float]10.0, [float]10.0, [float]35, [float]290)
                $arrow = [System.Drawing.PointF[]]@(
                    (New-Object System.Drawing.PointF(($ix + 10.6), ($iy + 4.2))),
                    (New-Object System.Drawing.PointF(($ix + 10.4), ($iy + 0.3))),
                    (New-Object System.Drawing.PointF(($ix + 6.8), ($iy + 3.2)))
                )
                $g.FillPolygon($iconBrush, $arrow)

                $textRect = New-Object System.Drawing.Rectangle(20, 0, [Math]::Max(1, ($s.Width - 22)), $s.Height)
                $flags = [System.Windows.Forms.TextFormatFlags]::Left -bor
                    [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor
                    [System.Windows.Forms.TextFormatFlags]::SingleLine -bor
                    [System.Windows.Forms.TextFormatFlags]::NoPadding -bor
                    [System.Windows.Forms.TextFormatFlags]::EndEllipsis
                [System.Windows.Forms.TextRenderer]::DrawText($g, $s.Text, $s.Font, $textRect, $s.ForeColor, $flags)
            }
            finally {
                $g.SmoothingMode = $prevMode
                $iconBrush.Dispose()
                $pen.Dispose()
                if ($null -ne $borderPen) { $borderPen.Dispose() }
                $bgBrush.Dispose()
            }
        })
        $lblOnline.Add_MouseEnter({
            param($s, $e)
            $s.AccessibleDescription = 'hover'
            $s.Invalidate()
        })
        $lblOnline.Add_MouseLeave({
            param($s, $e)
            $s.AccessibleDescription = 'normal'
            $s.Invalidate()
        })
        Apply-OnlineStatusStyle -Label $lblOnline -State 'Checking'
        $toolTip.SetToolTip($lblOnline, 'Click to refresh printer online/offline status.')
        $card.Controls.Add($lblOnline)

        $lblStatus = New-Object System.Windows.Forms.Label
        $lblStatus.Location = New-Object System.Drawing.Point(($cardWidth - 430), 30)
        $lblStatus.Size = New-Object System.Drawing.Size(164, 36)
        $lblStatus.Text = 'Checking...'
        $lblStatus.BackColor = [System.Drawing.Color]::FromArgb(241, 243, 245)
        $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(88, 96, 104)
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

        $btnTestPage = New-Object System.Windows.Forms.Button
        $btnTestPage.Location = New-Object System.Drawing.Point(($cardWidth - 196), 30)
        $btnTestPage.Size = New-Object System.Drawing.Size(92, 36)
        $btnTestPage.Text = 'Test Page'
        $btnTestPage.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
        $btnTestPage.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 250)
        $btnTestPage.ForeColor = [System.Drawing.Color]::FromArgb(33, 37, 41)
        $btnTestPage.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnTestPage.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(196, 202, 210)
        $btnTestPage.FlatAppearance.BorderSize = 1
        $btnTestPage.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnTestPage.Visible = $false
        $card.Controls.Add($btnTestPage)

        $btnCardInstall = New-Object System.Windows.Forms.Button
        $btnCardInstall.Location = New-Object System.Drawing.Point(($cardWidth - 138), 30)
        $btnCardInstall.Size = New-Object System.Drawing.Size(100, 36)
        $btnCardInstall.Text = 'Install'
        $btnCardInstall.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        $btnCardInstall.BackColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
        $btnCardInstall.ForeColor = [System.Drawing.Color]::White
        $btnCardInstall.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnCardInstall.FlatAppearance.BorderSize = 0
        $btnCardInstall.Cursor = [System.Windows.Forms.Cursors]::Hand
        $card.Controls.Add($btnCardInstall)

        $btnCardMenu = New-Object System.Windows.Forms.Label
        $btnCardMenu.Location = New-Object System.Drawing.Point(($cardWidth - 32), 30)
        $btnCardMenu.Size = New-Object System.Drawing.Size(24, 36)
        $btnCardMenu.BackColor = [System.Drawing.Color]::White
        $btnCardMenu.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnCardMenu.AccessibleDescription = 'normal'
        $btnCardMenu.Add_Paint({
            param($s, $e)
            $g = $e.Graphics
            $isHover = ($s.AccessibleDescription -eq 'hover')
            $bgColor = if ($isHover) { [System.Drawing.Color]::FromArgb(240, 244, 249) } else { [System.Drawing.Color]::White }
            $dotColor = if ($isHover) { [System.Drawing.Color]::FromArgb(24, 28, 34) } else { [System.Drawing.Color]::FromArgb(100, 110, 122) }
            $bgBrush = New-Object System.Drawing.SolidBrush($bgColor)
            $borderPen = if ($isHover) { New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(210, 218, 228), 1) } else { $null }
            $dotBrush = New-Object System.Drawing.SolidBrush($dotColor)
            $prevMode = $g.SmoothingMode
            try {
                $g.FillRectangle($bgBrush, $s.ClientRectangle)
                if ($null -ne $borderPen) {
                    $g.DrawRectangle($borderPen, 0, 0, ($s.Width - 1), ($s.Height - 1))
                }
                $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
                [float]$cx = [float](($s.Width - 3.6) / 2.0)
                [float]$cy = [float](($s.Height - 3.6) / 2.0)
                $g.FillEllipse($dotBrush, $cx, ($cy - 6.0), [float]3.6, [float]3.6)
                $g.FillEllipse($dotBrush, $cx, $cy, [float]3.6, [float]3.6)
                $g.FillEllipse($dotBrush, $cx, ($cy + 6.0), [float]3.6, [float]3.6)
            }
            finally {
                $g.SmoothingMode = $prevMode
                $dotBrush.Dispose()
                if ($null -ne $borderPen) { $borderPen.Dispose() }
                $bgBrush.Dispose()
            }
        })
        $btnCardMenu.Add_MouseEnter({
            param($s, $e)
            $s.AccessibleDescription = 'hover'
            $s.Invalidate()
        })
        $btnCardMenu.Add_MouseLeave({
            param($s, $e)
            $s.AccessibleDescription = 'normal'
            $s.Invalidate()
        })
        $toolTip.SetToolTip($btnCardMenu, 'More options')
        $card.Controls.Add($btnCardMenu)

        $rowObj = [PSCustomObject]@{
            Config             = $printer
            Card               = $card
            NameLabel          = $lblName
            EditNameButton     = $btnEditName
            StatusBadge        = $lblStatus
            IpLabel            = $lblIp
            OnlineLabel        = $lblOnline
            MakeDefaultButton  = $btnMakeDefault
            TestPageButton     = $btnTestPage
            InstallButton      = $btnCardInstall
            MenuButton         = $btnCardMenu
            CurrentStatus      = 'Not Installed'
            EffectiveQueueName = ''
        }

        $card.Tag = $rowObj
        $btnEditName.Tag = $rowObj
        $lblOnline.Tag = $rowObj
        $btnMakeDefault.Tag = $rowObj
        $btnTestPage.Tag = $rowObj
        $btnCardInstall.Tag = $rowObj
        $btnCardMenu.Tag = $rowObj

        $btnCardMenu.Add_Click({
            param($sender, $e)
            if ($Script:IsInstalling) { return }
            $r = $sender.Tag
            if ($null -eq $r) { return }

            $ctx = New-Object System.Windows.Forms.ContextMenuStrip
            $miDelete = New-Object System.Windows.Forms.ToolStripMenuItem('Delete')
            $miDelete.ForeColor = [System.Drawing.Color]::FromArgb(180, 35, 45)
            $miDelete.Tag = $r
            $miDelete.Add_Click({
                param($ms, $me)
                $rowToDel = $ms.Tag
                if ($null -eq $rowToDel) { return }
                $delName = [string]$rowToDel.Config.displayName

                $confirm = [System.Windows.Forms.MessageBox]::Show(
                    $form,
                    "Are you sure you want to delete '$delName' from this list?`r`n`r`nThis removes the card from printers.json (it does not uninstall the printer from Windows).",
                    'Delete Printer Card',
                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                    [System.Windows.Forms.MessageBoxIcon]::Warning,
                    [System.Windows.Forms.MessageBoxDefaultButton]::Button2
                )
                if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) {
                    return
                }
                if (-not (Test-DirectoryWritable -DirectoryPath $Script:ScriptRoot)) {
                    [System.Windows.Forms.MessageBox]::Show($form, 'This setup folder is read-only, so the card cannot be deleted.', 'Read-Only Folder', 'OK', 'Warning') | Out-Null
                    return
                }

                try {
                    [void]$Script:PrintersList.Remove($rowToDel.Config)
                    Save-PackagePrintersJson -ConfigPath $configPath -ItUnitTitle $ItUnitTitle -DepartmentName $DepartmentName -PrintersList $Script:PrintersList
                    if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                        $Script:PendingDefaultPrinterName.Equals($delName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $Script:PendingDefaultPrinterName = $null
                    }
                    Write-SetupLog -Message "Deleted printer card '$delName' from $configPath."
                    Rebuild-PrinterCards
                    Refresh-AllPrinterRows
                    Refresh-AllPrintersOnlineStatus
                }
                catch {
                    Write-SetupLog -Message "Failed deleting printer card '$delName': $($_.Exception.Message)" -Level 'ERROR'
                    [System.Windows.Forms.MessageBox]::Show($form, "Could not delete '$delName':`r`n$($_.Exception.Message)", 'Delete Error', 'OK', 'Error') | Out-Null
                }
            })
            [void]$ctx.Items.Add($miDelete)
            $ctx.Show($sender, (New-Object System.Drawing.Point(0, $sender.Height)))
        })

        $btnEditName.Add_Click({
            param($sender, $e)
            if ($Script:IsInstalling) { return }
            $r = $sender.Tag
            if ($null -eq $r) { return }
            $oldName = [string]$r.Config.displayName
            $newName = Show-RenamePrinterDialog -OwnerForm $form -CurrentName $oldName
            if ($null -eq $newName -or $newName -ceq $oldName) { return }
            if ([string]::IsNullOrWhiteSpace($newName)) {
                [System.Windows.Forms.MessageBox]::Show($form, 'Printer name cannot be empty.', 'Invalid Name', 'OK', 'Warning') | Out-Null
                return
            }
            if ($newName -match '[\\,]') {
                [System.Windows.Forms.MessageBox]::Show($form, 'Printer name cannot contain backslash (\) or comma (,).', 'Invalid Name', 'OK', 'Warning') | Out-Null
                return
            }
            foreach ($other in $Script:PrintersList) {
                if ([object]::ReferenceEquals($other, $r.Config)) { continue }
                if (([string]$other.displayName).Trim().Equals($newName, [System.StringComparison]::OrdinalIgnoreCase)) {
                    [System.Windows.Forms.MessageBox]::Show($form, "A printer named '$newName' already exists in the list.", 'Duplicate Name', 'OK', 'Warning') | Out-Null
                    return
                }
            }
            if (-not (Test-DirectoryWritable -DirectoryPath $Script:ScriptRoot)) {
                [System.Windows.Forms.MessageBox]::Show($form, 'This setup folder is read-only, so the renamed printer cannot be saved.', 'Read-Only Folder', 'OK', 'Warning') | Out-Null
                return
            }

            try {
                $r.Config.displayName = $newName
                Save-PackagePrintersJson -ConfigPath $configPath -ItUnitTitle $ItUnitTitle -DepartmentName $DepartmentName -PrintersList $Script:PrintersList
                if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
                    $Script:PendingDefaultPrinterName.Equals($oldName, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $Script:PendingDefaultPrinterName = $newName
                }
                $r.NameLabel.Text = $newName
                $maxW = $r.Card.Width - 616
                $mW = ([System.Windows.Forms.TextRenderer]::MeasureText($r.NameLabel.Text, $r.NameLabel.Font)).Width
                $newActualW = [Math]::Min($maxW, ($mW + 4))
                $r.NameLabel.Size = New-Object System.Drawing.Size($newActualW, 28)
                $r.EditNameButton.Location = New-Object System.Drawing.Point((64 + $newActualW + 2), 12)
                $r.EditNameButton.BringToFront()
                Write-SetupLog -Message "Renamed printer '$oldName' -> '$newName' in $configPath."
                Refresh-AllPrinterRows
            }
            catch {
                $r.Config.displayName = $oldName
                Write-SetupLog -Message "Failed renaming printer '$oldName': $($_.Exception.Message)" -Level 'ERROR'
                [System.Windows.Forms.MessageBox]::Show($form, "Could not save renamed printer:`r`n$($_.Exception.Message)", 'Rename Error', 'OK', 'Error') | Out-Null
            }
        })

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
            $targetQueue = if (-not [string]::IsNullOrWhiteSpace([string]$r.EffectiveQueueName)) {
                [string]$r.EffectiveQueueName
            }
            else {
                $pName
            }

            if ($r.CurrentStatus -eq 'Installed (Default)') {
                try {
                    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
                    $Script:PendingDefaultPrinterName = $null
                    Clear-LegacyDefaultPrinter
                    Refresh-AllPrinterRows
                    $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
                    $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
                    $lblProgressStatus.Text = "$targetQueue is no longer set as your default printer."
                }
                catch {
                    Write-SetupLog -Message "Failed to clear default printer '$targetQueue': $($_.Exception.Message)" -Level 'ERROR'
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
                    Set-LegacyDefaultPrinter -PrinterName $targetQueue
                    Refresh-AllPrinterRows
                    $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(228, 246, 234)
                    $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
                    $lblProgressStatus.Text = "$targetQueue is now set as your default printer."
                }
                catch {
                    Write-SetupLog -Message "Failed to set '$targetQueue' as default: $($_.Exception.Message)" -Level 'ERROR'
                    [System.Windows.Forms.MessageBox]::Show(
                        "Could not set '$targetQueue' as your default printer:`r`n$($_.Exception.Message)",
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

        # Per-card Test Page button handler
        $btnTestPage.Add_Click({
            param($sender, $e)
            if ($Script:IsInstalling) { return }
            $r = $sender.Tag
            if ($null -eq $r) { return }
            $targetQueue = if (-not [string]::IsNullOrWhiteSpace([string]$r.EffectiveQueueName)) {
                [string]$r.EffectiveQueueName
            }
            else {
                [string]$r.Config.displayName
            }
            $targetIp = ([string]$r.Config.ipAddress).Trim()
            $targetPort = Get-PrinterPortNumber -PrinterConfig $r.Config

            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
            $r.TestPageButton.Enabled = $false
            try {
                $tpRes = Invoke-PrinterTestPage -PrinterName $targetQueue -IpAddress $targetIp -PortNumber $targetPort
                if (-not $tpRes.Success -and $tpRes.Offline) {
                    $ans = [System.Windows.Forms.MessageBox]::Show(
                        "$($tpRes.Message)`r`n`r`nPlease check that the printer is powered on and connected. Send the test page anyway?",
                        'Printer Appears Offline',
                        [System.Windows.Forms.MessageBoxButtons]::YesNo,
                        [System.Windows.Forms.MessageBoxIcon]::Warning
                    )
                    if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
                        $tpRes = Invoke-PrinterTestPage -PrinterName $targetQueue -SkipReachabilityCheck
                    }
                    else {
                        return
                    }
                }

                if ($tpRes.Success) {
                    $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(228, 246, 234)
                    $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
                    $lblProgressStatus.Text = "Test page sent to $targetQueue. Check the printer tray."
                }
                else {
                    [System.Windows.Forms.MessageBox]::Show(
                        "Could not send test page to '$targetQueue':`r`n$($tpRes.Message)",
                        'Test Page Error',
                        [System.Windows.Forms.MessageBoxButtons]::OK,
                        [System.Windows.Forms.MessageBoxIcon]::Error
                    ) | Out-Null
                }
            }
            finally {
                $r.TestPageButton.Enabled = (-not $Script:IsInstalling)
                [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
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
        }
        finally {
            $pnlPrinterList.ResumeLayout($true)
        }
    }

    Rebuild-PrinterCards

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
                $portNum = Get-PrinterPortNumber -PrinterConfig $row.Config
                $probeKey = "$ip`:$portNum"
                if (-not [string]::IsNullOrWhiteSpace($ip) -and -not $ipStatusMap.ContainsKey($probeKey)) {
                    $ipStatusMap[$probeKey] = $false
                    $client = New-Object System.Net.Sockets.TcpClient
                    $async = $null
                    try {
                        $async = $client.BeginConnect($ip, $portNum, $null, $null)
                    }
                    catch {
                        $async = $null
                    }
                    $probes.Add([PSCustomObject]@{
                        Key    = $probeKey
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
                $ipStatusMap[$probe.Key] = $isUp
            }

            foreach ($row in $Script:PrinterRows) {
                $ip = ([string]$row.Config.ipAddress).Trim()
                $portNum = Get-PrinterPortNumber -PrinterConfig $row.Config
                $probeKey = "$ip`:$portNum"
                $online = ($ipStatusMap.ContainsKey($probeKey) -and $ipStatusMap[$probeKey])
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
        [System.Windows.Forms.Application]::DoEvents()
        Clear-ReadySignalFile

        Refresh-AllPrinterRows

        $hasExistingDefault = $false
        foreach ($row in $Script:PrinterRows) {
            if ($row.CurrentStatus -eq 'Installed (Default)') {
                $hasExistingDefault = $true
                break
            }
        }
        if (-not $hasExistingDefault -and $Script:PrinterRows.Count -gt 0) {
            $firstRow = $Script:PrinterRows[0]
            if ($firstRow.CurrentStatus -in @('Not Installed', 'Needs Repair')) {
                $Script:PendingDefaultPrinterName = [string]$firstRow.Config.displayName
                Apply-MakeDefaultButtonStyle -Button $firstRow.MakeDefaultButton -Mode 'Pending'
            }
        }

        Refresh-AllPrintersOnlineStatus

        if (-not $form.IsDisposed) {
            $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
            $progressBar.Value = 0
            $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
            $lblProgressStatus.Text = "Ready. Click 'Install' on a printer above to begin."

            $Script:AutoRecheckTimer = New-Object System.Windows.Forms.Timer
            $Script:AutoRecheckTimer.Interval = 1300
            $Script:AutoRecheckTimer.Add_Tick({
                param($t, $args)
                $t.Stop()
                $t.Dispose()
                $Script:AutoRecheckTimer = $null
                if (-not $form.IsDisposed -and -not $Script:IsInstalling) {
                    Refresh-AllPrintersOnlineStatus
                }
            })
            $Script:AutoRecheckTimer.Start()
        }
    })

    # Status Banner & Progress Bar
    $pnlStatus = New-Object System.Windows.Forms.Panel
    $pnlStatus.Location = New-Object System.Drawing.Point(22, 460)
    $pnlStatus.Size = New-Object System.Drawing.Size(916, 90)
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
    $lblProgressStatus.Size = New-Object System.Drawing.Size(884, 44)
    $lblProgressStatus.Text = 'Checking installed printers and network status, please wait...'
    $lblProgressStatus.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
    $pnlStatus.Controls.Add($lblProgressStatus)

    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Location = New-Object System.Drawing.Point(16, 60)
    $progressBar.Size = New-Object System.Drawing.Size(884, 16)
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $progressBar.Value = 0
    $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
    $progressBar.MarqueeAnimationSpeed = 30
    $pnlStatus.Controls.Add($progressBar)

    # Bottom Bar
    $lnkTechnicianLog = New-Object System.Windows.Forms.LinkLabel
    $lnkTechnicianLog.Location = New-Object System.Drawing.Point(22, 574)
    $lnkTechnicianLog.Size = New-Object System.Drawing.Size(145, 24)
    $lnkTechnicianLog.Text = 'Technician Log'
    $lnkTechnicianLog.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
    $lnkTechnicianLog.LinkColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
    $lnkTechnicianLog.ActiveLinkColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
    $form.Controls.Add($lnkTechnicianLog)

    $lnkThisPcPrinters = New-Object System.Windows.Forms.LinkLabel
    $lnkThisPcPrinters.Location = New-Object System.Drawing.Point(174, 574)
    $lnkThisPcPrinters.Size = New-Object System.Drawing.Size(185, 24)
    $lnkThisPcPrinters.Text = "Add This PC's Printers"
    $lnkThisPcPrinters.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
    $lnkThisPcPrinters.LinkColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
    $lnkThisPcPrinters.ActiveLinkColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
    $lnkThisPcPrinters.Add_LinkClicked({
        if ($Script:IsInstalling) { return }
        $addedAny = Show-InstalledPrintersDialog -OwnerForm $form -ItUnitTitle $ItUnitTitle -DepartmentName $DepartmentName -PrintersList $Script:PrintersList -ConfigPath $configPath
        if ($addedAny) {
            Rebuild-PrinterCards
            Refresh-AllPrinterRows
            Refresh-AllPrintersOnlineStatus
        }
        else {
            Refresh-AllPrinterRows
        }
    })
    $form.Controls.Add($lnkThisPcPrinters)

    $lblContact = New-Object System.Windows.Forms.Label
    $lblContact.Location = New-Object System.Drawing.Point(375, 574)
    $lblContact.Size = New-Object System.Drawing.Size(260, 24)
    $lblContact.Text = 'Contact: chamara@sjp.ac.lk'
    $lblContact.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
    $lblContact.ForeColor = [System.Drawing.Color]::FromArgb(115, 122, 132)
    $form.Controls.Add($lblContact)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Location = New-Object System.Drawing.Point(828, 564)
    $btnClose.Size = New-Object System.Drawing.Size(110, 42)
    $btnClose.Text = 'Close'
    $btnClose.Font = New-Object System.Drawing.Font('Segoe UI', 11)
    $btnClose.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $btnClose.Add_Click({ $form.Close() })
    $form.Controls.Add($btnClose)

    # Collapsible Technician Log Panel
    $pnlDetails = New-Object System.Windows.Forms.Panel
    $pnlDetails.Location = New-Object System.Drawing.Point(22, 624)
    $pnlDetails.Size = New-Object System.Drawing.Size(916, 192)
    $pnlDetails.Visible = $false
    $form.Controls.Add($pnlDetails)

    $lblLogTitle = New-Object System.Windows.Forms.Label
    $lblLogTitle.Location = New-Object System.Drawing.Point(0, 4)
    $lblLogTitle.Size = New-Object System.Drawing.Size(740, 22)
    $lblLogTitle.Text = "Technician Log (Saved to $Script:LogFilePath)"
    $lblLogTitle.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $lblLogTitle.ForeColor = [System.Drawing.Color]::FromArgb(80, 88, 98)
    $lblLogTitle.AutoEllipsis = $true
    $pnlDetails.Controls.Add($lblLogTitle)

    $btnCopyLog = New-Object System.Windows.Forms.Button
    $btnCopyLog.Location = New-Object System.Drawing.Point(796, 0)
    $btnCopyLog.Size = New-Object System.Drawing.Size(120, 28)
    $btnCopyLog.Text = 'Copy Log'
    $btnCopyLog.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $btnCopyLog.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $pnlDetails.Controls.Add($btnCopyLog)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Location = New-Object System.Drawing.Point(0, 34)
    $txtLog.Size = New-Object System.Drawing.Size(916, 156)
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
        $lnkThisPcPrinters.Enabled = $Enabled
        foreach ($row in $Script:PrinterRows) {
            if (-not $Enabled) {
                $row.EditNameButton.Enabled = $false
                $row.MenuButton.Enabled = $false
                $row.MakeDefaultButton.Enabled = $false
                $row.TestPageButton.Enabled = $false
                $row.InstallButton.Enabled = $false
            }
            else {
                $row.EditNameButton.Enabled = $true
                $row.MenuButton.Enabled = $true
            }
        }
        if ($Enabled) {
            Refresh-AllPrinterRows
        }
    }

    function Set-ProgressBarInstant {
        param(
            [Parameter(Mandatory = $true)]
            [int]$Value
        )
        if ($null -eq $progressBar -or $progressBar.IsDisposed) { return }
        $clamped = [Math]::Max($progressBar.Minimum, [Math]::Min($progressBar.Maximum, $Value))
        if ($clamped -eq $progressBar.Maximum) {
            $origMax = $progressBar.Maximum
            $progressBar.Maximum = $origMax + 1
            $progressBar.Value = $clamped + 1
            $progressBar.Value = $clamped
            $progressBar.Maximum = $origMax
        }
        else {
            $progressBar.Value = $clamped + 1
            $progressBar.Value = $clamped
        }
        $progressBar.Refresh()
    }

    function Ensure-PrintSpoolerRunning {
        $lblProgressStatus.Text = 'Checking Windows Print Spooler service...'
        $pnlStatus.Refresh()
        [System.Windows.Forms.Application]::DoEvents()

        $spooler = Get-Service -Name 'Spooler' -ErrorAction Stop
        if ($spooler.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
            Write-SetupLog -Message "Print Spooler service is '$($spooler.Status)'. Starting Spooler..."
            $lblProgressStatus.Text = 'Starting Windows Print Spooler service...'
            $pnlStatus.Refresh()
            [System.Windows.Forms.Application]::DoEvents()
            Start-Service -Name 'Spooler' -ErrorAction Stop
            $spooler.WaitForStatus([System.ServiceProcess.ServiceControllerStatus]::Running, [TimeSpan]::FromSeconds(15))
        }
        Write-SetupLog -Message 'Print Spooler service is Running.'
    }

    function Confirm-WiredEthernetOrProceed {
        if (-not (Test-WiredEthernetConnected)) {
            $lanAnswer = [System.Windows.Forms.MessageBox]::Show(
                "No active wired Ethernet (LAN) connection was detected on this computer. Department printers normally require a wired LAN cable to print.`r`n`r`nDo you still want to proceed with the installation anyway?",
                'Wired Network Not Detected',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            if ($lanAnswer -ne [System.Windows.Forms.DialogResult]::Yes) {
                Write-SetupLog -Message 'User cancelled installation after wired Ethernet warning.'
                return $false
            }
            Write-SetupLog -Message 'User chose to proceed without an active wired Ethernet connection.' -Level 'WARN'
        }
        return $true
    }

    # ---------------------------------------------------------------------
    # Installation Engine (Single Printer)
    # ---------------------------------------------------------------------
    function Install-PrinterCore {
        param(
            [Parameter(Mandatory = $true)]
            $PrinterConfig
        )

        $p = $PrinterConfig
        $pName = [string]$p.displayName
        $pIp = ([string]$p.ipAddress).Trim()
        $pPortNum = Get-PrinterPortNumber -PrinterConfig $p
        $pDriver = [string]$p.driverName
        $isBuiltIn = Test-IsBuiltInDriverConfig -PrinterConfig $p
        $a4Applied = $true

        Write-SetupLog -Message '------------------------------------------------------------'
        Write-SetupLog -Message "Installing: $pName ($($p.modelLabel), IP: ${pIp}:${pPortNum})"

        if ($isBuiltIn) {
            Write-SetupLog -Message "Using built-in Windows driver '$pDriver' (skipping pnputil.exe)."
            $lblProgressStatus.Text = "Step 1 of 4: Using built-in Windows driver for $pName..."
            Set-ProgressBarInstant -Value 20
            [System.Windows.Forms.Application]::DoEvents()
        }
        else {
            $infRelative = ([string]$p.infRelativePath).TrimStart('\', '/')
            $infFullPath = Join-Path $Script:ScriptRoot $infRelative
            if (-not [System.IO.File]::Exists($infFullPath)) {
                throw "Driver INF file not found: $infFullPath"
            }

            $lblProgressStatus.Text = "Step 1 of 4: Staging driver files for $pName..."
            Set-ProgressBarInstant -Value 20
            [System.Windows.Forms.Application]::DoEvents()

            Invoke-StageDriverWithPnpUtil -InfFullPath $infFullPath
        }

        # Register printer driver (retry once if Spooler needs a moment after pnputil indexing)
        $lblProgressStatus.Text = "Step 2 of 4: Registering driver for $pName..."
        Set-ProgressBarInstant -Value 42
        [System.Windows.Forms.Application]::DoEvents()
        Write-SetupLog -Message "Registering printer driver '$pDriver'..."
        try {
            Add-PrinterDriver -Name $pDriver -ErrorAction Stop
        }
        catch {
            Write-SetupLog -Message "First Add-PrinterDriver attempt for '$pDriver' failed ($($_.Exception.Message)); retrying once after 1.5s..." -Level 'WARN'
            for ($w = 0; $w -lt 15; $w++) {
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 100
            }
            Add-PrinterDriver -Name $pDriver -ErrorAction Stop
        }

        # Configure Static TCP/IP Port (SNMP disabled by omission)
        $portName = if ($pPortNum -eq 9100) { "IP_$pIp" } else { "IP_${pIp}_$pPortNum" }
        $lblProgressStatus.Text = "Step 3 of 4: Configuring network port for $pName..."
        Set-ProgressBarInstant -Value 62
        [System.Windows.Forms.Application]::DoEvents()

        $existingPort = $null
        try {
            $existingPort = Get-PrinterPort -Name $portName -ErrorAction SilentlyContinue
        }
        catch {
            $existingPort = $null
        }
        if ($null -eq $existingPort) {
            Write-SetupLog -Message "Creating TCP/IP port '$portName' -> ${pIp}:${pPortNum} (SNMP disabled by omission)..."
            Add-PrinterPort -Name $portName -PrinterHostAddress $pIp -PortNumber $pPortNum -ErrorAction Stop
        }
        else {
            Write-SetupLog -Message "Port '$portName' already exists."
        }

        # Replace/Create queue safely (exact-name isolation + pending-deletion poll)
        $lblProgressStatus.Text = "Step 4 of 4: Setting up $pName..."
        Set-ProgressBarInstant -Value 80
        [System.Windows.Forms.Application]::DoEvents()

        $existingQueue = $null
        try {
            $existingQueue = Get-Printer -Name $pName -ErrorAction SilentlyContinue
        }
        catch {
            $existingQueue = $null
        }
        if ($null -ne $existingQueue) {
            Write-SetupLog -Message "Existing queue '$pName' found. Clearing jobs ONLY for '$pName' and removing queue..."
            try {
                Get-PrintJob -PrinterName $pName -ErrorAction SilentlyContinue | Remove-PrintJob -ErrorAction SilentlyContinue
            }
            catch {
                # Ignore job cleanup errors before queue removal
            }
            Remove-Printer -Name $pName -ErrorAction Stop

            $delSw = [System.Diagnostics.Stopwatch]::StartNew()
            while ($delSw.ElapsedMilliseconds -lt 5000) {
                $checkQueue = $null
                try {
                    $checkQueue = Get-Printer -Name $pName -ErrorAction SilentlyContinue
                }
                catch {
                    $checkQueue = $null
                }
                if ($null -eq $checkQueue) {
                    break
                }
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 250
            }
            $delSw.Stop()
            $remainingQueue = $null
            try {
                $remainingQueue = Get-Printer -Name $pName -ErrorAction SilentlyContinue
            }
            catch {
                $remainingQueue = $null
            }
            if ($null -ne $remainingQueue) {
                Write-SetupLog -Message "Timed out waiting for Spooler to clear '$pName'; attempting Add-Printer anyway." -Level 'WARN'
            }
        }

        Write-SetupLog -Message "Adding printer queue '$pName' (Driver='$pDriver', Port='$portName')..."
        Add-Printer -Name $pName -DriverName $pDriver -PortName $portName -ErrorAction Stop

        # Force A4 paper size as default (truthful reporting)
        try {
            Set-PrintConfiguration -PrinterName $pName -PaperSize A4 -ErrorAction Stop
            Write-SetupLog -Message "Configured default paper size to A4 for '$pName'."
        }
        catch {
            $a4Applied = $false
            Write-SetupLog -Message "Could not force A4 paper size on '$pName' (driver may use custom forms): $($_.Exception.Message)" -Level 'WARN'
        }

        # Apply pending default if requested for this printer
        if (-not [string]::IsNullOrWhiteSpace($Script:PendingDefaultPrinterName) -and
            $Script:PendingDefaultPrinterName.Equals($pName, [System.StringComparison]::OrdinalIgnoreCase)) {
            try {
                Set-LegacyDefaultPrinter -PrinterName $pName
            }
            catch {
                Write-SetupLog -Message "Printer installed, but could not set '$pName' as default: $($_.Exception.Message)" -Level 'WARN'
            }
            $Script:PendingDefaultPrinterName = $null
        }

        # Re-verify
        $activeDef = Get-ActiveDefaultPrinterName
        $verified = Get-PrinterInstallStatus -PrinterConfig $p -ActiveDefaultName $activeDef -AllowCimFallback
        Write-SetupLog -Message "Verification for '$pName': $($verified.Status) - $($verified.Detail)"

        if ($verified.Status -notin @('Installed', 'Installed (Default)')) {
            throw "Verification returned '$($verified.Status)'."
        }

        return [PSCustomObject]@{
            A4Applied = $a4Applied
            Status    = $verified.Status
        }
    }

    function Invoke-InstallSinglePrinter {
        param(
            [Parameter(Mandatory = $true)]
            $Row
        )

        if ($Script:IsInstalling) { return }

        $p = $Row.Config
        $pName = [string]$p.displayName
        $a4Applied = $true

        $Script:IsInstalling = $true
        Set-ControlsEnabledDuringInstall -Enabled $false
        $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 250)
        $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(40, 48, 58)
        $lblProgressStatus.Text = "Starting setup for $pName..."
        $progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
        Set-ProgressBarInstant -Value 10
        $pnlStatus.Refresh()
        [System.Windows.Forms.Application]::DoEvents()

        if (-not (Confirm-WiredEthernetOrProceed)) {
            $progressBar.Value = 0
            $lblProgressStatus.Text = "Ready. Click 'Install' on a printer above to begin."
            $Script:IsInstalling = $false
            Set-ControlsEnabledDuringInstall -Enabled $true
            return
        }

        try {
            Ensure-PrintSpoolerRunning
            $coreRes = Install-PrinterCore -PrinterConfig $p
            $a4Applied = [bool]$coreRes.A4Applied
            Set-ProgressBarInstant -Value 100

            $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(228, 246, 234)
            $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
            if ($a4Applied) {
                $lblProgressStatus.Text = "All Done! $pName is ready (A4 paper configured). You can click 'Default Printer', 'Test Page', or 'Close'."
            }
            else {
                $lblProgressStatus.Text = "All Done! $pName is ready. You can click 'Default Printer', 'Test Page', or 'Close'."
            }
        }
        catch {
            $errMsg = $_.Exception.Message
            Write-SetupLog -Message "Failed installing '$pName': $errMsg" -Level 'ERROR'
            $pnlStatus.BackColor = [System.Drawing.Color]::FromArgb(253, 232, 234)
            $lblProgressStatus.ForeColor = [System.Drawing.Color]::FromArgb(165, 28, 42)
            $lblProgressStatus.Text = "Installation did not complete for $pName. Click 'Technician Log' below for details or contact CITS (chamara@sjp.ac.lk)."
        }
        finally {
            $Script:IsInstalling = $false
            Set-ControlsEnabledDuringInstall -Enabled $true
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
        if ($null -ne $editIconFont) {
            $editIconFont.Dispose()
        }
        if ($null -ne $Script:AutoRecheckTimer) {
            try { $Script:AutoRecheckTimer.Stop() } catch {}
            try { $Script:AutoRecheckTimer.Dispose() } catch {}
            $Script:AutoRecheckTimer = $null
        }
    })

    [void]$form.ShowDialog()
}
catch {
    $fatalMsg = $_.Exception.Message
    Write-SetupLog -Message "Fatal startup error: $fatalMsg" -Level 'ERROR'
    Clear-ReadySignalFile
    [System.Windows.Forms.MessageBox]::Show(
        "CITS Printer Setup encountered an unexpected error while starting:`r`n`r`n$fatalMsg`r`n`r`nPlease contact CITS (chamara@sjp.ac.lk).",
        'CITS Printer Setup - Startup Error',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    ) | Out-Null
    exit 1
}
