#Requires -Version 5.1
<#
.SYNOPSIS
    CITS Admin Department Printer DVD Builder (Windows 10/11 64-bit).
.DESCRIPTION
    WinForms GUI utility for IT officers to assemble ready-to-burn department
    printer installation DVD folders and .ISO images, parse 64-bit printer driver
    .INF files, import printers installed on the reference PC, validate IPv4
    addresses, deduplicate shared driver folders, and emit UTF-8 (no BOM)
    printers.json packages into _System\.
#>

param(
    [switch]$SkipGui
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
if (-not $SkipGui) {
    [System.Windows.Forms.Application]::EnableVisualStyles()
}

$Script:AdminRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Script:AdminRoot)) {
    $Script:AdminRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
}
$Script:TemplateRoot = [System.IO.Path]::GetFullPath((Join-Path $Script:AdminRoot '..\CD_Package'))

# -------------------------------------------------------------------------
# Core Helper Functions (Testable without GUI)
# -------------------------------------------------------------------------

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

function Test-ValidIPv4 {
    param(
        [AllowEmptyString()]
        [string]$IpAddress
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

function Normalize-DirectoryPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $full = [System.IO.Path]::GetFullPath($Path).TrimEnd('\', '/')
    return ($full + '\')
}

function Test-PathInsideDirectory {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ChildPath,
        [Parameter(Mandatory = $true)]
        [string]$ParentDirectory
    )

    try {
        $normChild = [System.IO.Path]::GetFullPath($ChildPath)
        $normParent = Normalize-DirectoryPath -Path $ParentDirectory
        return $normChild.StartsWith($normParent, [System.StringComparison]::OrdinalIgnoreCase)
    }
    catch {
        return $false
    }
}

function Get-RelativePathFromBase {
    param(
        [Parameter(Mandatory = $true)]
        [string]$BaseDirectory,
        [Parameter(Mandatory = $true)]
        [string]$TargetPath
    )

    $normBase = Normalize-DirectoryPath -Path $BaseDirectory
    $normTarget = [System.IO.Path]::GetFullPath($TargetPath)
    if (-not $normTarget.StartsWith($normBase, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Target '$TargetPath' is not inside base directory '$BaseDirectory'."
    }
    return $normTarget.Substring($normBase.Length).Replace('/', '\')
}

function Read-InfFileText {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InfPath
    )

    $bytes = [System.IO.File]::ReadAllBytes($InfPath)
    if ($bytes.Length -eq 0) {
        return ''
    }

    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }

    $sampleLimit = [Math]::Min($bytes.Length, 512)
    if ($sampleLimit -ge 4) {
        $oddZeros = 0
        $evenChars = 0
        for ($i = 0; $i -lt ($sampleLimit - 1); $i += 2) {
            if ($bytes[$i] -ne 0 -and $bytes[$i + 1] -eq 0) {
                $oddZeros++
            }
            $evenChars++
        }
        if ($evenChars -gt 0 -and ($oddZeros / $evenChars) -gt 0.6) {
            return [System.Text.Encoding]::Unicode.GetString($bytes)
        }
    }

    try {
        $strictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
        return $strictUtf8.GetString($bytes)
    }
    catch {
        return [System.Text.Encoding]::Default.GetString($bytes)
    }
}

function Strip-InfComment {
    param(
        [AllowEmptyString()]
        [string]$Line
    )

    if ([string]::IsNullOrEmpty($Line)) {
        return ''
    }

    $inQuotes = $false
    $sb = New-Object System.Text.StringBuilder($Line.Length)
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($ch -eq '"') {
            if ($inQuotes -and ($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq '"') {
                [void]$sb.Append('""')
                $i++
                continue
            }
            $inQuotes = -not $inQuotes
            [void]$sb.Append($ch)
            continue
        }
        if ($ch -eq ';' -and -not $inQuotes) {
            break
        }
        [void]$sb.Append($ch)
    }
    return $sb.ToString().Trim()
}

function Split-InfAssignment {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Line
    )

    $inQuotes = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = $Line[$i]
        if ($ch -eq '"') {
            if ($inQuotes -and ($i + 1) -lt $Line.Length -and $Line[$i + 1] -eq '"') {
                $i++
                continue
            }
            $inQuotes = -not $inQuotes
            continue
        }
        if ($ch -eq '=' -and -not $inQuotes) {
            return [PSCustomObject]@{
                Left  = $Line.Substring(0, $i).Trim()
                Right = $Line.Substring($i + 1).Trim()
            }
        }
    }
    return $null
}

function Unquote-InfValue {
    param(
        [AllowEmptyString()]
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return ''
    }
    $t = $Value.Trim()
    if ($t.Length -ge 2 -and $t.StartsWith('"') -and $t.EndsWith('"')) {
        $t = $t.Substring(1, $t.Length - 2).Replace('""', '"')
    }
    return $t.Trim()
}

function Resolve-InfTokens {
    param(
        [AllowEmptyString()]
        [string]$Text,
        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$StringsMap
    )

    if ([string]::IsNullOrEmpty($Text)) {
        return ''
    }

    $unquoted = Unquote-InfValue -Value $Text
    $resolved = [System.Text.RegularExpressions.Regex]::Replace(
        $unquoted,
        '%([^%]*)%',
        {
            param($m)
            $key = $m.Groups[1].Value
            if ($key -eq '') {
                return '%'
            }
            if ($StringsMap.Contains($key)) {
                return [string]$StringsMap[$key]
            }
            return $m.Value
        }
    )
    return $resolved.Trim()
}

function Parse-PrinterInfContent {
    param(
        [AllowEmptyString()]
        [string]$Content
    )

    if ([string]::IsNullOrWhiteSpace($Content)) {
        return [string[]]@()
    }

    $rawLines = $Content -split "`r?`n"
    $logicalLines = New-Object System.Collections.Generic.List[string]
    $acc = ''
    foreach ($rawLine in $rawLines) {
        $clean = Strip-InfComment -Line $rawLine
        if ([string]::IsNullOrWhiteSpace($clean)) {
            if (-not [string]::IsNullOrWhiteSpace($acc)) {
                $logicalLines.Add($acc)
                $acc = ''
            }
            continue
        }
        if ($clean.EndsWith('\')) {
            $acc += $clean.Substring(0, $clean.Length - 1).TrimEnd() + ' '
        }
        else {
            if (-not [string]::IsNullOrWhiteSpace($acc)) {
                $logicalLines.Add(($acc + $clean).Trim())
                $acc = ''
            }
            else {
                $logicalLines.Add($clean)
            }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($acc)) {
        $logicalLines.Add($acc.Trim())
    }

    $sections = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[string]]' ([System.StringComparer]::OrdinalIgnoreCase)
    $currentSection = ''
    foreach ($line in $logicalLines) {
        if ($line -match '^\[([^\]]+)\]$') {
            $currentSection = $Matches[1].Trim()
            if (-not $sections.ContainsKey($currentSection)) {
                $sections[$currentSection] = New-Object System.Collections.Generic.List[string]
            }
            continue
        }
        if (-not [string]::IsNullOrEmpty($currentSection)) {
            $sections[$currentSection].Add($line)
        }
    }

    $stringsMap = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($secName in @('Strings', 'Strings.0409')) {
        if ($sections.ContainsKey($secName)) {
            foreach ($line in $sections[$secName]) {
                $pair = Split-InfAssignment -Line $line
                if ($null -ne $pair -and -not [string]::IsNullOrWhiteSpace($pair.Left)) {
                    $tokenKey = Unquote-InfValue -Value $pair.Left
                    $tokenVal = Unquote-InfValue -Value $pair.Right
                    $stringsMap[$tokenKey] = $tokenVal
                }
            }
        }
    }

    if (-not $sections.ContainsKey('Manufacturer')) {
        return [string[]]@()
    }

    $targetModelSections = New-Object System.Collections.Generic.List[string]
    $seenSections = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($mfgLine in $sections['Manufacturer']) {
        $pair = Split-InfAssignment -Line $mfgLine
        if ($null -eq $pair -or [string]::IsNullOrWhiteSpace($pair.Right)) {
            continue
        }

        $parts = @($pair.Right -split ',' | ForEach-Object { Unquote-InfValue -Value $_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($parts.Count -eq 0) {
            continue
        }

        $baseModelSection = $parts[0]
        $amd64Matches = New-Object System.Collections.Generic.List[string]

        if ($parts.Count -gt 1) {
            for ($idx = 1; $idx -lt $parts.Count; $idx++) {
                $targetDec = $parts[$idx]
                if ($targetDec -match '^NTamd64(\..+)?$') {
                    $candidateSection = "$baseModelSection.$targetDec"
                    if ($sections.ContainsKey($candidateSection)) {
                        $amd64Matches.Add($candidateSection)
                    }
                }
            }
        }

        if ($amd64Matches.Count -gt 0) {
            foreach ($sec in $amd64Matches) {
                if ($seenSections.Add($sec)) {
                    $targetModelSections.Add($sec)
                }
            }
        }
        elseif ($parts.Count -eq 1 -and $sections.ContainsKey($baseModelSection)) {
            if ($seenSections.Add($baseModelSection)) {
                $targetModelSections.Add($baseModelSection)
            }
        }
        elseif ($sections.ContainsKey("$baseModelSection.NTamd64")) {
            $fallbackAmd64 = "$baseModelSection.NTamd64"
            if ($seenSections.Add($fallbackAmd64)) {
                $targetModelSections.Add($fallbackAmd64)
            }
        }
        elseif ($sections.ContainsKey($baseModelSection)) {
            if ($seenSections.Add($baseModelSection)) {
                $targetModelSections.Add($baseModelSection)
            }
        }
    }

    $drivers = New-Object System.Collections.Generic.List[string]
    $seenDrivers = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($modelSec in $targetModelSections) {
        if (-not $sections.ContainsKey($modelSec)) {
            continue
        }
        foreach ($modelLine in $sections[$modelSec]) {
            $pair = Split-InfAssignment -Line $modelLine
            if ($null -eq $pair -or [string]::IsNullOrWhiteSpace($pair.Left)) {
                continue
            }
            $driverName = Resolve-InfTokens -Text $pair.Left -StringsMap $stringsMap
            if (-not [string]::IsNullOrWhiteSpace($driverName)) {
                if ($seenDrivers.Add($driverName)) {
                    $drivers.Add($driverName)
                }
            }
        }
    }

    $sorted = @($drivers | Sort-Object)
    return [string[]]$sorted
}

function Parse-PrinterInfDrivers {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InfPath
    )

    if (-not (Test-Path -LiteralPath $InfPath -PathType Leaf)) {
        return [string[]]@()
    }
    $text = Read-InfFileText -InfPath $InfPath
    return (Parse-PrinterInfContent -Content $text)
}

function ConvertTo-DepartmentPrintersJson {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ItUnitTitle,
        [Parameter(Mandatory = $true)]
        [string]$Department,
        [AllowEmptyCollection()]
        [array]$Printers = @()
    )

    $printerList = New-Object System.Collections.Generic.List[object]
    foreach ($p in $Printers) {
        if ($null -eq $p) { continue }
        $isBuiltIn = $false
        if ($p.PSObject.Properties['isBuiltIn'] -and [bool]$p.isBuiltIn) {
            $isBuiltIn = $true
        }
        elseif ($p.PSObject.Properties['infRelativePath'] -and ([string]$p.infRelativePath).Trim().Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase)) {
            $isBuiltIn = $true
        }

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
        if ($p.PSObject.Properties['portNumber']) {
            $pNum = 0
            if ([int]::TryParse([string]$p.portNumber, [ref]$pNum) -and $pNum -ge 1 -and $pNum -le 65535 -and $pNum -ne 9100) {
                $itemHash['portNumber'] = $pNum
            }
        }

        $printerList.Add($itemHash)
    }

    $payload = [ordered]@{
        itUnitTitle = $ItUnitTitle
        department  = $Department
        printers    = $printerList
    }

    return ($payload | ConvertTo-Json -Depth 5)
}

function Get-DirectorySizeBytes {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DirectoryPath
    )

    if (-not (Test-Path -LiteralPath $DirectoryPath -PathType Container)) {
        return [int64]0
    }

    [int64]$total = 0
    try {
        foreach ($file in [System.IO.Directory]::EnumerateFiles($DirectoryPath, '*', [System.IO.SearchOption]::AllDirectories)) {
            try {
                $fi = New-Object System.IO.FileInfo($file)
                $total += $fi.Length
            }
            catch {
                # Ignore unreadable individual file
            }
        }
    }
    catch {
        # Ignore directory enumeration errors
    }
    return $total
}

function Get-SanitizedFolderName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name,
        [string]$Fallback = 'Driver'
    )

    $clean = [System.Text.RegularExpressions.Regex]::Replace($Name.Trim(), '[^A-Za-z0-9._-]+', '_')
    $clean = $clean.Trim('_', '.')
    if ([string]::IsNullOrWhiteSpace($clean)) {
        return $Fallback
    }
    return $clean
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
    $clean = Get-SanitizedFolderName -Name $stripped -Fallback $Fallback
    if ($clean.Length -gt $MaxLength) {
        $clean = $clean.Substring(0, $MaxLength).Trim('_', '.')
        if ([string]::IsNullOrWhiteSpace($clean)) {
            return $Fallback
        }
    }
    return $clean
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

function Get-LocalInstalledPrintersInfo {
    $results = New-Object System.Collections.Generic.List[object]

    $allPrinters = @()
    $allPorts = @()
    $allDrivers = @()
    try { $allPrinters = @(Get-Printer -ErrorAction SilentlyContinue | Sort-Object Name) } catch { $allPrinters = @() }
    try { $allPorts = @(Get-PrinterPort -ErrorAction SilentlyContinue) } catch { $allPorts = @() }
    try { $allDrivers = @(Get-PrinterDriver -ErrorAction SilentlyContinue) } catch { $allDrivers = @() }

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
                    Type       = 'Local'
                })
            }
            $allPrinters = @($regPrinters | Sort-Object Name)
        }
        catch {
            $allPrinters = @()
        }
    }

    $portsByName = New-Object 'System.Collections.Generic.Dictionary[string, object]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($pt in $allPorts) {
        if ($null -ne $pt -and -not [string]::IsNullOrWhiteSpace([string]$pt.Name)) {
            $portsByName[[string]$pt.Name] = $pt
        }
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
            # Ignore registry TCP/IP port fallback failure
        }
    }

    $driversByName = New-Object 'System.Collections.Generic.Dictionary[string, object]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($dr in $allDrivers) {
        if ($null -ne $dr -and -not [string]::IsNullOrWhiteSpace([string]$dr.Name)) {
            $driversByName[[string]$dr.Name] = $dr
        }
    }

    if ($driversByName.Count -eq 0) {
        try {
            foreach ($drvVer in @('Version-3', 'Version-4')) {
                $drvRegBase = "HKLM:\SYSTEM\CurrentControlSet\Control\Print\Environments\Windows x64\Drivers\$drvVer"
                foreach ($dk in @(Get-ChildItem $drvRegBase -ErrorAction SilentlyContinue)) {
                    if ($null -eq $dk -or [string]::IsNullOrWhiteSpace([string]$dk.PSChildName)) { continue }
                    if ($driversByName.ContainsKey([string]$dk.PSChildName)) { continue }
                    $dProps = Get-ItemProperty -LiteralPath $dk.PSPath -ErrorAction SilentlyContinue
                    if ($null -eq $dProps) { continue }
                    $dInf = if ($dProps.PSObject.Properties['InfPath']) { [string]$dProps.InfPath } else { '' }
                    $dMfg = if ($dProps.PSObject.Properties['Manufacturer']) { [string]$dProps.Manufacturer } else { '' }
                    $dCore = if ($dProps.PSObject.Properties['Core Driver Dependencies']) { $dProps.'Core Driver Dependencies' } else { $null }
                    $driversByName[[string]$dk.PSChildName] = [PSCustomObject]@{
                        Name                   = [string]$dk.PSChildName
                        InfPath                = $dInf
                        Manufacturer           = $dMfg
                        CoreDriverDependencies = $dCore
                    }
                }
            }
        }
        catch {
            # Ignore registry driver fallback failure
        }
    }

    foreach ($pr in $allPrinters) {
        if ($null -eq $pr) { continue }
        $pName = [string]$pr.Name
        if ($pName -match '^S-1-5-') { continue }
        $pPortName = [string]$pr.PortName
        $pDriverName = [string]$pr.DriverName
        $pType = if ($pr.PSObject.Properties['Type']) { [string]$pr.Type } else { '' }

        $isVirtual = ($pPortName -match '^(PORTPROMPT:|FILE:|SHRFAX:|NUL:|AD_Port)' -or
            $pPortName -like '*OneNote*' -or
            $pName -match '^(Microsoft Print to PDF|Microsoft XPS Document Writer|Fax|OneNote|Send To OneNote|AnyDesk|Adobe PDF|Foxit.*PDF|CutePDF|Bullzip)' -or
            $pDriverName -match '(Microsoft Print To PDF|Microsoft XPS Document Writer|Microsoft Shared Fax|OneNote|AnyDesk)')

        $ipAddress = ''
        $portNumber = 9100
        $portKindNote = ''
        $portReady = $false

        if ($pType -eq 'Connection' -or $pName.StartsWith('\\')) {
            $portKindNote = 'Shared UNC Printer (enter direct IP if network printer)'
        }
        elseif ($pPortName -match '^(USB|LPT|COM)') {
            $portKindNote = "Local port ($pPortName) - needs network IP"
        }
        elseif ($portsByName.ContainsKey($pPortName)) {
            $ptObj = $portsByName[$pPortName]
            $hostRaw = if ($ptObj.PSObject.Properties['PrinterHostAddress']) { ([string]$ptObj.PrinterHostAddress).Trim() } else { '' }
            if ($ptObj.PSObject.Properties['PortNumber']) {
                $pnParsed = 0
                if ([int]::TryParse([string]$ptObj.PortNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
                    $portNumber = $pnParsed
                }
            }

            if (-not [string]::IsNullOrWhiteSpace($hostRaw)) {
                if (Test-ValidIPv4 -IpAddress $hostRaw) {
                    $ipAddress = $hostRaw
                    $portReady = $true
                }
                else {
                    try {
                        $dnsAddrs = @([System.Net.Dns]::GetHostAddresses($hostRaw) | Where-Object {
                            $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork
                        })
                        if ($dnsAddrs.Count -gt 0) {
                            $candidateIp = $dnsAddrs[0].IPAddressToString
                            if (Test-ValidIPv4 -IpAddress $candidateIp) {
                                $ipAddress = $candidateIp
                                $portReady = $true
                                $portKindNote = "Resolved hostname '$hostRaw' -> $ipAddress"
                            }
                        }
                    }
                    catch {
                        $portKindNote = "Hostname '$hostRaw' did not resolve to IPv4"
                    }
                }
            }

            if (-not $portReady -and $pPortName -match '^WSD') {
                $portKindNote = 'WSD Port (IP unknown - edit IP after import)'
            }
            elseif (-not $portReady -and [string]::IsNullOrWhiteSpace($portKindNote)) {
                $portKindNote = "Port: $pPortName"
            }
        }
        elseif ($pPortName -match '^WSD') {
            $portKindNote = 'WSD Port (IP unknown - edit IP after import)'
        }
        else {
            $portKindNote = "Port: $pPortName"
        }

        $infFullPath = ''
        $driverRootPath = ''
        $isBuiltIn = $false
        $driverReady = $false
        $driverNote = ''

        if ($driversByName.ContainsKey($pDriverName)) {
            $drvObj = $driversByName[$pDriverName]
            $rawInf = if ($drvObj.PSObject.Properties['InfPath']) { ([string]$drvObj.InfPath).Trim() } else { '' }
            $drvMfg = if ($drvObj.PSObject.Properties['Manufacturer']) { ([string]$drvObj.Manufacturer).Trim() } else { '' }
            $hasCoreDeps = ($drvObj.PSObject.Properties['CoreDriverDependencies'] -and
                $null -ne $drvObj.CoreDriverDependencies -and
                @($drvObj.CoreDriverDependencies).Count -gt 0)

            $infLeaf = if (-not [string]::IsNullOrWhiteSpace($rawInf)) { [System.IO.Path]::GetFileName($rawInf) } else { '' }
            $looksInbox = ($infLeaf -match '^(ntprint|prnms[0-9]{3})\.inf$' -or
                $rawInf -match '(?i)\\Windows\\INF\\ntprint\.inf$' -or
                ($drvMfg -eq 'Microsoft' -and $pDriverName -match '(Class Driver|Generic / Text Only)'))

            if ($looksInbox) {
                $isBuiltIn = $true
                $infFullPath = 'BUILTIN'
                $driverRootPath = ''
                $driverReady = $true
                $driverNote = 'Built-in Windows Driver'
            }
            elseif (-not [string]::IsNullOrWhiteSpace($rawInf) -and (Test-Path -LiteralPath $rawInf -PathType Leaf)) {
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
                $infFullPath = $fullInf
                $driverRootPath = $candRoot
                $driverReady = $true
                $driverNote = "DriverStore INF: $infLeaf"
                if ($hasCoreDeps) {
                    $driverNote += ' (v4 driver - verify offline install)'
                }
            }
            elseif ([string]::IsNullOrWhiteSpace($rawInf)) {
                $driverNote = 'Missing INF path (legacy .exe driver - browse .INF manually)'
            }
            else {
                $driverNote = "Driver INF not found on disk: $infLeaf"
            }
        }
        else {
            $driverNote = 'Driver metadata not found'
        }

        $statusLabel = if ($isVirtual) {
            'Virtual Printer'
        }
        elseif ($driverReady -and $portReady) {
            if ([string]::IsNullOrWhiteSpace($portKindNote)) { $driverNote } else { "$driverNote; $portKindNote" }
        }
        elseif ($driverReady) {
            "$driverNote; $portKindNote"
        }
        else {
            $driverNote
        }

        $defaultSel = (-not $isVirtual -and $driverReady -and $portReady)

        $paperSize = Get-PrinterDefaultPaperSize -PrinterName $pName

        $results.Add([PSCustomObject]@{
            PrinterName     = $pName
            ModelLabel      = $pDriverName
            IpAddress       = $ipAddress
            PortNumber      = $portNumber
            PortName        = $pPortName
            PaperSize       = $paperSize
            DriverName      = $pDriverName
            InfFullPath     = $infFullPath
            DriverRootPath  = $driverRootPath
            IsBuiltIn       = $isBuiltIn
            IsVirtual       = $isVirtual
            CanImport       = (-not $isVirtual -and ($driverReady -or $portReady))
            DefaultSelected = $defaultSel
            StatusLabel     = $statusLabel
        })
    }

    return $results.ToArray()
}

function Export-LocalPrinterDrivers {
    param(
        [AllowEmptyCollection()]
        [array]$SelectedPrinters = @(),
        [Parameter(Mandatory = $true)]
        [string]$DestinationFolder,
        [string]$ItUnitTitle = 'Centre for IT Services (CITS) - University of Sri Jayewardenepura',
        [string]$DepartmentName = ''
    )

    if ([string]::IsNullOrWhiteSpace($DestinationFolder)) {
        throw 'Destination export folder path cannot be empty.'
    }

    $destFull = [System.IO.Path]::GetFullPath($DestinationFolder.Trim()).TrimEnd('\', '/')
    $driversBaseDir = Join-Path $destFull 'Drivers'
    [void][System.IO.Directory]::CreateDirectory($destFull)
    [void][System.IO.Directory]::CreateDirectory($driversBaseDir)

    $rootToSubfolderMap = New-Object 'System.Collections.Generic.Dictionary[string, string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $usedSubfolderNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $usedDisplayNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $jsonPrinters = New-Object System.Collections.Generic.List[object]
    $builderEntries = New-Object System.Collections.Generic.List[object]
    $warnings = New-Object System.Collections.Generic.List[string]
    $needsReview = New-Object System.Collections.Generic.List[string]
    $needsReviewSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $summaryLines = New-Object System.Collections.Generic.List[string]
    $builtInCount = 0

    foreach ($lp in @($SelectedPrinters)) {
        if ($null -eq $lp) { continue }

        $baseDispName = Format-PrinterDisplayName -LocationName ([string]$lp.PrinterName)
        if ([string]::IsNullOrWhiteSpace($baseDispName)) { continue }

        $dispName = $baseDispName
        $nameSuffix = 2
        while (-not $usedDisplayNames.Add($dispName)) {
            $dispName = Format-PrinterDisplayName -LocationName ("$($lp.PrinterName) $nameSuffix")
            $nameSuffix++
        }

        $modelLabel = [string]$lp.ModelLabel
        $ipAddr = ([string]$lp.IpAddress).Trim()
        $driverName = [string]$lp.DriverName
        $isBuiltIn = [bool]$lp.IsBuiltIn

        $portNum = 9100
        $pnParsed = 0
        if ([int]::TryParse([string]$lp.PortNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
            $portNum = $pnParsed
        }

        $srcInf = [string]$lp.InfFullPath
        $srcRoot = [string]$lp.DriverRootPath
        $infRelPath = ''
        $exportedInfFull = ''
        $exportedDrvRoot = ''
        $exportNote = ''

        if ($isBuiltIn) {
            $builtInCount++
            $infRelPath = 'BUILTIN'
            $exportedInfFull = 'BUILTIN'
            $exportedDrvRoot = ''
            $exportNote = 'Built-in Windows Driver'
        }
        elseif (-not [string]::IsNullOrWhiteSpace($srcInf) -and
                -not [string]::IsNullOrWhiteSpace($srcRoot) -and
                (Test-Path -LiteralPath $srcInf -PathType Leaf) -and
                (Test-Path -LiteralPath $srcRoot -PathType Container) -and
                (Test-PathInsideDirectory -ChildPath $srcInf -ParentDirectory $srcRoot)) {
            try {
                $normRoot = Normalize-DirectoryPath -Path $srcRoot
                if (-not $rootToSubfolderMap.ContainsKey($normRoot)) {
                    $baseName = Get-ShortDriverFolderName -Name (Split-Path -Leaf $srcRoot) -Fallback 'Driver'
                    $candidateName = $baseName
                    $suffix = 2
                    while (-not $usedSubfolderNames.Add($candidateName)) {
                        $suffixStr = "_$suffix"
                        $maxPrefix = [Math]::Max(1, (32 - $suffixStr.Length))
                        $trimmedBase = if ($baseName.Length -gt $maxPrefix) { $baseName.Substring(0, $maxPrefix).Trim('_', '.') } else { $baseName }
                        $candidateName = "$trimmedBase$suffixStr"
                        $suffix++
                    }
                    $destDriverDir = Join-Path $driversBaseDir $candidateName
                    Copy-DirectoryRecursive -SourceDir $srcRoot -DestinationDir $destDriverDir
                    $rootToSubfolderMap[$normRoot] = $candidateName
                }

                $assignedSubfolder = $rootToSubfolderMap[$normRoot]
                $relWithinRoot = Get-RelativePathFromBase -BaseDirectory $srcRoot -TargetPath $srcInf
                $infRelPath = "Drivers\$assignedSubfolder\$relWithinRoot"
                $exportedInfFull = Join-Path $destFull $infRelPath
                $exportedDrvRoot = Join-Path $driversBaseDir $assignedSubfolder

                if (-not (Test-Path -LiteralPath $exportedInfFull -PathType Leaf)) {
                    throw "Expected INF file missing after copy: $exportedInfFull"
                }
                $exportNote = "Exported -> $infRelPath"
            }
            catch {
                $infRelPath = ''
                $exportedInfFull = ''
                $exportedDrvRoot = ''
                $exportNote = 'Export failed'
                $warnings.Add("$dispName : Failed copying driver ($($_.Exception.Message))")
                if ($needsReviewSet.Add($dispName)) {
                    $needsReview.Add($dispName)
                }
            }
        }
        else {
            $infRelPath = ''
            $exportedInfFull = ''
            $exportedDrvRoot = ''
            $exportNote = 'No DriverStore INF (browse manually)'
            $warnings.Add("$dispName : No DriverStore .INF found (legacy .exe driver)")
            if ($needsReviewSet.Add($dispName)) {
                $needsReview.Add($dispName)
            }
        }

        if (-not (Test-ValidIPv4 -IpAddress $ipAddr)) {
            $warnings.Add("$dispName : Missing/non-IPv4 address ('$ipAddr')")
            if ($needsReviewSet.Add($dispName)) {
                $needsReview.Add($dispName)
            }
        }

        $jsonPrinters.Add([PSCustomObject]@{
            displayName     = $dispName
            modelLabel      = $modelLabel
            ipAddress       = $ipAddr
            portNumber      = $portNum
            driverName      = $driverName
            infRelativePath = $infRelPath
            isBuiltIn       = $isBuiltIn
        })

        $builderEntries.Add([PSCustomObject]@{
            displayName    = $dispName
            modelLabel     = $modelLabel
            ipAddress      = $ipAddr
            portNumber     = $portNum
            driverName     = $driverName
            infFullPath    = $exportedInfFull
            driverRootPath = $exportedDrvRoot
            isBuiltIn      = $isBuiltIn
        })

        $ipSummary = if ([string]::IsNullOrWhiteSpace($ipAddr)) { '(none)' } else { "${ipAddr}:${portNum}" }
        $summaryLines.Add("- $dispName | IP: $ipSummary | Driver: $driverName | $exportNote")
    }

    $jsonOutput = ConvertTo-DepartmentPrintersJson -ItUnitTitle $ItUnitTitle -Department $DepartmentName -Printers $jsonPrinters.ToArray()
    $jsonDest = Join-Path $destFull 'printers.json'
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($jsonDest, ($jsonOutput -replace "`r?`n", "`r`n"), $utf8NoBom)

    $summaryBody = New-Object System.Collections.Generic.List[string]
    $summaryBody.Add('CITS Printer Driver Export Summary')
    $summaryBody.Add('==================================')
    $summaryBody.Add("Source PC: $env:COMPUTERNAME")
    $summaryBody.Add("Exported At: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))")
    $summaryBody.Add("Export Folder: $destFull")
    $summaryBody.Add("Total Printers: $($builderEntries.Count)")
    $summaryBody.Add("Unique Driver Folders Copied: $($rootToSubfolderMap.Count)")
    $summaryBody.Add("Built-in Windows Drivers: $builtInCount")
    $summaryBody.Add('')
    $summaryBody.Add('Printers:')
    foreach ($sl in $summaryLines) {
        $summaryBody.Add($sl)
    }
    if ($warnings.Count -gt 0) {
        $summaryBody.Add('')
        $summaryBody.Add('Warnings / Needs Review:')
        foreach ($w in $warnings) {
            $summaryBody.Add("* $w")
        }
    }

    $summaryDest = Join-Path $destFull 'Export_Summary.txt'
    [System.IO.File]::WriteAllText($summaryDest, ($summaryBody -join "`r`n") + "`r`n", $utf8NoBom)

    return [PSCustomObject]@{
        DestinationFolder   = $destFull
        PrintersJsonPath    = $jsonDest
        SummaryPath         = $summaryDest
        ExportedEntries     = @($builderEntries.ToArray())
        UniqueDriverFolders = $rootToSubfolderMap.Count
        BuiltInCount        = $builtInCount
        Warnings            = @($warnings.ToArray())
        NeedsReview         = @($needsReview.ToArray())
    }
}

function Get-SanitizedDepartmentFolderName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DepartmentName,
        [string]$Fallback = 'Department'
    )

    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $DepartmentName.Trim().ToCharArray()) {
        if ($invalidChars -contains $ch) {
            [void]$sb.Append('_')
        }
        else {
            [void]$sb.Append($ch)
        }
    }
    $clean = $sb.ToString().Trim().TrimEnd('.')
    if ([string]::IsNullOrWhiteSpace($clean)) {
        return $Fallback
    }
    return $clean
}

function Get-DepartmentOutputFolderPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DepartmentName
    )

    $folderName = Get-SanitizedDepartmentFolderName -DepartmentName $DepartmentName -Fallback 'Department'
    return (Join-Path $Script:AdminRoot $folderName)
}

function ConvertTo-CapitalizedWords {
    param(
        [AllowEmptyString()]
        [string]$Text
    )

    if ([string]::IsNullOrEmpty($Text)) {
        return ''
    }

    return [System.Text.RegularExpressions.Regex]::Replace(
        $Text,
        '(^|[\s\-\/\(])([a-z])',
        {
            param($m)
            return ($m.Groups[1].Value + $m.Groups[2].Value.ToUpperInvariant())
        }
    )
}

function Format-PrinterDisplayName {
    param(
        [AllowEmptyString()]
        [string]$LocationName
    )

    if ([string]::IsNullOrWhiteSpace($LocationName)) {
        return ''
    }

    $trimmed = (ConvertTo-CapitalizedWords -Text $LocationName.Trim())
    if ($trimmed -match '(?i)(^|\s)Printer$') {
        return $trimmed
    }
    return "$trimmed Printer"
}

function Clear-HiddenReadOnlyAttribute {
    param(
        [Parameter(Mandatory = $true)]
        [string]$TargetPath
    )

    if ([string]::IsNullOrWhiteSpace($TargetPath)) {
        return
    }
    if ([System.IO.File]::Exists($TargetPath) -or [System.IO.Directory]::Exists($TargetPath)) {
        $attrs = [System.IO.File]::GetAttributes($TargetPath)
        $cleaned = $attrs -band (-bnot ([System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::ReadOnly))
        if ($cleaned -eq [System.IO.FileAttributes]0) {
            $cleaned = [System.IO.FileAttributes]::Normal
        }
        [System.IO.File]::SetAttributes($TargetPath, $cleaned)
    }
}

function Copy-FileSafeOverwrite {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceFile,
        [Parameter(Mandatory = $true)]
        [string]$DestinationFile
    )

    $fullSrc = [System.IO.Path]::GetFullPath($SourceFile)
    $fullDst = [System.IO.Path]::GetFullPath($DestinationFile)
    if ($fullSrc.Equals($fullDst, [System.StringComparison]::OrdinalIgnoreCase)) {
        return
    }

    if (Test-Path -LiteralPath $fullDst -PathType Leaf) {
        Clear-HiddenReadOnlyAttribute -TargetPath $fullDst
    }
    [System.IO.File]::Copy($fullSrc, $fullDst, $true)
    Clear-HiddenReadOnlyAttribute -TargetPath $fullDst
}

function Copy-DirectoryRecursive {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceDir,
        [Parameter(Mandatory = $true)]
        [string]$DestinationDir
    )

    $fullSrc = [System.IO.Path]::GetFullPath($SourceDir)
    $fullDst = [System.IO.Path]::GetFullPath($DestinationDir)
    $normSrc = Normalize-DirectoryPath -Path $fullSrc
    $normDst = Normalize-DirectoryPath -Path $fullDst
    if ($normSrc.Equals($normDst, [System.StringComparison]::OrdinalIgnoreCase)) {
        return
    }
    if (Test-PathInsideDirectory -ChildPath $fullDst -ParentDirectory $fullSrc) {
        throw "Destination driver folder '$fullDst' cannot be inside source driver folder '$fullSrc'."
    }

    [void][System.IO.Directory]::CreateDirectory($fullDst)

    foreach ($subDir in [System.IO.Directory]::EnumerateDirectories($fullSrc, '*', [System.IO.SearchOption]::AllDirectories)) {
        $relDir = Get-RelativePathFromBase -BaseDirectory $fullSrc -TargetPath $subDir
        $targetSubDir = Join-Path $fullDst $relDir
        [void][System.IO.Directory]::CreateDirectory($targetSubDir)
    }

    foreach ($srcFile in [System.IO.Directory]::EnumerateFiles($fullSrc, '*', [System.IO.SearchOption]::AllDirectories)) {
        $relFile = Get-RelativePathFromBase -BaseDirectory $fullSrc -TargetPath $srcFile
        $targetFile = Join-Path $fullDst $relFile
        $targetParent = Split-Path -Parent $targetFile
        if (-not [string]::IsNullOrWhiteSpace($targetParent)) {
            [void][System.IO.Directory]::CreateDirectory($targetParent)
        }
        Copy-FileSafeOverwrite -SourceFile $srcFile -DestinationFile $targetFile
    }
}

function Initialize-IsoStreamWriterType {
    if (-not ('CitsIsoHelper.IsoStreamWriter' -as [type])) {
        $csharpCode = @'
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace CitsIsoHelper {
    public static class IsoStreamWriter {
        public static void WriteComStreamToFile(object comStream, string outputPath) {
            if (comStream == null) {
                throw new ArgumentNullException("comStream");
            }
            IStream stream = (IStream)comStream;
            byte[] buffer = new byte[65536];
            IntPtr bytesReadPtr = Marshal.AllocHGlobal(sizeof(int));
            try {
                using (FileStream fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write, FileShare.None)) {
                    while (true) {
                        Marshal.WriteInt32(bytesReadPtr, 0);
                        stream.Read(buffer, buffer.Length, bytesReadPtr);
                        int bytesRead = Marshal.ReadInt32(bytesReadPtr);
                        if (bytesRead <= 0) {
                            break;
                        }
                        fs.Write(buffer, 0, bytesRead);
                    }
                }
            }
            finally {
                Marshal.FreeHGlobal(bytesReadPtr);
            }
        }
    }
}
'@
        Add-Type -TypeDefinition $csharpCode -Language CSharp
    }
}

function New-DepartmentCdIso {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceFolder,
        [Parameter(Mandatory = $true)]
        [string]$IsoOutputPath
    )

    Initialize-IsoStreamWriterType

    $fsi = $null
    $resultImage = $null
    $imageStream = $null
    try {
        $fsi = New-Object -ComObject IMAPI2FS.MsftFileSystemImage
        $fsi.FileSystemsToCreate = 3
        $fsi.VolumeName = 'CITS_PRINTERS'
        $fsi.FreeMediaBlocks = 0
        $fsi.Root.AddTree($SourceFolder, $false)

        $resultImage = $fsi.CreateResultImage()
        $imageStream = $resultImage.ImageStream
        [CitsIsoHelper.IsoStreamWriter]::WriteComStreamToFile($imageStream, $IsoOutputPath)
    }
    finally {
        if ($null -ne $imageStream) {
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($imageStream) } catch {}
        }
        if ($null -ne $resultImage) {
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($resultImage) } catch {}
        }
        if ($null -ne $fsi) {
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($fsi) } catch {}
        }
    }
}

function Get-UsjDepartmentSuggestions {
    $rawItems = @(
        # Faculties (11)
        'Faculty of Allied Health Sciences',
        'Faculty of Applied Sciences',
        'Faculty of Computing',
        'Faculty of Dental Sciences',
        'Faculty of Engineering',
        'Faculty of Graduate Studies',
        'Faculty of Humanities and Social Sciences',
        'Faculty of Management Studies and Commerce',
        'Faculty of Medical Sciences',
        'Faculty of Technology',
        'Faculty of Urban and Aquatic Bioresources',

        # Faculty of Humanities and Social Sciences (FHSS)
        'Department of Anthropology',
        'Department of Criminology and Criminal Justice',
        'Department of Economics',
        'Department of English and Linguistics',
        'Department of English Language Teaching',
        'Department of Geography',
        'Department of History and Archaeology',
        'Department of Information and Communication Technology (FHSS)',
        'Department of Languages, Cultural Studies and Performing Arts',
        'Department of Music and Creative Technology',
        'Department of Pali and Buddhist Studies',
        'Department of Philosophy and Psychology',
        'Department of Political Science',
        'Department of Sinhala and Mass Communication',
        'Department of Social Statistics',
        'Department of Sociology',

        # Faculty of Applied Sciences (FAS)
        'Department of Botany',
        'Department of Chemistry',
        'Department of Computer Science',
        'Department of Food Science and Technology',
        'Department of Forestry and Environmental Science',
        'Department of Mathematics',
        'Department of Physics',
        'Department of Polymer Science',
        'Department of Sports Science',
        'Department of Statistics',
        'Department of Zoology',
        'Genetics and Molecular Biology Unit',

        # Faculty of Management Studies and Commerce (FMSC)
        'Department of Accounting',
        'Department of Business Administration',
        'Department of Business Economics',
        'Department of Commerce',
        'Department of Decision Sciences',
        'Department of Entrepreneurship',
        'Department of Estate Management and Valuation',
        'Department of Finance',
        'Department of Human Resource Management',
        'Department of Information Technology',
        'Department of Marketing Management',
        'Department of Public Administration',

        # Faculty of Medical Sciences (FMS)
        'Department of Anatomy',
        'Department of Biochemistry',
        'Department of Community Medicine',
        'Department of Family Medicine',
        'Department of Forensic Medicine',
        'Department of Immunology and Molecular Medicine',
        'Department of Medical Education',
        'Department of Medicine',
        'Department of Microbiology',
        'Department of Obstetrics and Gynaecology',
        'Department of Paediatrics',
        'Department of Parasitology',
        'Department of Pathology',
        'Department of Pharmacology',
        'Department of Physiology',
        'Department of Psychiatry',
        'Department of Surgery',

        # Faculty of Technology (FOT)
        'Department of Biosystems Technology',
        'Department of Civil and Environmental Technology',
        'Department of Information and Communication Technology (FOT)',
        'Department of Materials and Mechanical Technology',
        'Department of Science for Technology',

        # Faculty of Engineering (FOE)
        'Department of Civil Engineering',
        'Department of Computer Engineering',
        'Department of Electrical and Electronic Engineering',
        'Department of Interdisciplinary Studies',
        'Department of Mechanical Engineering',

        # Faculty of Computing (FOC)
        'Department of Information Systems Engineering and Informatics',
        'Department of Knowledge Engineering and Communication',
        'Department of Scientific Computing',

        # Faculty of Allied Health Sciences (FAHS)
        'Department of Basic Sciences (FAHS)',
        'Department of Medical Laboratory Sciences',
        'Department of Nursing and Midwifery',
        'Department of Optometry',
        'Department of Pharmacy and Pharmaceutical Sciences',

        # Faculty of Dental Sciences (FDS)
        'Department of Basic Sciences (FDS)',
        'Department of Community Dental Health',
        'Department of Oral Medicine and Periodontology',
        'Department of Oral Pathology',
        'Department of Oral and Maxillofacial Surgery',
        'Department of Prosthetic Dentistry',
        'Department of Restorative Dentistry',

        # Faculty of Urban and Aquatic Bioresources (FUAB)
        'Department of Aquatic Bioresources',
        'Department of Multidisciplinary Studies',
        'Department of Urban Bioresources',

        # Administration, Branches, Centres & Units
        'Office of the Vice-Chancellor',
        'Office of the Registrar',
        'Board and Council Secretariat',
        'General Administration Division',
        'Academic Establishment Division',
        'Non-Academic Establishment Division',
        'Academic Student Affairs, Publications and Examinations Division',
        'Examinations Branch',
        'Student Registration Branch',
        'Student Welfare Division',
        'Mahapola and Bursary Branch',
        'Hostel Administration Branch',
        "Finance Division (Bursar's Office)",
        'Accounts Branch',
        'Payments Branch',
        'Salaries and Wages Branch',
        'Supplies and Procurement Division',
        'Stores Division',
        'Internal Audit Division',
        'Legal and Documentation Division',
        'Capital Works and Planning Division',
        'Maintenance Division',
        'Landscape and Grounds Division',
        'Security Division',
        'Transport Division',
        'Postal and Dispatch Branch',
        'Main Library',
        'Medical Centre',
        'Department of Physical Education',
        'Centre for IT Services (CITS)',
        'External Degrees and Extension Courses Unit (EDECU)',
        'Staff Development Centre (SDC)',
        'Career Guidance Unit (CGU)',
        'Quality Assurance Council (QAC)',
        'Research Council',
        'International Affairs Division',
        'Media Unit',
        'Counselling Unit',
        'Statistics and Planning Unit'
    )

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($item in $rawItems) {
        if (-not [string]::IsNullOrWhiteSpace($item) -and $seen.Add($item)) {
            $list.Add($item)
        }
    }
    $sorted = @($list | Sort-Object)
    return [string[]]$sorted
}

if ($SkipGui) {
    return
}

# -------------------------------------------------------------------------
# WinForms GUI State & Construction
# -------------------------------------------------------------------------
$Script:ConfiguredPrinters = New-Object System.Collections.Generic.List[PSCustomObject]
$Script:LogoPreviewBitmap = $null
$Script:EditingIndex = -1
$Script:EditingPortNumber = 9100
$Script:SuppressDeptSuggest = $false
$Script:IsFormattingLocation = $false
$Script:UsjDepartmentList = @(Get-UsjDepartmentSuggestions)

$form = New-Object System.Windows.Forms.Form
$form.Text = 'CITS Admin Tool - Department Printer DVD Builder'
$form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.BackColor = [System.Drawing.Color]::FromArgb(247, 248, 250)
$form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.ClientSize = New-Object System.Drawing.Size(960, 760)
$form.MinimumSize = New-Object System.Drawing.Size(920, 720)

$toolTip = New-Object System.Windows.Forms.ToolTip

# --- Section 1: Department & Package Metadata ---
$grpHeader = New-Object System.Windows.Forms.GroupBox
$grpHeader.Text = '1. Department && DVD Package Settings'
$grpHeader.Location = New-Object System.Drawing.Point(14, 12)
$grpHeader.Size = New-Object System.Drawing.Size(932, 138)
$grpHeader.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpHeader.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($grpHeader)

$btnLoadJson = New-Object System.Windows.Forms.Button
$btnLoadJson.Text = 'Load printers.json...'
$btnLoadJson.Location = New-Object System.Drawing.Point(16, 24)
$btnLoadJson.Size = New-Object System.Drawing.Size(162, 30)
$btnLoadJson.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpHeader.Controls.Add($btnLoadJson)

$btnImportLocal = New-Object System.Windows.Forms.Button
$btnImportLocal.Text = 'Import from This PC...'
$btnImportLocal.Location = New-Object System.Drawing.Point(186, 24)
$btnImportLocal.Size = New-Object System.Drawing.Size(166, 30)
$btnImportLocal.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpHeader.Controls.Add($btnImportLocal)
$toolTip.SetToolTip($btnImportLocal, 'Import printers, IP addresses, and drivers already installed on this PC')

$btnExportLocal = New-Object System.Windows.Forms.Button
$btnExportLocal.Text = "Export This PC's Drivers..."
$btnExportLocal.Location = New-Object System.Drawing.Point(360, 24)
$btnExportLocal.Size = New-Object System.Drawing.Size(188, 30)
$btnExportLocal.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpHeader.Controls.Add($btnExportLocal)
$toolTip.SetToolTip($btnExportLocal, 'Export installed printer drivers (.INF folders) and printers.json from this PC')

$lblLoadedHint = New-Object System.Windows.Forms.Label
$lblLoadedHint.Text = "Load a saved config, import local printers, or export this PC's drivers."
$lblLoadedHint.Location = New-Object System.Drawing.Point(558, 30)
$lblLoadedHint.Size = New-Object System.Drawing.Size(358, 20)
$lblLoadedHint.ForeColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
$lblLoadedHint.AutoEllipsis = $true
$lblLoadedHint.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpHeader.Controls.Add($lblLoadedHint)

$lblItUnit = New-Object System.Windows.Forms.Label
$lblItUnit.Text = 'IT Unit Title:'
$lblItUnit.Location = New-Object System.Drawing.Point(16, 66)
$lblItUnit.Size = New-Object System.Drawing.Size(120, 22)
$grpHeader.Controls.Add($lblItUnit)

$txtItUnit = New-Object System.Windows.Forms.TextBox
$txtItUnit.Text = 'Centre for IT Services (CITS) - University of Sri Jayewardenepura'
$txtItUnit.Location = New-Object System.Drawing.Point(140, 63)
$txtItUnit.Size = New-Object System.Drawing.Size(420, 24)
$grpHeader.Controls.Add($txtItUnit)

$lblDept = New-Object System.Windows.Forms.Label
$lblDept.Text = 'Department Name:'
$lblDept.Location = New-Object System.Drawing.Point(576, 66)
$lblDept.Size = New-Object System.Drawing.Size(120, 22)
$grpHeader.Controls.Add($lblDept)

$txtDept = New-Object System.Windows.Forms.TextBox
$txtDept.Location = New-Object System.Drawing.Point(700, 63)
$txtDept.Size = New-Object System.Drawing.Size(216, 24)
$txtDept.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpHeader.Controls.Add($txtDept)
$toolTip.SetToolTip($txtDept, 'Start typing any USJ academic department, faculty, or administrative division for suggestions')

$lstDeptSuggest = New-Object System.Windows.Forms.ListBox
$lstDeptSuggest.Visible = $false
$lstDeptSuggest.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$lstDeptSuggest.BackColor = [System.Drawing.Color]::White
$lstDeptSuggest.ForeColor = [System.Drawing.Color]::FromArgb(24, 28, 34)
$lstDeptSuggest.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$lstDeptSuggest.IntegralHeight = $false
$form.Controls.Add($lstDeptSuggest)

$lblLogo = New-Object System.Windows.Forms.Label
$lblLogo.Text = 'Logo File (PNG):'
$lblLogo.Location = New-Object System.Drawing.Point(16, 98)
$lblLogo.Size = New-Object System.Drawing.Size(120, 22)
$grpHeader.Controls.Add($lblLogo)

$txtLogoPath = New-Object System.Windows.Forms.TextBox
$txtLogoPath.Location = New-Object System.Drawing.Point(140, 95)
$txtLogoPath.Size = New-Object System.Drawing.Size(624, 24)
$txtLogoPath.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpHeader.Controls.Add($txtLogoPath)

$btnBrowseLogo = New-Object System.Windows.Forms.Button
$btnBrowseLogo.Text = 'Browse...'
$btnBrowseLogo.Location = New-Object System.Drawing.Point(772, 94)
$btnBrowseLogo.Size = New-Object System.Drawing.Size(96, 26)
$btnBrowseLogo.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$btnBrowseLogo.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpHeader.Controls.Add($btnBrowseLogo)

$picLogoPreview = New-Object System.Windows.Forms.PictureBox
$picLogoPreview.Location = New-Object System.Drawing.Point(878, 90)
$picLogoPreview.Size = New-Object System.Drawing.Size(36, 36)
$picLogoPreview.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$picLogoPreview.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$picLogoPreview.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$grpHeader.Controls.Add($picLogoPreview)

# --- Section 2: Add / Edit Printer ---
$grpPrinter = New-Object System.Windows.Forms.GroupBox
$grpPrinter.Text = '2. Add / Edit Printer && Parse 64-bit Driver .INF'
$grpPrinter.Location = New-Object System.Drawing.Point(14, 158)
$grpPrinter.Size = New-Object System.Drawing.Size(932, 200)
$grpPrinter.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpPrinter.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($grpPrinter)

$lblDispName = New-Object System.Windows.Forms.Label
$lblDispName.Text = 'Printer Location:'
$lblDispName.Location = New-Object System.Drawing.Point(16, 28)
$lblDispName.Size = New-Object System.Drawing.Size(115, 22)
$grpPrinter.Controls.Add($lblDispName)

$pnlDispName = New-Object System.Windows.Forms.Panel
$pnlDispName.Location = New-Object System.Drawing.Point(135, 25)
$pnlDispName.Size = New-Object System.Drawing.Size(220, 24)
$pnlDispName.BackColor = [System.Drawing.Color]::White
$pnlDispName.Cursor = [System.Windows.Forms.Cursors]::IBeam
$pnlDispName.Add_Paint({
    param($s, $e)
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(130, 135, 144), 1)
    try {
        $e.Graphics.DrawRectangle($pen, 0, 0, $s.Width - 1, $s.Height - 1)
    }
    finally {
        $pen.Dispose()
    }
})
$grpPrinter.Controls.Add($pnlDispName)

$lblPrinterSuffix = New-Object System.Windows.Forms.Label
$lblPrinterSuffix.Dock = [System.Windows.Forms.DockStyle]::Right
$lblPrinterSuffix.Width = 52
$lblPrinterSuffix.Text = 'Printer'
$lblPrinterSuffix.ForeColor = [System.Drawing.Color]::FromArgb(145, 152, 160)
$lblPrinterSuffix.BackColor = [System.Drawing.Color]::White
$lblPrinterSuffix.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
$lblPrinterSuffix.Cursor = [System.Windows.Forms.Cursors]::IBeam
$pnlDispName.Controls.Add($lblPrinterSuffix)

$txtDispName = New-Object System.Windows.Forms.TextBox
$txtDispName.BorderStyle = [System.Windows.Forms.BorderStyle]::None
$txtDispName.BackColor = [System.Drawing.Color]::White
$txtDispName.Location = New-Object System.Drawing.Point(5, 4)
$txtDispName.Size = New-Object System.Drawing.Size(160, 17)
$txtDispName.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$pnlDispName.Controls.Add($txtDispName)

$pnlDispName.Add_Click({ $txtDispName.Focus() })
$lblPrinterSuffix.Add_Click({ $txtDispName.Focus() })
$txtDispName.Add_TextChanged({
    if ($Script:IsFormattingLocation) {
        return
    }
    $raw = $txtDispName.Text
    $formatted = ConvertTo-CapitalizedWords -Text $raw
    if ($formatted -cne $raw) {
        $Script:IsFormattingLocation = $true
        try {
            $selStart = $txtDispName.SelectionStart
            $selLen = $txtDispName.SelectionLength
            $txtDispName.Text = $formatted
            $txtDispName.SelectionStart = [Math]::Min($selStart, $txtDispName.Text.Length)
            $txtDispName.SelectionLength = $selLen
        }
        finally {
            $Script:IsFormattingLocation = $false
        }
    }
})
$toolTip.SetToolTip($txtDispName, 'Example: Department Office, Exam Room (" Printer" is added automatically)')
$toolTip.SetToolTip($lblPrinterSuffix, 'Automatically appended after your Printer Location.')

$lblModel = New-Object System.Windows.Forms.Label
$lblModel.Text = 'Model Label:'
$lblModel.Location = New-Object System.Drawing.Point(370, 28)
$lblModel.Size = New-Object System.Drawing.Size(92, 22)
$grpPrinter.Controls.Add($lblModel)

$txtModel = New-Object System.Windows.Forms.TextBox
$txtModel.Location = New-Object System.Drawing.Point(466, 25)
$txtModel.Size = New-Object System.Drawing.Size(190, 24)
$modelSuggestions = New-Object System.Windows.Forms.AutoCompleteStringCollection
[void]$modelSuggestions.AddRange([string[]]@(
    'Brother ', 'Brother DCP-', 'Brother HL-', 'Brother MFC-',
    'Canon ', 'Canon imageCLASS ', 'Canon imageRUNNER ', 'Canon iR',
    'Epson ', 'Epson EcoTank ', 'Epson WorkForce ',
    'Fuji Xerox ', 'Fuji Xerox DocuCentre ', 'Fujifilm Apeos ',
    'HP ', 'HP Color LaserJet ', 'HP LaserJet ', 'HP OfficeJet ',
    'Konica Minolta ', 'Konica Minolta bizhub ',
    'Kyocera ', 'Kyocera ECOSYS ', 'Kyocera TASKalfa ',
    'Lexmark ', 'Lexmark MS', 'Lexmark MX',
    'OKI ', 'Pantum ',
    'Ricoh ', 'Ricoh IM ', 'Ricoh MP ', 'Ricoh SP ',
    'Samsung ', 'Samsung ProXpress ', 'Samsung Xpress ',
    'Sharp ', 'Sharp BP-', 'Sharp MX-',
    'Toshiba ', 'Toshiba e-STUDIO ',
    'Xerox ', 'Xerox AltaLink ', 'Xerox VersaLink ', 'Xerox WorkCentre '
))
$txtModel.AutoCompleteMode = [System.Windows.Forms.AutoCompleteMode]::Suggest
$txtModel.AutoCompleteSource = [System.Windows.Forms.AutoCompleteSource]::CustomSource
$txtModel.AutoCompleteCustomSource = $modelSuggestions
$grpPrinter.Controls.Add($txtModel)
$toolTip.SetToolTip($txtModel, 'Example: Canon iR2425 (type a brand name for suggestions)')

$lblIp = New-Object System.Windows.Forms.Label
$lblIp.Text = 'IPv4 Address:'
$lblIp.Location = New-Object System.Drawing.Point(672, 28)
$lblIp.Size = New-Object System.Drawing.Size(88, 22)
$grpPrinter.Controls.Add($lblIp)

$txtIp = New-Object System.Windows.Forms.TextBox
$txtIp.Location = New-Object System.Drawing.Point(764, 25)
$txtIp.Size = New-Object System.Drawing.Size(152, 24)
$txtIp.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$ipSuggestions = New-Object System.Windows.Forms.AutoCompleteStringCollection
[void]$ipSuggestions.Add('10.32.')
$txtIp.AutoCompleteMode = [System.Windows.Forms.AutoCompleteMode]::SuggestAppend
$txtIp.AutoCompleteSource = [System.Windows.Forms.AutoCompleteSource]::CustomSource
$txtIp.AutoCompleteCustomSource = $ipSuggestions
$grpPrinter.Controls.Add($txtIp)
$toolTip.SetToolTip($txtIp, 'Strict IPv4 address (e.g., 10.32.184.101)')

$lblInf = New-Object System.Windows.Forms.Label
$lblInf.Text = 'Driver .INF File:'
$lblInf.Location = New-Object System.Drawing.Point(16, 62)
$lblInf.Size = New-Object System.Drawing.Size(115, 22)
$grpPrinter.Controls.Add($lblInf)

$txtInfPath = New-Object System.Windows.Forms.TextBox
$txtInfPath.Location = New-Object System.Drawing.Point(135, 59)
$txtInfPath.Size = New-Object System.Drawing.Size(600, 24)
$txtInfPath.ReadOnly = $true
$txtInfPath.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 250)
$txtInfPath.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpPrinter.Controls.Add($txtInfPath)

$btnBrowseInf = New-Object System.Windows.Forms.Button
$btnBrowseInf.Text = 'Browse .INF Driver File...'
$btnBrowseInf.Location = New-Object System.Drawing.Point(744, 58)
$btnBrowseInf.Size = New-Object System.Drawing.Size(172, 26)
$btnBrowseInf.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$btnBrowseInf.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpPrinter.Controls.Add($btnBrowseInf)

$lblDrvRoot = New-Object System.Windows.Forms.Label
$lblDrvRoot.Text = 'Driver Root Folder:'
$lblDrvRoot.Location = New-Object System.Drawing.Point(16, 96)
$lblDrvRoot.Size = New-Object System.Drawing.Size(115, 22)
$grpPrinter.Controls.Add($lblDrvRoot)

$txtDriverRoot = New-Object System.Windows.Forms.TextBox
$txtDriverRoot.Location = New-Object System.Drawing.Point(135, 93)
$txtDriverRoot.Size = New-Object System.Drawing.Size(600, 24)
$txtDriverRoot.ReadOnly = $true
$txtDriverRoot.BackColor = [System.Drawing.Color]::FromArgb(248, 249, 250)
$txtDriverRoot.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpPrinter.Controls.Add($txtDriverRoot)

$btnChangeRoot = New-Object System.Windows.Forms.Button
$btnChangeRoot.Text = 'Change Root...'
$btnChangeRoot.Location = New-Object System.Drawing.Point(744, 92)
$btnChangeRoot.Size = New-Object System.Drawing.Size(172, 26)
$btnChangeRoot.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$btnChangeRoot.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpPrinter.Controls.Add($btnChangeRoot)

$lblDriverName = New-Object System.Windows.Forms.Label
$lblDriverName.Text = 'Driver Name:'
$lblDriverName.Location = New-Object System.Drawing.Point(16, 130)
$lblDriverName.Size = New-Object System.Drawing.Size(115, 22)
$grpPrinter.Controls.Add($lblDriverName)

$cmbDriverName = New-Object System.Windows.Forms.ComboBox
$cmbDriverName.Location = New-Object System.Drawing.Point(135, 127)
$cmbDriverName.Size = New-Object System.Drawing.Size(550, 25)
$cmbDriverName.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown
$cmbDriverName.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpPrinter.Controls.Add($cmbDriverName)

$lblInfStatus = New-Object System.Windows.Forms.Label
$lblInfStatus.Text = 'Select an .INF file to detect 64-bit driver names'
$lblInfStatus.Location = New-Object System.Drawing.Point(694, 130)
$lblInfStatus.Size = New-Object System.Drawing.Size(222, 22)
$lblInfStatus.ForeColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
$lblInfStatus.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$lblInfStatus.AutoEllipsis = $true
$grpPrinter.Controls.Add($lblInfStatus)

$lblEditBanner = New-Object System.Windows.Forms.Label
$lblEditBanner.Text = ''
$lblEditBanner.Location = New-Object System.Drawing.Point(135, 165)
$lblEditBanner.Size = New-Object System.Drawing.Size(470, 22)
$lblEditBanner.ForeColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
$lblEditBanner.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$grpPrinter.Controls.Add($lblEditBanner)

$btnCancelEdit = New-Object System.Windows.Forms.Button
$btnCancelEdit.Text = 'Cancel Edit'
$btnCancelEdit.Location = New-Object System.Drawing.Point(616, 160)
$btnCancelEdit.Size = New-Object System.Drawing.Size(118, 30)
$btnCancelEdit.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$btnCancelEdit.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$btnCancelEdit.Visible = $false
$grpPrinter.Controls.Add($btnCancelEdit)

$btnAddPrinter = New-Object System.Windows.Forms.Button
$btnAddPrinter.Text = 'Add Printer'
$btnAddPrinter.Location = New-Object System.Drawing.Point(744, 160)
$btnAddPrinter.Size = New-Object System.Drawing.Size(172, 30)
$btnAddPrinter.BackColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
$btnAddPrinter.ForeColor = [System.Drawing.Color]::White
$btnAddPrinter.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnAddPrinter.FlatAppearance.BorderSize = 0
$btnAddPrinter.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$btnAddPrinter.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$grpPrinter.Controls.Add($btnAddPrinter)

# --- Section 3: Configured Printers ListView ---
$grpList = New-Object System.Windows.Forms.GroupBox
$grpList.Text = '3. Configured Department Printers (Double-click a row to edit)'
$grpList.Location = New-Object System.Drawing.Point(14, 368)
$grpList.Size = New-Object System.Drawing.Size(932, 288)
$grpList.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$grpList.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($grpList)

$lvPrinters = New-Object System.Windows.Forms.ListView
$lvPrinters.Location = New-Object System.Drawing.Point(16, 26)
$lvPrinters.Size = New-Object System.Drawing.Size(900, 210)
$lvPrinters.View = [System.Windows.Forms.View]::Details
$lvPrinters.FullRowSelect = $true
$lvPrinters.GridLines = $true
$lvPrinters.MultiSelect = $false
$lvPrinters.HideSelection = $false
$lvPrinters.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
[void]$lvPrinters.Columns.Add('Printer Location', 190)
[void]$lvPrinters.Columns.Add('Model', 145)
[void]$lvPrinters.Columns.Add('IP Address', 115)
[void]$lvPrinters.Columns.Add('Driver Name', 235)
[void]$lvPrinters.Columns.Add('Driver Folder', 205)
$grpList.Controls.Add($lvPrinters)

$btnEditSelected = New-Object System.Windows.Forms.Button
$btnEditSelected.Text = 'Edit Selected'
$btnEditSelected.Location = New-Object System.Drawing.Point(16, 246)
$btnEditSelected.Size = New-Object System.Drawing.Size(130, 30)
$btnEditSelected.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
$btnEditSelected.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpList.Controls.Add($btnEditSelected)

$btnRemoveSelected = New-Object System.Windows.Forms.Button
$btnRemoveSelected.Text = 'Remove Selected'
$btnRemoveSelected.Location = New-Object System.Drawing.Point(766, 246)
$btnRemoveSelected.Size = New-Object System.Drawing.Size(150, 30)
$btnRemoveSelected.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
$btnRemoveSelected.FlatStyle = [System.Windows.Forms.FlatStyle]::System
$grpList.Controls.Add($btnRemoveSelected)

# --- Section 4: Bottom Capacity Monitor, ISO Option & Build Button ---
$pnlFooter = New-Object System.Windows.Forms.Panel
$pnlFooter.Location = New-Object System.Drawing.Point(14, 666)
$pnlFooter.Size = New-Object System.Drawing.Size(932, 80)
$pnlFooter.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$pnlFooter.BackColor = [System.Drawing.Color]::White
$pnlFooter.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$form.Controls.Add($pnlFooter)

$lblCapacity = New-Object System.Windows.Forms.Label
$lblCapacity.Location = New-Object System.Drawing.Point(14, 10)
$lblCapacity.Size = New-Object System.Drawing.Size(680, 26)
$lblCapacity.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$lblCapacity.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
$lblCapacity.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$pnlFooter.Controls.Add($lblCapacity)

$chkGenerateIso = New-Object System.Windows.Forms.CheckBox
$chkGenerateIso.Text = 'Also generate ready-to-burn .ISO image (recommended so hidden _System && autorun.inf are preserved)'
$chkGenerateIso.Location = New-Object System.Drawing.Point(16, 42)
$chkGenerateIso.Size = New-Object System.Drawing.Size(680, 24)
$chkGenerateIso.Checked = $false
$chkGenerateIso.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$pnlFooter.Controls.Add($chkGenerateIso)

$btnGenerate = New-Object System.Windows.Forms.Button
$btnGenerate.Text = 'Generate DVD Folder'
$btnGenerate.Location = New-Object System.Drawing.Point(710, 20)
$btnGenerate.Size = New-Object System.Drawing.Size(206, 40)
$btnGenerate.BackColor = [System.Drawing.Color]::FromArgb(25, 135, 84)
$btnGenerate.ForeColor = [System.Drawing.Color]::White
$btnGenerate.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
$btnGenerate.FlatAppearance.BorderSize = 0
$btnGenerate.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnGenerate.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$btnGenerate.Cursor = [System.Windows.Forms.Cursors]::Hand
$pnlFooter.Controls.Add($btnGenerate)

# -------------------------------------------------------------------------
# UI Logic & Event Handlers
# -------------------------------------------------------------------------
function Update-LogoPreview {
    param([string]$Path)

    if ($null -ne $Script:LogoPreviewBitmap) {
        $picLogoPreview.Image = $null
        $Script:LogoPreviewBitmap.Dispose()
        $Script:LogoPreviewBitmap = $null
    }

    if (-not [string]::IsNullOrWhiteSpace($Path) -and (Test-Path -LiteralPath $Path -PathType Leaf)) {
        try {
            $Script:LogoPreviewBitmap = Load-BitmapNoLock -ImagePath $Path
            $picLogoPreview.Image = $Script:LogoPreviewBitmap
        }
        catch {
            $picLogoPreview.Image = $null
        }
    }
}

function Update-CapacityMonitor {
    [int64]$totalBytes = 0

    foreach ($tplFile in @('Double_Click_To_Install_Printers.cmd', 'autorun.inf', '_System\Install-Printers.ps1', '_System\printer_icon.png')) {
        $fp = Join-Path $Script:TemplateRoot $tplFile
        if ([System.IO.File]::Exists($fp)) {
            $totalBytes += (New-Object System.IO.FileInfo($fp)).Length
        }
    }

    $chosenLogo = $txtLogoPath.Text.Trim()
    if (-not [string]::IsNullOrWhiteSpace($chosenLogo) -and [System.IO.File]::Exists($chosenLogo)) {
        $totalBytes += (New-Object System.IO.FileInfo($chosenLogo)).Length
    }

    $seenRoots = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $Script:ConfiguredPrinters) {
        $isBuiltInItem = ($p.PSObject.Properties['isBuiltIn'] -and [bool]$p.isBuiltIn) -or
            ($p.PSObject.Properties['infFullPath'] -and ([string]$p.infFullPath).Trim().Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase))
        if (-not $isBuiltInItem -and -not [string]::IsNullOrWhiteSpace($p.driverRootPath)) {
            $normRoot = Normalize-DirectoryPath -Path $p.driverRootPath
            if ($seenRoots.Add($normRoot)) {
                $totalBytes += (Get-DirectorySizeBytes -DirectoryPath $p.driverRootPath)
            }
        }
    }

    $mb = [Math]::Round(($totalBytes / 1MB), 2)
    $uniqueCount = $seenRoots.Count
    if ($mb -gt 4300) {
        $lblCapacity.Text = "WARNING: Estimated DVD size is $mb MB ($uniqueCount unique driver folder(s)) - exceeds 4,300 MB safe threshold for 4.7 GB DVD!"
        $lblCapacity.ForeColor = [System.Drawing.Color]::FromArgb(180, 30, 30)
    }
    elseif ($mb -gt 3800) {
        $lblCapacity.Text = "Estimated DVD Size: $mb MB / 4,480 MB (4.7 GB DVD) ($uniqueCount unique driver folder(s)) - Approaching limit"
        $lblCapacity.ForeColor = [System.Drawing.Color]::FromArgb(165, 100, 0)
    }
    else {
        $lblCapacity.Text = "Estimated DVD Size: $mb MB / 4,480 MB (4.7 GB DVD) ($($Script:ConfiguredPrinters.Count) printer(s), $uniqueCount unique driver folder(s))"
        $lblCapacity.ForeColor = [System.Drawing.Color]::FromArgb(25, 110, 65)
    }
}

function Refresh-PrintersListView {
    $lvPrinters.BeginUpdate()
    try {
        $lvPrinters.Items.Clear()
        foreach ($p in $Script:ConfiguredPrinters) {
            $item = New-Object System.Windows.Forms.ListViewItem([string]$p.displayName)
            [void]$item.SubItems.Add([string]$p.modelLabel)
            [void]$item.SubItems.Add([string]$p.ipAddress)
            [void]$item.SubItems.Add([string]$p.driverName)
            $isBuiltInItem = ($p.PSObject.Properties['isBuiltIn'] -and [bool]$p.isBuiltIn) -or
                ($p.PSObject.Properties['infFullPath'] -and ([string]$p.infFullPath).Trim().Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase))
            $folderDisplay = if ($isBuiltInItem) { '[Built-in Windows Driver]' } else { [string]$p.driverRootPath }
            [void]$item.SubItems.Add($folderDisplay)
            $item.Tag = $p
            [void]$lvPrinters.Items.Add($item)
        }
    }
    finally {
        $lvPrinters.EndUpdate()
    }
    Update-CapacityMonitor
}

function Populate-InfDriversCombo {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InfPath,
        [string]$PreferredDriver = ''
    )

    $cmbDriverName.Items.Clear()
    $cmbDriverName.Text = ''

    try {
        $drivers = @(Parse-PrinterInfDrivers -InfPath $InfPath)
        foreach ($d in $drivers) {
            [void]$cmbDriverName.Items.Add($d)
        }

        if (-not [string]::IsNullOrWhiteSpace($PreferredDriver)) {
            $cmbDriverName.Text = $PreferredDriver
        }
        elseif ($drivers.Count -gt 0) {
            $cmbDriverName.SelectedIndex = 0
        }

        if ($drivers.Count -gt 0) {
            $lblInfStatus.Text = "Detected $($drivers.Count) 64-bit driver(s)"
            $lblInfStatus.ForeColor = [System.Drawing.Color]::FromArgb(21, 115, 71)
        }
        else {
            $lblInfStatus.Text = 'No drivers auto-detected; type manually'
            $lblInfStatus.ForeColor = [System.Drawing.Color]::FromArgb(165, 100, 0)
        }
    }
    catch {
        $lblInfStatus.Text = 'INF parse warning; type driver manually'
        $lblInfStatus.ForeColor = [System.Drawing.Color]::FromArgb(165, 30, 42)
        if (-not [string]::IsNullOrWhiteSpace($PreferredDriver)) {
            $cmbDriverName.Text = $PreferredDriver
        }
    }
}

function Reset-PrinterEditMode {
    $Script:EditingIndex = -1
    $Script:EditingPortNumber = 9100
    $btnAddPrinter.Text = 'Add Printer'
    $btnCancelEdit.Visible = $false
    $lblEditBanner.Text = ''
    $txtDispName.Clear()
    $txtModel.Clear()
    $txtIp.Clear()
    $txtInfPath.Clear()
    $txtDriverRoot.Clear()
    $cmbDriverName.Items.Clear()
    $cmbDriverName.Text = ''
    $lblInfStatus.Text = 'Select an .INF file to detect 64-bit driver names'
    $lblInfStatus.ForeColor = [System.Drawing.Color]::FromArgb(95, 102, 112)
}

function Begin-EditSelectedPrinter {
    if ($lvPrinters.SelectedItems.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Select a printer in the list to edit.', 'No Selection', 'OK', 'Information') | Out-Null
        return
    }
    $idx = $lvPrinters.SelectedIndices[0]
    $sel = $Script:ConfiguredPrinters[$idx]

    $Script:EditingIndex = $idx
    $Script:EditingPortNumber = 9100
    if ($sel.PSObject.Properties['portNumber']) {
        $pnParsed = 0
        if ([int]::TryParse([string]$sel.portNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
            $Script:EditingPortNumber = $pnParsed
        }
    }

    $txtDispName.Text = [System.Text.RegularExpressions.Regex]::Replace([string]$sel.displayName, '(?i)\s+Printer$', '')
    $txtModel.Text = $sel.modelLabel
    $txtIp.Text = $sel.ipAddress

    $isBuiltInItem = ($sel.PSObject.Properties['isBuiltIn'] -and [bool]$sel.isBuiltIn) -or
        ($sel.PSObject.Properties['infFullPath'] -and ([string]$sel.infFullPath).Trim().Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase))

    if ($isBuiltInItem) {
        $txtInfPath.Text = 'BUILTIN'
        $txtDriverRoot.Text = '(Built-in Windows Driver)'
        $cmbDriverName.Items.Clear()
        [void]$cmbDriverName.Items.Add([string]$sel.driverName)
        $cmbDriverName.Text = [string]$sel.driverName
        $lblInfStatus.Text = 'Built-in Windows inbox driver (no .INF folder needed)'
        $lblInfStatus.ForeColor = [System.Drawing.Color]::FromArgb(25, 110, 65)
    }
    else {
        $txtInfPath.Text = $sel.infFullPath
        $txtDriverRoot.Text = $sel.driverRootPath

        if (-not [string]::IsNullOrWhiteSpace($sel.infFullPath) -and (Test-Path -LiteralPath $sel.infFullPath -PathType Leaf)) {
            Populate-InfDriversCombo -InfPath $sel.infFullPath -PreferredDriver $sel.driverName
        }
        else {
            $cmbDriverName.Items.Clear()
            $cmbDriverName.Text = $sel.driverName
            $lblInfStatus.Text = 'INF not on disk; re-browse if needed'
            $lblInfStatus.ForeColor = [System.Drawing.Color]::FromArgb(165, 100, 0)
        }
    }

    $btnAddPrinter.Text = 'Update Printer'
    $btnCancelEdit.Visible = $true
    $lblEditBanner.Text = "Editing: $($sel.displayName)"
    $txtDispName.Focus()
}

# Default logo from ..\CD_Package\_System\logo.png if present
$defaultLogo = Join-Path $Script:TemplateRoot '_System\logo.png'
if (Test-Path -LiteralPath $defaultLogo -PathType Leaf) {
    $txtLogoPath.Text = $defaultLogo
    Update-LogoPreview -Path $defaultLogo
}
Update-CapacityMonitor

function Commit-DepartmentSuggestion {
    if ($lstDeptSuggest.SelectedIndex -lt 0) {
        return
    }
    $chosen = [string]$lstDeptSuggest.SelectedItem
    $Script:SuppressDeptSuggest = $true
    try {
        $txtDept.Text = $chosen
        $txtDept.SelectionStart = $txtDept.Text.Length
        $txtDept.SelectionLength = 0
    }
    finally {
        $Script:SuppressDeptSuggest = $false
    }
    $lstDeptSuggest.Visible = $false
}

$txtDept.Add_TextChanged({
    if ($Script:SuppressDeptSuggest) {
        return
    }
    $q = $txtDept.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($q)) {
        $lstDeptSuggest.Visible = $false
        return
    }

    $startsWithMatches = New-Object System.Collections.Generic.List[string]
    $containsMatches = New-Object System.Collections.Generic.List[string]
    foreach ($item in $Script:UsjDepartmentList) {
        $idx = $item.IndexOf($q, [System.StringComparison]::OrdinalIgnoreCase)
        if ($idx -eq 0) {
            $startsWithMatches.Add($item)
        }
        elseif ($idx -gt 0) {
            $containsMatches.Add($item)
        }
    }

    $lstDeptSuggest.BeginUpdate()
    try {
        $lstDeptSuggest.Items.Clear()
        foreach ($m in $startsWithMatches) { [void]$lstDeptSuggest.Items.Add($m) }
        foreach ($m in $containsMatches) { [void]$lstDeptSuggest.Items.Add($m) }
    }
    finally {
        $lstDeptSuggest.EndUpdate()
    }

    if ($lstDeptSuggest.Items.Count -eq 0) {
        $lstDeptSuggest.Visible = $false
        return
    }

    $lstDeptSuggest.SelectedIndex = 0
    $screenBottomRight = $txtDept.Parent.PointToScreen((New-Object System.Drawing.Point($txtDept.Right, $txtDept.Bottom)))
    $clientBottomRight = $form.PointToClient($screenBottomRight)
    $dropWidth = [Math]::Max(380, $txtDept.Width)
    $dropX = [Math]::Max(14, $clientBottomRight.X - $dropWidth)
    $dropY = $clientBottomRight.Y + 2
    $visibleRows = [Math]::Min(8, $lstDeptSuggest.Items.Count)
    $dropHeight = ($visibleRows * $lstDeptSuggest.ItemHeight) + 6

    $lstDeptSuggest.Location = New-Object System.Drawing.Point($dropX, $dropY)
    $lstDeptSuggest.Size = New-Object System.Drawing.Size($dropWidth, $dropHeight)
    $lstDeptSuggest.Visible = $true
    $lstDeptSuggest.BringToFront()
})

$txtDept.Add_KeyDown({
    param($sender, $e)
    if (-not $lstDeptSuggest.Visible -or $lstDeptSuggest.Items.Count -eq 0) {
        return
    }
    switch ($e.KeyCode) {
        ([System.Windows.Forms.Keys]::Down) {
            $next = $lstDeptSuggest.SelectedIndex + 1
            if ($next -ge $lstDeptSuggest.Items.Count) { $next = $lstDeptSuggest.Items.Count - 1 }
            $lstDeptSuggest.SelectedIndex = $next
            $e.SuppressKeyPress = $true
            $e.Handled = $true
        }
        ([System.Windows.Forms.Keys]::Up) {
            $prev = $lstDeptSuggest.SelectedIndex - 1
            if ($prev -lt 0) { $prev = 0 }
            $lstDeptSuggest.SelectedIndex = $prev
            $e.SuppressKeyPress = $true
            $e.Handled = $true
        }
        ([System.Windows.Forms.Keys]::Enter) {
            Commit-DepartmentSuggestion
            $e.SuppressKeyPress = $true
            $e.Handled = $true
        }
        ([System.Windows.Forms.Keys]::Tab) {
            Commit-DepartmentSuggestion
        }
        ([System.Windows.Forms.Keys]::Escape) {
            $lstDeptSuggest.Visible = $false
            $e.SuppressKeyPress = $true
            $e.Handled = $true
        }
    }
})

$txtDept.Add_LostFocus({
    if (-not $lstDeptSuggest.Focused) {
        $lstDeptSuggest.Visible = $false
    }
})

$lstDeptSuggest.Add_LostFocus({
    if (-not $txtDept.Focused) {
        $lstDeptSuggest.Visible = $false
    }
})

$lstDeptSuggest.Add_MouseClick({
    Commit-DepartmentSuggestion
    $txtDept.Focus()
})

$lstDeptSuggest.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
        Commit-DepartmentSuggestion
        $txtDept.Focus()
        $e.SuppressKeyPress = $true
        $e.Handled = $true
    }
    elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
        $lstDeptSuggest.Visible = $false
        $txtDept.Focus()
        $e.SuppressKeyPress = $true
        $e.Handled = $true
    }
})

$btnBrowseLogo.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Select Department / Unit Logo PNG'
    $dlg.Filter = 'PNG Images (*.png)|*.png|All Files (*.*)|*.*'
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtLogoPath.Text = $dlg.FileName
        Update-LogoPreview -Path $dlg.FileName
        Update-CapacityMonitor
    }
    $dlg.Dispose()
})

$btnBrowseInf.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Select 64-bit Printer Driver .INF File'
    $dlg.Filter = 'Setup Information (*.inf)|*.inf|All Files (*.*)|*.*'
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtInfPath.Text = $dlg.FileName
        $txtDriverRoot.Text = Split-Path -Parent $dlg.FileName
        Populate-InfDriversCombo -InfPath $dlg.FileName
    }
    $dlg.Dispose()
})

$btnChangeRoot.Add_Click({
    $infPath = $txtInfPath.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($infPath) -or -not (Test-Path -LiteralPath $infPath -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show(
            'Please select a valid .INF driver file first.',
            'Select .INF First',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
        return
    }

    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = 'Select the Driver Root Folder containing the selected .INF and its shared driver files'
    if (-not [string]::IsNullOrWhiteSpace($txtDriverRoot.Text) -and (Test-Path -LiteralPath $txtDriverRoot.Text)) {
        $dlg.SelectedPath = $txtDriverRoot.Text
    }
    else {
        $dlg.SelectedPath = Split-Path -Parent $infPath
    }

    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        if (-not (Test-PathInsideDirectory -ChildPath $infPath -ParentDirectory $dlg.SelectedPath)) {
            [System.Windows.Forms.MessageBox]::Show(
                "The selected Driver Root Folder must contain the .INF file:`r`n$infPath",
                'Invalid Driver Root Folder',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }
        else {
            $txtDriverRoot.Text = $dlg.SelectedPath
        }
    }
    $dlg.Dispose()
})

$btnCancelEdit.Add_Click({
    Reset-PrinterEditMode
})

$btnAddPrinter.Add_Click({
    $dispName = $txtDispName.Text.Trim()
    $modelLabel = $txtModel.Text.Trim()
    $ipAddr = $txtIp.Text.Trim()
    $infPath = $txtInfPath.Text.Trim()
    $drvRoot = $txtDriverRoot.Text.Trim()
    $drvName = $cmbDriverName.Text.Trim()
    $isBuiltIn = $infPath.Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase)

    if ([string]::IsNullOrWhiteSpace($dispName)) {
        [System.Windows.Forms.MessageBox]::Show('Please enter a Printer Location.', 'Validation Error', 'OK', 'Warning') | Out-Null
        $txtDispName.Focus()
        return
    }
    $dispName = Format-PrinterDisplayName -LocationName $dispName
    if ([string]::IsNullOrWhiteSpace($modelLabel)) {
        [System.Windows.Forms.MessageBox]::Show('Please enter a Friendly Model Label.', 'Validation Error', 'OK', 'Warning') | Out-Null
        $txtModel.Focus()
        return
    }
    if (-not (Test-ValidIPv4 -IpAddress $ipAddr)) {
        [System.Windows.Forms.MessageBox]::Show('Please enter a valid IPv4 address (e.g., 10.32.184.101).', 'Invalid IPv4 Address', 'OK', 'Warning') | Out-Null
        $txtIp.Focus()
        return
    }
    if (-not $isBuiltIn) {
        if ([string]::IsNullOrWhiteSpace($infPath) -or -not (Test-Path -LiteralPath $infPath -PathType Leaf)) {
            [System.Windows.Forms.MessageBox]::Show('Please browse and select an existing .INF driver file.', 'Missing .INF File', 'OK', 'Warning') | Out-Null
            return
        }
        if ([string]::IsNullOrWhiteSpace($drvRoot) -or -not (Test-Path -LiteralPath $drvRoot -PathType Container)) {
            [System.Windows.Forms.MessageBox]::Show('Please select a valid Driver Root Folder.', 'Missing Driver Root Folder', 'OK', 'Warning') | Out-Null
            return
        }
        if (-not (Test-PathInsideDirectory -ChildPath $infPath -ParentDirectory $drvRoot)) {
            [System.Windows.Forms.MessageBox]::Show('The selected .INF file must sit inside the selected Driver Root Folder.', 'Invalid Driver Root Folder', 'OK', 'Warning') | Out-Null
            return
        }
    }
    if ([string]::IsNullOrWhiteSpace($drvName)) {
        [System.Windows.Forms.MessageBox]::Show('Please choose or type the exact Driver Name from the .INF.', 'Missing Driver Name', 'OK', 'Warning') | Out-Null
        $cmbDriverName.Focus()
        return
    }

    for ($i = 0; $i -lt $Script:ConfiguredPrinters.Count; $i++) {
        if ($i -eq $Script:EditingIndex) { continue }
        $existing = $Script:ConfiguredPrinters[$i]
        if ($existing.displayName.Equals($dispName, [System.StringComparison]::OrdinalIgnoreCase)) {
            [System.Windows.Forms.MessageBox]::Show(
                "A printer with location '$dispName' is already in the list. Choose another location or edit that row.",
                'Duplicate Printer Location',
                'OK',
                'Warning'
            ) | Out-Null
            return
        }
    }

    $portNum = if ($Script:EditingIndex -ge 0) { $Script:EditingPortNumber } else { 9100 }
    $entry = [PSCustomObject]@{
        displayName    = $dispName
        modelLabel     = $modelLabel
        ipAddress      = $ipAddr
        portNumber     = $portNum
        driverName     = $drvName
        infFullPath    = $(if ($isBuiltIn) { 'BUILTIN' } else { [System.IO.Path]::GetFullPath($infPath) })
        driverRootPath = $(if ($isBuiltIn) { '' } else { [System.IO.Path]::GetFullPath($drvRoot) })
        isBuiltIn      = $isBuiltIn
    }

    if ($Script:EditingIndex -ge 0 -and $Script:EditingIndex -lt $Script:ConfiguredPrinters.Count) {
        $Script:ConfiguredPrinters[$Script:EditingIndex] = $entry
    }
    else {
        $Script:ConfiguredPrinters.Add($entry)
    }

    Refresh-PrintersListView
    Reset-PrinterEditMode
    $txtDispName.Focus()
})

$btnEditSelected.Add_Click({
    Begin-EditSelectedPrinter
})

$lvPrinters.Add_DoubleClick({
    Begin-EditSelectedPrinter
})

$btnRemoveSelected.Add_Click({
    if ($lvPrinters.SelectedItems.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Select a printer in the list to remove.', 'No Selection', 'OK', 'Information') | Out-Null
        return
    }
    $idx = $lvPrinters.SelectedIndices[0]
    if ($Script:EditingIndex -eq $idx) {
        Reset-PrinterEditMode
    }
    elseif ($Script:EditingIndex -gt $idx) {
        $Script:EditingIndex--
    }
    $Script:ConfiguredPrinters.RemoveAt($idx)
    Refresh-PrintersListView
})

function Show-ImportLocalPrintersDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Import Printers Installed on This PC'
    $dlg.Size = New-Object System.Drawing.Size(840, 470)
    $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.BackColor = [System.Drawing.Color]::White
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    $lblIntro = New-Object System.Windows.Forms.Label
    $lblIntro.Location = New-Object System.Drawing.Point(16, 12)
    $lblIntro.Size = New-Object System.Drawing.Size(792, 22)
    $lblIntro.Text = 'Select the printers installed on this PC to add to your DVD package (DriverStore files and IP addresses will be captured).'
    $lblIntro.ForeColor = [System.Drawing.Color]::FromArgb(75, 82, 92)
    $dlg.Controls.Add($lblIntro)

    $lvLocal = New-Object System.Windows.Forms.ListView
    $lvLocal.Location = New-Object System.Drawing.Point(16, 40)
    $lvLocal.Size = New-Object System.Drawing.Size(792, 326)
    $lvLocal.View = [System.Windows.Forms.View]::Details
    $lvLocal.CheckBoxes = $true
    $lvLocal.FullRowSelect = $true
    $lvLocal.GridLines = $true
    [void]$lvLocal.Columns.Add('Printer Name', 180)
    [void]$lvLocal.Columns.Add('IP / Port', 110)
    [void]$lvLocal.Columns.Add('Paper', 65)
    [void]$lvLocal.Columns.Add('Driver Name', 195)
    [void]$lvLocal.Columns.Add('Driver Source / Status', 220)
    $dlg.Controls.Add($lvLocal)

    $chkShowVirtual = New-Object System.Windows.Forms.CheckBox
    $chkShowVirtual.Location = New-Object System.Drawing.Point(16, 378)
    $chkShowVirtual.Size = New-Object System.Drawing.Size(220, 24)
    $chkShowVirtual.Text = 'Show virtual && PDF printers'
    $chkShowVirtual.Checked = $false
    $dlg.Controls.Add($chkShowVirtual)

    $btnLocalRefresh = New-Object System.Windows.Forms.Button
    $btnLocalRefresh.Location = New-Object System.Drawing.Point(246, 375)
    $btnLocalRefresh.Size = New-Object System.Drawing.Size(100, 30)
    $btnLocalRefresh.Text = 'Refresh'
    $btnLocalRefresh.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnLocalRefresh)

    $btnImportConfirm = New-Object System.Windows.Forms.Button
    $btnImportConfirm.Location = New-Object System.Drawing.Point(552, 374)
    $btnImportConfirm.Size = New-Object System.Drawing.Size(146, 32)
    $btnImportConfirm.Text = 'Import Selected'
    $btnImportConfirm.BackColor = [System.Drawing.Color]::FromArgb(13, 110, 253)
    $btnImportConfirm.ForeColor = [System.Drawing.Color]::White
    $btnImportConfirm.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnImportConfirm.FlatAppearance.BorderSize = 0
    $btnImportConfirm.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $dlg.Controls.Add($btnImportConfirm)

    $btnLocalCancel = New-Object System.Windows.Forms.Button
    $btnLocalCancel.Location = New-Object System.Drawing.Point(708, 374)
    $btnLocalCancel.Size = New-Object System.Drawing.Size(100, 32)
    $btnLocalCancel.Text = 'Cancel'
    $btnLocalCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnLocalCancel.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnLocalCancel)
    $dlg.CancelButton = $btnLocalCancel

    $populateLocalList = {
        $lvLocal.Items.Clear()
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $localPrinters = @(Get-LocalInstalledPrintersInfo)
            foreach ($lp in $localPrinters) {
                if (-not $chkShowVirtual.Checked -and $lp.IsVirtual) {
                    continue
                }
                $ipShow = if (-not [string]::IsNullOrWhiteSpace($lp.IpAddress)) { $lp.IpAddress } else { $lp.PortName }
                $paperShow = if ($lp.PSObject.Properties['PaperSize'] -and -not [string]::IsNullOrWhiteSpace([string]$lp.PaperSize)) { [string]$lp.PaperSize } else { '-' }
                $lvi = New-Object System.Windows.Forms.ListViewItem([string]$lp.PrinterName)
                [void]$lvi.SubItems.Add($ipShow)
                [void]$lvi.SubItems.Add($paperShow)
                [void]$lvi.SubItems.Add([string]$lp.DriverName)
                [void]$lvi.SubItems.Add([string]$lp.StatusLabel)
                $lvi.Tag = $lp
                $lvi.Checked = [bool]$lp.DefaultSelected
                if (-not $lp.DefaultSelected) {
                    $lvi.ForeColor = [System.Drawing.Color]::FromArgb(110, 118, 128)
                }
                [void]$lvLocal.Items.Add($lvi)
            }
        }
        finally {
            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
        }
    }

    $chkShowVirtual.Add_CheckedChanged({ & $populateLocalList })
    $btnLocalRefresh.Add_Click({ & $populateLocalList })

    $btnImportConfirm.Add_Click({
        $checkedItems = @($lvLocal.CheckedItems)
        if ($checkedItems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Please check at least one printer to import.', 'No Printers Checked', 'OK', 'Information') | Out-Null
            return
        }

        $importedCount = 0
        $updatedCount = 0
        $needsReview = New-Object System.Collections.Generic.List[string]

        foreach ($ci in $checkedItems) {
            $lp = $ci.Tag
            if ($null -eq $lp) { continue }

            $formattedName = Format-PrinterDisplayName -LocationName $lp.PrinterName
            if ([string]::IsNullOrWhiteSpace($formattedName)) { continue }

            $entry = [PSCustomObject]@{
                displayName    = $formattedName
                modelLabel     = [string]$lp.ModelLabel
                ipAddress      = [string]$lp.IpAddress
                portNumber     = [int]$lp.PortNumber
                driverName     = [string]$lp.DriverName
                infFullPath    = [string]$lp.InfFullPath
                driverRootPath = [string]$lp.DriverRootPath
                isBuiltIn      = [bool]$lp.IsBuiltIn
            }

            if (-not (Test-ValidIPv4 -IpAddress $entry.ipAddress) -or ([string]::IsNullOrWhiteSpace($entry.infFullPath))) {
                $needsReview.Add($formattedName)
            }

            $existingIdx = -1
            for ($i = 0; $i -lt $Script:ConfiguredPrinters.Count; $i++) {
                if ($Script:ConfiguredPrinters[$i].displayName.Equals($formattedName, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $existingIdx = $i
                    break
                }
            }

            if ($existingIdx -ge 0) {
                $Script:ConfiguredPrinters[$existingIdx] = $entry
                $updatedCount++
            }
            else {
                $Script:ConfiguredPrinters.Add($entry)
                $importedCount++
            }
        }

        Refresh-PrintersListView
        $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $dlg.Close()

        if ($needsReview.Count -gt 0) {
            [System.Windows.Forms.MessageBox]::Show(
                "Imported $importedCount new and updated $updatedCount existing printer(s).`r`n`r`nThe following printer(s) need an IP address or .INF file reviewed using 'Edit Selected' before building the DVD:`r`n- " + ($needsReview -join "`r`n- "),
                'Import Completed - Review Needed',
                'OK',
                'Warning'
            ) | Out-Null
        }
    })

    & $populateLocalList
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose()
}

$btnImportLocal.Add_Click({
    Show-ImportLocalPrintersDialog
})

function Show-ExportLocalDriversDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Export This PC's Printer Drivers"
    $dlg.Size = New-Object System.Drawing.Size(840, 515)
    $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.BackColor = [System.Drawing.Color]::White
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    $lblIntro = New-Object System.Windows.Forms.Label
    $lblIntro.Location = New-Object System.Drawing.Point(16, 12)
    $lblIntro.Size = New-Object System.Drawing.Size(792, 22)
    $lblIntro.Text = 'Select installed printers on this PC to export their DriverStore .INF packages and printers.json to a folder.'
    $lblIntro.ForeColor = [System.Drawing.Color]::FromArgb(75, 82, 92)
    $dlg.Controls.Add($lblIntro)

    $lvExport = New-Object System.Windows.Forms.ListView
    $lvExport.Location = New-Object System.Drawing.Point(16, 40)
    $lvExport.Size = New-Object System.Drawing.Size(792, 292)
    $lvExport.View = [System.Windows.Forms.View]::Details
    $lvExport.CheckBoxes = $true
    $lvExport.FullRowSelect = $true
    $lvExport.GridLines = $true
    [void]$lvExport.Columns.Add('Printer Name', 180)
    [void]$lvExport.Columns.Add('IP / Port', 110)
    [void]$lvExport.Columns.Add('Paper', 65)
    [void]$lvExport.Columns.Add('Driver Name', 195)
    [void]$lvExport.Columns.Add('Driver Source / Status', 220)
    $dlg.Controls.Add($lvExport)

    $lblExportDir = New-Object System.Windows.Forms.Label
    $lblExportDir.Location = New-Object System.Drawing.Point(16, 348)
    $lblExportDir.Size = New-Object System.Drawing.Size(92, 22)
    $lblExportDir.Text = 'Export Folder:'
    $dlg.Controls.Add($lblExportDir)

    $defaultExportName = 'Exported_Printers_' + (Get-SanitizedFolderName -Name $env:COMPUTERNAME -Fallback 'PC')
    $txtExportDir = New-Object System.Windows.Forms.TextBox
    $txtExportDir.Location = New-Object System.Drawing.Point(112, 345)
    $txtExportDir.Size = New-Object System.Drawing.Size(592, 24)
    $txtExportDir.Text = (Join-Path $Script:AdminRoot $defaultExportName)
    $dlg.Controls.Add($txtExportDir)

    $btnBrowseExportDir = New-Object System.Windows.Forms.Button
    $btnBrowseExportDir.Location = New-Object System.Drawing.Point(712, 344)
    $btnBrowseExportDir.Size = New-Object System.Drawing.Size(96, 26)
    $btnBrowseExportDir.Text = 'Browse...'
    $btnBrowseExportDir.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnBrowseExportDir)

    $chkExportVirtual = New-Object System.Windows.Forms.CheckBox
    $chkExportVirtual.Location = New-Object System.Drawing.Point(16, 382)
    $chkExportVirtual.Size = New-Object System.Drawing.Size(210, 24)
    $chkExportVirtual.Text = 'Show virtual && PDF printers'
    $chkExportVirtual.Checked = $false
    $dlg.Controls.Add($chkExportVirtual)

    $chkLoadIntoBuilder = New-Object System.Windows.Forms.CheckBox
    $chkLoadIntoBuilder.Location = New-Object System.Drawing.Point(236, 382)
    $chkLoadIntoBuilder.Size = New-Object System.Drawing.Size(480, 24)
    $chkLoadIntoBuilder.Text = 'Load exported printers into Builder (ready to Generate DVD Folder)'
    $chkLoadIntoBuilder.Checked = $true
    $dlg.Controls.Add($chkLoadIntoBuilder)

    $btnExportRefresh = New-Object System.Windows.Forms.Button
    $btnExportRefresh.Location = New-Object System.Drawing.Point(16, 422)
    $btnExportRefresh.Size = New-Object System.Drawing.Size(100, 32)
    $btnExportRefresh.Text = 'Refresh'
    $btnExportRefresh.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnExportRefresh)

    $btnExportConfirm = New-Object System.Windows.Forms.Button
    $btnExportConfirm.Location = New-Object System.Drawing.Point(548, 422)
    $btnExportConfirm.Size = New-Object System.Drawing.Size(150, 32)
    $btnExportConfirm.Text = 'Export Drivers'
    $btnExportConfirm.BackColor = [System.Drawing.Color]::FromArgb(25, 135, 84)
    $btnExportConfirm.ForeColor = [System.Drawing.Color]::White
    $btnExportConfirm.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExportConfirm.FlatAppearance.BorderSize = 0
    $btnExportConfirm.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $dlg.Controls.Add($btnExportConfirm)

    $btnExportCancel = New-Object System.Windows.Forms.Button
    $btnExportCancel.Location = New-Object System.Drawing.Point(708, 422)
    $btnExportCancel.Size = New-Object System.Drawing.Size(100, 32)
    $btnExportCancel.Text = 'Cancel'
    $btnExportCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnExportCancel.FlatStyle = [System.Windows.Forms.FlatStyle]::System
    $dlg.Controls.Add($btnExportCancel)
    $dlg.CancelButton = $btnExportCancel

    $populateExportList = {
        $lvExport.Items.Clear()
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        try {
            $localPrinters = @(Get-LocalInstalledPrintersInfo)
            foreach ($lp in $localPrinters) {
                if (-not $chkExportVirtual.Checked -and $lp.IsVirtual) {
                    continue
                }
                $ipShow = if (-not [string]::IsNullOrWhiteSpace($lp.IpAddress)) { $lp.IpAddress } else { $lp.PortName }
                $paperShow = if ($lp.PSObject.Properties['PaperSize'] -and -not [string]::IsNullOrWhiteSpace([string]$lp.PaperSize)) { [string]$lp.PaperSize } else { '-' }
                $lvi = New-Object System.Windows.Forms.ListViewItem([string]$lp.PrinterName)
                [void]$lvi.SubItems.Add($ipShow)
                [void]$lvi.SubItems.Add($paperShow)
                [void]$lvi.SubItems.Add([string]$lp.DriverName)
                [void]$lvi.SubItems.Add([string]$lp.StatusLabel)
                $lvi.Tag = $lp
                $lvi.Checked = [bool]$lp.DefaultSelected
                if (-not $lp.DefaultSelected) {
                    $lvi.ForeColor = [System.Drawing.Color]::FromArgb(110, 118, 128)
                }
                [void]$lvExport.Items.Add($lvi)
            }
        }
        finally {
            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
        }
    }

    $btnBrowseExportDir.Add_Click({
        $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
        $fbd.Description = 'Select destination folder for exported printer drivers and printers.json'
        if (-not [string]::IsNullOrWhiteSpace($txtExportDir.Text) -and (Test-Path -LiteralPath $txtExportDir.Text)) {
            $fbd.SelectedPath = $txtExportDir.Text
        }
        else {
            $fbd.SelectedPath = $Script:AdminRoot
        }
        if ($fbd.ShowDialog($dlg) -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtExportDir.Text = $fbd.SelectedPath
        }
        $fbd.Dispose()
    })

    $chkExportVirtual.Add_CheckedChanged({ & $populateExportList })
    $btnExportRefresh.Add_Click({ & $populateExportList })

    $btnExportConfirm.Add_Click({
        $checkedItems = @($lvExport.CheckedItems)
        if ($checkedItems.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Please check at least one printer to export.', 'No Printers Checked', 'OK', 'Information') | Out-Null
            return
        }

        $destText = $txtExportDir.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($destText)) {
            [System.Windows.Forms.MessageBox]::Show($dlg, 'Please enter or browse an Export Folder path.', 'Missing Export Folder', 'OK', 'Warning') | Out-Null
            $txtExportDir.Focus()
            return
        }

        $selectedObjects = @($checkedItems | ForEach-Object { $_.Tag } | Where-Object { $null -ne $_ })
        $itTitle = $txtItUnit.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($itTitle)) {
            $itTitle = 'Centre for IT Services (CITS) - University of Sri Jayewardenepura'
        }
        $deptVal = $txtDept.Text.Trim()

        $btnExportConfirm.Enabled = $false
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        $res = $null
        try {
            $res = Export-LocalPrinterDrivers -SelectedPrinters $selectedObjects -DestinationFolder $destText -ItUnitTitle $itTitle -DepartmentName $deptVal
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show($dlg, "Export failed:`r`n$($_.Exception.Message)", 'Export Error', 'OK', 'Error') | Out-Null
            $btnExportConfirm.Enabled = $true
            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
            return
        }

        if ($chkLoadIntoBuilder.Checked -and $null -ne $res) {
            foreach ($entry in @($res.ExportedEntries)) {
                $existingIdx = -1
                for ($i = 0; $i -lt $Script:ConfiguredPrinters.Count; $i++) {
                    if ($Script:ConfiguredPrinters[$i].displayName.Equals($entry.displayName, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $existingIdx = $i
                        break
                    }
                }
                if ($existingIdx -ge 0) {
                    $Script:ConfiguredPrinters[$existingIdx] = $entry
                }
                else {
                    $Script:ConfiguredPrinters.Add($entry)
                }
            }
            Refresh-PrintersListView
        }

        $btnExportConfirm.Enabled = $true
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
        $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $dlg.Close()

        $msgLines = New-Object System.Collections.Generic.List[string]
        $msgLines.Add("Exported $($res.ExportedEntries.Count) printer(s) successfully!")
        $msgLines.Add('')
        $msgLines.Add("Export Folder: $($res.DestinationFolder)")
        $msgLines.Add("Unique Driver Folders Copied: $($res.UniqueDriverFolders)")
        $msgLines.Add("Built-in Windows Drivers: $($res.BuiltInCount)")
        if (@($res.Warnings).Count -gt 0) {
            $msgLines.Add('')
            $msgLines.Add('Warnings (use Edit Selected to fix before building DVD):')
            foreach ($w in @($res.Warnings)) {
                $msgLines.Add("- $w")
            }
        }
        $msgLines.Add('')
        if ($chkLoadIntoBuilder.Checked) {
            $msgLines.Add("All exported printers have been loaded into the Builder. Confirm Department Name and click 'Generate DVD Folder'.")
        }
        else {
            $msgLines.Add("To build a DVD later or on another PC, click 'Load printers.json...' and open:")
            $msgLines.Add($res.PrintersJsonPath)
        }

        $iconType = if (@($res.Warnings).Count -gt 0) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
        [System.Windows.Forms.MessageBox]::Show($form, ($msgLines -join "`r`n"), 'Printer Drivers Exported', [System.Windows.Forms.MessageBoxButtons]::OK, $iconType) | Out-Null

        if (-not $chkLoadIntoBuilder.Checked) {
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $res.DestinationFolder + '"')
        }
    })

    & $populateExportList
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose()
}

$btnExportLocal.Add_Click({
    Show-ExportLocalDriversDialog
})

$btnLoadJson.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Load Existing Department printers.json'
    $dlg.Filter = 'JSON Config (printers.json)|printers.json|JSON Files (*.json)|*.json'
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        $dlg.Dispose()
        return
    }

    $jsonPath = $dlg.FileName
    $jsonDir = Split-Path -Parent $jsonPath
    $dlg.Dispose()

    try {
        $raw = [System.IO.File]::ReadAllText($jsonPath, [System.Text.Encoding]::UTF8)
        $loaded = $raw | ConvertFrom-Json
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Could not parse JSON file:`r`n$($_.Exception.Message)", 'Load Error', 'OK', 'Error') | Out-Null
        return
    }

    Reset-PrinterEditMode

    if ($loaded.PSObject.Properties['itUnitTitle'] -and -not [string]::IsNullOrWhiteSpace([string]$loaded.itUnitTitle)) {
        $txtItUnit.Text = [string]$loaded.itUnitTitle
    }
    if ($loaded.PSObject.Properties['department'] -and -not [string]::IsNullOrWhiteSpace([string]$loaded.department)) {
        $Script:SuppressDeptSuggest = $true
        try {
            $txtDept.Text = [string]$loaded.department
        }
        finally {
            $Script:SuppressDeptSuggest = $false
        }
        $lstDeptSuggest.Visible = $false
    }

    $adjLogo = Join-Path $jsonDir 'logo.png'
    if (Test-Path -LiteralPath $adjLogo -PathType Leaf) {
        $txtLogoPath.Text = $adjLogo
        Update-LogoPreview -Path $adjLogo
    }

    $Script:ConfiguredPrinters.Clear()
    $loadedPrinters = @()
    if ($loaded.PSObject.Properties['printers']) {
        $loadedPrinters = @($loaded.printers | Where-Object { $null -ne $_ })
    }
    $missingWarnings = New-Object System.Collections.Generic.List[string]

    foreach ($lp in $loadedPrinters) {
        $relInf = ([string]$lp.infRelativePath).TrimStart('\', '/')
        $isBuiltIn = ($lp.PSObject.Properties['isBuiltIn'] -and [bool]$lp.isBuiltIn) -or
            ($relInf.Trim().Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase))

        $portNum = 9100
        if ($lp.PSObject.Properties['portNumber']) {
            $pnParsed = 0
            if ([int]::TryParse([string]$lp.portNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
                $portNum = $pnParsed
            }
        }

        if ($isBuiltIn) {
            $resolvedInf = 'BUILTIN'
            $drvRoot = ''
        }
        elseif ([string]::IsNullOrWhiteSpace($relInf)) {
            $resolvedInf = ''
            $drvRoot = ''
            $missingWarnings.Add("$($lp.displayName) -> (No .INF exported; browse manually)")
        }
        else {
            $resolvedInf = [System.IO.Path]::GetFullPath((Join-Path $jsonDir $relInf))

            $drvRoot = Split-Path -Parent $resolvedInf
            $relParts = @($relInf -split '[\\/]' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
            if ($relParts.Count -ge 3 -and $relParts[0].Equals('Drivers', [System.StringComparison]::OrdinalIgnoreCase)) {
                $candidateRoot = Join-Path (Join-Path $jsonDir 'Drivers') $relParts[1]
                if (Test-PathInsideDirectory -ChildPath $resolvedInf -ParentDirectory $candidateRoot) {
                    $drvRoot = [System.IO.Path]::GetFullPath($candidateRoot)
                }
            }

            if (-not (Test-Path -LiteralPath $resolvedInf -PathType Leaf)) {
                $missingWarnings.Add("$($lp.displayName) -> $resolvedInf")
            }
        }

        $Script:ConfiguredPrinters.Add([PSCustomObject]@{
            displayName    = [string]$lp.displayName
            modelLabel     = [string]$lp.modelLabel
            ipAddress      = [string]$lp.ipAddress
            portNumber     = $portNum
            driverName     = [string]$lp.driverName
            infFullPath    = $resolvedInf
            driverRootPath = $drvRoot
            isBuiltIn      = $isBuiltIn
        })
    }

    Refresh-PrintersListView

    if ($lvPrinters.Items.Count -gt 0) {
        $lvPrinters.Items[0].Selected = $true
        $lvPrinters.Items[0].Focused = $true
        Begin-EditSelectedPrinter
    }

    if ($missingWarnings.Count -gt 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Loaded $($Script:ConfiguredPrinters.Count) printer(s), but the following referenced .INF files were not found on disk:`r`n`r`n" +
            ($missingWarnings -join "`r`n") +
            "`r`n`r`nUse 'Edit Selected' to re-browse missing driver files before generating a new DVD folder.",
            'Loaded with Missing Driver Files',
            'OK',
            'Warning'
        ) | Out-Null
    }
})

$btnGenerate.Add_Click({
    $itTitle = $txtItUnit.Text.Trim()
    $dept = $txtDept.Text.Trim()
    $logoSrc = $txtLogoPath.Text.Trim()

    if ([string]::IsNullOrWhiteSpace($itTitle)) {
        $itTitle = 'Centre for IT Services (CITS) - University of Sri Jayewardenepura'
    }
    if ([string]::IsNullOrWhiteSpace($dept)) {
        [System.Windows.Forms.MessageBox]::Show('Please enter a Department Name.', 'Missing Department Name', 'OK', 'Warning') | Out-Null
        $txtDept.Focus()
        return
    }

    $outDir = Get-DepartmentOutputFolderPath -DepartmentName $dept
    if ($Script:ConfiguredPrinters.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Please add at least one printer before generating the DVD folder.', 'No Printers', 'OK', 'Warning') | Out-Null
        return
    }

    # Verify master template files exist in ..\CD_Package
    $tplCmd = Join-Path $Script:TemplateRoot 'Double_Click_To_Install_Printers.cmd'
    $tplAutorun = Join-Path $Script:TemplateRoot 'autorun.inf'
    $tplPs1 = Join-Path $Script:TemplateRoot '_System\Install-Printers.ps1'
    foreach ($tpl in @($tplCmd, $tplAutorun, $tplPs1)) {
        if (-not (Test-Path -LiteralPath $tpl -PathType Leaf)) {
            [System.Windows.Forms.MessageBox]::Show(
                "Master CD_Package file is missing:`r`n$tpl",
                'Template File Missing',
                'OK',
                'Error'
            ) | Out-Null
            return
        }
    }

    # Validate every configured printer
    foreach ($p in $Script:ConfiguredPrinters) {
        $isBuiltInItem = ($p.PSObject.Properties['isBuiltIn'] -and [bool]$p.isBuiltIn) -or
            ($p.PSObject.Properties['infFullPath'] -and ([string]$p.infFullPath).Trim().Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase))

        if (-not (Test-ValidIPv4 -IpAddress $p.ipAddress)) {
            [System.Windows.Forms.MessageBox]::Show("Printer '$($p.displayName)' has an invalid IPv4 address: '$($p.ipAddress)'. Use 'Edit Selected' to enter a valid IPv4 address.", 'Validation Error', 'OK', 'Warning') | Out-Null
            return
        }
        if (-not $isBuiltInItem) {
            if ([string]::IsNullOrWhiteSpace($p.infFullPath) -or -not (Test-Path -LiteralPath $p.infFullPath -PathType Leaf)) {
                [System.Windows.Forms.MessageBox]::Show("Driver .INF file for '$($p.displayName)' was not found:`r`n$($p.infFullPath)", 'Missing Driver File', 'OK', 'Error') | Out-Null
                return
            }
            if ([string]::IsNullOrWhiteSpace($p.driverRootPath) -or -not (Test-Path -LiteralPath $p.driverRootPath -PathType Container)) {
                [System.Windows.Forms.MessageBox]::Show("Driver Root Folder for '$($p.displayName)' was not found:`r`n$($p.driverRootPath)", 'Missing Driver Folder', 'OK', 'Error') | Out-Null
                return
            }
            if (-not (Test-PathInsideDirectory -ChildPath $p.infFullPath -ParentDirectory $p.driverRootPath)) {
                [System.Windows.Forms.MessageBox]::Show("The .INF file for '$($p.displayName)' is not inside its Driver Root Folder.", 'Invalid Driver Folder', 'OK', 'Error') | Out-Null
                return
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($logoSrc) -and -not (Test-Path -LiteralPath $logoSrc -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show("Selected logo file does not exist:`r`n$logoSrc", 'Missing Logo File', 'OK', 'Warning') | Out-Null
        return
    }

    $btnGenerate.Enabled = $false
    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $outDirFull = [System.IO.Path]::GetFullPath($outDir).TrimEnd('\', '/')
        $sysDir = Join-Path $outDirFull '_System'
        $driversBaseDir = Join-Path $sysDir 'Drivers'
        $destAutorun = Join-Path $outDirFull 'autorun.inf'

        if (-not [System.IO.Directory]::Exists($outDirFull)) {
            [void][System.IO.Directory]::CreateDirectory($outDirFull)
        }

        # Clear Hidden/ReadOnly attributes before overwriting existing regeneration artifacts
        Clear-HiddenReadOnlyAttribute -TargetPath $destAutorun
        Clear-HiddenReadOnlyAttribute -TargetPath $sysDir
        foreach ($existingItem in @(
            (Join-Path $outDirFull 'Double_Click_To_Install_Printers.cmd'),
            (Join-Path $sysDir 'Install-Printers.ps1'),
            (Join-Path $sysDir 'printers.json'),
            (Join-Path $sysDir 'logo.png'),
            (Join-Path $sysDir 'printer_icon.png')
        )) {
            Clear-HiddenReadOnlyAttribute -TargetPath $existingItem
        }

        if (-not [System.IO.Directory]::Exists($sysDir)) {
            [void][System.IO.Directory]::CreateDirectory($sysDir)
        }
        if (-not [System.IO.Directory]::Exists($driversBaseDir)) {
            [void][System.IO.Directory]::CreateDirectory($driversBaseDir)
        }

        # Copy root launcher, autorun.inf, and _System\Install-Printers.ps1
        Copy-FileSafeOverwrite -SourceFile $tplCmd -DestinationFile (Join-Path $outDirFull 'Double_Click_To_Install_Printers.cmd')
        Copy-FileSafeOverwrite -SourceFile $tplAutorun -DestinationFile $destAutorun
        Copy-FileSafeOverwrite -SourceFile $tplPs1 -DestinationFile (Join-Path $sysDir 'Install-Printers.ps1')

        $tplPrinterIcon = Join-Path $Script:TemplateRoot '_System\printer_icon.png'
        if (Test-Path -LiteralPath $tplPrinterIcon -PathType Leaf) {
            Copy-FileSafeOverwrite -SourceFile $tplPrinterIcon -DestinationFile (Join-Path $sysDir 'printer_icon.png')
        }

        # Copy logo if provided (guarded against self-copy)
        if (-not [string]::IsNullOrWhiteSpace($logoSrc)) {
            Copy-FileSafeOverwrite -SourceFile $logoSrc -DestinationFile (Join-Path $sysDir 'logo.png')
        }

        # Deduplicate Driver Root Folders and copy each unique folder once into _System\Drivers\
        $rootToSubfolderMap = New-Object 'System.Collections.Generic.Dictionary[string, string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $usedSubfolderNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

        $jsonPrinters = New-Object System.Collections.Generic.List[object]
        foreach ($p in $Script:ConfiguredPrinters) {
            $isBuiltInItem = ($p.PSObject.Properties['isBuiltIn'] -and [bool]$p.isBuiltIn) -or
                ($p.PSObject.Properties['infFullPath'] -and ([string]$p.infFullPath).Trim().Equals('BUILTIN', [System.StringComparison]::OrdinalIgnoreCase))

            $pPortNum = 9100
            if ($p.PSObject.Properties['portNumber']) {
                $pnParsed = 0
                if ([int]::TryParse([string]$p.portNumber, [ref]$pnParsed) -and $pnParsed -ge 1 -and $pnParsed -le 65535) {
                    $pPortNum = $pnParsed
                }
            }

            if ($isBuiltInItem) {
                $jsonPrinters.Add([PSCustomObject]@{
                    displayName     = $p.displayName
                    modelLabel      = $p.modelLabel
                    ipAddress       = $p.ipAddress
                    portNumber      = $pPortNum
                    driverName      = $p.driverName
                    infRelativePath = 'BUILTIN'
                    isBuiltIn       = $true
                })
                continue
            }

            $normRoot = Normalize-DirectoryPath -Path $p.driverRootPath
            if (-not $rootToSubfolderMap.ContainsKey($normRoot)) {
                $baseName = Get-ShortDriverFolderName -Name (Split-Path -Leaf $p.driverRootPath) -Fallback 'Driver'
                $candidateName = $baseName
                $suffix = 2
                while (-not $usedSubfolderNames.Add($candidateName)) {
                    $suffixStr = "_$suffix"
                    $maxPrefix = [Math]::Max(1, (32 - $suffixStr.Length))
                    $trimmedBase = if ($baseName.Length -gt $maxPrefix) { $baseName.Substring(0, $maxPrefix).Trim('_', '.') } else { $baseName }
                    $candidateName = "$trimmedBase$suffixStr"
                    $suffix++
                }
                $destDriverDir = Join-Path $driversBaseDir $candidateName
                Copy-DirectoryRecursive -SourceDir $p.driverRootPath -DestinationDir $destDriverDir
                $rootToSubfolderMap[$normRoot] = $candidateName
            }

            $assignedSubfolder = $rootToSubfolderMap[$normRoot]
            $relWithinRoot = Get-RelativePathFromBase -BaseDirectory $p.driverRootPath -TargetPath $p.infFullPath
            $infRelPath = "Drivers\$assignedSubfolder\$relWithinRoot"
            $copiedInfPath = Join-Path $sysDir $infRelPath
            if (-not (Test-Path -LiteralPath $copiedInfPath -PathType Leaf)) {
                throw "Driver file copy verification failed: expected '$copiedInfPath' was not copied."
            }

            $jsonPrinters.Add([PSCustomObject]@{
                displayName     = $p.displayName
                modelLabel      = $p.modelLabel
                ipAddress       = $p.ipAddress
                portNumber      = $pPortNum
                driverName      = $p.driverName
                infRelativePath = $infRelPath
                isBuiltIn       = $false
            })
        }

        $jsonOutput = ConvertTo-DepartmentPrintersJson -ItUnitTitle $itTitle -Department $dept -Printers $jsonPrinters.ToArray()
        $jsonDest = Join-Path $sysDir 'printers.json'
        [System.IO.File]::WriteAllText($jsonDest, $jsonOutput, (New-Object System.Text.UTF8Encoding($false)))

        # Apply Hidden attributes to autorun.inf and _System so only Double_Click_To_Install_Printers.cmd is visible
        & attrib.exe +h $destAutorun | Out-Null
        & attrib.exe +h $sysDir | Out-Null

        # Optional ready-to-burn .ISO generation
        $isoPath = $outDirFull + '.iso'
        $isoCreated = $false
        $isoWarning = ''
        if ($chkGenerateIso.Checked) {
            try {
                New-DepartmentCdIso -SourceFolder $outDirFull -IsoOutputPath $isoPath
                $isoCreated = (Test-Path -LiteralPath $isoPath -PathType Leaf)
            }
            catch {
                $isoWarning = $_.Exception.Message
            }
        }

        $summaryMsg = "Department DVD folder generated successfully!`r`n`r`nFolder: $outDirFull`r`nPrinters: $($jsonPrinters.Count)`r`nUnique Driver Folders Copied: $($rootToSubfolderMap.Count)"
        if ($isoCreated) {
            $summaryMsg += "`r`nISO Image: $isoPath"
        }
        elseif (-not [string]::IsNullOrWhiteSpace($isoWarning)) {
            $summaryMsg += "`r`n`r`nNote: Folder build succeeded, but ISO generation failed:`r`n$isoWarning"
        }

        [System.Windows.Forms.MessageBox]::Show(
            $summaryMsg,
            'DVD Package Ready',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            $(if ([string]::IsNullOrWhiteSpace($isoWarning)) { [System.Windows.Forms.MessageBoxIcon]::Information } else { [System.Windows.Forms.MessageBoxIcon]::Warning })
        ) | Out-Null

        if ($isoCreated) {
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $isoPath + '"')
        }
        else {
            Start-Process -FilePath 'explorer.exe' -ArgumentList ('"' + $outDirFull + '"')
        }
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to generate DVD folder:`r`n$($_.Exception.Message)",
            'Build Error',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
    finally {
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
        $btnGenerate.Enabled = $true
    }
})

$form.Add_FormClosed({
    if ($null -ne $Script:LogoPreviewBitmap) {
        $Script:LogoPreviewBitmap.Dispose()
    }
})

[void]$form.ShowDialog()
