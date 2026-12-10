#Requires -Version 5.1
<#
.SYNOPSIS
    WLANMon - live Wi-Fi monitor with roaming log and configurable multi-target ping graph.

.DESCRIPTION
    Polls 'netsh wlan show interfaces' once a second and shows signal, channel, rates and
    security in a resizable dark UI. Records roaming events, and pings any number of
    user-defined targets, graphing latency and loss (with roam markers and an optional
    RSSI overlay). Optional CSV logging of WLAN state and ping results.

    No admin rights are needed. Run with:
        powershell -ExecutionPolicy Bypass -File .\WLANMon.ps1

    An improved version of https://github.com/mackenziewifi/netsh-wlanmon (this repo's upstream),
    which was inspired by Nigel Bowden's script:
    http://wifinigel.blogspot.com/2016/09/getting-data-out-of-windows-netsh-wlan.html
    which was inspired by Matt Frederick's post:
    https://finesine.com/2016/09/17/using-netsh-wlan-show-interfaces-to-monitor-associationroaming/

.PARAMETER LibraryOnly
    Define the functions and return without showing the UI (used for testing).

.PARAMETER Headless
    Run with no window: ping the saved targets, poll the Wi-Fi adapter, sample airtime of the
    connected AP and write all three CSV logs until Ctrl+C (or -Minutes elapses). Uses the saved
    settings (targets, interval, log folder and prefix) but always logs and never changes them.

.PARAMETER Minutes
    With -Headless: stop after this many minutes. 0 (default) runs until stopped.

.PARAMETER LogFolder
    With -Headless: write the logs here instead of the saved log folder.

.PARAMETER Interface
    With -Headless: name of the Wi-Fi interface to watch (default: the first one).

.NOTES
    Version history
    BETA v0.01  Original
    BETA v0.02  Log output changed to ASCII so the CSV opens correctly in Excel
    v1.0.0-beta Rewrite: timer-based (no UI freeze), structured netsh parsing, multi-interface,
                configurable multi-target ping with live graph, redesigned resizable UI,
                persisted settings, safer CSV logging.
#>
[CmdletBinding()]
param(
    [switch]$LibraryOnly,
    [switch]$Headless,
    [ValidateRange(0, 100000)][int]$Minutes = 0,
    [string]$LogFolder = '',
    [string]$Interface = ''
)

$script:AppVersion = '1.0.0-beta'

# --------------------------------------------------------------------------------------
# Native helpers (DPI awareness, dark scrollbars/headers on list views)
# --------------------------------------------------------------------------------------
if (-not ('WlanMon.Native' -as [type])) {
    Add-Type -Namespace WlanMon -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
[System.Runtime.InteropServices.DllImport("uxtheme.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
public static extern int SetWindowTheme(System.IntPtr hWnd, string pszSubAppName, string pszSubIdList);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanOpenHandle(uint dwClientVersion, System.IntPtr pReserved, out uint pdwNegotiatedVersion, out System.IntPtr phClientHandle);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanCloseHandle(System.IntPtr hClientHandle, System.IntPtr pReserved);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanScan(System.IntPtr hClientHandle, ref System.Guid pInterfaceGuid, System.IntPtr pDot11Ssid, System.IntPtr pIeData, System.IntPtr pReserved);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanGetNetworkBssList(System.IntPtr hClientHandle, ref System.Guid pInterfaceGuid, System.IntPtr pDot11Ssid, int dot11BssType, bool bSecurityEnabled, System.IntPtr pReserved, out System.IntPtr ppWlanBssList);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern void WlanFreeMemory(System.IntPtr pMemory);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanQueryInterface(System.IntPtr hClientHandle, ref System.Guid pInterfaceGuid, int OpCode, System.IntPtr pReserved, out uint pdwDataSize, out System.IntPtr ppData, System.IntPtr pWlanOpcodeValueType);
'@
}
try { [void][WlanMon.Native]::SetProcessDPIAware() } catch { }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture

function Get-Color { param([string]$Hex) [System.Drawing.ColorTranslator]::FromHtml($Hex) }

$script:C = @{
    Bg     = Get-Color '#0F1115'
    Panel  = Get-Color '#171A21'
    Panel2 = Get-Color '#1F2430'
    Border = Get-Color '#2A2F3A'
    Text   = Get-Color '#E6E8EB'
    Muted  = Get-Color '#9AA3AF'
    Good   = Get-Color '#4ADE80'
    Bad    = Get-Color '#F87171'
    Warn   = Get-Color '#FBBF24'
    Accent = Get-Color '#60A5FA'
    Roam   = Get-Color '#C084FC'
    Rssi   = Get-Color '#8B93A1'
}

# Colour-blind-friendly palette (Okabe-Ito) for ping targets
$script:Palette = @('#56B4E9', '#E69F00', '#009E73', '#F0E442', '#CC79A7', '#D55E00', '#0072B2', '#FFFFFF')

# --------------------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------------------
$script:SettingsPath = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'WLANMon\settings.json'
$script:MaxTargets = 16

function Get-DefaultSettings {
    [ordered]@{
        SignalThreshold  = -65
        RateThreshold    = 24
        LatencyThreshold = 100
        LogEnabled       = $true
        LogFolder        = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WLANMon')
        LogName          = 'WLANMonLog'
        PingIntervalMs   = 1000
        PingTimeoutMs    = 1000
        PingSize         = 32
        WindowMinutes    = 5
        ShowRssi         = $true
        AirScan          = $false
        DnsAuto          = $true
        SurveyMetric     = 'conn'
        SurveyColors     = 'safe'
        SurveyCaptureSec = 5
        SurveyScan       = $true
        WindowWidth    = 1100
        WindowHeight     = 760
        Targets          = @(
            @{ Name = 'Default gateway'; Host = 'gateway'; Enabled = $true },
            @{ Name = 'Google DNS'; Host = '8.8.8.8'; Enabled = $true }
        )
    }
}

function Test-PingHost {
    param([string]$HostName)
    if ([string]::IsNullOrWhiteSpace($HostName)) { return $false }
    $h = $HostName.Trim()
    if ($h -ieq 'gateway' -or $h -ieq 'dns') { return $true }
    $ip = $null
    if ([System.Net.IPAddress]::TryParse($h, [ref]$ip)) {
        return ($h.Contains(':') -or ($h -split '\.').Count -eq 4)
    }
    if ($h -match '^\d+$') { return $false }
    return ($h -match '^(?=.{1,253}$)[a-zA-Z0-9]([a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?(\.[a-zA-Z0-9]([a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?)*$')
}

function Limit-Value {
    param($Value, $Min, $Max, $Default)
    $n = 0
    if (-not [double]::TryParse([string]$Value, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$n)) { return $Default }
    [int][math]::Min($Max, [math]::Max($Min, $n))
}

function Import-Settings {
    $s = Get-DefaultSettings
    if (-not (Test-Path -LiteralPath $script:SettingsPath)) { return $s }
    try {
        $j = Get-Content -LiteralPath $script:SettingsPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch { return $s }

    if ($null -ne $j.SignalThreshold)  { $s.SignalThreshold  = Limit-Value $j.SignalThreshold -100 -30 $s.SignalThreshold }
    if ($null -ne $j.RateThreshold)    { $s.RateThreshold    = Limit-Value $j.RateThreshold 0 10000 $s.RateThreshold }
    if ($null -ne $j.LatencyThreshold) { $s.LatencyThreshold = Limit-Value $j.LatencyThreshold 1 10000 $s.LatencyThreshold }
    if ($null -ne $j.PingIntervalMs)   { $s.PingIntervalMs   = Limit-Value $j.PingIntervalMs 200 60000 $s.PingIntervalMs }
    if ($null -ne $j.PingTimeoutMs)    { $s.PingTimeoutMs    = Limit-Value $j.PingTimeoutMs 100 30000 $s.PingTimeoutMs }
    if ($null -ne $j.PingSize)         { $s.PingSize         = Limit-Value $j.PingSize 1 1472 $s.PingSize }
    if ($null -ne $j.WindowMinutes -and @(1, 5, 15, 30) -contains [int]$j.WindowMinutes) { $s.WindowMinutes = [int]$j.WindowMinutes }
    if ($null -ne $j.WindowWidth)      { $s.WindowWidth      = Limit-Value $j.WindowWidth 900 5000 $s.WindowWidth }
    if ($null -ne $j.WindowHeight)     { $s.WindowHeight     = Limit-Value $j.WindowHeight 620 5000 $s.WindowHeight }
    if ($null -ne $j.LogEnabled)       { $s.LogEnabled = [bool]$j.LogEnabled }
    if ($null -ne $j.ShowRssi)         { $s.ShowRssi = [bool]$j.ShowRssi }
    if ($null -ne $j.AirScan)          { $s.AirScan = [bool]$j.AirScan }
    if ($j.SurveyMetric -is [string] -and @('conn', 'best', 'count', 'util', 'ping', 'loss', 'rx', 'tx') -contains $j.SurveyMetric) { $s.SurveyMetric = $j.SurveyMetric }
    if ($j.SurveyColors -is [string] -and @('safe', 'classic') -contains $j.SurveyColors) { $s.SurveyColors = $j.SurveyColors }
    if ($null -ne $j.SurveyCaptureSec) { $s.SurveyCaptureSec = Limit-Value $j.SurveyCaptureSec 1 30 $s.SurveyCaptureSec }
    if ($null -ne $j.SurveyScan)       { $s.SurveyScan = [bool]$j.SurveyScan }
    if ($j.LogFolder -is [string] -and $j.LogFolder.Trim()) { $s.LogFolder = $j.LogFolder.Trim() }
    if ($j.LogName -is [string] -and $j.LogName.Trim())     { $s.LogName = $j.LogName.Trim() }

    if ($null -ne $j.Targets) {
        $list = New-Object System.Collections.Generic.List[object]
        foreach ($t in @($j.Targets)) {
            if ($t.Host -is [string] -and (Test-PingHost $t.Host) -and $t.Name -is [string] -and $t.Name.Trim() -and $list.Count -lt $script:MaxTargets) {
                $list.Add(@{ Name = $t.Name.Trim(); Host = $t.Host.Trim(); Enabled = ($t.Enabled -ne $false) })
            }
        }
        if ($list.Count -gt 0) { $s.Targets = $list.ToArray() }
    }

    # DNS servers are now added automatically (one target per server the adapter actually has), so drop the
    # fixed 'dns1' / 'dns2' entries that earlier builds saved. DnsAuto defaults to on.
    $s.Targets = @($s.Targets | Where-Object { $_.Host -notmatch '^(?i)dns[12]?$' })
    $s.DnsAuto = $(if ($null -ne $j.DnsAuto) { [bool]$j.DnsAuto } else { $true })
    $s
}

function Export-Settings {
    try {
        $out = [ordered]@{}
        foreach ($k in $script:S.Keys) { if ($k -ne 'Targets') { $out[$k] = $script:S[$k] } }
        $out['Targets'] = @($script:Targets | Where-Object { -not $_.Auto } | ForEach-Object { [ordered]@{ Name = $_.Name; Host = $_.Host; Enabled = [bool]$_.Enabled } })
        $dir = Split-Path -Parent $script:SettingsPath
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $out | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $script:SettingsPath -Encoding UTF8
    } catch { }
}

# --------------------------------------------------------------------------------------
# WLAN parsing
# --------------------------------------------------------------------------------------
function Get-WlanInterfaces {
    # Parse 'netsh wlan show interfaces' into one key/value table per interface.
    # A new interface block starts whenever the first key (the interface "Name") repeats.
    $raw = & netsh.exe wlan show interfaces 2>&1
    $list = New-Object System.Collections.Generic.List[hashtable]
    $cur = $null
    $firstKey = $null
    foreach ($line in $raw) {
        if ("$line" -match '^\s+(.+?)\s+:\s?(.*)$') {
            $k = $Matches[1].Trim()
            $v = $Matches[2].Trim()
            if (-not $firstKey) { $firstKey = $k }
            if ($k -eq $firstKey) { $cur = @{}; $list.Add($cur) }
            if ($cur -and -not $cur.ContainsKey($k)) { $cur[$k] = $v }
        }
    }
    , $list
}

function Get-Field {
    param([hashtable]$Table, [string[]]$Keys)
    foreach ($k in $Keys) { if ($Table.ContainsKey($k) -and $Table[$k]) { return $Table[$k] } }
    ''
}

function ConvertTo-Number {
    param([string]$Text)
    if ($Text -match '(\d+(\.\d+)?)') { return [double]::Parse($Matches[1], $script:Inv) }
    $null
}

function ConvertTo-WlanState {
    param([hashtable]$H)
    $sigPct = $null
    if ((Get-Field $H @('Signal')) -match '(\d+)') { $sigPct = [int]$Matches[1] }
    $ssid = Get-Field $H @('SSID')
    $state = Get-Field $H @('State')
    [pscustomobject]@{
        Name        = Get-Field $H @('Name')
        Description = Get-Field $H @('Description')
        Guid        = Get-Field $H @('GUID')
        Mac         = Get-Field $H @('Physical address')
        State       = $state
        Connected   = ($state -ieq 'connected' -or ($ssid -and $null -ne $sigPct))
        Ssid        = $ssid
        Bssid       = Get-Field $H @('BSSID', 'AP BSSID')
        NetworkType = Get-Field $H @('Network type')
        RadioType   = Get-Field $H @('Radio type')
        Auth        = Get-Field $H @('Authentication')
        Cipher      = Get-Field $H @('Cipher')
        Mode        = Get-Field $H @('Connection mode')
        Band        = Get-Field $H @('Band')
        Channel     = Get-Field $H @('Channel')
        RxMbps      = ConvertTo-Number (Get-Field $H @('Receive rate (Mbps)'))
        TxMbps      = ConvertTo-Number (Get-Field $H @('Transmit rate (Mbps)'))
        SignalPct   = $sigPct
        # Windows reports only a percentage; dBm is the usual linear estimate.
        EstDbm      = $(if ($null -ne $sigPct) { [int][math]::Round($sigPct / 2 - 100) } else { $null })
        Profile     = Get-Field $H @('Profile')
    }
}

# --------------------------------------------------------------------------------------
# CSV logging
# --------------------------------------------------------------------------------------
function ConvertTo-CsvField {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) { return $Value.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss', $script:Inv) }
    if ($Value -is [double] -or $Value -is [single]) { return ([double]$Value).ToString('0.###', $script:Inv) }
    $s = [string]$Value
    # Neutralise spreadsheet formula injection from attacker-controlled text (e.g. an SSID of "=...")
    if ($Value -is [string] -and $s -match '^[=+\-@]') { $s = "'" + $s }
    if ($s -match '[",\r\n]') { $s = '"' + $s.Replace('"', '""') + '"' }
    $s
}

function Join-Csv { param([object[]]$Values) ($Values | ForEach-Object { ConvertTo-CsvField $_ }) -join ',' }

function Open-Logs {
    $folder = $script:S.LogFolder
    if (-not (Test-Path -LiteralPath $folder)) { [void](New-Item -ItemType Directory -Path $folder -Force) }
    $bad = [System.IO.Path]::GetInvalidFileNameChars()
    $prefix = (($script:S.LogName.ToCharArray() | ForEach-Object { if ($bad -contains $_) { '_' } else { $_ } }) -join '')
    if (-not $prefix) { $prefix = 'WLANMonLog' }
    $ts = (Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss', $script:Inv) + 'Z'
    $enc = New-Object System.Text.UTF8Encoding($true)   # BOM so Excel reads it correctly
    $script:WlanLogPath = Join-Path $folder "$prefix-$ts.csv"
    $script:PingLogPath = Join-Path $folder "$prefix-ping-$ts.csv"
    $script:WlanLog = New-Object System.IO.StreamWriter($script:WlanLogPath, $false, $enc)
    $script:PingLog = New-Object System.IO.StreamWriter($script:PingLogPath, $false, $enc)
    $script:AirLogPath = Join-Path $folder "$prefix-airtime-$ts.csv"
    $script:AirLog = New-Object System.IO.StreamWriter($script:AirLogPath, $false, $enc)
    $script:WlanLog.AutoFlush = $true
    $script:PingLog.AutoFlush = $true
    $script:AirLog.AutoFlush = $true
    $script:AirLog.WriteLine('TimeUtc,SSID,BSSID,Band,Channel,ChannelUtilizationPercent,ClientCount,RssiDbm')
    $script:WlanLog.WriteLine('TimeUtc,Interface,Description,GUID,MAC,State,SSID,BSSID,NetworkType,RadioType,Authentication,Cipher,Mode,Band,Channel,RxMbps,TxMbps,SignalPercent,SignalDbm,SignalDbmSource,Profile')
    $script:PingLog.WriteLine('TimeUtc,Target,Host,RttMs,Status')
}

function Close-Logs {
    foreach ($n in 'WlanLog', 'PingLog', 'AirLog') {
        $w = Get-Variable -Name $n -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($w) { try { $w.Dispose() } catch { } ; Set-Variable -Name $n -Scope Script -Value $null }
    }
}

# --------------------------------------------------------------------------------------
# Ping engine (async, non-blocking, any number of targets)
# --------------------------------------------------------------------------------------
$script:Targets = New-Object System.Collections.Generic.List[object]
$script:GwCache = @{ At = [datetime]::MinValue; Addr = $null; Guid = '' }
$script:CurrentGuid = ''

function Get-GatewayAddress {
    param([string]$Guid)
    $now = [datetime]::Now
    if (($now - $script:GwCache.At).TotalSeconds -lt 5 -and $script:GwCache.Guid -eq $Guid) { return $script:GwCache.Addr }
    $addr = $null
    try {
        $nics = @([System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces() |
                Where-Object { $_.OperationalStatus -eq 'Up' -and $_.NetworkInterfaceType -ne 'Loopback' })
        $pick = $null
        if ($Guid) { $pick = $nics | Where-Object { $_.Id.Trim('{', '}') -ieq $Guid } | Select-Object -First 1 }
        $ordered = @()
        if ($pick) { $ordered += $pick }
        $ordered += @($nics | Where-Object { $_.NetworkInterfaceType -eq 'Wireless80211' })
        $ordered += $nics
        foreach ($n in $ordered) {
            $gw = $n.GetIPProperties().GatewayAddresses |
                Where-Object { $_.Address.AddressFamily -eq 'InterNetwork' -and $_.Address.ToString() -ne '0.0.0.0' } |
                Select-Object -First 1
            if ($gw) { $addr = $gw.Address.ToString(); break }
        }
    } catch { }
    $script:GwCache = @{ At = $now; Addr = $addr; Guid = $Guid }
    $addr
}

# IPv4 address, gateway and DNS servers of the selected Wi-Fi adapter (cached for 5 s)
$script:IpCache = @{ At = [datetime]::MinValue; Guid = ''; Info = $null }
function Get-IpInfo {
    param([string]$Guid)
    $now = [datetime]::Now
    if (($now - $script:IpCache.At).TotalSeconds -lt 5 -and $script:IpCache.Guid -eq $Guid) { return $script:IpCache.Info }
    $info = $null
    try {
        $nic = [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces() |
            Where-Object { $_.Id.Trim('{', '}') -ieq $Guid } | Select-Object -First 1
        if ($nic) {
            $p = $nic.GetIPProperties()
            $ua = $p.UnicastAddresses | Where-Object { $_.Address.AddressFamily -eq 'InterNetwork' } | Select-Object -First 1
            $gw = @($p.GatewayAddresses | Where-Object { $_.Address.AddressFamily -eq 'InterNetwork' -and $_.Address.ToString() -ne '0.0.0.0' } | ForEach-Object { $_.Address.ToString() })
            $dns = @($p.DnsAddresses | Where-Object { $_.AddressFamily -eq 'InterNetwork' } | ForEach-Object { $_.ToString() })
            $info = [pscustomobject]@{
                Ip      = $(if ($ua) { $ua.Address.ToString() } else { '' })
                Prefix  = $(if ($ua) { [int]$ua.PrefixLength } else { 0 })
                Mask    = $(if ($ua -and $ua.IPv4Mask) { $ua.IPv4Mask.ToString() } else { '' })
                Gateway = ($gw -join ', ')
                Dns     = ($dns -join ', ')
                DnsList = $dns
            }
        }
    } catch { }
    $script:IpCache = @{ At = $now; Guid = $Guid; Info = $info }
    $info
}

# Resolve the special host 'gateway' to the Wi-Fi adapter's current default gateway.
# Returns the host unchanged if it is not a keyword, or $null when there is no gateway right now.
function Resolve-PingHost {
    param([string]$HostName)
    if ($HostName -ieq 'gateway') { return (Get-GatewayAddress $script:CurrentGuid) }
    $HostName
}

function New-Target {
    param([string]$Name, [string]$HostName, [bool]$Enabled = $true, [switch]$Auto)
    $used = @($script:Targets | ForEach-Object { $_.ColorHex })
    $hex = $script:Palette | Where-Object { $used -notcontains $_ } | Select-Object -First 1
    if (-not $hex) { $hex = $script:Palette[$script:Targets.Count % $script:Palette.Count] }
    $pen = New-Object System.Drawing.Pen((Get-Color $hex), 2)
    $pen.LineJoin = 'Round'
    [pscustomobject]@{
        Name     = $Name
        Host     = $HostName
        Enabled  = $Enabled
        Auto     = [bool]$Auto
        ColorHex = $hex
        Color    = (Get-Color $hex)
        Pen      = $pen
        Brush    = (New-Object System.Drawing.SolidBrush((Get-Color $hex)))
        Ping     = New-Object System.Net.NetworkInformation.Ping
        Pending  = $null
        SentAt   = [datetime]::MinValue
        LastSent = [datetime]::MinValue
        Samples  = New-Object System.Collections.Generic.List[object]
        LastText = ''
    }
}

function Remove-TargetObject {
    param($Target)
    try { $Target.Ping.Dispose() } catch { }
    try { $Target.Pen.Dispose(); $Target.Brush.Dispose() } catch { }
    [void]$script:Targets.Remove($Target)
}

function Add-PingTarget {
    # Returns $null on success or an error message.
    param([string]$Name, [string]$HostName)
    $Name = $Name.Trim(); $HostName = $HostName.Trim()
    if (-not (Test-PingHost $HostName)) { return 'Enter a valid IPv4/IPv6 address or host name (or "gateway" or "dns").' }
    if ($HostName -ieq 'dns') {   # turn automatic DNS-server targets back on
        $script:S.DnsAuto = $true
        [void](Sync-DnsTargets)
        return $null
    }
    if (-not $Name) { $Name = $HostName }
    if ($script:Targets.Count -ge $script:MaxTargets) { return "Maximum of $($script:MaxTargets) targets reached." }
    if (@($script:Targets | Where-Object { $_.Host -ieq $HostName }).Count -gt 0) { return 'That host is already in the list.' }
    if (@($script:Targets | Where-Object { $_.Name -ieq $Name }).Count -gt 0) { return 'That name is already used; pick a unique name.' }
    $script:Targets.Add((New-Target -Name $Name -HostName $HostName))
    $null
}

# Keep one automatic ping target per DNS server the Wi-Fi adapter actually has (so a single-DNS
# network gets one target, not a failing second one). Servers that disappear (e.g. after a DHCP change
# or roam) have their target removed; new ones get a target. Returns $true if the target list changed.
function Sync-DnsTargets {
    $auto = @($script:Targets | Where-Object { $_.Auto })
    $want = @()
    if ($script:S.DnsAuto) {
        $ip = Get-IpInfo $script:CurrentGuid
        if (-not $ip -or -not $ip.Ip) { return $false }   # not connected / no address yet: leave things as they are
        $want = @($ip.DnsList | Where-Object { $_ } | Select-Object -First 4)
    }
    $changed = $false
    foreach ($t in $auto) {
        if ($want -notcontains $t.Host) { Remove-TargetObject $t; $changed = $true }
    }
    foreach ($addr in $want) {
        if (@($script:Targets | Where-Object { $_.Host -ieq $addr }).Count -gt 0) { continue }   # already pinged (e.g. typed in by hand)
        if ($script:Targets.Count -ge $script:MaxTargets) { break }
        $script:Targets.Add((New-Target -Name "DNS $addr" -HostName $addr -Auto))
        $changed = $true
    }
    $changed
}

function Add-PingSample {
    param($Target, [datetime]$At, $Rtt, [string]$Status)
    $Target.Samples.Add([pscustomobject]@{ T = $At; Rtt = $Rtt; Status = $Status })
    $cut = [datetime]::Now.AddMinutes(-31)   # keep a little more than the longest graph window (30 min)
    while ($Target.Samples.Count -gt 0 -and $Target.Samples[0].T -lt $cut) { $Target.Samples.RemoveAt(0) }
    $Target.LastText = $(if ($null -ne $Rtt) { ('{0:0} ms' -f $Rtt) } else { $Status })
    if ($script:PingLog) {
        $script:PingLog.WriteLine((Join-Csv @($At, $Target.Name, $Target.Host, $Rtt, $Status)))
    }
    $script:GraphDirty = $true
    # Surface real failures (not ordinary timeouts) so they are visible without digging
    if ($null -eq $Rtt -and $Status -ne 'Timed out' -and $Status -notlike 'No *' -and $script:ui) {   # 'No gateway' / 'No DNS server' show in the table instead
        Set-StatusText "Ping '$($Target.Name)': $Status" $true
    }
}

function Invoke-PingTick {
    $now = [datetime]::Now
    $interval = $script:S.PingIntervalMs
    foreach ($t in $script:Targets.ToArray()) {
        if ($t.Pending -and $t.Pending.IsCompleted) {
            $rtt = $null
            $status = 'Error'
            if ($t.Pending.IsFaulted -or $t.Pending.IsCanceled) {
                $ex = $t.Pending.Exception
                $status = 'Failed'
                if ($ex) { $status = 'Failed: ' + $ex.GetBaseException().Message }
            } else {
                $r = $t.Pending.Result
                $status = switch ($r.Status.ToString()) { 'Success' { 'OK' } 'TimedOut' { 'Timed out' } default { $r.Status.ToString() } }
                if ($r.Status -eq 'Success') { $rtt = [double]$r.RoundtripTime }
            }
            Add-PingSample $t $t.SentAt $rtt $status
            $t.Pending = $null
        }
        if (-not $t.Pending -and $t.Enabled -and ($now - $t.LastSent).TotalMilliseconds -ge $interval) {
            $t.LastSent = $now
            $target = Resolve-PingHost $t.Host
            if (-not $target) { Add-PingSample $t $now $null $(if ($t.Host -ieq 'gateway') { 'No gateway' } else { 'No address' }); continue }
            try {
                $t.SentAt = $now
                $buf = New-Object byte[] $script:S.PingSize
                $t.Pending = $t.Ping.SendPingAsync($target, $script:S.PingTimeoutMs, $buf)
            } catch {
                $t.Pending = $null
                Add-PingSample $t $now $null ('Error: ' + $_.Exception.Message)
            }
        }
    }
}

function Get-TargetStats {
    param($Target, [datetime]$Since)
    $sent = 0; $lost = 0; $sum = 0.0; $min = [double]::MaxValue; $max = 0.0
    $prev = $null; $jsum = 0.0; $jn = 0
    foreach ($s in $Target.Samples) {
        if ($s.T -lt $Since) { continue }
        $sent++
        if ($null -eq $s.Rtt) { $lost++; continue }
        $sum += $s.Rtt
        if ($s.Rtt -lt $min) { $min = $s.Rtt }
        if ($s.Rtt -gt $max) { $max = $s.Rtt }
        if ($null -ne $prev) { $jsum += [math]::Abs($s.Rtt - $prev); $jn++ }
        $prev = $s.Rtt
    }
    $ok = $sent - $lost
    [pscustomobject]@{
        Sent   = $sent
        Lost   = $lost
        LossPc = $(if ($sent -gt 0) { 100.0 * $lost / $sent } else { $null })
        Min    = $(if ($ok -gt 0) { $min } else { $null })
        Avg    = $(if ($ok -gt 0) { $sum / $ok } else { $null })
        Max    = $(if ($ok -gt 0) { $max } else { $null })
        Jitter = $(if ($jn -gt 0) { $jsum / $jn } else { $null })
    }
}

# --------------------------------------------------------------------------------------
# Monitor state
# --------------------------------------------------------------------------------------
$script:Running = $false
$script:FrozenAt = $null   # time the graphs froze at (set when Stop is pressed)
$script:Rebuilding = $false
$script:GraphDirty = $true
$script:LastStatsAt = [datetime]::MinValue
$script:HoverX = $null
$script:Wlan = $null
$script:LastBssid = ''
$script:LastDbm = $null
$script:DisconnectedAt = $null
$script:RoamTimes = New-Object System.Collections.Generic.List[datetime]
$script:RssiHist = New-Object System.Collections.Generic.List[object]
$script:WlanLog = $null
$script:PingLog = $null
$script:AirLog = $null
# Airtime history of the connected AP (channel utilization %, client count, RSSI)
$script:AirHist = New-Object System.Collections.Generic.List[object]
$script:AirNext = [datetime]::MinValue
$script:AirScanNext = [datetime]::MinValue
$script:AirLast = $null
$script:AirStatus = ''
$script:AirHoverX = $null

# --------------------------------------------------------------------------------------
# Spectrum: neighbouring APs from 'netsh wlan show networks mode=bssid'
# --------------------------------------------------------------------------------------
$script:Spectrum = New-Object System.Collections.Generic.List[object]
$script:SpectrumAt = $null
$script:SpectrumMsg = ''
$script:SpectrumNext = [datetime]::MinValue
$script:SpecSortKey = 'Dbm'
$script:SpecSortDesc = $true
$script:SpecHover = $null
$script:SpecCache = @{}
$script:SpecSelected = ''        # BSSID selected in the table (highlighted on the charts)
$script:SpecTipAp = $null        # AP under the mouse on the last paint (used for click-to-select)
$script:SpecRebuilding = $false  # true while the table is being repopulated
$script:LiveSel = $null       # name of the target highlighted on the Live graph (selected in the table below it)
$script:SpecSeen = @{}       # BSSID -> last time it was heard + its last details
$script:SpecHoldSec = 120     # keep an AP in the list this long after it last appeared in a scan
$script:SpecScanNext = [datetime]::MinValue   # next automatic scan request while the Spectrum page is open
$script:SpecBurst = 0 # extra quick refreshes left after pressing Scan now
$script:SpecBandOn = @{ '2.4 GHz' = $true; '5 GHz' = $true; '6 GHz' = $true }   # which band charts are shown
$script:SpecFilter = ''          # text filter for the Spectrum table and charts (see Test-SpecFilter)
$script:ApNames = @{}   # bssid (lower-case) -> AP name read from its beacons (last known)
$script:SpecColKeys = @('Connected', 'Ssid', 'ApName', 'Bssid', 'BandNum', 'Channel', 'Width', 'Dbm', 'SignalPct', 'Util', 'Stations', 'Radio', 'Auth')
$script:SpecColBase = @('●', 'SSID', 'AP name', 'BSSID', 'Band', 'Channel', 'Width', 'Signal (dBm)', 'Signal %', 'Util %', 'Clients', 'Radio', 'Security')

# Frequency axes in MHz. Every AP is drawn 20 MHz wide (netsh does not report channel width).
$script:SpecBands = @(
    @{ Name = '2.4 GHz'; Num = 2.4; Min = 2397.0; Max = 2495.0; Base = 2407.0; Labels = @(1..13) },
    @{ Name = '5 GHz'; Num = 5.0; Min = 5165.0; Max = 5895.0; Base = 5000.0
        Labels = @(36, 40, 44, 48, 52, 56, 60, 64, 100, 104, 108, 112, 116, 120, 124, 128, 132, 136, 140, 144, 149, 153, 157, 161, 165, 169, 173, 177) },
    @{ Name = '6 GHz'; Num = 6.0; Min = 5925.0; Max = 7125.0; Base = 5950.0
        Labels = @(1..233 | Where-Object { ($_ - 1) % 16 -eq 0 }) }
)

function Get-ChannelFreq {
    param([double]$Band, [int]$Channel)
    if ($Band -eq 2.4) { if ($Channel -eq 14) { return 2484.0 }; return 2407.0 + 5 * $Channel }
    if ($Band -eq 5) { return 5000.0 + 5 * $Channel }
    5950.0 + 5 * $Channel
}

function ConvertFrom-NetshNetworks {
    param([string[]]$Lines)
    $tmp = New-Object System.Collections.Generic.List[hashtable]
    $ssid = ''; $auth = ''; $enc = ''; $ap = $null
    foreach ($line in $Lines) {
        # BSS Load lines (printed by some Windows builds when the AP advertises them)
        if ($ap -and "$line" -match 'Channel Utilization\s*:\s*(\d+)(?:\s*\((\d+)\s*%\))?') {
            if ($Matches[2]) { $ap.Util = [int]$Matches[2] } else { $ap.Util = [int][math]::Round([int]$Matches[1] * 100.0 / 255.0) }
            continue
        }
        if ($ap -and "$line" -match 'Connected Stations\s*:\s*(\d+)') { $ap.Stations = [int]$Matches[1]; continue }
        if ("$line" -notmatch '^\s*(.+?)\s+:\s?(.*)$') { continue }
        $key = $Matches[1].Trim(); $val = $Matches[2].Trim()
        if ($key -match '^SSID \d+$') { $ssid = $val; $auth = ''; $enc = ''; $ap = $null; continue }
        if ($key -match '^BSSID \d+$') {
            $ap = @{ Bssid = $val.ToLowerInvariant(); Ssid = $ssid; Auth = $auth; Enc = $enc; Signal = $null; Radio = ''; Band = ''; Channel = $null; Util = $null; Stations = $null }
            $tmp.Add($ap)
            continue
        }
        if ($ap) {
            if ($key -ieq 'Signal') { if ($val -match '(\d+)') { $ap.Signal = [int]$Matches[1] } }
            elseif ($key -ieq 'Radio type') { $ap.Radio = $val }
            elseif ($key -ieq 'Band') { $ap.Band = $val }
            elseif ($key -ieq 'Channel') { if ($val -match '(\d+)') { $ap.Channel = [int]$Matches[1] } }
        } else {
            if ($key -ieq 'Authentication') { $auth = $val }
            elseif ($key -ieq 'Encryption') { $enc = $val }
        }
    }
    $byBssid = @{}
    foreach ($a in $tmp) {
        if ($null -eq $a.Signal -or $null -eq $a.Channel) { continue }
        $ch = [int]$a.Channel
        $bn = 0.0
        if ($a.Band -match '2\.4') { $bn = 2.4 }
        elseif ($a.Band -match '^\s*5') { $bn = 5.0 }
        elseif ($a.Band -match '^\s*6') { $bn = 6.0 }
        elseif ($ch -le 14) { $bn = 2.4 }       # band not reported: infer from channel number
        elseif ($ch -le 177) { $bn = 5.0 }
        else { $bn = 6.0 }
        $obj = [pscustomobject]@{
            Ssid      = $(if ($a.Ssid) { $a.Ssid } else { '(hidden)' })
            Bssid     = $a.Bssid
            Auth      = $a.Auth
            Enc       = $a.Enc
            Radio     = $a.Radio
            BandNum   = $bn
            BandText  = ($bn.ToString('0.#', $script:Inv) + ' GHz')
            Channel   = $ch
            SignalPct = [int]$a.Signal
            Dbm       = [int][math]::Round($a.Signal / 2 - 100)
            Freq      = (Get-ChannelFreq $bn $ch)
            Center    = $null      # MHz, centre of the whole (possibly bonded) channel; set from beacon IEs
            Width     = $null      # MHz; set from beacon IEs
            Util      = $a.Util    # % channel utilization (BSS Load)
            Stations  = $a.Stations
        }
        if (-not $byBssid.ContainsKey($obj.Bssid) -or $byBssid[$obj.Bssid].Dbm -lt $obj.Dbm) { $byBssid[$obj.Bssid] = $obj }
    }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($o in $byBssid.Values) { $list.Add($o) }
    , $list
}

function Invoke-WlanScan {
    # Ask the driver for a fresh scan. Returns '' on success or an error message.
    # Windows may throttle this; results show up in the cache a few seconds later.
    $guidText = $script:CurrentGuid
    if (-not $guidText) { return 'No Wi-Fi adapter selected.' }
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    try {
        $rc = [WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle)
        if ($rc -ne 0) { return "Could not open the WLAN API (error $rc)." }
        try {
            $guid = [System.Guid]::Parse($guidText)
            $rc = [WlanMon.Native]::WlanScan($handle, [ref]$guid, [System.IntPtr]::Zero, [System.IntPtr]::Zero, [System.IntPtr]::Zero)
            if ($rc -ne 0) { return "Scan request refused (error $rc); Windows may be throttling scans." }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { return "Scan request failed: $($_.Exception.Message)" }
    ''
}

# Live RSSI (dBm) of the current connection straight from the driver (wlan_intf_opcode_rssi = 0x10000102).
# Much more accurate than the percentage-based estimate. Returns $null if unavailable.
function Get-LiveRssi {
    param([string]$GuidText)
    if (-not $GuidText) { return $null }
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    try {
        if ([WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle) -ne 0) { return $null }
        try {
            $guid = [System.Guid]::Parse($GuidText)
            [uint32]$size = 0
            $data = [System.IntPtr]::Zero
            $rc = [WlanMon.Native]::WlanQueryInterface($handle, [ref]$guid, 0x10000102, [System.IntPtr]::Zero, [ref]$size, [ref]$data, [System.IntPtr]::Zero)
            if ($rc -ne 0 -or $data -eq [System.IntPtr]::Zero) { return $null }
            try {
                if ($size -lt 4) { return $null }
                $v = [System.Runtime.InteropServices.Marshal]::ReadInt32($data, 0)
                if ($v -lt 0 -and $v -gt -120) { return [int]$v }
            } finally { [WlanMon.Native]::WlanFreeMemory($data) }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { }
    $null
}

# Live interface state straight from the WLAN service (wlan_intf_opcode_interface_state = 6).
# Returns the wlan_interface_state number (1 = connected, 4 = disconnecting, 5 = disconnected, ...) or $null.
function Get-LiveInterfaceState {
    param([string]$GuidText)
    if (-not $GuidText) { return $null }
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    try {
        if ([WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle) -ne 0) { return $null }
        try {
            $guid = [System.Guid]::Parse($GuidText)
            [uint32]$size = 0
            $data = [System.IntPtr]::Zero
            $rc = [WlanMon.Native]::WlanQueryInterface($handle, [ref]$guid, 6, [System.IntPtr]::Zero, [ref]$size, [ref]$data, [System.IntPtr]::Zero)
            if ($rc -ne 0 -or $data -eq [System.IntPtr]::Zero) { return $null }
            try {
                if ($size -lt 4) { return $null }
                return [int][System.Runtime.InteropServices.Marshal]::ReadInt32($data, 0)
            } finally { [WlanMon.Native]::WlanFreeMemory($data) }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { }
    $null
}

# Replace the percentage-based dBm estimate in a WLAN state with the live RSSI when the driver provides it.
# Also corrects Connected from the WLAN service's live state, so a disconnect shows up immediately even if
# the netsh text still carries the last SSID/signal.
function Set-LiveSignal {
    param($State)
    $State | Add-Member -NotePropertyName DbmReal -NotePropertyValue $false -Force
    $ls = Get-LiveInterfaceState ($State.Guid.Trim('{', '}'))
    if ($null -ne $ls) {
        $State.Connected = ($ls -eq 1)
        if (-not $State.Connected) {
            $State.SignalPct = $null; $State.EstDbm = $null
            $State.Ssid = ''; $State.Bssid = ''; $State.Channel = ''; $State.Band = ''; $State.RxMbps = $null; $State.TxMbps = $null
            if ($State.State -ieq 'connected') { $State.State = 'disconnected' }
        }
    }
    if (-not $State.Connected) { return }
    $r = Get-LiveRssi ($State.Guid.Trim('{', '}'))
    if ($null -ne $r) { $State.EstDbm = $r; $State.DbmReal = $true }
}

function Get-AsciiName {
    # Printable-ASCII text from bytes (stops at the first NUL); '' when it does not look like a name
    param([byte[]]$Bytes, [int]$Start, [int]$Count)
    $sb = New-Object System.Text.StringBuilder
    for ($i = $Start; $i -lt ($Start + $Count) -and $i -lt $Bytes.Length; $i++) {
        $b = [int]$Bytes[$i]
        if ($b -eq 0) { break }
        if ($b -lt 32 -or $b -gt 126) { return '' }
        [void]$sb.Append([char]$b)
    }
    $sb.ToString().Trim()
}

function Get-IeInfo {
    # Decode channel width / centre frequency / BSS Load from an AP's raw information elements.
    param([byte[]]$Ie, [double]$FreqMHz)
    $best = @{ W = 20; C = $FreqMHz }
    $util = $null; $sta = $null; $apName = ''
    $apply = { param($w, $c) if ($w -gt $best.W) { $best.W = $w; $best.C = $c } }
    # VHT Operation info: width field, centre-frequency segment 0 and 1 (5 GHz channel numbers)
    $vht = {
        param($vw, $s0, $s1)
        if ($vw -eq 1) {
            if ($s1 -ne 0 -and [math]::Abs($s1 - $s0) -eq 8) { & $apply 160 (5000.0 + 5 * $s1) }
            else { & $apply 80 (5000.0 + 5 * $s0) }
        }
        elseif ($vw -eq 2) { & $apply 160 (5000.0 + 5 * $s0) }
        elseif ($vw -eq 3) { & $apply 80 (5000.0 + 5 * $s0) }
    }
    $pos = 0; $n = $Ie.Length
    while (($pos + 2) -le $n) {
        $id = [int]$Ie[$pos]; $len = [int]$Ie[$pos + 1]
        $d = $pos + 2
        if (($d + $len) -gt $n) { break }
        if ($id -eq 11 -and $len -ge 3) {
            # BSS Load: station count (2 bytes), channel utilization (0-255)
            $sta = [int]$Ie[$d] + 256 * [int]$Ie[$d + 1]
            $util = [int][math]::Round([int]$Ie[$d + 2] * 100.0 / 255.0)
        }
        elseif ($id -eq 221 -and $len -ge 6 -and -not $apName) {
            # Vendor-specific: some vendors advertise the AP's configured name in its beacons
            if ([int]$Ie[$d] -eq 0x00 -and [int]$Ie[$d + 1] -eq 0x40 -and [int]$Ie[$d + 2] -eq 0x96 -and [int]$Ie[$d + 3] -eq 0x85 -and $len -ge 30) {
                # Cisco CCX "device name": 10 unknown bytes, then a 16-byte NUL-padded name
                $apName = Get-AsciiName $Ie ($d + 14) 16
            }
            elseif ([int]$Ie[$d] -eq 0x5c -and [int]$Ie[$d + 1] -eq 0x5b -and [int]$Ie[$d + 2] -eq 0x35 -and [int]$Ie[$d + 3] -eq 0x01) {
                # Juniper Mist: the AP name as plain text after the OUI and type
                $apName = Get-AsciiName $Ie ($d + 4) ($len - 4)
            }
            elseif ([int]$Ie[$d] -eq 0x00 -and [int]$Ie[$d + 1] -eq 0x0b -and [int]$Ie[$d + 2] -eq 0x86 -and [int]$Ie[$d + 3] -eq 0x01 -and [int]$Ie[$d + 4] -eq 0x03) {
                # Aruba: subtype 3 carries the AP name as text
                $apName = Get-AsciiName $Ie ($d + 5) ($len - 5)
            }
        }
        elseif ($id -eq 61 -and $len -ge 2) {
            # HT Operation: 40 MHz when the width bit is set and a secondary channel exists
            $b1 = [int]$Ie[$d + 1]; $off = $b1 -band 3
            if (($b1 -band 4) -ne 0 -and ($off -eq 1 -or $off -eq 3)) { & $apply 40 ($FreqMHz + $(if ($off -eq 1) { 10 } else { -10 })) }
        }
        elseif ($id -eq 192 -and $len -ge 3) {
            & $vht ([int]$Ie[$d]) ([int]$Ie[$d + 1]) ([int]$Ie[$d + 2])
        }
        elseif ($id -eq 255 -and $len -ge 7 -and [int]$Ie[$d] -eq 36) {
            # HE Operation
            $p = [int]$Ie[$d + 1] + 256 * [int]$Ie[$d + 2] + 65536 * [int]$Ie[$d + 3]
            $idx = $d + 7; $end = $d + $len
            if (($p -band 0x4000) -ne 0 -and ($idx + 3) -le $end) { & $vht ([int]$Ie[$idx]) ([int]$Ie[$idx + 1]) ([int]$Ie[$idx + 2]); $idx += 3 }
            if (($p -band 0x8000) -ne 0) { $idx += 1 }
            if (($p -band 0x20000) -ne 0 -and ($idx + 4) -le $end) {
                # 6 GHz operation info
                $cw = [int]$Ie[$idx + 1] -band 3; $s0 = [int]$Ie[$idx + 2]; $s1 = [int]$Ie[$idx + 3]
                if ($cw -eq 1) { & $apply 40 (5950.0 + 5 * $s0) }
                elseif ($cw -eq 2) { & $apply 80 (5950.0 + 5 * $s0) }
                elseif ($cw -eq 3) { $c160 = $(if ($s1 -ne 0) { $s1 } else { $s0 }); & $apply 160 (5950.0 + 5 * $c160) }
            }
        }
        $pos = $d + $len
    }
    [pscustomobject]@{ Width = [int]$best.W; Center = [double]$best.C; Util = $util; Stations = $sta; Rssi = $null; Primary = $FreqMHz; ApName = $apName }
}

function Get-BssEnrichment {
    # Read the driver's BSS list (WlanGetNetworkBssList) and return per-BSSID width, centre,
    # utilization, clients and real RSSI. Never throws; on failure Map is empty and Error says why.
    # -OnlyBssid (lower-case aa:bb:...) decodes just that AP, which is much cheaper for polling.
    param([string]$OnlyBssid = '')
    $map = @{}
    $guidText = $script:CurrentGuid
    if (-not $guidText) { return [pscustomobject]@{ Map = $map; Error = 'no adapter selected' } }
    $mar = [System.Runtime.InteropServices.Marshal]
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    $listPtr = [System.IntPtr]::Zero
    try {
        $rc = [WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle)
        if ($rc -ne 0) { return [pscustomobject]@{ Map = $map; Error = "WLAN API error $rc" } }
        try {
            $guid = [System.Guid]::Parse($guidText)
            $rc = [WlanMon.Native]::WlanGetNetworkBssList($handle, [ref]$guid, [System.IntPtr]::Zero, 3, $false, [System.IntPtr]::Zero, [ref]$listPtr)
            if ($rc -ne 0) { return [pscustomobject]@{ Map = $map; Error = "BSS list error $rc" } }
            try {
                # WLAN_BSS_LIST: DWORD totalSize, DWORD count, then 360-byte WLAN_BSS_ENTRY records
                $total = $mar::ReadInt32($listPtr, 0)
                $count = $mar::ReadInt32($listPtr, 4)
                $base0 = $listPtr.ToInt64()
                if ($count -lt 0 -or $count -gt 1000 -or (8 + 360 * $count) -gt $total) {
                    return [pscustomobject]@{ Map = $map; Error = 'unexpected BSS list layout' }
                }
                for ($i = 0; $i -lt $count; $i++) {
                    $eb = $base0 + 8 + 360 * $i
                    $ep = [System.IntPtr]$eb
                    $ieOff = $mar::ReadInt32($ep, 352); $ieSize = $mar::ReadInt32($ep, 356)
                    if ($ieOff -lt 0 -or $ieSize -lt 0 -or ($eb - $base0 + $ieOff + $ieSize) -gt $total) { continue }
                    $mac = New-Object 'string[]' 6
                    for ($j = 0; $j -lt 6; $j++) { $mac[$j] = '{0:x2}' -f $mar::ReadByte($ep, 40 + $j) }
                    $bssid = $mac -join ':'
                    if ($OnlyBssid -and $bssid -ne $OnlyBssid) { continue }
                    $rssi = $mar::ReadInt32($ep, 56)
                    $freq = $mar::ReadInt32($ep, 92) / 1000.0
                    $ie = New-Object byte[] $ieSize
                    if ($ieSize -gt 0) { $mar::Copy([System.IntPtr]($eb + $ieOff), $ie, 0, $ieSize) }
                    $info = Get-IeInfo $ie $freq
                    if ($rssi -lt 0 -and $rssi -gt -120) { $info.Rssi = $rssi }
                    if ($info.ApName) { $script:ApNames[$bssid] = $info.ApName }
                    # SSID (length + up to 32 bytes at offset 0) and link quality (0-100) let us list APs that netsh left out
                    $sl = $mar::ReadInt32($ep, 0)
                    $ssidTxt = ''
                    if ($sl -gt 0 -and $sl -le 32) {
                        $sb = New-Object byte[] $sl
                        for ($j = 0; $j -lt $sl; $j++) { $sb[$j] = $mar::ReadByte($ep, 4 + $j) }
                        $ssidTxt = [System.Text.Encoding]::UTF8.GetString($sb)
                    }
                    $info | Add-Member -NotePropertyName Ssid -NotePropertyValue $ssidTxt -Force
                    $info | Add-Member -NotePropertyName Quality -NotePropertyValue ([int]$mar::ReadInt32($ep, 60)) -Force
                    $map[$bssid] = $info
                }
            } finally { [WlanMon.Native]::WlanFreeMemory($listPtr) }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { return [pscustomobject]@{ Map = $map; Error = $_.Exception.Message } }
    [pscustomobject]@{ Map = $map; Error = $(if ($map.Count -eq 0) { 'driver returned no BSS data' } else { '' }) }
}

function Get-SpecBrush {
    param([string]$Hex, [int]$Alpha)
    $key = "b|$Hex|$Alpha"
    if (-not $script:SpecCache.ContainsKey($key)) {
        $script:SpecCache[$key] = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb($Alpha, (Get-Color $Hex)))
    }
    $script:SpecCache[$key]
}

function Get-SpecPen {
    param([string]$Hex, [int]$Alpha, [double]$Width)
    $key = "p|$Hex|$Alpha|$Width"
    if (-not $script:SpecCache.ContainsKey($key)) {
        $script:SpecCache[$key] = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb($Alpha, (Get-Color $Hex)), [single]$Width)
    }
    $script:SpecCache[$key]
}

function Get-ApColor {
    # Stable colour per SSID so all BSSIDs of one network match.
    param([string]$Ssid)
    if (-not $Ssid -or $Ssid -eq '(hidden)') { return '#8B93A1' }
    $sum = 0
    foreach ($ch in $Ssid.ToCharArray()) { $sum += [int]$ch }
    $script:Palette[$sum % 7]
}

if ($LibraryOnly) { return }

# --------------------------------------------------------------------------------------
# UI construction
# --------------------------------------------------------------------------------------
function New-Ctl {
    param([string]$Type, [hashtable]$Props = @{})
    $c = New-Object "System.Windows.Forms.$Type"
    foreach ($k in $Props.Keys) { $c.$k = $Props[$k] }
    $c
}

function New-Pad { param([int]$L, [int]$T = $L, [int]$R = $L, [int]$B = $T) New-Object System.Windows.Forms.Padding($L, $T, $R, $B) }

function New-Lbl {
    param([string]$Text, $Font, $Color, [hashtable]$Props = @{})
    $p = @{ Text = $Text; Font = $Font; ForeColor = $Color; AutoSize = $false; UseMnemonic = $false; AutoEllipsis = $true; BackColor = [System.Drawing.Color]::Transparent }
    foreach ($k in $Props.Keys) { $p[$k] = $Props[$k] }
    New-Ctl Label $p
}

function New-FlatButton {
    param([string]$Text, [int]$Width = 100, [bool]$Primary = $false)
    $C = $script:C
    $b = New-Ctl Button @{
        Text = $Text; Width = $Width; Height = 30; FlatStyle = 'Flat'; Cursor = 'Hand'
        BackColor = $(if ($Primary) { $C.Accent } else { $C.Panel2 })
        ForeColor = $(if ($Primary) { (Get-Color '#0B1220') } else { $C.Text })
        Font = $script:Fonts.Body; UseVisualStyleBackColor = $false
    }
    $b.FlatAppearance.BorderSize = 1
    $b.FlatAppearance.BorderColor = $C.Border
    $b
}

function Set-DarkListView {
    param($Lv)
    $C = $script:C
    $Lv.BackColor = $C.Panel; $Lv.ForeColor = $C.Text; $Lv.BorderStyle = 'None'
    $Lv.View = 'Details'; $Lv.FullRowSelect = $true; $Lv.HideSelection = $false; $Lv.Font = $script:Fonts.Body
    $Lv.Add_HandleCreated({ param($s, $e) try { [void][WlanMon.Native]::SetWindowTheme($s.Handle, 'DarkMode_Explorer', $null) } catch { } })
}

function Set-DarkInput {
    param($Ctl)
    $Ctl.BackColor = $script:C.Panel2; $Ctl.ForeColor = $script:C.Text; $Ctl.Font = $script:Fonts.Body
    if ($Ctl -is [System.Windows.Forms.TextBox] -or $Ctl -is [System.Windows.Forms.NumericUpDown]) { $Ctl.BorderStyle = 'FixedSingle' }
}

# A status card. Full text is always available by hovering over it or clicking it (tooltip),
# so nothing is lost when a narrow window truncates the text with "…".
# -Compact makes a one-line card (title on the left, text on the right) for the second row.
function New-Card {
    param([string]$Title, [switch]$Compact)
    $C = $script:C
    if (-not $script:CardTip) {
        $script:CardTip = New-Object System.Windows.Forms.ToolTip
        $script:CardTip.AutoPopDelay = 30000; $script:CardTip.InitialDelay = 350; $script:CardTip.ReshowDelay = 100; $script:CardTip.ShowAlways = $true
    }
    $s = $null
    if ($Compact) {
        $p = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Panel; Margin = (New-Pad 4); Padding = (New-Pad 12 2 8 2) }
        $t = New-Lbl $Title $script:Fonts.Small $C.Muted @{ Dock = 'Left'; Width = 120; TextAlign = 'MiddleLeft' }
        $v = New-Lbl '–' $script:Fonts.Body $C.Text @{ Dock = 'Fill'; TextAlign = 'MiddleLeft' }
        $p.Controls.AddRange(@($v, $t))   # Fill first, then the Left-docked title
        $s = New-Lbl '' $script:Fonts.Small $C.Muted @{ Visible = $false }   # unused in compact cards; keeps callers simple
    } else {
        $p = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Panel; Margin = (New-Pad 4); Padding = (New-Pad 12 6 8 6) }
        $t = New-Lbl $Title $script:Fonts.Small $C.Muted @{ Dock = 'Top'; Height = 18 }
        $v = New-Lbl '–' $script:Fonts.Big $C.Text @{ Dock = 'Top'; Height = 38 }
        $s = New-Lbl '' $script:Fonts.Small $C.Muted @{ Dock = 'Top'; Height = 20 }
        $p.Controls.AddRange(@($s, $v, $t))
    }
    $card = @{ Panel = $p; Value = $v; Sub = $s; Title = $Title; Compact = [bool]$Compact; LastTip = ''; Controls = @($p, $t, $v) }
    # Hover tooltips only. A click-triggered Show() fought with the hover tooltip (it flickered and
    # vanished), so there is no click handler.
    if (-not $Compact) { $card.Controls += $s }
    $card
}

function Show-Page {
    param([string]$Name)
    $ui = $script:ui
    if ($Name -ne 'Survey' -and $script:SvMax) { Set-SurveyMaximized $false }
    foreach ($k in 'Live', 'Spectrum', 'Survey', 'Airtime', 'Roam', 'Targets', 'Settings') {
        $ui.Pages[$k].Visible = ($k -eq $Name)
        $ui.Nav[$k].BackColor = $(if ($k -eq $Name) { $script:C.Panel2 } else { $script:C.Bg })
        $ui.Nav[$k].ForeColor = $(if ($k -eq $Name) { $script:C.Accent } else { $script:C.Muted })
    }
    $script:GraphDirty = $true
    if ($Name -eq 'Spectrum') { $script:SpectrumNext = [datetime]::MinValue }   # refresh as soon as the page is shown
    if ($Name -eq 'Survey') { $script:SvHeatDirty = $true; $ui.SvMap.Invalidate() }   # settings (colours, thresholds) may have changed
}

function Build-UI {
    $C = $script:C
    $script:S = Import-Settings
    foreach ($t in $script:S.Targets) { [void](Add-PingTarget -Name $t.Name -HostName $t.Host) }
    # restore enabled flags (Add-PingTarget always enables)
    for ($i = 0; $i -lt $script:S.Targets.Count -and $i -lt $script:Targets.Count; $i++) { $script:Targets[$i].Enabled = [bool]$script:S.Targets[$i].Enabled }

    $script:Fonts = @{
        Body  = New-Object System.Drawing.Font('Segoe UI', 9)
        Small = New-Object System.Drawing.Font('Segoe UI', 8.25)
        Big   = New-Object System.Drawing.Font('Segoe UI Semibold', 17)
        Bold  = New-Object System.Drawing.Font('Segoe UI Semibold', 9.5)
        Mono  = New-Object System.Drawing.Font('Consolas', 9)
    }
    $script:Gdi = @{
        Grid   = New-Object System.Drawing.Pen($C.Border, 1)
        Muted  = New-Object System.Drawing.SolidBrush($C.Muted)
        Text   = New-Object System.Drawing.SolidBrush($C.Text)
        Thresh = New-Object System.Drawing.Pen($C.Warn, 1)
        Roam   = New-Object System.Drawing.Pen($C.Roam, 1)
        Rssi   = New-Object System.Drawing.Pen($C.Rssi, 1.5)
        SigMin = New-Object System.Drawing.Pen($C.Bad, 1)
        AirUtil = New-Object System.Drawing.Pen($C.Warn, 2)
        AirSta = New-Object System.Drawing.Pen($C.Accent, 2)
        AccentB = New-Object System.Drawing.SolidBrush($C.Accent)
        Loss   = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(90, $C.Bad), 1)
        LossB  = New-Object System.Drawing.SolidBrush($C.Bad)
        TipBg  = New-Object System.Drawing.SolidBrush((Get-Color '#1F2430'))
        TipPen = New-Object System.Drawing.Pen($C.Border, 1)
        Hover  = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(140, $C.Muted), 1)
        WarnB  = New-Object System.Drawing.SolidBrush($C.Warn)
        RoamB  = New-Object System.Drawing.SolidBrush($C.Roam)
        PanelB = New-Object System.Drawing.SolidBrush($C.Panel)
    }
    $script:Gdi.Thresh.DashStyle = 'Dash'; $script:Gdi.Roam.DashStyle = 'Dash'; $script:Gdi.Hover.DashStyle = 'Dot'

    $ui = @{ Pages = @{}; Nav = @{} }
    $script:ui = $ui

    # ---- Form ----
    $f = New-Ctl Form @{
        Text = "WLANMon $($script:AppVersion)"; BackColor = $C.Bg; ForeColor = $C.Text; Font = $script:Fonts.Body
        StartPosition = 'CenterScreen'; MinimumSize = (New-Object System.Drawing.Size(900, 620))
        AutoScaleMode = 'Dpi'
    }
    $f.AutoScaleDimensions = New-Object System.Drawing.SizeF(96, 96)
    $f.ClientSize = New-Object System.Drawing.Size($script:S.WindowWidth, $script:S.WindowHeight)
    $ui.Form = $f

    # ---- Header ----
    $hdr = New-Ctl Panel @{ Dock = 'Top'; Height = 54; BackColor = $C.Panel; Padding = (New-Pad 12 10 12 10) }
    $ui.IfLabel = New-Lbl 'Wi-Fi adapter' $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(14, 6)); Size = (New-Object System.Drawing.Size(120, 14)) }
    $ui.IfCombo = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Location = (New-Object System.Drawing.Point(14, 22)); Width = 300 }
    Set-DarkInput $ui.IfCombo
    $ui.Start = New-FlatButton 'Start' 100 $true
    $ui.Start.Location = New-Object System.Drawing.Point(330, 18)
    $ui.Pill = New-Lbl '● No adapter' $script:Fonts.Bold $C.Muted @{ Location = (New-Object System.Drawing.Point(446, 22)); Size = (New-Object System.Drawing.Size(140, 22)); TextAlign = 'MiddleLeft' }
    # Quick logging switch (mirrors the one on the Settings page)
    $ui.ChkLogTop = New-Ctl CheckBox @{ Text = 'Log to CSV'; Checked = [bool]$script:S.LogEnabled; ForeColor = $C.Text; AutoSize = $true; Location = (New-Object System.Drawing.Point(596, 20)); Cursor = 'Hand' }
    $ui.Status = New-Lbl '' $script:Fonts.Small $C.Muted @{ Anchor = 'Top,Right'; Location = (New-Object System.Drawing.Point(710, 22)); Size = (New-Object System.Drawing.Size(290, 22)); TextAlign = 'MiddleRight' }
    $hdr.Controls.AddRange(@($ui.IfLabel, $ui.IfCombo, $ui.Start, $ui.Pill, $ui.ChkLogTop, $ui.Status))

    # ---- Cards ----
    $cards = New-Ctl TableLayoutPanel @{ Dock = 'Top'; Height = 92; ColumnCount = 6; RowCount = 1; Padding = (New-Pad 8 6 8 0); BackColor = $C.Bg }
    foreach ($w in 26, 16, 16, 14, 14, 14) { [void]$cards.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', $w))) }
    $ui.CardNet = New-Card 'NETWORK'
    $ui.CardSig = New-Card 'SIGNAL'
    $ui.CardChan = New-Card 'CHANNEL'
    $ui.CardTx = New-Card 'TX RATE'
    $ui.CardRx = New-Card 'RX RATE'
    $ui.CardSec = New-Card 'SECURITY'
    $i = 0
    foreach ($cd in $ui.CardNet, $ui.CardSig, $ui.CardChan, $ui.CardTx, $ui.CardRx, $ui.CardSec) { $cards.Controls.Add($cd.Panel, $i, 0); $i++ }

    # Second, compact row: adapter and addressing details
    $cards2 = New-Ctl TableLayoutPanel @{ Dock = 'Top'; Height = 44; ColumnCount = 2; RowCount = 1; Padding = (New-Pad 8 0 8 2); BackColor = $C.Bg }
    foreach ($w in 42, 58) { [void]$cards2.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', $w))) }
    # Fixed 100% row so the cards fill the strip instead of collapsing to their (tiny) preferred height
    [void]$cards2.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$cards.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    $ui.CardAdp = New-Card 'WI-FI ADAPTER' -Compact
    $ui.CardIp = New-Card 'IP · GW · DNS' -Compact
    $cards2.Controls.Add($ui.CardAdp.Panel, 0, 0); $cards2.Controls.Add($ui.CardIp.Panel, 1, 0)
    $ui.CardNet.Value.Font = $script:Fonts.Bold
    $ui.CardNet.Value.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 13)

    # ---- Nav ----
    $nav = New-Ctl FlowLayoutPanel @{ Dock = 'Top'; Height = 38; BackColor = $C.Bg; Padding = (New-Pad 8 4 8 0) }
    foreach ($n in @(@('Live', 'Live graph'), @('Airtime', 'Airtime'), @('Spectrum', 'Spectrum'), @('Survey', 'Survey'), @('Roam', 'Roaming log'), @('Targets', 'Ping targets'), @('Settings', 'Settings'))) {
        $b = New-Ctl Button @{ Text = $n[1]; Width = 120; Height = 32; FlatStyle = 'Flat'; Cursor = 'Hand'; Font = $script:Fonts.Bold; BackColor = $C.Bg; ForeColor = $C.Muted; Tag = $n[0]; UseVisualStyleBackColor = $false }
        $b.FlatAppearance.BorderSize = 0
        $b.Add_Click({ param($s, $e) Show-Page $s.Tag })
        $nav.Controls.Add($b)
        $ui.Nav[$n[0]] = $b
    }
    $ui.Chrome = @($hdr, $cards, $cards2, $nav)   # hidden by the Survey page's "Maximize map"

    # ---- Pages ----
    $content = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg; Padding = (New-Pad 12 4 12 12) }
    foreach ($k in 'Live', 'Spectrum', 'Survey', 'Airtime', 'Roam', 'Targets', 'Settings') {
        $pg = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Panel; Visible = $false }
        $ui.Pages[$k] = $pg
        $content.Controls.Add($pg)
    }

    # Live page: graph (fill), toolbar (top), stats list (bottom)
    $graph = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg }
    [System.Windows.Forms.Control].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($graph, $true)
    $ui.Graph = $graph
    $graph.Add_Paint({ param($s, $e) try { Draw-Graph $e.Graphics $s.ClientSize.Width $s.ClientSize.Height } catch { Set-StatusText "Graph error: $($_.Exception.Message)" $true } })
    $graph.Add_Resize({ param($s, $e) $s.Invalidate() })
    $graph.Add_MouseMove({ param($s, $e) $script:HoverX = $e.X; $s.Invalidate() })
    $graph.Add_MouseLeave({ param($s, $e) $script:HoverX = $null; $s.Invalidate() })

    $tool = New-Ctl Panel @{ Dock = 'Top'; Height = 38; BackColor = $C.Panel; Padding = (New-Pad 10 6 10 4) }
    $tool.Controls.Add((New-Lbl 'Time window' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 11)); Size = (New-Object System.Drawing.Size(80, 20)) }))
    $ui.WinCombo = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Location = (New-Object System.Drawing.Point(95, 7)); Width = 90 }
    Set-DarkInput $ui.WinCombo
    [void]$ui.WinCombo.Items.AddRange(@('1 minute', '5 minutes', '15 minutes', '30 minutes'))
    $ui.WinCombo.SelectedIndex = @(1, 5, 15, 30).IndexOf([int]$script:S.WindowMinutes)
    $ui.WinCombo.Add_SelectedIndexChanged({
            $script:S.WindowMinutes = @(1, 5, 15, 30)[$script:ui.WinCombo.SelectedIndex]
            if ($script:ui.AirWin -and $script:ui.AirWin.SelectedIndex -ne $script:ui.WinCombo.SelectedIndex) { $script:ui.AirWin.SelectedIndex = $script:ui.WinCombo.SelectedIndex }
            $script:GraphDirty = $true; $script:ui.Graph.Invalidate()
        })
    $ui.ChkRssi = New-Ctl CheckBox @{ Text = 'Show signal (RSSI)'; Checked = [bool]$script:S.ShowRssi; ForeColor = $C.Text; Location = (New-Object System.Drawing.Point(205, 10)); AutoSize = $true }
    $ui.ChkRssi.Add_CheckedChanged({ $script:S.ShowRssi = $script:ui.ChkRssi.Checked; $script:ui.Graph.Invalidate() })
    $ui.ClearData = New-FlatButton 'Clear data' 90
    $ui.ClearData.Height = 26
    $ui.ClearData.Location = New-Object System.Drawing.Point(360, 6)
    $ui.ClearData.Add_Click({
            foreach ($t in $script:Targets) { $t.Samples.Clear(); $t.LastText = '' }
            $script:RssiHist.Clear(); $script:RoamTimes.Clear()
            $script:AirHist.Clear(); $script:AirLast = $null; $script:ui.AirGraph.Invalidate()
            $script:ui.Graph.Invalidate()
        })
    # Highlight a target: click its row in the table below (the graph emphasises it and dims the rest)
    $ui.ChkOnlySel = New-Ctl CheckBox @{ Text = 'Show only the selected target'; Checked = $false; ForeColor = $C.Text; AutoSize = $true; Cursor = 'Hand'; Location = (New-Object System.Drawing.Point(470, 10)) }
    $ui.ChkOnlySel.Add_CheckedChanged({ $script:ui.Graph.Invalidate() })
    $ui.ClearSel = New-FlatButton 'Clear highlight' 110
    $ui.ClearSel.Height = 26
    $ui.ClearSel.Location = New-Object System.Drawing.Point(700, 6)
    $ui.ClearSel.Add_Click({ $script:LiveSel = $null; $script:ui.Stats.SelectedItems.Clear(); $script:ui.Graph.Invalidate() })
    $tool.Controls.AddRange(@($ui.WinCombo, $ui.ChkRssi, $ui.ClearData, $ui.ChkOnlySel, $ui.ClearSel))

    $ui.Stats = New-Ctl ListView @{ Dock = 'Bottom'; Height = 130 }
    Set-DarkListView $ui.Stats
    $ui.Stats.MultiSelect = $false; $ui.Stats.FullRowSelect = $true; $ui.Stats.HideSelection = $false
    $ui.Stats.Add_SelectedIndexChanged({
            try {
                $lv = $script:ui.Stats
                if ($lv.SelectedItems.Count -gt 0) { $script:LiveSel = [string]$lv.SelectedItems[0].Tag.Name }
                else { $script:LiveSel = $null }
                $script:ui.Graph.Invalidate()
            } catch { }
        })
    foreach ($col in @(@('Target', 150), @('Host', 150), @('Last', 80), @('Min', 70), @('Avg', 70), @('Max', 70), @('Jitter', 70), @('Loss', 70), @('Samples', 70))) {
        [void]$ui.Stats.Columns.Add($col[0], $col[1])
    }
    $ui.Pages.Live.Controls.AddRange(@($graph, $tool, $ui.Stats))

    # Spectrum page: band charts (fill), toolbar (top), AP table (bottom)
    $spec = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg }
    [System.Windows.Forms.Control].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($spec, $true)
    $ui.SpecGraph = $spec
    $spec.Add_Paint({ param($s, $e) try { Draw-Spectrum $e.Graphics $s.ClientSize.Width $s.ClientSize.Height } catch { Set-StatusText "Spectrum error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true } })
    $spec.Add_Resize({ param($s, $e) $s.Invalidate() })
    $spec.Add_MouseMove({ param($s, $e) $script:SpecHover = $e.Location; $s.Invalidate() })
    $spec.Add_MouseLeave({ param($s, $e) $script:SpecHover = $null; $s.Invalidate() })
    # Click a shape to select its row in the table; click empty space to clear the selection
    $spec.Add_MouseClick({
            param($s, $e)
            $lv = $script:ui.SpecList
            if ($script:SpecTipAp) {
                foreach ($row in $lv.Items) {
                    if ("$($row.Tag)" -eq $script:SpecTipAp.Bssid) { $row.Selected = $true; $row.EnsureVisible(); break }
                }
            } else {
                $lv.SelectedItems.Clear()
            }
        })

    $stool = New-Ctl Panel @{ Dock = 'Top'; Height = 66; BackColor = $C.Panel }
    $ui.SpecScan = New-FlatButton 'Scan now' 90
    $ui.SpecScan.Height = 26
    $ui.SpecScan.Location = New-Object System.Drawing.Point(10, 6)
    $ui.SpecInfo = New-Lbl '' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(112, 10)); Size = (New-Object System.Drawing.Size(560, 20)) }
    $ui.SpecNote = New-Lbl 'Width, utilization and dBm come from AP beacons  ·  "–" = not advertised' $script:Fonts.Small $C.Muted @{ Anchor = 'Top,Right'; Location = (New-Object System.Drawing.Point(690, 11)); Size = (New-Object System.Drawing.Size(420, 18)); TextAlign = 'MiddleRight' }
    $stool.Controls.AddRange(@($ui.SpecScan, $ui.SpecInfo, $ui.SpecNote))
    # Band toggles: untick a band to hide it so the remaining ones share (or fill) the chart area
    $stool.Controls.Add((New-Lbl 'Show bands:' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 40)); Size = (New-Object System.Drawing.Size(86, 20)) }))
    $bx = 100
    foreach ($bn in '2.4 GHz', '5 GHz', '6 GHz') {
        $cb = New-Ctl CheckBox @{ Text = $bn; Checked = [bool]$script:SpecBandOn[$bn]; ForeColor = $C.Text; AutoSize = $true; Cursor = 'Hand'; Tag = $bn; Location = (New-Object System.Drawing.Point($bx, 38)) }
        $cb.Add_CheckedChanged({ param($s, $e) $script:SpecBandOn["$($s.Tag)"] = $s.Checked; Update-SpectrumTable; $script:ui.SpecGraph.Invalidate() })
        $stool.Controls.Add($cb)
        $bx += 80
    }
    # Windows' own scan cache loses APs between scans (DFS 5 GHz channels especially), so ask for a scan every 10 s while this page is open
    $ui.ChkSpecAuto = New-Ctl CheckBox @{ Text = 'Auto-scan every 10 s while this page is open'; Checked = $false; ForeColor = $C.Text; AutoSize = $true; Cursor = 'Hand'; Location = (New-Object System.Drawing.Point(($bx + 20), 38)) }
    $stool.Controls.Add($ui.ChkSpecAuto)
    # Filter: space-separated terms (all must match). Plain term = substring of any field; field:value limits it to one field
    $stool.Controls.Add((New-Lbl 'Filter:' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(680, 40)); Size = (New-Object System.Drawing.Size(46, 20)) }))
    $ui.SpecFilter = New-Ctl TextBox @{ Location = (New-Object System.Drawing.Point(728, 37)); Width = 240 }
    Set-DarkInput $ui.SpecFilter
    $ui.SpecFilter.Add_TextChanged({
            $script:SpecFilter = $script:ui.SpecFilter.Text
            Update-SpectrumTable
            $script:ui.SpecGraph.Invalidate()
        })
    $ui.SpecFilterClear = New-FlatButton 'Clear' 56
    $ui.SpecFilterClear.Height = 24
    $ui.SpecFilterClear.Location = New-Object System.Drawing.Point(974, 36)
    $ui.SpecFilterClear.Add_Click({ $script:ui.SpecFilter.Text = '' })
    $stool.Controls.AddRange(@($ui.SpecFilter, $ui.SpecFilterClear))
    (New-Object System.Windows.Forms.ToolTip).SetToolTip($ui.SpecFilter, "Space-separated terms, all must match. Plain text searches SSID, BSSID, band, channel, width, radio and auth.`nField search: ssid:  bssid:  band:  ch:  width:  radio:  auth:  dbm:>-70  (e.g. 'ssid:corp band:5 ch:36')")
    # Warning strip: its own docked panel under the toolbar, so it never depends on pixel positions or display scaling
    $ui.SpecWarn = New-Lbl '⚠ Active scanning (Scan now or auto-scan) takes the radio off your channel for a moment, so you may see latency spikes or lost pings on the Live graph while a scan is running.' $script:Fonts.Body $C.Warn @{ Dock = 'Fill'; AutoEllipsis = $false; TextAlign = 'MiddleLeft'; BackColor = $C.Panel }
    $swarn = New-Ctl Panel @{ Dock = 'Top'; Height = 44; BackColor = $C.Panel; Padding = (New-Object System.Windows.Forms.Padding(12, 0, 12, 0)) }
    $swarn.Controls.Add($ui.SpecWarn)

    $ui.SpecList = New-Ctl ListView @{ Dock = 'Bottom'; Height = 170 }
    Set-DarkListView $ui.SpecList
    $specW = @(28, 170, 120, 130, 60, 65, 75, 90, 75, 60, 60, 85, 130)
    for ($ci = 0; $ci -lt $script:SpecColBase.Count; $ci++) { [void]$ui.SpecList.Columns.Add($script:SpecColBase[$ci], $specW[$ci]) }
    $ui.SpecList.Add_ColumnClick({
            param($s, $e)
            $key = $script:SpecColKeys[$e.Column]
            if ($script:SpecSortKey -eq $key) { $script:SpecSortDesc = -not $script:SpecSortDesc }
            else { $script:SpecSortKey = $key; $script:SpecSortDesc = ($key -eq 'Dbm' -or $key -eq 'SignalPct' -or $key -eq 'Connected') }
            Update-SpectrumTable
        })
    $ui.SpecList.MultiSelect = $false
    $ui.SpecList.Add_SelectedIndexChanged({
            if ($script:SpecRebuilding) { return }
            $lv = $script:ui.SpecList
            $script:SpecSelected = $(if ($lv.SelectedItems.Count -gt 0) { "$($lv.SelectedItems[0].Tag)" } else { '' })
            $script:ui.SpecGraph.Invalidate()
        })
    $ui.SpecScan.Add_Click({
            $m = Invoke-WlanScan
            if ($m) { Set-SpecInfo $m $true }
            else {
                Set-SpecInfo 'Scan requested - the list refreshes a few times over the next ~12 seconds…' $false
                $script:SpecBurst = 3   # re-read the list at 4 s intervals while Windows finishes scanning
                $script:SpectrumNext = [datetime]::Now.AddSeconds(4)
            }
        })
    # Draggable divider between the charts and the table (added after the fill control, before the list it resizes)
    $specSplit = New-Ctl Splitter @{ Dock = 'Bottom'; Height = 6; BackColor = $C.Border; MinExtra = 150; MinSize = 60 }
    $ui.Pages.Spectrum.Controls.AddRange(@($spec, $swarn, $stool, $specSplit, $ui.SpecList))

    Build-SurveyPage $ui.Pages.Survey

    # Airtime page: channel utilization and client count of the connected AP over time
    $air =New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg }
    [System.Windows.Forms.Control].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($air, $true)
    $ui.AirGraph = $air
    $air.Add_Paint({ param($s, $e) try { Draw-Airtime $e.Graphics $s.ClientSize.Width $s.ClientSize.Height } catch { Set-StatusText "Airtime error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true } })
    $air.Add_Resize({ param($s, $e) $s.Invalidate() })
    $air.Add_MouseMove({ param($s, $e) $script:AirHoverX = $e.X; $s.Invalidate() })
    $air.Add_MouseLeave({ param($s, $e) $script:AirHoverX = $null; $s.Invalidate() })

    $atool = New-Ctl Panel @{ Dock = 'Top'; Height = 38; BackColor = $C.Panel; Padding = (New-Pad 10 6 10 4) }
    $atool.Controls.Add((New-Lbl 'Time window' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 11)); Size = (New-Object System.Drawing.Size(80, 20)) }))
    $ui.AirWin = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Location = (New-Object System.Drawing.Point(95, 7)); Width = 90 }
    Set-DarkInput $ui.AirWin
    [void]$ui.AirWin.Items.AddRange(@('1 minute', '5 minutes', '15 minutes', '30 minutes'))
    $ui.AirWin.SelectedIndex = @(1, 5, 15, 30).IndexOf([int]$script:S.WindowMinutes)
    $ui.AirWin.Add_SelectedIndexChanged({
            $script:S.WindowMinutes = @(1, 5, 15, 30)[$script:ui.AirWin.SelectedIndex]
            if ($script:ui.WinCombo.SelectedIndex -ne $script:ui.AirWin.SelectedIndex) { $script:ui.WinCombo.SelectedIndex = $script:ui.AirWin.SelectedIndex }
            $script:ui.AirGraph.Invalidate()
        })
    $ui.ChkAirScan = New-Ctl CheckBox @{ Text = 'Ask Windows for a fresh scan every 30 s'; Checked = [bool]$script:S.AirScan; ForeColor = $C.Text; Location = (New-Object System.Drawing.Point(205, 10)); AutoSize = $true }
    $ui.ChkAirScan.Add_CheckedChanged({ $script:S.AirScan = $script:ui.ChkAirScan.Checked; $script:AirScanNext = [datetime]::MinValue })
    $ui.AirClear = New-FlatButton 'Clear data' 90
    $ui.AirClear.Height = 26
    $ui.AirClear.Location = New-Object System.Drawing.Point(500, 6)
    $ui.AirClear.Add_Click({ $script:AirHist.Clear(); $script:AirLast = $null; $script:ui.AirGraph.Invalidate() })
    $atool.Controls.AddRange(@($ui.AirWin, $ui.ChkAirScan, $ui.AirClear))
    $ui.Pages.Airtime.Controls.AddRange(@($air, $atool))

    # Roaming page
    $ui.RoamList =New-Ctl ListView @{ Dock = 'Fill' }
    Set-DarkListView $ui.RoamList
    foreach ($col in @(@('#', 40), @('Time (UTC)', 150), @('From BSSID', 150), @('To BSSID', 150), @('Channel', 70), @('Signal before → after', 150), @('Disconnected', 100))) {
        [void]$ui.RoamList.Columns.Add($col[0], $col[1])
    }
    $rtool = New-Ctl Panel @{ Dock = 'Top'; Height = 44; BackColor = $C.Panel; Padding = (New-Pad 10 7 10 4) }
    $ui.RoamCopy = New-FlatButton 'Copy selected' 110; $ui.RoamCopy.Location = New-Object System.Drawing.Point(10, 7)
    $ui.RoamExport = New-FlatButton 'Export CSV…' 110;  $ui.RoamExport.Location = New-Object System.Drawing.Point(128, 7)
    $ui.RoamClear = New-FlatButton 'Clear' 80;          $ui.RoamClear.Location = New-Object System.Drawing.Point(246, 7)
    $ui.RoamCount = New-Lbl '0 roams' $script:Fonts.Bold $C.Text @{ Location = (New-Object System.Drawing.Point(340, 12)); Size = (New-Object System.Drawing.Size(200, 22)) }
    $rtool.Controls.AddRange(@($ui.RoamCopy, $ui.RoamExport, $ui.RoamClear, $ui.RoamCount))
    $ui.Pages.Roam.Controls.AddRange(@($ui.RoamList, $rtool))
    $ui.RoamCopy.Add_Click({
            $rows = foreach ($it in $script:ui.RoamList.SelectedItems) { ($it.SubItems | ForEach-Object { $_.Text }) -join "`t" }
            if ($rows) { [System.Windows.Forms.Clipboard]::SetText(($rows -join "`r`n")) }
        })
    $ui.RoamClear.Add_Click({ $script:ui.RoamList.Items.Clear(); $script:ui.RoamCount.Text = '0 roams'; $script:RoamTimes.Clear(); $script:RoamNum = 0 })
    $ui.RoamExport.Add_Click({
            $dlg = New-Object System.Windows.Forms.SaveFileDialog
            $dlg.Filter = 'CSV (*.csv)|*.csv'; $dlg.FileName = 'WLANMon-roams.csv'
            if ($dlg.ShowDialog() -eq 'OK') {
                $lines = New-Object System.Collections.Generic.List[string]
                $lines.Add('Num,Time,FromBSSID,ToBSSID,Channel,Signal,Disconnected')
                foreach ($it in $script:ui.RoamList.Items) { $lines.Add((Join-Csv @($it.SubItems | ForEach-Object { $_.Text }))) }
                [System.IO.File]::WriteAllLines($dlg.FileName, $lines, (New-Object System.Text.UTF8Encoding($true)))
            }
        })

    # Targets page
    $ui.TargetList = New-Ctl ListView @{ Dock = 'Fill'; CheckBoxes = $true }
    Set-DarkListView $ui.TargetList
    foreach ($col in @(@('Name', 180), @('Host', 200), @('Latest', 120))) { [void]$ui.TargetList.Columns.Add($col[0], $col[1]) }
    $ttool = New-Ctl Panel @{ Dock = 'Top'; Height = 150; BackColor = $C.Panel }
    $mk = {
        param($text, $x, $y)
        $ttool.Controls.Add((New-Lbl $text $script:Fonts.Body $script:C.Muted @{ Location = (New-Object System.Drawing.Point($x, $y)); Size = (New-Object System.Drawing.Size(120, 20)) }))
    }
    & $mk 'Name (optional)' 12 10
    & $mk 'Host / IP' 192 10
    $ui.AddName = New-Ctl TextBox @{ Location = (New-Object System.Drawing.Point(12, 32)); Width = 170 }
    $ui.AddHost = New-Ctl TextBox @{ Location = (New-Object System.Drawing.Point(192, 32)); Width = 200 }
    Set-DarkInput $ui.AddName; Set-DarkInput $ui.AddHost
    # Hover helpers for each field
    $addTip = New-Object System.Windows.Forms.ToolTip
    $addTip.AutoPopDelay = 15000; $addTip.InitialDelay = 300
    $addTip.SetToolTip($ui.AddName, "Friendly label shown on the graph and in the logs, e.g. 'Cloudflare' or 'Core switch'.`nLeave blank to use the host/IP as the name. Must be unique.")
    $addTip.SetToolTip($ui.AddHost, "What to ping: an IPv4/IPv6 address (1.1.1.1), a host name (www.microsoft.com),`n'gateway' for the current default gateway, or 'dns' to turn the automatic DNS-server targets back on.")
    $ui.AddBtn = New-FlatButton 'Add' 70 $true; $ui.AddBtn.Location = New-Object System.Drawing.Point(402, 29)
    $ui.RemBtn = New-FlatButton 'Remove selected' 130; $ui.RemBtn.Location = New-Object System.Drawing.Point(482, 29)
    $ui.AddMsg = New-Lbl 'Examples:  Cloudflare / 1.1.1.1   ·   (blank) / www.microsoft.com   ·   Gateway / gateway   ·   "dns" re-enables automatic DNS targets.  Hover a box for details.' $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 60)); Size = (New-Object System.Drawing.Size(700, 18)) }
    $ttool.Controls.AddRange(@($ui.AddName, $ui.AddHost, $ui.AddBtn, $ui.RemBtn, $ui.AddMsg))
    $numSpec = @(
        @('Interval (ms)', 'NumInterval', 200, 60000, 'PingIntervalMs', 12),
        @('Timeout (ms)', 'NumTimeout', 100, 30000, 'PingTimeoutMs', 142),
        @('Packet size (bytes)', 'NumSize', 1, 1472, 'PingSize', 272),
        @('Latency limit (ms)', 'NumLimit', 1, 10000, 'LatencyThreshold', 402)
    )
    foreach ($sp in $numSpec) {
        & $mk $sp[0] $sp[5] 86
        $n = New-Ctl NumericUpDown @{ Location = (New-Object System.Drawing.Point($sp[5], 108)); Width = 110; Tag = $sp[4] }
        # Set range before value (hashtable property order is not guaranteed)
        $n.Minimum = $sp[2]; $n.Maximum = $sp[3]
        $n.Value = [math]::Min($sp[3], [math]::Max($sp[2], [int]$script:S[$sp[4]]))
        Set-DarkInput $n
        $n.Add_ValueChanged({ param($s, $e) $script:S[$s.Tag] = [int]$s.Value; $script:GraphDirty = $true })
        $ui[$sp[1]] = $n
        $ttool.Controls.Add($n)
    }
    $ui.Pages.Targets.Controls.AddRange(@($ui.TargetList, $ttool))

    $addAction = {
        $err = Add-PingTarget -Name $script:ui.AddName.Text -HostName $script:ui.AddHost.Text
        if ($err) { $script:ui.AddMsg.ForeColor = $script:C.Bad; $script:ui.AddMsg.Text = $err }
        else {
            $script:ui.AddName.Clear(); $script:ui.AddHost.Clear()
            $script:ui.AddMsg.ForeColor = $script:C.Good; $script:ui.AddMsg.Text = 'Target added.'
            Update-TargetList -Rebuild; Export-Settings
        }
    }
    $ui.AddBtn.Add_Click($addAction)
    $ui.AddHost.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Return') { $e.SuppressKeyPress = $true; $script:ui.AddBtn.PerformClick() } })
    $ui.AddName.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Return') { $e.SuppressKeyPress = $true; $script:ui.AddHost.Focus() } })
    $ui.RemBtn.Add_Click({
            $sel = @($script:ui.TargetList.SelectedItems | ForEach-Object { $_.Tag })
            $hadAuto = $false
            foreach ($t in $sel) { if ($t.Auto) { $hadAuto = $true }; Remove-TargetObject $t }
            if ($hadAuto) {
                # Removing an automatic DNS target turns the automatic DNS targets off (type "dns" + Add to get them back)
                $script:S.DnsAuto = $false
                [void](Sync-DnsTargets)
                $script:ui.AddMsg.ForeColor = $script:C.Warn
                $script:ui.AddMsg.Text = 'Automatic DNS targets turned off. Type dns in the Host box and press Add to turn them back on.'
            }
            Update-TargetList -Rebuild; $script:ui.Stats.Items.Clear(); Export-Settings; $script:ui.Graph.Invalidate()
        })
    $ui.TargetList.Add_ItemChecked({
            param($s, $e)
            if (-not $script:Rebuilding) { $e.Item.Tag.Enabled = $e.Item.Checked; $script:GraphDirty = $true }
        })

    # Settings page
    $sp = $ui.Pages.Settings
    $sp.Padding = New-Pad 16
    $y = 16
    $addRow = {
        param($label, $ctl, $x2 = 220)
        # An empty label would sit on top of the control (first added = top of z-order) and hide it
        if ($label) { $sp.Controls.Add((New-Lbl $label $script:Fonts.Body $script:C.Muted @{ Location = (New-Object System.Drawing.Point(16, ($y + 3))); Size = (New-Object System.Drawing.Size(190, 20)) })) }
        $ctl.Location = New-Object System.Drawing.Point($x2, $y)
        $sp.Controls.Add($ctl)
    }
    $ui.NumSignal = New-Ctl NumericUpDown @{ Width = 90 }
    $ui.NumSignal.Minimum = -100; $ui.NumSignal.Maximum = -30
    $ui.NumSignal.Value = [math]::Min(-30, [math]::Max(-100, [int]$script:S.SignalThreshold))
    Set-DarkInput $ui.NumSignal
    $ui.NumSignal.Add_ValueChanged({
            $script:S.SignalThreshold = [int]$script:ui.NumSignal.Value
            try { Update-ThresholdCards } catch { }
            $script:ui.Graph.Invalidate()
        })
    & $addRow 'Minimum signal (dBm)' $ui.NumSignal; $y += 36
    $ui.NumRate = New-Ctl NumericUpDown @{ Width = 90 }
    $ui.NumRate.Minimum = 0; $ui.NumRate.Maximum = 10000
    $ui.NumRate.Value = [math]::Min(10000, [math]::Max(0, [int]$script:S.RateThreshold))
    Set-DarkInput $ui.NumRate
    $ui.NumRate.Add_ValueChanged({
            $script:S.RateThreshold = [int]$script:ui.NumRate.Value
            try { Update-ThresholdCards } catch { }
        })
    & $addRow 'Minimum data rate (Mbps)' $ui.NumRate; $y += 36
    $sp.Controls.Add((New-Lbl 'Logging' $script:Fonts.Bold $C.Text @{ Location = (New-Object System.Drawing.Point(16, ($y + 8))); Size = (New-Object System.Drawing.Size(200, 20)) })); $y += 36
    $ui.ChkLog = New-Ctl CheckBox @{ Text = 'Write WLAN, ping and airtime results to CSV while monitoring'; Checked = [bool]$script:S.LogEnabled; ForeColor = $C.Text; AutoSize = $true }
    & $addRow '' $ui.ChkLog 16; $y += 32
    $ui.LogFolder = New-Ctl TextBox @{ Text = $script:S.LogFolder; Width = 420 }
    Set-DarkInput $ui.LogFolder
    & $addRow 'Log folder' $ui.LogFolder
    $ui.Browse = New-FlatButton 'Browse…' 80; $ui.Browse.Location = New-Object System.Drawing.Point(650, ($y - 2)); $sp.Controls.Add($ui.Browse); $y += 36
    $ui.LogName = New-Ctl TextBox @{ Text = $script:S.LogName; Width = 220 }
    Set-DarkInput $ui.LogName
    & $addRow 'File name prefix' $ui.LogName; $y += 36
    $ui.OpenLogs = New-FlatButton 'Open log folder' 130; $ui.OpenLogs.Location = New-Object System.Drawing.Point(220, $y); $sp.Controls.Add($ui.OpenLogs); $y += 40
    $ui.LogInfo = New-Lbl 'Logging off' $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(16, $y)); Size = (New-Object System.Drawing.Size(760, 36)); AutoEllipsis = $false }
    $sp.Controls.Add($ui.LogInfo); $y += 44
    $sp.Controls.Add((New-Lbl ("Settings are saved to $($script:SettingsPath)`nLogs contain SSIDs, BSSIDs and MAC addresses; handle them as Internal data and do not commit them to source control.`ndBm is the live RSSI from the driver; if the driver does not provide it, an estimate from Windows' signal percentage is used (shown as est.).") $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(16, $y)); Size = (New-Object System.Drawing.Size(760, 56)); AutoEllipsis = $false }))

    $ui.ChkLogTop.Add_CheckedChanged({
            if ($script:ui.ChkLog.Checked -ne $script:ui.ChkLogTop.Checked) { $script:ui.ChkLog.Checked = $script:ui.ChkLogTop.Checked }
        })
    $ui.ChkLog.Add_CheckedChanged({
            if ($script:ui.ChkLogTop.Checked -ne $script:ui.ChkLog.Checked) { $script:ui.ChkLogTop.Checked = $script:ui.ChkLog.Checked }
            $script:S.LogEnabled = $script:ui.ChkLog.Checked
            if ($script:Running) {
                if ($script:S.LogEnabled) {
                    try { Open-Logs; Set-StatusText "Logging to $($script:WlanLogPath)" }
                    catch { $script:ui.ChkLog.Checked = $false; Set-StatusText "Cannot open log: $($_.Exception.Message)" $true }
                }
                else { Close-Logs; Set-StatusText 'Logging stopped' }
            } else {
                Set-StatusText $(if ($script:S.LogEnabled) { 'Logging is on; files are created when monitoring is running.' } else { 'Logging off' })
            }
            Update-LogInfo
        })
    $ui.LogFolder.Add_TextChanged({ $script:S.LogFolder = $script:ui.LogFolder.Text.Trim() })
    $ui.LogName.Add_TextChanged({ $script:S.LogName = $script:ui.LogName.Text.Trim() })
    $ui.Browse.Add_Click({
            $d = New-Object System.Windows.Forms.FolderBrowserDialog
            $d.SelectedPath = $script:S.LogFolder
            if ($d.ShowDialog() -eq 'OK') { $script:ui.LogFolder.Text = $d.SelectedPath }
        })
    $ui.OpenLogs.Add_Click({
            $p = $script:S.LogFolder
            if (-not (Test-Path -LiteralPath $p)) { [void](New-Item -ItemType Directory -Path $p -Force) }
            Start-Process -FilePath explorer.exe -ArgumentList "`"$p`""
        })

    # Dock order: Fill control first, then edge controls (last added is outermost)
    $f.Controls.AddRange(@($content, $nav, $cards2, $cards, $hdr))

    # ---- Timers ----
    $script:WlanTimer = New-Object System.Windows.Forms.Timer; $script:WlanTimer.Interval = 1000
    $script:WlanTimer.Add_Tick({ Update-Wlan })
    $script:PingTimer = New-Object System.Windows.Forms.Timer; $script:PingTimer.Interval = 250
    $script:PingTimer.Add_Tick({
            try { Invoke-PingTick } catch { Set-StatusText "Ping error: $($_.Exception.Message)" $true }
            if (([datetime]::Now - $script:LastStatsAt).TotalMilliseconds -ge 1000) {
                $script:LastStatsAt = [datetime]::Now
                try { Update-StatsList; Update-TargetList } catch { Set-StatusText "Stats error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
            }
            if ($script:GraphDirty) { $script:GraphDirty = $false; $script:ui.Graph.Invalidate() }
        })

    # Ctrl+C in the host console: with TreatControlCAsInput set (see bottom), Ctrl+C arrives as a
    # key press instead of stopping the pipeline under the running timers. Close the form cleanly.
    $script:KeyTimer = New-Object System.Windows.Forms.Timer; $script:KeyTimer.Interval = 200
    $script:KeyTimer.Add_Tick({
            try {
                while ([Console]::KeyAvailable) {
                    $key = [Console]::ReadKey($true)
                    if ($key.Key -eq 'C' -and ($key.Modifiers -band [ConsoleModifiers]::Control)) { $script:ui.Form.Close(); return }
                }
            } catch { $script:KeyTimer.Stop() }   # no console / input redirected
        })

    # Spectrum refresh: only does work while the Spectrum page is visible
    $script:SpecTimer = New-Object System.Windows.Forms.Timer; $script:SpecTimer.Interval = 1000
    $script:SpecTimer.Add_Tick({
            try {
                if ($script:ui.Pages.Spectrum.Visible -and $script:ui.ChkSpecAuto.Checked -and [datetime]::Now -ge $script:SpecScanNext) {
                    $script:SpecScanNext = [datetime]::Now.AddSeconds(10)
                    [void](Invoke-WlanScan)   # best effort; Windows may throttle it
                }
                if ($script:ui.Pages.Spectrum.Visible -and [datetime]::Now -ge $script:SpectrumNext) { Update-Spectrum }
            } catch { Set-SpecInfo "Spectrum error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
        })

    # ---- Events ----
    $ui.Start.Add_Click({ Switch-Monitor })
    $ui.IfCombo.Add_SelectedIndexChanged({
            if (-not $script:Rebuilding) { $script:LastBssid = ''; $script:DisconnectedAt = $null; Update-Wlan }
        })
    # Start monitoring (WLAN polling + pings) as soon as the window is up; Stop/Start toggles it.
    $f.Add_Shown({
            $script:KeyTimer.Start(); $script:SpecTimer.Start()
            Update-TargetList -Rebuild
            try { Switch-Monitor } catch { Set-StatusText "Start error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
            $script:ui.Graph.Invalidate()
        })
    $f.Add_FormClosing({
            param($s, $e)
            try { if (-not (Confirm-SurveyDiscard 'before closing')) { $e.Cancel = $true; return } } catch { }
            $script:SvTimer.Stop()
            $script:WlanTimer.Stop(); $script:PingTimer.Stop(); $script:KeyTimer.Stop(); $script:SpecTimer.Stop()
            $script:S.WindowWidth = [math]::Max(900, $script:ui.Form.ClientSize.Width)
            $script:S.WindowHeight = [math]::Max(620, $script:ui.Form.ClientSize.Height)
            Export-Settings
            Close-Logs
            foreach ($t in $script:Targets.ToArray()) { try { $t.Ping.Dispose() } catch { } }
        })

    Show-Page 'Live'
    Update-TargetList -Rebuild
}

function Set-StatusText {
    param([string]$Text, [bool]$IsError = $false)
    if (-not $script:ui) {   # headless: no window, so print instead
        Write-Host ("[{0:HH:mm:ss} UTC] {1}" -f [datetime]::UtcNow, $Text) -ForegroundColor $(if ($IsError) { 'Red' } else { 'Gray' })
        return
    }
    $script:ui.Status.Text = $Text
    $script:ui.Status.ForeColor = $(if ($IsError) { $script:C.Bad } else { $script:C.Muted })
}

function Update-TargetList {
    param([switch]$Rebuild)
    $lv = $script:ui.TargetList
    $script:Rebuilding = $true
    try {
        if ($Rebuild -or $lv.Items.Count -ne $script:Targets.Count) {
            $lv.Items.Clear()
            foreach ($t in $script:Targets) {
                $it = New-Object System.Windows.Forms.ListViewItem($t.Name)
                [void]$it.SubItems.Add($t.Host); [void]$it.SubItems.Add($t.LastText)
                $it.Checked = [bool]$t.Enabled; $it.Tag = $t; $it.ForeColor = $t.Color
                [void]$lv.Items.Add($it)
            }
        } else {
            foreach ($it in $lv.Items) { $it.SubItems[2].Text = $it.Tag.LastText }
        }
    } finally { $script:Rebuilding = $false }
}

function Format-Ms { param($V) if ($null -eq $V) { '–' } else { '{0:0.#} ms' -f $V } }

function Update-StatsList {
    $lv = $script:ui.Stats
    $since = [datetime]::Now.AddMinutes(-$script:S.WindowMinutes)
    if ($lv.Items.Count -ne $script:Targets.Count) {
        $lv.Items.Clear()
        foreach ($t in $script:Targets) {
            $it = New-Object System.Windows.Forms.ListViewItem($t.Name)
            1..8 | ForEach-Object { [void]$it.SubItems.Add('') }
            $it.Tag = $t
            [void]$lv.Items.Add($it)
        }
    }
    foreach ($it in $lv.Items) {
        $t = $it.Tag
        $st = Get-TargetStats $t $since
        $hostText = $t.Host
        if ($t.Host -match '^(?i)(gateway|dns[12])$') { $res = Resolve-PingHost $t.Host; if ($res) { $hostText = "$($t.Host) ($res)" } }
        $it.Text = $t.Name; $it.ForeColor = $t.Color
        $it.SubItems[1].Text = $hostText
        $it.SubItems[2].Text = $(if ($t.LastText) { $t.LastText } else { '–' })
        $it.SubItems[3].Text = Format-Ms $st.Min
        $it.SubItems[4].Text = Format-Ms $st.Avg
        $it.SubItems[5].Text = Format-Ms $st.Max
        $it.SubItems[6].Text = Format-Ms $st.Jitter
        $it.SubItems[7].Text = $(if ($null -ne $st.LossPc) { '{0:0.#}%' -f $st.LossPc } else { '–' })
        $it.SubItems[8].Text = "$($st.Sent)"
    }
}

# --------------------------------------------------------------------------------------
# WLAN update
# --------------------------------------------------------------------------------------
function Set-Card {
    param($Card, [string]$Value, [string]$Sub, $Color = $null, [string]$Tip = '')
    $joined = (@($Value, $Sub) | Where-Object { $_ }) -join '   ·   '
    if ($Card.Compact) { $Card.Value.Text = $joined }
    else { $Card.Value.Text = $Value; $Card.Sub.Text = $Sub }
    $Card.Value.ForeColor = $(if ($Color) { $Color } else { $script:C.Text })
    # Hover / click text: the full, untruncated content (or the caller's detailed text)
    $body = $(if ($Tip) { $Tip } else { (@($Value, $Sub) | Where-Object { $_ }) -join "`n" })
    $text = "$($Card.Title)`n$body"
    if ($text -ne $Card.LastTip) {
        $Card.LastTip = $text
        foreach ($c in $Card.Controls) { $script:CardTip.SetToolTip($c, $text) }
    }
}

function Set-Pill {
    param([string]$Text, $Color)
    $script:ui.Pill.Text = $Text; $script:ui.Pill.ForeColor = $Color
}

function Update-Wlan {
    # Safe wrapper: timer/event handlers swallow exceptions, so report them in the header instead.
    try { Update-WlanCore }
    catch { Set-StatusText "WLAN update error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
}

function Update-WlanCore {
    $ui = $script:ui; $C = $script:C
    try {
        $ifs = Get-WlanInterfaces
    } catch {
        Set-StatusText "netsh failed: $($_.Exception.Message)" $true
        return
    }

    # Keep adapter list in sync
    $names = @($ifs | ForEach-Object { Get-Field $_ @('Name') })
    $current = @($ui.IfCombo.Items | ForEach-Object { "$_" })
    if (($names -join '|') -ne ($current -join '|')) {
        $keep = $ui.IfCombo.SelectedItem
        $script:Rebuilding = $true
        try {
            $ui.IfCombo.Items.Clear()
            foreach ($n in $names) { [void]$ui.IfCombo.Items.Add($n) }
            if ($keep -and $names -contains $keep) { $ui.IfCombo.SelectedItem = $keep }
            elseif ($names.Count -gt 0) { $ui.IfCombo.SelectedIndex = 0 }
        } finally { $script:Rebuilding = $false }
    }

    $h = $null
    if ($ifs.Count -gt 0) {
        $sel = $ui.IfCombo.SelectedItem
        $h = $ifs | Where-Object { (Get-Field $_ @('Name')) -eq $sel } | Select-Object -First 1
        if (-not $h) { $h = $ifs[0] }
    }

    $now = [datetime]::Now
    if (-not $h) {
        $script:Wlan = $null
        Set-Pill '● No Wi-Fi adapter' $C.Muted
        foreach ($cd in $ui.CardNet, $ui.CardSig, $ui.CardChan, $ui.CardTx, $ui.CardRx, $ui.CardSec, $ui.CardAdp, $ui.CardIp) { Set-Card $cd '–' '' }
        $ui.CardNet.Sub.Text = 'WLAN service not running or no adapter'
        Update-StatsList; Update-TargetList
        return
    }

    $st = ConvertTo-WlanState $h
    Set-LiveSignal $st
    $script:Wlan = $st
    $script:CurrentGuid = $st.Guid.Trim('{', '}')

    # One ping target per DNS server the adapter has right now
    if (Sync-DnsTargets) { Update-TargetList -Rebuild; $ui.Stats.Items.Clear(); $script:GraphDirty = $true }

    if ($st.Connected) {
        Set-Pill '● Connected' $C.Good
        $apn = $script:ApNames["$($st.Bssid)".ToLowerInvariant()]
        Set-Card $ui.CardNet $st.Ssid ((@($st.Bssid, $apn) | Where-Object { $_ }) -join '  ·  ')
        $band = @($st.Band, $st.RadioType) | Where-Object { $_ }
        Set-Card $ui.CardChan "Ch $($st.Channel)" ($band -join '  ·  ')
        Update-ThresholdCards
        Set-Card $ui.CardSec $st.Auth ((@($st.Cipher, $st.Mode) | Where-Object { $_ }) -join '  ·  ')

        # Roaming
        if ($st.Bssid) {
            if ($script:LastBssid -and ($script:LastBssid -ine $st.Bssid)) {
                $down = '–'
                if ($script:DisconnectedAt) { $down = ('{0:0.0} s' -f ($now - $script:DisconnectedAt).TotalSeconds) }
                $before = $(if ($null -ne $script:LastDbm) { "$($script:LastDbm)" } else { '?' })
                $n = $ui.RoamList.Items.Count + 1
                $it = New-Object System.Windows.Forms.ListViewItem("$n")
                foreach ($txt in @($now.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss', $script:Inv), $script:LastBssid, $st.Bssid, "$($st.Channel)", "$before → $($st.EstDbm) dBm", $down)) { [void]$it.SubItems.Add($txt) }
                [void]$ui.RoamList.Items.Add($it)
                $it.EnsureVisible()
                $ui.RoamCount.Text = "$n roam$(if ($n -ne 1) { 's' })"
                $script:RoamTimes.Add($now)
                $script:GraphDirty = $true
            }
            $script:LastBssid = $st.Bssid
            $script:LastDbm = $st.EstDbm
            $script:DisconnectedAt = $null
        }
        if ($null -ne $st.EstDbm) {
            $script:RssiHist.Add([pscustomobject]@{ T = $now; Dbm = $st.EstDbm })
            $cut = $now.AddMinutes(-31)
            while ($script:RssiHist.Count -gt 0 -and $script:RssiHist[0].T -lt $cut) { $script:RssiHist.RemoveAt(0) }
        }
    } else {
        Set-Pill '● Disconnected' $C.Bad
        foreach ($cd in $ui.CardNet, $ui.CardSig, $ui.CardChan, $ui.CardTx, $ui.CardRx, $ui.CardSec, $ui.CardAdp, $ui.CardIp) { Set-Card $cd '–' '' }
        $ui.CardNet.Sub.Text = $st.State
        if (-not $script:DisconnectedAt) { $script:DisconnectedAt = $now }
    }

    # Adapter card is shown whether or not we are connected
    $adpTop = $(if ($st.Description) { $st.Description } else { $st.Name })
    $adpSub = ((@($st.Name, $st.Mac) | Where-Object { $_ }) -join '  ·  ')
    Set-Card $ui.CardAdp $adpTop $adpSub $null "Description: $($st.Description)`nInterface: $($st.Name)`nMAC: $($st.Mac)`nGUID: $($st.Guid)"

    # IP / gateway / DNS of this adapter (full detail on hover or click)
    $ip = Get-IpInfo $script:CurrentGuid
    if ($ip -and $ip.Ip) {
        $gwT = $(if ($ip.Gateway) { $ip.Gateway } else { 'none' }); $dnsT = $(if ($ip.Dns) { $ip.Dns } else { 'none' })
        Set-Card $ui.CardIp "$($ip.Ip)/$($ip.Prefix)" "GW $gwT   ·   DNS $dnsT" $null "IP: $($ip.Ip)`nMask: $($ip.Mask) (/$($ip.Prefix))`nGateway: $gwT`nDNS: $dnsT"
    } else {
        Set-Card $ui.CardIp 'No IPv4 address' ''
    }

    if ($script:Running -and $script:WlanLog) {
        try {
            $script:WlanLog.WriteLine((Join-Csv @($now, $st.Name, $st.Description, $st.Guid, $st.Mac, $st.State, $st.Ssid, $st.Bssid, $st.NetworkType, $st.RadioType, $st.Auth, $st.Cipher, $st.Mode, $st.Band, $st.Channel, $st.RxMbps, $st.TxMbps, $st.SignalPct, $st.EstDbm, $(if ($st.DbmReal) { 'measured' } else { 'estimated' }), $st.Profile)))
            $script:LogRows++
            if (($script:LogRows % 5) -eq 1) { Update-LogInfo }
        } catch { Set-StatusText "Log write failed: $($_.Exception.Message)" $true }
    }

    try { Update-Airtime } catch { Set-StatusText "Airtime error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }

    Update-StatsList
    Update-TargetList
    $script:GraphDirty = $true
}

# --------------------------------------------------------------------------------------
# Spectrum page
# --------------------------------------------------------------------------------------
function Set-SpecInfo {
    param([string]$Text, [bool]$IsWarn = $false)
    $script:ui.SpecInfo.Text = $Text
    $script:ui.SpecInfo.ForeColor = $(if ($IsWarn) { $script:C.Warn } else { $script:C.Muted })
}

function Update-Spectrum {
    if ($script:SpecBurst -gt 0) { $script:SpecBurst--; $script:SpectrumNext = [datetime]::Now.AddSeconds(4) }
    else { $script:SpectrumNext = [datetime]::Now.AddSeconds(5) }
    $list = $null
    $msg = ''
    try {
        $raw = @(& netsh.exe wlan show networks mode=bssid 2>&1 | ForEach-Object { "$_" })
        $list = ConvertFrom-NetshNetworks $raw
        if ($list.Count -eq 0) {
            $txt = $raw -join ' '
            if ($txt -match 'location|elevation|permission') { $msg = 'Windows is hiding the Wi-Fi scan list. Turn on Location services (Settings > Privacy & security > Location) and try again.' }
            elseif ($txt -match 'not running|wlansvc') { $msg = 'The WLAN AutoConfig service is not running, or there is no Wi-Fi adapter.' }
            else { $msg = 'No networks found. The adapter may be off or still scanning; try Scan now.' }
        }
    } catch { $msg = "Could not read the network list: $($_.Exception.Message)" }
    if ($null -eq $list) { $list = New-Object System.Collections.Generic.List[object] }
    $script:Spectrum = $list
    $script:SpectrumMsg = $msg

    # Enrich with real channel width / centre / utilization / RSSI from the driver's BSS list
    $enrichMsg = ''
    $enrichNote = ''
    if ($script:CurrentGuid) {   # also runs when netsh returned nothing: the driver list may still have APs
        try {
            $en = Get-BssEnrichment
            $enrichMsg = $(if ($list.Count -gt 0) { $en.Error } else { '' })
            foreach ($ap in $list) {
                $inf = $en.Map[$ap.Bssid]
                if (-not $inf) { continue }
                $ap | Add-Member -NotePropertyName ApName -NotePropertyValue ([string]$inf.ApName) -Force
                # The driver's real frequency is authoritative for the band (channel numbers repeat across bands)
                if ($inf.Primary -gt 1000) {
                    $nb = $(if ($inf.Primary -ge 5925) { 6.0 } elseif ($inf.Primary -ge 4900) { 5.0 } else { 2.4 })
                    if ($nb -ne $ap.BandNum) {
                        $ap.BandNum = $nb
                        $ap.BandText = $nb.ToString('0.#', $script:Inv) + ' GHz'
                        $ap.Freq = $inf.Primary
                    }
                }
                $ap.Width = $inf.Width
                if ($inf.Center -gt 1000) { $ap.Center = $inf.Center }
                if ($null -ne $inf.Util) { $ap.Util = $inf.Util }
                if ($null -ne $inf.Stations) { $ap.Stations = $inf.Stations }
                if ($null -ne $inf.Rssi) { $ap.Dbm = $inf.Rssi }
            }
            # Add APs the driver knows about but netsh left out of its list
            $have = @{}
            foreach ($ap in $list) { $have[$ap.Bssid] = $true }
            $added = 0
            foreach ($kv in $en.Map.GetEnumerator()) {
                if ($have.ContainsKey($kv.Key)) { continue }
                $inf = $kv.Value
                if (-not ($inf.Primary -gt 1000)) { continue }
                $f = [double]$inf.Primary
                if ($f -ge 5925) { $bn = 6.0; $ch = [int][math]::Round(($f - 5950.0) / 5) }
                elseif ($f -ge 4900) { $bn = 5.0; $ch = [int][math]::Round(($f - 5000.0) / 5) }
                elseif ($f -eq 2484) { $bn = 2.4; $ch = 14 }
                else { $bn = 2.4; $ch = [int][math]::Round(($f - 2407.0) / 5) }
                $q = [int]$inf.Quality
                $dbm = $(if ($null -ne $inf.Rssi) { [int]$inf.Rssi } else { [int][math]::Round($q / 2 - 100) })
                $list.Add([pscustomobject]@{
                        Ssid      = $(if ($inf.Ssid) { $inf.Ssid } else { '(hidden)' })
                        Bssid     = $kv.Key
                        Auth      = ''
                        Enc       = ''
                        Radio     = ''
                        BandNum   = $bn
                        BandText  = ($bn.ToString('0.#', $script:Inv) + ' GHz')
                        Channel   = $ch
                        SignalPct = $q
                        Dbm       = $dbm
                        Freq      = $f
                        Center    = $(if ($inf.Center -gt 1000) { $inf.Center } else { $null })
                        Width     = $inf.Width
                        Util      = $inf.Util
                        Stations  = $inf.Stations
                        ApName    = [string]$inf.ApName
                    })
                $added++
            }
            if ($added -gt 0) { $enrichNote = "  ·  +$added from driver list" }
        } catch { $enrichMsg = $_.Exception.Message }
    }
    # Hold APs that dropped out of a scan for a while (shown dimmed with their age) instead of letting them flicker away
    $nowT = [datetime]::Now
    $fresh = @{}
    foreach ($ap in $list) {
        $ap | Add-Member -NotePropertyName AgeSec -NotePropertyValue 0 -Force
        if ($null -eq $ap.PSObject.Properties['ApName']) { $ap | Add-Member -NotePropertyName ApName -NotePropertyValue ([string]$script:ApNames[$ap.Bssid]) -Force }
        $fresh[$ap.Bssid] = $true
        $script:SpecSeen[$ap.Bssid] = @{ Ap = $ap; Seen = $nowT }
    }
    $held = 0
    foreach ($bk in @($script:SpecSeen.Keys)) {
        if ($fresh.ContainsKey($bk)) { continue }
        $age = ($nowT - $script:SpecSeen[$bk].Seen).TotalSeconds
        if ($age -gt $script:SpecHoldSec) { $script:SpecSeen.Remove($bk); continue }
        $old = $script:SpecSeen[$bk].Ap
        $old.AgeSec = [int][math]::Round($age)
        $list.Add($old)
        $held++
    }
    if ($held -gt 0) { $enrichNote += "  ·  $held held (not heard in latest scan)" }
    if ($list.Count -gt 0) {
        $script:SpectrumAt = [datetime]::Now
        $n24 = @($list | Where-Object { $_.BandNum -eq 2.4 }).Count
        $n5 = @($list | Where-Object { $_.BandNum -eq 5.0 }).Count
        $n6 = @($list | Where-Object { $_.BandNum -eq 6.0 }).Count
        $suffix = $enrichNote
        if ($enrichMsg) { $suffix = "  ·  width/utilization unavailable ($enrichMsg)" }
        Set-SpecInfo (("Updated {0:HH:mm:ss} UTC  ·  {1} APs  (2.4 GHz: {2}  ·  5 GHz: {3}  ·  6 GHz: {4})" -f $script:SpectrumAt.ToUniversalTime(), $list.Count, $n24, $n5, $n6) + $suffix) ($enrichMsg -ne '')
    } else {
        Set-SpecInfo $msg $true
    }
    Update-SpectrumTable
    $script:ui.SpecGraph.Invalidate()
}

function Test-SpecFilter {
    # True when the AP matches every term of the filter box (blank filter matches everything)
    param($Ap, [string]$Filter = $script:SpecFilter)   # the Survey page passes its own filter text
    $f = "$Filter".Trim()
    if (-not $f) { return $true }
    foreach ($term in ($f -split '\s+')) {
        if (-not $term) { continue }
        if ($term -match '^(ssid|ap|name|bssid|band|ch|channel|width|radio|auth|dbm):(.*)$') {
            $field = $Matches[1]; $val = $Matches[2]
            if (-not $val) { continue }
            switch ($field) {
                'ssid'    { if ("$($Ap.Ssid)" -notlike "*$val*") { return $false } }
                { $_ -in 'ap', 'name' } { if ("$($Ap.ApName)" -notlike "*$val*") { return $false } }
                'bssid'   { if ("$($Ap.Bssid)" -notlike "*$val*") { return $false } }
                'band'    { if ("$($Ap.BandText)" -notlike "*$val*") { return $false } }
                { $_ -in 'ch', 'channel' } { if ("$($Ap.Channel)" -ne $val) { return $false } }
                'width'   { if ("$($Ap.Width)" -ne ($val -replace '(?i)mhz$', '')) { return $false } }
                'radio'   { if ("$($Ap.Radio)" -notlike "*$val*") { return $false } }
                'auth'    { if ("$($Ap.Auth)" -notlike "*$val*") { return $false } }
                'dbm'     {
                    if ($val -match '^([<>]=?)?(-?\d+)$') {
                        $n = [int]$Matches[2]; $d = [int]$Ap.Dbm
                        $ok = switch ($Matches[1]) { '>' { $d -gt $n } '>=' { $d -ge $n } '<' { $d -lt $n } '<=' { $d -le $n } default { $d -eq $n } }
                        if (-not $ok) { return $false }
                    }
                }
            }
            continue
        }
        $hay = "$($Ap.Ssid) $($Ap.ApName) $($Ap.Bssid) $($Ap.BandText) ch$($Ap.Channel) $($Ap.Channel) $($Ap.Width) $($Ap.Radio) $($Ap.Auth)"
        if ($hay -notlike "*$term*") { return $false }
    }
    return $true
}

function Update-SpectrumTable {
    $lv = $script:ui.SpecList
    $C = $script:C
    $conn = ''
    if ($script:Wlan -and $script:Wlan.Connected) { $conn = "$($script:Wlan.Bssid)".ToLowerInvariant() }
    $rows = foreach ($a in $script:Spectrum) {
        if ($script:SpecBandOn.ContainsKey($a.BandText) -and -not $script:SpecBandOn[$a.BandText]) { continue }   # band hidden by its checkbox
        if (-not (Test-SpecFilter $a)) { continue }
        [pscustomobject]@{
            Connected = ($a.Bssid -eq $conn); Ssid = $a.Ssid; ApName = $a.ApName; Bssid = $a.Bssid; BandNum = $a.BandNum; BandText = $a.BandText
            Channel = $a.Channel; Dbm = $a.Dbm; SignalPct = $a.SignalPct; Radio = $a.Radio; Auth = $a.Auth
            Width = $a.Width; Util = $a.Util; Stations = $a.Stations; AgeSec = [int]$a.AgeSec
        }
    }
    $sorted = @($rows | Sort-Object -Property $script:SpecSortKey -Descending:$script:SpecSortDesc)

    $selected = "$($script:SpecSelected)"
    $found = $false
    $script:SpecRebuilding = $true
    $lv.BeginUpdate()
    try {
        $lv.Items.Clear()
        foreach ($r in $sorted) {
            $it = New-Object System.Windows.Forms.ListViewItem($(if ($r.Connected) { '●' } else { '' }))
            $wTxt = $(if ($r.Width) { "$($r.Width) MHz" } else { '–' })
            $uTxt = $(if ($null -ne $r.Util) { "$($r.Util)%" } else { '–' })
            $cTxt = $(if ($null -ne $r.Stations) { "$($r.Stations)" } else { '–' })
            $ssidTxt = $(if ($r.AgeSec -gt 0) { "$($r.Ssid)  (last heard $($r.AgeSec)s ago)" } else { $r.Ssid })
            foreach ($txt in @($ssidTxt, $r.ApName, $r.Bssid, $r.BandText, "$($r.Channel)", $wTxt, "$($r.Dbm) dBm", "$($r.SignalPct)%", $uTxt, $cTxt, $r.Radio, $r.Auth)) { [void]$it.SubItems.Add($txt) }
            $it.Tag = $r.Bssid
            $it.ForeColor = $(if ($r.Connected) { $C.Accent } elseif ($r.AgeSec -gt 0) { $C.Muted } else { $C.Text })
            [void]$lv.Items.Add($it)
            if ($selected -and $r.Bssid -eq $selected) { $it.Selected = $true; $found = $true }
        }
    } finally { $lv.EndUpdate(); $script:SpecRebuilding = $false }
    if (-not $found) { $script:SpecSelected = '' }   # the selected AP is no longer visible

    for ($ci = 0; $ci -lt $script:SpecColKeys.Count; $ci++) {
        $arrow = ''
        if ($script:SpecColKeys[$ci] -eq $script:SpecSortKey) { $arrow = $(if ($script:SpecSortDesc) { ' ▼' } else { ' ▲' }) }
        $lv.Columns[$ci].Text = $script:SpecColBase[$ci] + $arrow
    }
}

function Draw-Spectrum {
    param([System.Drawing.Graphics]$g, [int]$w, [int]$h)
    $C = $script:C; $gd = $script:Gdi; $fn = $script:Fonts
    $k = $g.DpiX / 96.0
    $g.SmoothingMode = 'AntiAlias'
    $g.TextRenderingHint = 'ClearTypeGridFit'
    $g.Clear($C.Bg)

    $aps = $script:Spectrum
    if ($null -eq $aps -or $aps.Count -eq 0) {
        $msg = $(if ($script:SpectrumMsg) { $script:SpectrumMsg } else { 'Scanning for networks…' })
        $rect = [System.Drawing.RectangleF]::new([single]20, [single]20, [single]($w - 40), [single]($h - 40))
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
        $g.DrawString($msg, $fn.Body, $gd.Muted, $rect, $sf)
        $sf.Dispose()
        return
    }

    $conn = ''
    if ($script:Wlan -and $script:Wlan.Connected) { $conn = "$($script:Wlan.Bssid)".ToLowerInvariant() }
    $bands = @($script:SpecBands | Where-Object { $script:SpecBandOn[$_.Name] })
    if ($bands.Count -eq 0) {
        $g.DrawString('All bands are hidden. Tick a band above to show it.', $fn.Body, $gd.Muted, [single]20, [single]20)
        return
    }
    $gap = 10 * $k
    $secH = ($h - $gap * ($bands.Count - 1)) / $bands.Count
    $ml = 44 * $k; $mr = 14 * $k
    $pw = $w - $ml - $mr
    if ($pw -lt 120 -or $secH -lt 70) { return }
    $hov = $script:SpecHover
    $tip = $null
    $script:SpecTipAp = $null
    # Selection from the table: the chosen BSSID is highlighted, same-SSID BSSIDs are medium, the rest dim
    $selB = "$($script:SpecSelected)"
    $selS = ''
    if ($selB) { foreach ($q in $aps) { if ($q.Bssid -eq $selB) { $selS = $q.Ssid; break } } }
    $dbmFloor = -100.0; $dbmCeil = -30.0; $span = 70.0

    for ($bi = 0; $bi -lt $bands.Count; $bi++) {
        $b = $bands[$bi]
        $y0 = $bi * ($secH + $gap)
        $top = $y0 + 20 * $k
        $ph = $secH - 20 * $k - 28 * $k
        $bottom = $top + $ph
        $fmin = $b.Min; $frng = $b.Max - $b.Min
        $bandAps = @($aps | Where-Object { $_.BandNum -eq $b.Num -and (Test-SpecFilter $_) })

        $g.FillRectangle($gd.PanelB, [single]0, [single]$y0, [single]$w, [single]$secH)
        $plural = $(if ($bandAps.Count -ne 1) { 's' } else { '' })
        $g.DrawString(("{0}  ·  {1} AP{2}" -f $b.Name, $bandAps.Count, $plural), $fn.Bold, $gd.Text, [single]$ml, [single]($y0 + 3 * $k))

        # utilization legend (first section only, right-aligned in the title row)
        if ($bi -eq 0) {
            $legend = @(@('<30%', '#4ADE80'), @('30-60%', '#FBBF24'), @('>60%', '#F87171'), @('n/a', '#4B5563'))
            $legTitle = 'Channel utilization'
            $legW = $g.MeasureString($legTitle, $fn.Small).Width + 8 * $k
            foreach ($lg in $legend) { $legW += 12 * $k + $g.MeasureString($lg[0], $fn.Small).Width + 10 * $k }
            $lx = $w - $mr - $legW
            $g.DrawString($legTitle, $fn.Small, $gd.Muted, [single]$lx, [single]($y0 + 4 * $k))
            $lx += $g.MeasureString($legTitle, $fn.Small).Width + 8 * $k
            foreach ($lg in $legend) {
                $g.FillRectangle((Get-SpecBrush $lg[1] 230), [single]$lx, [single]($y0 + 7 * $k), [single](9 * $k), [single](9 * $k))
                $g.DrawString($lg[0], $fn.Small, $gd.Muted, [single]($lx + 12 * $k), [single]($y0 + 4 * $k))
                $lx += 12 * $k + $g.MeasureString($lg[0], $fn.Small).Width + 10 * $k
            }
        }

        # dBm grid + labels
        foreach ($d in -90, -70, -50, -30) {
            $yy = $bottom - (($d - $dbmFloor) / $span) * $ph
            $g.DrawLine($gd.Grid, [single]$ml, [single]$yy, [single]($ml + $pw), [single]$yy)
            $sz = $g.MeasureString("$d", $fn.Small)
            $g.DrawString("$d", $fn.Small, $gd.Muted, [single]($ml - $sz.Width - 2), [single]($yy - $sz.Height / 2))
        }
        # channel labels (skip any that would overlap)
        $lastR = -1000.0
        foreach ($ch in $b.Labels) {
            $fq = Get-ChannelFreq $b.Num $ch
            $xx = $ml + (($fq - $fmin) / $frng) * $pw
            $sz = $g.MeasureString("$ch", $fn.Small)
            if (($xx - $sz.Width / 2) -lt ($lastR + 3)) { continue }
            $g.DrawLine($gd.Grid, [single]$xx, [single]($bottom + 9 * $k), [single]$xx, [single]($bottom + 12 * $k))
            $g.DrawString("$ch", $fn.Small, $gd.Muted, [single]($xx - $sz.Width / 2), [single]($bottom + 12 * $k))
            $lastR = $xx + $sz.Width / 2
        }
        $g.DrawRectangle($gd.Grid, [single]$ml, [single]$top, [single]$pw, [single]$ph)

        # utilization strip under the plot: for each 5 MHz slice, the busiest known AP covering it
        $stripY = $bottom + 2 * $k; $stripH = 6 * $k
        $g.DrawString('util', $fn.Small, $gd.Muted, [single]($ml - $g.MeasureString('util', $fn.Small).Width - 2), [single]($stripY - 4 * $k))
        for ($fs = $b.Min; $fs -lt $b.Max; $fs += 5) {
            $mx = -1; $any = $false
            foreach ($ap in $bandAps) {
                $cf = $(if ($ap.Center) { [double]$ap.Center } else { [double]$ap.Freq })
                $half = $(if ($ap.Width) { [double]$ap.Width / 2.0 } else { 10.0 })
                if (($fs + 2.5) -ge ($cf - $half) -and ($fs + 2.5) -le ($cf + $half)) {
                    $any = $true
                    if ($null -ne $ap.Util -and $ap.Util -gt $mx) { $mx = $ap.Util }
                }
            }
            if (-not $any) { continue }
            $uhex = $(if ($mx -lt 0) { '#4B5563' } elseif ($mx -lt 30) { '#4ADE80' } elseif ($mx -lt 60) { '#FBBF24' } else { '#F87171' })
            $sx = $ml + (($fs - $fmin) / $frng) * $pw
            $g.FillRectangle((Get-SpecBrush $uhex 230), [single]$sx, [single]$stripY, [single]((5 / $frng) * $pw + 0.6), [single]$stripH)
        }

        if ($bandAps.Count -eq 0) {
            $note = $(if ($b.Num -eq 6.0) { 'No 6 GHz networks seen (the adapter may not support 6 GHz)' } else { 'No networks seen on this band' })
            $sz = $g.MeasureString($note, $fn.Body)
            $g.DrawString($note, $fn.Body, $gd.Muted, [single]($ml + ($pw - $sz.Width) / 2), [single]($top + ($ph - $sz.Height) / 2))
            continue
        }

        # curves (weakest first, connected AP on top)
        $g.SetClip([System.Drawing.RectangleF]::new([single]$ml, [single]($top - 1), [single]$pw, [single]($ph + 2)))
        $ordered = @($bandAps | Sort-Object @{ Expression = { 2 * [int]($selB -ne '' -and $_.Bssid -eq $selB) + [int]($_.Bssid -eq $conn) } }, Dbm)
        foreach ($ap in $ordered) {
            $isConn = ($ap.Bssid -eq $conn)
            $isSel = ($selB -ne '' -and $ap.Bssid -eq $selB)
            $isDim = ($selB -ne '' -and -not $isSel)   # only the selected BSSID stays lit; everything else dims
            $hex = Get-ApColor $ap.Ssid
            $dbm = [math]::Max($dbmFloor, [math]::Min($dbmCeil, [double]$ap.Dbm))
            $frac = ($dbm - $dbmFloor) / $span
            # real centre/width from the AP's beacon when known; otherwise assume 20 MHz on the primary channel
            $cf = $(if ($ap.Center) { [double]$ap.Center } else { [double]$ap.Freq })
            $half = $(if ($ap.Width) { [double]$ap.Width / 2.0 } else { 10.0 })
            $pts = New-Object System.Collections.Generic.List[System.Drawing.PointF]
            # trapezoid: flat top, short sloped sides (about 2 MHz, less on very narrow channels)
            $skirt = [math]::Min(2.0, $half * 0.2)
            $yTop = $bottom - $frac * $ph
            foreach ($pt in @(@(($cf - $half), $bottom), @(($cf - $half + $skirt), $yTop), @(($cf + $half - $skirt), $yTop), @(($cf + $half), $bottom))) {
                $xx = $ml + (($pt[0] - $fmin) / $frng) * $pw
                $pts.Add([System.Drawing.PointF]::new([single]$xx, [single]$pt[1]))
            }
            $arr = $pts.ToArray()
            $isOld = ([int]$ap.AgeSec -gt 0 -and -not $isSel)   # not heard in the latest scan: drawn faint
            $fillA = $(if ($isSel) { 150 } elseif ($isDim) { 15 } elseif ($isOld) { 22 } elseif ($isConn) { 110 } else { 55 })
            $lineA = $(if ($isDim) { 70 } elseif ($isOld) { 110 } else { 235 })
            $lineW = $(if ($isSel) { 2.5 } elseif ($isConn) { 3 } else { 1.5 })
            $g.FillPolygon((Get-SpecBrush $hex $fillA), $arr)
            if ($isSel) { $g.DrawPolygon((Get-SpecPen '#FFFFFF' 255 5), $arr) }   # white halo under the coloured outline
            $g.DrawPolygon((Get-SpecPen $hex $lineA $lineW), $arr)

            if ($hov) {
                $hx = $hov.X; $hy = $hov.Y
                if ($hx -ge $ml -and $hx -le ($ml + $pw) -and $hy -ge $top -and $hy -le $bottom) {
                    $hf = $fmin + (($hx - $ml) / $pw) * $frng
                    $dist = [math]::Abs($hf - $cf)
                    if ($dist -lt $half) {
                        $shape = $(if ($dist -le ($half - $skirt)) { 1.0 } else { ($half - $dist) / $skirt })
                        $yc = $bottom - $frac * $ph * $shape
                        if ($hy -ge $yc -and ($null -eq $tip -or $ap.Dbm -gt $tip.Dbm)) { $tip = $ap }
                    }
                }
            }
        }
        $g.ResetClip()

        # SSID labels (strongest first; skip any that would overlap an earlier label)
        $placed = New-Object System.Collections.Generic.List[System.Drawing.RectangleF]
        $labelOrder = @($bandAps | Sort-Object @{ Expression = { 2 * [int]($selB -ne '' -and $_.Bssid -eq $selB) + [int]($_.Bssid -eq $conn) }; Descending = $true }, @{ Expression = 'Dbm'; Descending = $true })
        foreach ($ap in $labelOrder) {
            $isConn = ($ap.Bssid -eq $conn)
            $isSel = ($selB -ne '' -and $ap.Bssid -eq $selB)
            $isDim = ($selB -ne '' -and -not $isSel)
            $dbm = [math]::Max($dbmFloor, [math]::Min($dbmCeil, [double]$ap.Dbm))
            $ytop = $bottom - (($dbm - $dbmFloor) / $span) * $ph
            $font = $(if ($isConn -or $isSel) { $fn.Bold } else { $fn.Small })
            $lbl = $(if ($ap.ApName) { "$($ap.Ssid) · $($ap.ApName)" } else { $ap.Ssid })
            $sz = $g.MeasureString($lbl, $font)
            $cf = $(if ($ap.Center) { [double]$ap.Center } else { [double]$ap.Freq })
            $xx = $ml + (($cf - $fmin) / $frng) * $pw
            $rx = $xx - $sz.Width / 2
            if ($rx -lt $ml) { $rx = $ml }
            if (($rx + $sz.Width) -gt ($ml + $pw)) { $rx = $ml + $pw - $sz.Width }
            $ry = $ytop - $sz.Height - 1
            if ($ry -lt ($y0 + 18 * $k)) { $ry = $y0 + 18 * $k }
            $rect = [System.Drawing.RectangleF]::new([single]$rx, [single]$ry, [single]$sz.Width, [single]$sz.Height)
            $hit = $false
            foreach ($pr in $placed) { if ($pr.IntersectsWith($rect)) { $hit = $true; break } }
            if ($hit) { continue }
            $placed.Add($rect)
            $g.DrawString($lbl, $font, $(if ($isDim) { $gd.Muted } else { $gd.Text }), [single]$rx, [single]$ry)
        }
    }

    $script:SpecTipAp = $tip   # remembered so a click can select this AP's table row

    # Hover readout for the AP under the cursor
    if ($tip -and $hov) {
        $wTxt = $(if ($tip.Width) { "$($tip.Width) MHz wide" } else { 'width n/a' })
        $lines = @($tip.Ssid, $(if ($tip.ApName) { "AP  $($tip.ApName)" }), "BSSID  $($tip.Bssid)", ("Ch {0}  ·  {1}  ·  {2}" -f $tip.Channel, $tip.BandText, $wTxt), ("Signal {0} dBm  ({1}%)" -f $tip.Dbm, $tip.SignalPct))
        $lines = @($lines | Where-Object { $_ })
        if ($null -ne $tip.Util) {
            $uTxt = "Utilization $($tip.Util)%"
            if ($null -ne $tip.Stations) { $uTxt += "  ·  $($tip.Stations) clients" }
            $lines += $uTxt
        }
        $extra = (@($tip.Radio, $tip.Auth) | Where-Object { $_ }) -join '  ·  '
        if ($extra) { $lines += $extra }
        $tw = 0.0; $th = 0.0
        foreach ($ln in $lines) { $sz = $g.MeasureString($ln, $fn.Body); $tw = [math]::Max($tw, $sz.Width); $th += $sz.Height }
        $bx = $hov.X + 14 * $k
        if (($bx + $tw + 14) -gt $w) { $bx = $hov.X - $tw - 22 * $k }
        $by = $hov.Y + 14 * $k
        if (($by + $th + 10) -gt $h) { $by = $h - $th - 10 }
        $g.FillRectangle($gd.TipBg, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $g.DrawRectangle($gd.TipPen, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $yy = $by + 4
        foreach ($ln in $lines) { $g.DrawString($ln, $fn.Body, $gd.Text, [single]($bx + 6), [single]$yy); $yy += $g.MeasureString($ln, $fn.Body).Height }
    }
}

# Signal / TX / RX cards use the thresholds from Settings; called on every poll and when a threshold changes.
function Update-ThresholdCards {
    $ui = $script:ui; $C = $script:C; $st = $script:Wlan
    if (-not $st -or -not $st.Connected) { return }
    $okSig = ($null -ne $st.EstDbm -and $st.EstDbm -ge $script:S.SignalThreshold)
    $sigSub = $(if ($okSig) { "$($st.SignalPct)%  ·  $(if ($st.DbmReal) { 'live' } else { 'est.' })  ·  OK (min $($script:S.SignalThreshold) dBm)" } else { "$($st.SignalPct)%  ·  $(if ($st.DbmReal) { 'live' } else { 'est.' })  ·  below $($script:S.SignalThreshold) dBm" })
    Set-Card $ui.CardSig "$($st.EstDbm) dBm" $sigSub $(if ($okSig) { $C.Good } else { $C.Bad })
    foreach ($pair in @(@($ui.CardTx, $st.TxMbps), @($ui.CardRx, $st.RxMbps))) {
        $v = $pair[1]
        if ($null -eq $v) { Set-Card $pair[0] '–' '' }
        else {
            $ok = ($v -ge $script:S.RateThreshold)
            Set-Card $pair[0] ('{0:0.#} Mbps' -f $v) $(if ($ok) { "OK (min $($script:S.RateThreshold) Mbps)" } else { "below $($script:S.RateThreshold) Mbps" }) $(if ($ok) { $C.Good } else { $C.Bad })
        }
    }
}

# Sample channel utilization / client count / RSSI of the CONNECTED AP every 5 s (runs from the WLAN timer
# while monitoring, whichever page is showing). Reads the driver's cached BSS list for just that BSSID,
# so it is cheap. The values only change when Windows refreshes its scan data; see the option on the
# Airtime page to request a fresh scan every 30 s.
function Update-Airtime {
    $now = [datetime]::Now
    $st = $script:Wlan
    # Sample right away after a roam instead of waiting for the next 5 s tick
    $roamed = ($st -and $st.Connected -and $script:AirLast -and ("$($st.Bssid)".ToLowerInvariant() -ne $script:AirLast.Bssid))
    if ($now -lt $script:AirNext -and -not $roamed) { return }
    $script:AirNext = $now.AddSeconds(5)
    if (-not $st -or -not $st.Connected -or -not $st.Bssid) {
        $script:AirStatus = 'Not connected to a Wi-Fi network.'
        if ($script:ui) { $script:ui.AirGraph.Invalidate() }
        return
    }
    $bssid = "$($st.Bssid)".ToLowerInvariant()
    if ($script:S.AirScan -and $now -ge $script:AirScanNext) {
        $script:AirScanNext = $now.AddSeconds(30)
        [void](Invoke-WlanScan)   # best effort; Windows may throttle it
    }
    $en = Get-BssEnrichment -OnlyBssid $bssid
    $inf = $en.Map[$bssid]
    if (-not $inf) {
        $script:AirStatus = $(if ($en.Error -and $en.Map.Count -eq 0) { "Could not read AP data from the driver ($($en.Error))." } else { 'The connected AP is not in the driver''s BSS list yet.' })
        if ($script:ui) { $script:ui.AirGraph.Invalidate() }
        return
    }
    $s = [pscustomobject]@{ T = $now; Bssid = $bssid; Ssid = $st.Ssid; Channel = $st.Channel; Util = $inf.Util; Stations = $inf.Stations; Rssi = $inf.Rssi }
    $script:AirHist.Add($s)
    $script:AirLast = $s
    $script:AirStatus = ''
    $cut = $now.AddMinutes(-31)
    while ($script:AirHist.Count -gt 0 -and $script:AirHist[0].T -lt $cut) { $script:AirHist.RemoveAt(0) }
    if ($script:Running -and $script:AirLog) {
        try { $script:AirLog.WriteLine((Join-Csv @($now, $st.Ssid, $bssid, $st.Band, $st.Channel, $inf.Util, $inf.Stations, $inf.Rssi))) }
        catch { Set-StatusText "Airtime log write failed: $($_.Exception.Message)" $true }
    }
    if ($script:ui) { $script:ui.AirGraph.Invalidate() }
}

$script:LogRows = 0
function Update-LogInfo {
    $ui = $script:ui
    if (-not $ui.LogInfo) { return }
    if ($script:WlanLog) {
        $ui.LogInfo.Text = "● Logging: $($script:LogRows) WLAN rows written`n$($script:WlanLogPath)`n$($script:PingLogPath)`n$($script:AirLogPath)"
        $ui.LogInfo.ForeColor = $script:C.Good
    } elseif ($script:S.LogEnabled) {
        $ui.LogInfo.Text = 'Logging is on but monitoring is stopped; press Start to begin writing.'
        $ui.LogInfo.ForeColor = $script:C.Warn
    } else {
        $ui.LogInfo.Text = 'Logging off. Tick the box above to write CSV files.'
        $ui.LogInfo.ForeColor = $script:C.Muted
    }
}

function Switch-Monitor {
    $ui = $script:ui; $C = $script:C
    if (-not $script:Running) {
        if ($script:S.LogEnabled) {
            try { Open-Logs } catch { Set-StatusText "Cannot open log: $($_.Exception.Message)" $true; return }
        }
        $script:Running = $true
        $ui.Start.Text = 'Stop'; $ui.Start.BackColor = $C.Bad
        $script:PingTimer.Start(); $script:WlanTimer.Start()
        Set-StatusText ("Monitoring since {0:HH:mm:ss} UTC{1}" -f [datetime]::UtcNow, $(if ($script:WlanLog) { "  ·  logging to $($script:WlanLogPath)" } else { '' }))
        $script:LogRows = 0
        $script:AirNext = [datetime]::MinValue
        Update-Wlan
        Export-Settings
        Update-LogInfo
    } else {
        $script:Running = $false
        $script:FrozenAt = [datetime]::Now   # freeze the graphs' time axis
        $script:WlanTimer.Stop(); $script:PingTimer.Stop()
        $ui.Graph.Invalidate(); $ui.AirGraph.Invalidate()
        Close-Logs
        Update-LogInfo
        $ui.Start.Text = 'Start'; $ui.Start.BackColor = $C.Accent
        Set-StatusText 'Stopped'
    }
}

# --------------------------------------------------------------------------------------
# Graph
# --------------------------------------------------------------------------------------
function Draw-Graph {
    param([System.Drawing.Graphics]$g, [int]$w, [int]$h)
    $C = $script:C; $cfg = $script:S; $gd = $script:Gdi; $fn = $script:Fonts
    $k = $g.DpiX / 96.0
    $g.SmoothingMode = 'AntiAlias'
    $g.TextRenderingHint = 'ClearTypeGridFit'
    $g.Clear($C.Bg)

    $showRssi = [bool]$cfg.ShowRssi
    $ml = [int](56 * $k); $mr = $(if ($showRssi) { [int](50 * $k) } else { [int](16 * $k) })
    $mt = [int](16 * $k); $mb = [int](28 * $k)
    $pw = $w - $ml - $mr; $ph = $h - $mt - $mb
    if ($pw -lt 80 -or $ph -lt 60) { return }

    # While stopped the time axis is frozen at the moment Stop was pressed, so the graph stays put
    $now = $(if (-not $script:Running -and $script:FrozenAt) { $script:FrozenAt } else { [datetime]::Now })
    $win = [double]($cfg.WindowMinutes * 60)
    $t0 = $now.AddSeconds(-$win)
    $xs = $pw / $win

    # Y scale
    $vmax = 20.0
    foreach ($t in $script:Targets) {
        foreach ($s in $t.Samples) { if ($s.T -ge $t0 -and $null -ne $s.Rtt -and $s.Rtt -gt $vmax) { $vmax = $s.Rtt } }
    }
    if ($cfg.LatencyThreshold -gt 0) { $vmax = [math]::Max($vmax, $cfg.LatencyThreshold * 1.15) }
    $ymax = (20, 50, 100, 200, 300, 500, 1000, 2000, 5000, 10000 | Where-Object { $_ -ge $vmax } | Select-Object -First 1)
    if (-not $ymax) { $ymax = [math]::Ceiling($vmax / 1000) * 1000 }

    # Grid + axes
    for ($i = 0; $i -le 4; $i++) {
        $y = $mt + $ph - ($ph * $i / 4.0)
        $g.DrawLine($gd.Grid, $ml, [single]$y, $ml + $pw, [single]$y)
        $lbl = '{0:0.#} ms' -f ($ymax * $i / 4.0)
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]($ml - $sz.Width - 4), [single]($y - $sz.Height / 2))
        if ($showRssi) {
            $d = -100 + 70 * $i / 4.0
            $g.DrawString(('{0:0.#} dBm' -f $d), $fn.Small, $gd.Muted, [single]($ml + $pw + 4), [single]($y - $sz.Height / 2))
        }
    }
    for ($i = 0; $i -le 4; $i++) {
        $x = $ml + $pw * $i / 4.0
        $tm = $t0.AddSeconds($win * $i / 4.0)
        $lbl = $tm.ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + 'Z'
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]([math]::Min($w - $sz.Width, [math]::Max(0, $x - $sz.Width / 2))), [single]($mt + $ph + 6))
    }

    $hasData = $false
    foreach ($t in $script:Targets) { if ($t.Samples.Count -gt 0) { $hasData = $true; break } }
    if (-not $hasData -and $script:RssiHist.Count -eq 0) {
        $msg = $(if ($script:Running) { 'Waiting for data…' } else { 'Press Start to begin monitoring' })
        $sz = $g.MeasureString($msg, $fn.Big)
        $g.DrawString($msg, $fn.Big, $gd.Muted, [single]($ml + ($pw - $sz.Width) / 2), [single]($mt + ($ph - $sz.Height) / 2))
        return
    }

    $g.SetClip([System.Drawing.RectangleF]::new($ml, $mt, $pw, $ph))

    # Roam markers
    foreach ($rt in $script:RoamTimes) {
        if ($rt -lt $t0) { continue }
        $x = [single]($ml + ($rt - $t0).TotalSeconds * $xs)
        $g.DrawLine($gd.Roam, $x, $mt, $x, $mt + $ph)
    }

    # RSSI trace (right axis, -100..-30 dBm)
    if ($showRssi -and $script:RssiHist.Count -gt 1) {
        $seg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
        $prevT = $null
        foreach ($r in $script:RssiHist) {
            if ($r.T -lt $t0) { continue }
            if ($null -ne $prevT -and ($r.T - $prevT).TotalSeconds -gt 5) {
                if ($seg.Count -gt 1) { $g.DrawLines($gd.Rssi, $seg.ToArray()) }
                $seg.Clear()
            }
            $yy = $mt + $ph - (($r.Dbm + 100) / 70.0) * $ph
            $seg.Add([System.Drawing.PointF]::new([single]($ml + ($r.T - $t0).TotalSeconds * $xs), [single]$yy))
            $prevT = $r.T
        }
        if ($seg.Count -gt 1) { $g.DrawLines($gd.Rssi, $seg.ToArray()) }
    }

    # Minimum signal threshold (right axis): dashed red line; the signal trace dipping below it is a problem
    if ($showRssi -and $cfg.SignalThreshold -ge -100 -and $cfg.SignalThreshold -le -30) {
        $gd.SigMin.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash
        $y = [single]($mt + $ph - (($cfg.SignalThreshold + 100) / 70.0) * $ph)
        $g.DrawLine($gd.SigMin, $ml, $y, $ml + $pw, $y)
        $g.DrawString("min $($cfg.SignalThreshold) dBm", $fn.Small, $gd.Muted, [single]($ml + 6), [single]($y - 16))
    }

    # Latency threshold
    if ($cfg.LatencyThreshold -gt 0 -and $cfg.LatencyThreshold -le $ymax) {
        $y = [single]($mt + $ph - ($cfg.LatencyThreshold / $ymax) * $ph)
        $g.DrawLine($gd.Thresh, $ml, $y, $ml + $pw, $y)
    }

    # Targets
    $baseY = $mt + $ph
    # "Show only the selected target": name of the one to keep (nothing is filtered unless it matches a real target)
    $onlyName = $null
    try {
        if ($script:LiveSel -and $script:ui.ChkOnlySel.Checked) {
            foreach ($tx in $script:Targets) { if ($tx.Name -eq $script:LiveSel) { $onlyName = $script:LiveSel; break } }
        }
    } catch { $onlyName = $null }
    foreach ($t in $script:Targets) {
        if ($onlyName -and $t.Name -ne $onlyName) { continue }
        $seg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
        $flush = {
            if ($seg.Count -gt 1) { $g.DrawLines($t.Pen, $seg.ToArray()) }
            elseif ($seg.Count -eq 1) { $g.FillEllipse($t.Brush, $seg[0].X - 2, $seg[0].Y - 2, 4, 4) }
            $seg.Clear()
        }
        foreach ($s in $t.Samples) {
            if ($s.T -lt $t0) { continue }
            $x = [single]($ml + ($s.T - $t0).TotalSeconds * $xs)
            if ($null -eq $s.Rtt) {
                & $flush
                $g.DrawLine($gd.Loss, $x, $mt, $x, $baseY)
                $g.FillPolygon($gd.LossB, @([System.Drawing.PointF]::new($x, $baseY - 7 * $k), [System.Drawing.PointF]::new($x - 4 * $k, $baseY), [System.Drawing.PointF]::new($x + 4 * $k, $baseY)))
            } else {
                $yy = [single]($baseY - ([math]::Min($s.Rtt, $ymax) / $ymax) * $ph)
                $seg.Add([System.Drawing.PointF]::new($x, $yy))
            }
        }
        & $flush
    }

    # Highlight pass (separate from the normal drawing above, and it can never stop it): dim everything,
    # then redraw only the selected target thick and on top.
    try {
        $hlTarget = $null
        if ($script:LiveSel) { foreach ($tx in $script:Targets) { if ($tx.Name -eq $script:LiveSel) { $hlTarget = $tx; break } } }
        if ($hlTarget -and -not $onlyName) {
            $dimBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(165, $C.Bg))
            $g.FillRectangle($dimBrush, [single]$ml, [single]$mt, [single]$pw, [single]$ph)
            $dimBrush.Dispose()
            $hlPen = New-Object System.Drawing.Pen($hlTarget.Color, [single](3.5 * $k))
            $hlPen.LineJoin = 'Round'
            $hlSeg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
            foreach ($hs in $hlTarget.Samples) {
                if ($hs.T -lt $t0) { continue }
                $hx2 = [single]($ml + ($hs.T - $t0).TotalSeconds * $xs)
                if ($null -eq $hs.Rtt) {
                    if ($hlSeg.Count -gt 1) { $g.DrawLines($hlPen, $hlSeg.ToArray()) }
                    elseif ($hlSeg.Count -eq 1) { $g.FillEllipse($hlTarget.Brush, $hlSeg[0].X - 3, $hlSeg[0].Y - 3, 6, 6) }
                    $hlSeg.Clear()
                    $g.DrawLine($gd.Loss, $hx2, $mt, $hx2, $baseY)
                    $g.FillPolygon($gd.LossB, @([System.Drawing.PointF]::new($hx2, $baseY - 7 * $k), [System.Drawing.PointF]::new($hx2 - 4 * $k, $baseY), [System.Drawing.PointF]::new($hx2 + 4 * $k, $baseY)))
                } else {
                    $hy2 = [single]($baseY - ([math]::Min($hs.Rtt, $ymax) / $ymax) * $ph)
                    $hlSeg.Add([System.Drawing.PointF]::new($hx2, $hy2))
                }
            }
            if ($hlSeg.Count -gt 1) { $g.DrawLines($hlPen, $hlSeg.ToArray()) }
            elseif ($hlSeg.Count -eq 1) { $g.FillEllipse($hlTarget.Brush, $hlSeg[0].X - 3, $hlSeg[0].Y - 3, 6, 6) }
            $hlPen.Dispose()
        }
    } catch { }
    $g.ResetClip()

    # Legend
    $lx = $ml + 8 * $k; $ly = $mt + 6 * $k
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($t in $script:Targets) { if ($t.Enabled) { $items.Add(@($t.Name, $t.Brush)) } }
    if ($script:RoamTimes.Count -gt 0) { $items.Add(@('Roam', $gd.RoamB)) }
    if ($showRssi) { $items.Add(@('Signal (right axis)', $gd.Muted)) }
    $items.Add(@('Lost ping', $gd.LossB))
    foreach ($it in $items) {
        $sz = $g.MeasureString($it[0], $fn.Small)
        if ($lx + 16 * $k + $sz.Width -gt $ml + $pw) { $lx = $ml + 8 * $k; $ly += 16 * $k }
        $g.FillRectangle($it[1], [single]$lx, [single]($ly + 4 * $k), [single](9 * $k), [single](9 * $k))
        $g.DrawString($it[0], $fn.Small, $gd.Text, [single]($lx + 13 * $k), [single]$ly)
        $lx += 13 * $k + $sz.Width + 12 * $k
    }

    # Hover readout
    if ($null -ne $script:HoverX -and $script:HoverX -ge $ml -and $script:HoverX -le ($ml + $pw)) {
        $hx = [single]$script:HoverX
        $g.DrawLine($gd.Hover, $hx, $mt, $hx, $mt + $ph)
        $at = $t0.AddSeconds(($hx - $ml) / $xs)
        $lines = New-Object System.Collections.Generic.List[object]
        $lines.Add(@(($at.ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + ' UTC'), $gd.Text))
        $tol = [math]::Max(2.0, $cfg.PingIntervalMs * 1.5 / 1000.0)
        foreach ($t in $script:Targets) {
            $best = $null; $bd = [double]::MaxValue
            foreach ($s in $t.Samples) {
                $d = [math]::Abs(($s.T - $at).TotalSeconds)
                if ($d -lt $bd) { $bd = $d; $best = $s }
            }
            if ($best -and $bd -le $tol) {
                $txt = $(if ($null -ne $best.Rtt) { '{0}: {1:0.#} ms' -f $t.Name, $best.Rtt } else { '{0}: {1}' -f $t.Name, $best.Status })
                $lines.Add(@($txt, $t.Brush))
            }
        }
        if ($showRssi) {
            $bestR = $null; $bd = [double]::MaxValue
            foreach ($r in $script:RssiHist) { $d = [math]::Abs(($r.T - $at).TotalSeconds); if ($d -lt $bd) { $bd = $d; $bestR = $r } }
            if ($bestR -and $bd -le 3) { $lines.Add(@("Signal: ~$($bestR.Dbm) dBm", $gd.Muted)) }
        }
        $tw = 0; $th = 0
        foreach ($l in $lines) { $sz = $g.MeasureString($l[0], $fn.Body); $tw = [math]::Max($tw, $sz.Width); $th += $sz.Height }
        $bx = $hx + 12 * $k; if ($bx + $tw + 12 -gt $w) { $bx = $hx - $tw - 20 * $k }
        $by = $mt + 24 * $k
        $g.FillRectangle($gd.TipBg, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $g.DrawRectangle($gd.TipPen, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $yy = $by + 4
        foreach ($l in $lines) { $g.DrawString($l[0], $fn.Body, $l[1], [single]($bx + 6), [single]$yy); $yy += $g.MeasureString($l[0], $fn.Body).Height }
    }
}

# --------------------------------------------------------------------------------------
# Airtime graph: channel utilization (left, %) and client count (right) of the connected AP
# --------------------------------------------------------------------------------------
function Draw-Airtime {
    param([System.Drawing.Graphics]$g, [int]$w, [int]$h)
    $C = $script:C; $cfg = $script:S; $gd = $script:Gdi; $fn = $script:Fonts
    $k = $g.DpiX / 96.0
    $g.SmoothingMode = 'AntiAlias'
    $g.TextRenderingHint = 'ClearTypeGridFit'
    $g.Clear($C.Bg)

    $ml = [int](52 * $k); $mr = [int](52 * $k)
    $mt = [int](48 * $k); $mb = [int](28 * $k)
    $pw = $w - $ml - $mr; $ph = $h - $mt - $mb
    if ($pw -lt 80 -or $ph -lt 60) { return }

    $now = $(if (-not $script:Running -and $script:FrozenAt) { $script:FrozenAt } else { [datetime]::Now })
    $win = [double]($cfg.WindowMinutes * 60)
    $t0 = $now.AddSeconds(-$win)
    $xs = $pw / $win

    # Clients axis: smallest "nice" maximum that fits the data in the window
    $cmax = 5
    $anyUtil = $false; $anySta = $false; $inWin = 0
    foreach ($r in $script:AirHist) {
        if ($r.T -lt $t0) { continue }
        $inWin++
        if ($null -ne $r.Util) { $anyUtil = $true }
        if ($null -ne $r.Stations) { $anySta = $true; if ($r.Stations -gt $cmax) { $cmax = $r.Stations } }
    }
    $cmax = (5, 10, 20, 50, 100, 200, 500, 1000, 5000 | Where-Object { $_ -ge $cmax } | Select-Object -First 1)
    if (-not $cmax) { $cmax = 5000 }

    # Grid and axis labels
    for ($i = 0; $i -le 4; $i++) {
        $y = $mt + $ph - ($ph * $i / 4.0)
        $g.DrawLine($gd.Grid, $ml, [single]$y, $ml + $pw, [single]$y)
        $lbl = '{0}%' -f (25 * $i)
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]($ml - $sz.Width - 4), [single]($y - $sz.Height / 2))
        $g.DrawString(('{0:0.#}' -f ($cmax * $i / 4.0)), $fn.Small, $gd.Muted, [single]($ml + $pw + 4), [single]($y - $sz.Height / 2))
    }
    for ($i = 0; $i -le 4; $i++) {
        $x = $ml + $pw * $i / 4.0
        $lbl = $t0.AddSeconds($win * $i / 4.0).ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + 'Z'
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]([math]::Min($w - $sz.Width, [math]::Max(0, $x - $sz.Width / 2))), [single]($mt + $ph + 6))
    }

    # Header: which AP, and the latest values
    $last = $script:AirLast
    if ($last) {
        $apTxt = '{0}  ·  {1}  ·  Ch {2}' -f $last.Ssid, $last.Bssid, $last.Channel
        $g.DrawString($apTxt, $fn.Bold, $gd.Text, [single](4 * $k), [single](2 * $k))
        $uTxt = $(if ($null -ne $last.Util) { "Channel utilization $($last.Util)%" } else { 'Channel utilization: not advertised' })
        $cTxt = $(if ($null -ne $last.Stations) { "Clients $($last.Stations)" } else { 'Clients: not advertised' })
        $age = [int]($now - $last.T).TotalSeconds
        $lx = 4 * $k; $ly = 24 * $k
        $g.FillRectangle($gd.WarnB, [single]$lx, [single]($ly + 4 * $k), [single](9 * $k), [single](9 * $k))
        $g.DrawString("$uTxt (left axis)", $fn.Small, $gd.Text, [single]($lx + 13 * $k), [single]$ly)
        $lx += 13 * $k + $g.MeasureString("$uTxt (left axis)", $fn.Small).Width + 16 * $k
        $g.FillRectangle($gd.AccentB, [single]$lx, [single]($ly + 4 * $k), [single](9 * $k), [single](9 * $k))
        $g.DrawString("$cTxt (right axis)", $fn.Small, $gd.Text, [single]($lx + 13 * $k), [single]$ly)
        $lx += 13 * $k + $g.MeasureString("$cTxt (right axis)", $fn.Small).Width + 16 * $k
        $g.DrawString("updated ${age}s ago", $fn.Small, $gd.Muted, [single]$lx, [single]$ly)
    }

    # Empty / error states
    $msg = ''
    if ($inWin -eq 0) {
        if ($script:AirStatus) { $msg = $script:AirStatus }
        elseif ($script:Running) { $msg = 'Waiting for data…' }
        else { $msg = 'Press Start to begin monitoring' }
    } elseif (-not $anyUtil -and -not $anySta) {
        $msg = 'The connected AP does not advertise channel utilization or client count.'
    }
    if ($msg) {
        $sz = $g.MeasureString($msg, $fn.Big)
        $g.DrawString($msg, $fn.Big, $gd.Muted, [single]([math]::Max(0, $ml + ($pw - $sz.Width) / 2)), [single]($mt + ($ph - $sz.Height) / 2))
        if ($inWin -eq 0) { return }
    }

    $g.SetClip([System.Drawing.RectangleF]::new($ml, $mt, $pw, $ph))

    # Mark where the connected BSSID changed (roam)
    $prevB = $null
    foreach ($r in $script:AirHist) {
        if ($r.T -lt $t0) { continue }
        if ($null -ne $prevB -and $r.Bssid -ne $prevB) {
            $x = [single]($ml + ($r.T - $t0).TotalSeconds * $xs)
            $g.DrawLine($gd.Roam, $x, $mt, $x, $mt + $ph)
        }
        $prevB = $r.Bssid
    }

    # One line per series; a gap of more than 20 s (or a missing value) breaks the line
    foreach ($series in @(@('Util', 100.0, $gd.AirUtil, $gd.WarnB), @('Stations', [double]$cmax, $gd.AirSta, $gd.AccentB))) {
        $prop = $series[0]; $smax = $series[1]; $pen = $series[2]; $brush = $series[3]
        $seg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
        $prevT = $null
        foreach ($r in $script:AirHist) {
            if ($r.T -lt $t0) { continue }
            $v = $r.$prop
            if ($null -eq $v -or ($null -ne $prevT -and ($r.T - $prevT).TotalSeconds -gt 20)) {
                if ($seg.Count -gt 1) { $g.DrawLines($pen, $seg.ToArray()) }
                elseif ($seg.Count -eq 1) { $g.FillEllipse($brush, $seg[0].X - 2, $seg[0].Y - 2, 4, 4) }
                $seg.Clear()
                if ($null -eq $v) { $prevT = $null; continue }
            }
            $px = [single]($ml + ($r.T - $t0).TotalSeconds * $xs)
            $py = [single]($mt + $ph - ([math]::Min([double]$v, $smax) / $smax) * $ph)
            $seg.Add([System.Drawing.PointF]::new($px, $py))
            $prevT = $r.T
        }
        if ($seg.Count -gt 1) { $g.DrawLines($pen, $seg.ToArray()) }
        elseif ($seg.Count -eq 1) { $g.FillEllipse($brush, $seg[0].X - 2, $seg[0].Y - 2, 4, 4) }
    }
    $g.ResetClip()

    # Hover readout: nearest sample to the mouse
    if ($null -ne $script:AirHoverX -and $script:AirHoverX -ge $ml -and $script:AirHoverX -le ($ml + $pw)) {
        $hx = [single]$script:AirHoverX
        $g.DrawLine($gd.Hover, $hx, $mt, $hx, $mt + $ph)
        $at = $t0.AddSeconds(($hx - $ml) / $xs)
        $best = $null; $bd = [double]::MaxValue
        foreach ($r in $script:AirHist) { $d = [math]::Abs(($r.T - $at).TotalSeconds); if ($d -lt $bd) { $bd = $d; $best = $r } }
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add(($at.ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + ' UTC'))
        if ($best -and $bd -le 10) {
            $lines.Add($(if ($null -ne $best.Util) { "Channel utilization: $($best.Util)%" } else { 'Channel utilization: –' }))
            $lines.Add($(if ($null -ne $best.Stations) { "Clients: $($best.Stations)" } else { 'Clients: –' }))
            if ($null -ne $best.Rssi) { $lines.Add("Signal: $($best.Rssi) dBm") }
            $lines.Add("$($best.Ssid)  ·  $($best.Bssid)  ·  Ch $($best.Channel)")
        }
        $tw = 0.0; $th = 0.0
        foreach ($ln in $lines) { $sz = $g.MeasureString($ln, $fn.Body); $tw = [math]::Max($tw, $sz.Width); $th += $sz.Height }
        $bx = $hx + 12 * $k; if (($bx + $tw + 12) -gt $w) { $bx = $hx - $tw - 20 * $k }
        $by = $mt + 8 * $k
        $g.FillRectangle($gd.TipBg, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $g.DrawRectangle($gd.TipPen, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $yy = $by + 4
        foreach ($ln in $lines) { $g.DrawString($ln, $fn.Body, $gd.Text, [single]($bx + 6), [single]$yy); $yy += $g.MeasureString($ln, $fn.Body).Height }
    }
}

# --------------------------------------------------------------------------------------
# Survey page: load a floor plan, click to measure, view the results as a heat map
# --------------------------------------------------------------------------------------
$script:SvFilter = ''            # AP filter for the 'strongest AP' / 'APs heard' metrics (same syntax as the Spectrum filter)
$script:SvMode = 'sample'        # 'sample': a click measures.  'scale': a click marks one end of a known distance.
$script:SvScalePts = New-Object System.Collections.Generic.List[object]
$script:SvCap = $null            # the measurement in progress (see Start-SurveyCapture)
$script:SvSel = -1               # selected point (index into Sv.Points)
$script:SvHover = $null          # mouse position over the map
$script:SvLay = $null            # where the floor plan was drawn on the last paint (panel coordinates)
$script:SvHeat = $null           # cached heat-map bitmap
$script:SvVals = @()             # value of the current metric for each point ($null = no value)
$script:SvHeatDirty = $true
$script:SvBase = $null           # floor plan pre-scaled to the panel, so repainting while the mouse moves stays cheap
$script:SvGdi = $null
$script:SvMax = $false           # map maximized (header, cards, tabs and tables hidden)
$script:SvApCache = $null        # estimated AP positions (see Get-SurveyApPlot)
$script:SvRebuilding = $false
$script:SvLutCache = @{}
$script:SvMaxPoints = 5000
# Colour ramps, worst to best. 'safe' is colour-blind friendly (viridis); 'classic' is red to green.
$script:SvRamps = @{
    safe    = @('#440154', '#3B528B', '#21908C', '#5DC863', '#FDE725')
    classic = @('#B91C1C', '#F97316', '#FACC15', '#84CC16', '#16A34A')
}

function New-SurveyState {
    @{
        Bmp          = $null    # floor plan (System.Drawing.Bitmap, longest side capped at 4000 px)
        ImagePath    = ''
        Path         = ''       # survey file; once set, every new point is saved to it automatically
        Unit         = 'ft'
        UnitPerWidth = $null    # real-world width of the whole floor plan in Unit ($null = scale not set)
        ReachFrac    = 0.12     # how far a measurement influences the map, as a fraction of the plan width
        Points       = (New-Object System.Collections.Generic.List[object])
        Dirty        = $false
    }
}
$script:Sv = New-SurveyState

function Get-SurveyMetrics {
    $thr = $(if ($script:S) { [int]$script:S.SignalThreshold } else { -65 })
    $lat = $(if ($script:S) { [int]$script:S.LatencyThreshold } else { 100 })
    # Up = higher values are better (decides which end of the colour ramp a value gets)
    @(
        @{ Key = 'conn';  Label = 'Signal: connected AP (dBm)';                        Unit = 'dBm';  Lo = -90; Hi = -50; Up = $true;  Dec = 0 }
        @{ Key = 'best';  Label = 'Signal: strongest AP matching the filter (dBm)';    Unit = 'dBm';  Lo = -90; Hi = -50; Up = $true;  Dec = 0 }
        @{ Key = 'count'; Label = "APs heard at or above $thr dBm (matching the filter)"; Unit = 'APs'; Lo = 0;   Hi = 4;   Up = $true;  Dec = 0 }
        @{ Key = 'util';  Label = 'Channel utilization of the connected AP (%)';       Unit = '%';    Lo = 0;   Hi = 80;  Up = $false; Dec = 0 }
        @{ Key = 'ping';  Label = 'Ping latency (ms)';                                 Unit = 'ms';   Lo = 0;   Hi = $lat; Up = $false; Dec = 1 }
        @{ Key = 'loss';  Label = 'Ping loss (%)';                                     Unit = '%';    Lo = 0;   Hi = 10;  Up = $false; Dec = 1 }
        @{ Key = 'rx';    Label = 'Receive rate (Mbps)';                               Unit = 'Mbps'; Lo = 0;   Hi = 600; Up = $true;  Dec = 0 }
        @{ Key = 'tx';    Label = 'Transmit rate (Mbps)';                              Unit = 'Mbps'; Lo = 0;   Hi = 600; Up = $true;  Dec = 0 }
    )
}

function Get-SurveyMetricDef {
    param([string]$Key)
    $all = @(Get-SurveyMetrics)
    $d = $all | Where-Object { $_.Key -eq $Key } | Select-Object -First 1
    if (-not $d) { $d = $all[0] }
    if ($d.Key -eq 'rx' -or $d.Key -eq 'tx') {   # link rates have no natural limit: scale to what was measured
        $prop = $(if ($d.Key -eq 'rx') { 'RxMbps' } else { 'TxMbps' })
        $mx = 100.0
        foreach ($p in $script:Sv.Points) { $v = $p.$prop; if ($null -ne $v -and $v -gt $mx) { $mx = [double]$v } }
        $d.Hi = [math]::Ceiling($mx / 50.0) * 50
    }
    $d
}

function Get-SurveyValue {
    # The value of one metric at one measured point, or $null when the point has none.
    param($Pt, [string]$Key, [string]$Filter = '')
    switch ($Key) {
        'conn'  { return $Pt.Dbm }
        'util'  { return $Pt.Util }
        'ping'  { return $Pt.PingMs }
        'loss'  { return $Pt.LossPc }
        'rx'    { return $Pt.RxMbps }
        'tx'    { return $Pt.TxMbps }
        'best' {
            $best = $null
            foreach ($a in @($Pt.Aps)) {
                if ($null -eq $a.Dbm -or -not (Test-SpecFilter $a $Filter)) { continue }
                if ($null -eq $best -or $a.Dbm -gt $best) { $best = $a.Dbm }
            }
            return $best
        }
        'count' {
            if (@($Pt.Aps).Count -eq 0) { return $null }   # no scan data for this point
            $thr = $(if ($script:S) { [int]$script:S.SignalThreshold } else { -65 })
            $n = 0
            foreach ($a in @($Pt.Aps)) { if ($null -ne $a.Dbm -and $a.Dbm -ge $thr -and (Test-SpecFilter $a $Filter)) { $n++ } }
            return $n
        }
    }
    $null
}

function Get-SurveyGoodness {
    # 0 (worst) .. 1 (best) for a value of the metric
    param($Def, [double]$V)
    $t = ($V - $Def.Lo) / ($Def.Hi - $Def.Lo)
    $t = [math]::Min(1.0, [math]::Max(0.0, $t))
    if (-not $Def.Up) { $t = 1.0 - $t }
    $t
}

function Get-SurveyLut {
    # 256-entry ARGB lookup table for a colour scheme
    param([string]$Scheme)
    if ($script:SvLutCache.ContainsKey($Scheme)) { return , $script:SvLutCache[$Scheme] }
    $stops = $script:SvRamps[$Scheme]
    if (-not $stops) { $stops = $script:SvRamps['safe'] }
    $cols = @($stops | ForEach-Object { Get-Color $_ })
    $lut = New-Object 'int[]' 256
    for ($i = 0; $i -lt 256; $i++) {
        $pos = $i / 255.0 * ($cols.Count - 1)
        $k = [math]::Min($cols.Count - 2, [int][math]::Floor($pos))
        $f = $pos - $k
        $a = $cols[$k]; $b = $cols[$k + 1]
        $lut[$i] = [System.Drawing.Color]::FromArgb(255, [int][math]::Round($a.R + ($b.R - $a.R) * $f), [int][math]::Round($a.G + ($b.G - $a.G) * $f), [int][math]::Round($a.B + ($b.B - $a.B) * $f)).ToArgb()
    }
    $script:SvLutCache[$Scheme] = $lut
    , $lut
}

function Get-SurveyColor {
    param([double]$Goodness)
    $lut = Get-SurveyLut $script:S.SurveyColors
    [System.Drawing.Color]::FromArgb($lut[[int][math]::Round([math]::Min(1.0, [math]::Max(0.0, $Goodness)) * 255)])
}

function Format-SurveyNumber {
    param($V, [int]$Dec = 0)
    if ($null -eq $V) { return '–' }
    ([double]$V).ToString($(if ($Dec -eq 0) { '0' } else { '0.#' }), $script:Inv)
}

function ConvertFrom-FreqMHz {
    # Band label and channel number for a centre frequency (same rules as the Spectrum page)
    param([double]$F)
    if ($F -ge 5925) { return @{ Band = '6 GHz'; Channel = [int][math]::Round(($F - 5950.0) / 5) } }
    if ($F -ge 4900) { return @{ Band = '5 GHz'; Channel = [int][math]::Round(($F - 5000.0) / 5) } }
    if ($F -eq 2484) { return @{ Band = '2.4 GHz'; Channel = 14 } }
    @{ Band = '2.4 GHz'; Channel = [int][math]::Round(($F - 2407.0) / 5) }
}

# The heat-map maths runs in C#: it visits every cell of a ~200x150 grid for every measured point, which is
# far too slow as a PowerShell loop. Compiled the first time it is needed.
function Initialize-SurveyHeatType {
    if ('WlanMon.SurveyHeat' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
namespace WlanMon {
    public static class SurveyHeat {
        // xs/ys: measured positions (image pixels); ts: 0..1 goodness of each. Returns premultiplied ARGB pixels (gw x gh),
        // each cell holding the local-weighted average of the nearby measurements, fading out beyond half the reach.
        public static int[] Render(double[] xs, double[] ys, double[] ts, int gw, int gh, double cell, double reach, int alphaMax, int[] lut) {
            int n = xs.Length;
            int[] px = new int[gw * gh];
            double r2 = reach * reach;
            for (int j = 0; j < gh; j++) {
                double cy = (j + 0.5) * cell;
                for (int i = 0; i < gw; i++) {
                    double cx = (i + 0.5) * cell;
                    double sw = 0, sv = 0, dmin2 = double.MaxValue, ev = 0;
                    bool exact = false;
                    for (int k = 0; k < n; k++) {
                        double dx = cx - xs[k], dy = cy - ys[k];
                        double d2 = dx * dx + dy * dy;
                        if (d2 < dmin2) dmin2 = d2;
                        if (d2 >= r2) continue;
                        if (d2 < 1e-6) { exact = true; ev = ts[k]; break; }
                        double d = Math.Sqrt(d2);
                        double w = (reach - d) / (reach * d);   // Shepard's local weights: smooth, and zero at the reach limit
                        w *= w;
                        sw += w; sv += w * ts[k];
                    }
                    if (!exact && sw <= 0) continue;
                    double t = exact ? ev : sv / sw;
                    double dmin = Math.Sqrt(dmin2);
                    double conf = dmin <= 0.5 * reach ? 1.0 : Math.Max(0.0, (reach - dmin) / (0.5 * reach));
                    int a = (int)Math.Round(alphaMax * conf);
                    if (a <= 0) continue;
                    int idx = (int)Math.Round(t * 255);
                    if (idx < 0) idx = 0; if (idx > 255) idx = 255;
                    int c = lut[idx];
                    int r = ((c >> 16) & 255) * a / 255, g = ((c >> 8) & 255) * a / 255, b = (c & 255) * a / 255;
                    px[j * gw + i] = (a << 24) | (r << 16) | (g << 8) | b;
                }
            }
            return px;
        }
    }
}
'@
}

function Update-SurveyHeat {
    # Recompute the per-point values and the heat bitmap (after a point, metric, filter, colour or reach change)
    $script:SvHeatDirty = $false
    $script:SvApCache = $null   # estimated AP positions depend on the points too
    $sv = $script:Sv
    $def = Get-SurveyMetricDef $script:S.SurveyMetric
    $vals = New-Object 'object[]' $sv.Points.Count
    $xs = New-Object System.Collections.Generic.List[double]; $ys = New-Object System.Collections.Generic.List[double]; $ts = New-Object System.Collections.Generic.List[double]
    for ($i = 0; $i -lt $sv.Points.Count; $i++) {
        $p = $sv.Points[$i]
        $v = Get-SurveyValue $p $def.Key $script:SvFilter
        $vals[$i] = $v
        if ($null -eq $v -or -not $sv.Bmp) { continue }
        $xs.Add($p.NX * $sv.Bmp.Width); $ys.Add($p.NY * $sv.Bmp.Height); $ts.Add((Get-SurveyGoodness $def ([double]$v)))
    }
    $script:SvVals = $vals
    if ($script:SvHeat) { $script:SvHeat.Bmp.Dispose(); $script:SvHeat = $null }
    if ($xs.Count -eq 0 -or -not $sv.Bmp) { return }
    Initialize-SurveyHeatType
    $iw = $sv.Bmp.Width; $ih = $sv.Bmp.Height
    $cell = [math]::Max($iw, $ih) / 200.0
    $gw = [int][math]::Ceiling($iw / $cell); $gh = [int][math]::Ceiling($ih / $cell)
    $pix = [WlanMon.SurveyHeat]::Render($xs.ToArray(), $ys.ToArray(), $ts.ToArray(), $gw, $gh, $cell, ($sv.ReachFrac * $iw), 175, (Get-SurveyLut $script:S.SurveyColors))
    $fmt = [System.Drawing.Imaging.PixelFormat]::Format32bppPArgb
    $bmp = New-Object System.Drawing.Bitmap($gw, $gh, $fmt)
    $bd = $bmp.LockBits((New-Object System.Drawing.Rectangle(0, 0, $gw, $gh)), [System.Drawing.Imaging.ImageLockMode]::WriteOnly, $fmt)
    try { [System.Runtime.InteropServices.Marshal]::Copy($pix, 0, $bd.Scan0, $pix.Length) } finally { $bmp.UnlockBits($bd) }
    $script:SvHeat = @{ Bmp = $bmp; Cell = $cell; GW = $gw; GH = $gh }
}

# ---- Survey files -------------------------------------------------------------------
function Get-SurveyFolder { Join-Path $script:S.LogFolder 'Surveys' }

function ConvertTo-SurveyNumber {
    param($V)
    if ($null -eq $V) { return $null }
    $n = 0.0
    if ([double]::TryParse(([string]$V), [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$n) -and -not [double]::IsNaN($n) -and -not [double]::IsInfinity($n)) { return $n }
    $null
}

function Limit-Text { param($V, [int]$Max) $s = "$V"; if ($s.Length -gt $Max) { $s.Substring(0, $Max) } else { $s } }

function Import-SurveyImage {
    # Load a floor plan without keeping the file locked, flattened onto white, longest side capped at 4000 px
    param([string]$Path)
    $src = [System.Drawing.Image]::FromFile($Path)
    try {
        $s = [math]::Min(1.0, 4000.0 / [math]::Max($src.Width, $src.Height))
        $nw = [int][math]::Max(1, [math]::Round($src.Width * $s)); $nh = [int][math]::Max(1, [math]::Round($src.Height * $s))
        $bmp = New-Object System.Drawing.Bitmap($nw, $nh, [System.Drawing.Imaging.PixelFormat]::Format32bppPArgb)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        try {
            $g.Clear([System.Drawing.Color]::White)
            $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
            $g.DrawImage($src, 0, 0, $nw, $nh)
        } finally { $g.Dispose() }
        $bmp
    } finally { $src.Dispose() }
}

function Save-Survey {
    param([string]$Path)
    $sv = $script:Sv
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    # Keep a copy of the floor plan beside the survey so the pair can be moved or shared together
    $imgName = ''
    if ($sv.ImagePath -and (Test-Path -LiteralPath $sv.ImagePath)) {
        $dest = Join-Path $dir ([IO.Path]::GetFileNameWithoutExtension($Path) + '.floorplan' + [IO.Path]::GetExtension($sv.ImagePath))
        if ([IO.Path]::GetFullPath($sv.ImagePath) -ine [IO.Path]::GetFullPath($dest)) { Copy-Item -LiteralPath $sv.ImagePath -Destination $dest -Force }
        $imgName = Split-Path -Leaf $dest
        $sv.ImagePath = $dest
    }
    $pts = @(foreach ($p in $sv.Points) {
            [ordered]@{
                NX = $p.NX; NY = $p.NY; Time = ([datetime]$p.Time).ToString('o')
                Ssid = $p.Ssid; Bssid = $p.Bssid; Channel = $p.Channel; Band = $p.Band
                Dbm = $p.Dbm; RxMbps = $p.RxMbps; TxMbps = $p.TxMbps; Util = $p.Util; Stations = $p.Stations
                PingMs = $p.PingMs; LossPc = $p.LossPc; Samples = $p.Samples; Note = $p.Note
                Aps = @(foreach ($a in @($p.Aps)) { [ordered]@{ Bssid = $a.Bssid; Ssid = $a.Ssid; Dbm = $a.Dbm; BandText = $a.BandText; Channel = $a.Channel; Width = $a.Width; Util = $a.Util } })
            }
        })
    $doc = [ordered]@{
        Format = 'WLANMonSurvey'; Version = 1; App = $script:AppVersion; Saved = (Get-Date).ToString('o')
        Image = $imgName; Unit = $sv.Unit; UnitPerWidth = $sv.UnitPerWidth; ReachFrac = $sv.ReachFrac
        Points = $pts
    }
    ConvertTo-Json -InputObject $doc -Depth 6 -Compress | Set-Content -LiteralPath $Path -Encoding UTF8
}

function Read-SurveyFile {
    # Parse a survey file. The content is treated as untrusted data: only known fields are read, each coerced and bounded.
    param([string]$Path)
    $j = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if ($j.Format -ne 'WLANMonSurvey') { throw 'This is not a WLANMon survey file.' }
    $pts = New-Object System.Collections.Generic.List[object]
    foreach ($p in @($j.Points)) {
        if ($pts.Count -ge $script:SvMaxPoints) { break }
        $nx = ConvertTo-SurveyNumber $p.NX; $ny = ConvertTo-SurveyNumber $p.NY
        if ($null -eq $nx -or $null -eq $ny) { continue }
        $aps = New-Object System.Collections.Generic.List[object]
        foreach ($a in @($p.Aps)) {
            if ($aps.Count -ge 500 -or -not $a) { continue }
            $ad = ConvertTo-SurveyNumber $a.Dbm
            if ($null -eq $ad) { continue }
            $ac = ConvertTo-SurveyNumber $a.Channel; $aw = ConvertTo-SurveyNumber $a.Width; $au = ConvertTo-SurveyNumber $a.Util
            $aps.Add([pscustomobject]@{
                    Bssid = (Limit-Text $a.Bssid 24); Ssid = (Limit-Text $a.Ssid 64); Dbm = [int]$ad; BandText = (Limit-Text $a.BandText 10)
                    Channel = $(if ($null -ne $ac) { [int]$ac } else { $null }); Width = $(if ($null -ne $aw) { [int]$aw } else { $null }); Util = $(if ($null -ne $au) { [int]$au } else { $null })
                    Radio = ''; Auth = ''
                })
        }
        $when = [datetime]::Now
        [void][datetime]::TryParse([string]$p.Time, $script:Inv, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$when)
        $nums = @{}
        foreach ($k in 'Dbm', 'RxMbps', 'TxMbps', 'Util', 'Stations', 'PingMs', 'LossPc', 'Samples', 'Channel') { $nums[$k] = ConvertTo-SurveyNumber $p.$k }
        $pts.Add([pscustomobject]@{
                NX = [math]::Min(1.0, [math]::Max(0.0, $nx)); NY = [math]::Min(1.0, [math]::Max(0.0, $ny)); Time = $when
                Ssid = (Limit-Text $p.Ssid 64); Bssid = (Limit-Text $p.Bssid 24); Channel = $nums.Channel; Band = (Limit-Text $p.Band 10)
                Dbm = $nums.Dbm; RxMbps = $nums.RxMbps; TxMbps = $nums.TxMbps; Util = $nums.Util; Stations = $nums.Stations
                PingMs = $nums.PingMs; LossPc = $nums.LossPc; Samples = $nums.Samples; Note = (Limit-Text $p.Note 120); Aps = $aps.ToArray()
            })
    }
    $upw = ConvertTo-SurveyNumber $j.UnitPerWidth
    $reach = ConvertTo-SurveyNumber $j.ReachFrac
    [pscustomobject]@{
        Image        = [string]$j.Image
        Unit         = $(if ($j.Unit -eq 'm') { 'm' } else { 'ft' })
        UnitPerWidth = $(if ($null -ne $upw -and $upw -gt 0) { $upw } else { $null })
        ReachFrac    = $(if ($null -ne $reach) { [math]::Min(1.0, [math]::Max(0.01, $reach)) } else { 0.12 })
        Points       = $pts
    }
}

# ---- Measuring ----------------------------------------------------------------------
function Set-SurveyInfo {
    param([string]$Text, [bool]$IsWarn = $false)
    $script:ui.SvInfo.Text = $Text
    $script:ui.SvInfo.ForeColor = $(if ($IsWarn) { $script:C.Warn } else { $script:C.Muted })
}

function Start-SurveyCapture {
    param([double]$NX, [double]$NY)
    if ($script:SvCap) { Set-SurveyInfo 'Still measuring the previous point…' $true; return }
    if ($script:Sv.Points.Count -ge $script:SvMaxPoints) { Set-SurveyInfo "A survey holds at most $($script:SvMaxPoints) points." $true; return }
    if (-not $script:Running) { Set-SurveyInfo 'Monitoring is stopped. Press Start (top left), then click the map again.' $true; return }
    if (-not ($script:Wlan -and $script:Wlan.Connected)) { Set-SurveyInfo 'Not connected to Wi-Fi. Connect to the network you are surveying, then click again.' $true; return }
    $secs = [int]$script:S.SurveyCaptureSec
    $cap = @{ NX = $NX; NY = $NY; Start = [datetime]::Now; Secs = $secs; End = [datetime]::Now.AddSeconds($secs); Rssi = (New-Object System.Collections.Generic.List[int]); Bssid0 = "$($script:Wlan.Bssid)"; ScanMsg = '' }
    if ($script:S.SurveyScan) { $cap.ScanMsg = Invoke-WlanScan }   # ask the driver for fresh neighbour data; results land in a few seconds
    $script:SvCap = $cap
    Set-SurveyInfo "Measuring… $secs s. Stay where you are." $false
    $script:SvTimer.Start()
    $script:ui.SvMap.Invalidate()
}

function Invoke-SurveyTick {
    $cap = $script:SvCap
    if (-not $cap) { $script:SvTimer.Stop(); return }
    $r = Get-LiveRssi $script:CurrentGuid
    if ($null -ne $r) { $cap.Rssi.Add($r) }
    $left = ($cap.End - [datetime]::Now).TotalSeconds
    if ($left -gt 0) {
        Set-SurveyInfo ("Measuring… {0:0} s. Stay where you are." -f [math]::Ceiling($left)) $false
        $script:ui.SvMap.Invalidate()
        return
    }
    $script:SvTimer.Stop()
    try { Complete-SurveyCapture } catch { Set-SurveyInfo "Measurement failed: $($_.Exception.Message)" $true }
    finally { $script:SvCap = $null; $script:ui.SvMap.Invalidate() }
}

function Complete-SurveyCapture {
    $cap = $script:SvCap; $w = $script:Wlan; $sv = $script:Sv
    $dbm = $null
    if ($cap.Rssi.Count -gt 0) { $dbm = [math]::Round(($cap.Rssi | Measure-Object -Average).Average, 1) }
    elseif ($w -and $null -ne $w.EstDbm) { $dbm = [double]$w.EstDbm }

    # Everything the driver currently knows about the neighbourhood
    $en = Get-BssEnrichment
    $aps = New-Object System.Collections.Generic.List[object]
    foreach ($kv in $en.Map.GetEnumerator()) {
        $inf = $kv.Value
        if (-not ($inf.Primary -gt 1000)) { continue }
        $fi = ConvertFrom-FreqMHz ([double]$inf.Primary)
        $d = $(if ($null -ne $inf.Rssi) { [int]$inf.Rssi } else { [int][math]::Round([int]$inf.Quality / 2 - 100) })
        $aps.Add([pscustomobject]@{
                Bssid = $kv.Key; Ssid = $(if ($inf.Ssid) { Limit-Text $inf.Ssid 64 } else { '(hidden)' }); Dbm = $d
                BandText = $fi.Band; Channel = $fi.Channel; Width = $inf.Width; Util = $inf.Util; Radio = ''; Auth = ''
            })
    }
    $connKey = "$($w.Bssid)".ToLowerInvariant()
    $cinf = $(if ($connKey -and $en.Map.ContainsKey($connKey)) { $en.Map[$connKey] } else { $null })

    # Ping results over the measuring window
    $pings = New-Object System.Collections.Generic.List[double]; $losses = New-Object System.Collections.Generic.List[double]
    foreach ($t in $script:Targets) {
        if (-not $t.Enabled) { continue }
        $st = Get-TargetStats $t $cap.Start
        if ($null -ne $st.Avg) { $pings.Add($st.Avg) }
        if ($null -ne $st.LossPc) { $losses.Add($st.LossPc) }
    }
    $note = ''
    if ($cap.Bssid0 -and $w.Bssid -and ($cap.Bssid0 -ine "$($w.Bssid)")) { $note = 'roamed while measuring' }
    $chan = $null
    if ("$($w.Channel)" -match '(\d+)') { $chan = [int]$Matches[1] }
    $pt = [pscustomobject]@{
        NX = $cap.NX; NY = $cap.NY; Time = [datetime]::Now
        Ssid = "$($w.Ssid)"; Bssid = "$($w.Bssid)"; Channel = $chan; Band = "$($w.Band)"
        Dbm = $dbm; RxMbps = $w.RxMbps; TxMbps = $w.TxMbps
        Util = $(if ($cinf) { $cinf.Util } else { $null }); Stations = $(if ($cinf) { $cinf.Stations } else { $null })
        PingMs = $(if ($pings.Count -gt 0) { [math]::Round(($pings | Measure-Object -Average).Average, 1) } else { $null })
        LossPc = $(if ($losses.Count -gt 0) { [math]::Round(($losses | Measure-Object -Average).Average, 1) } else { $null })
        Samples = $cap.Rssi.Count; Note = $note; Aps = $aps.ToArray()
    }
    $sv.Points.Add($pt)
    $sv.Dirty = $true
    $script:SvSel = $sv.Points.Count - 1
    Save-SurveyIfPath
    Update-SurveyAll
    $msg = "Point $($sv.Points.Count) saved: $(Format-SurveyNumber $dbm 1) dBm on $($pt.Ssid), $($aps.Count) APs heard."
    if ($note) { $msg += " ($note)" }
    if ($cap.ScanMsg) { $msg += " Scan: $($cap.ScanMsg)" }
    elseif ($en.Error) { $msg += " AP list: $($en.Error)" }
    Set-SurveyInfo $msg ($note -ne '' -or $cap.ScanMsg -ne '' -or $en.Error -ne '')
}

function Save-SurveyIfPath {
    $sv = $script:Sv
    if (-not $sv.Path) { return }
    try { Save-Survey $sv.Path; $sv.Dirty = $false }
    catch { Set-SurveyInfo "Could not save $($sv.Path): $($_.Exception.Message)" $true }
}

function Save-SurveyAs {
    $sv = $script:Sv
    if (-not $sv.Bmp) { return $false }
    $dir = Get-SurveyFolder
    if (-not (Test-Path -LiteralPath $dir)) { try { [void](New-Item -ItemType Directory -Path $dir -Force) } catch { } }
    $d = New-Object System.Windows.Forms.SaveFileDialog
    $d.Title = 'Save survey'; $d.Filter = 'WLANMon survey (*.json)|*.json'; $d.DefaultExt = 'json'
    if (Test-Path -LiteralPath $dir) { $d.InitialDirectory = $dir }
    $d.FileName = $(if ($sv.Path) { Split-Path -Leaf $sv.Path } else { 'Survey {0:yyyy-MM-dd HHmm}.json' -f [datetime]::Now })
    if ($d.ShowDialog($script:ui.Form) -ne [System.Windows.Forms.DialogResult]::OK) { return $false }
    try {
        Save-Survey $d.FileName
        $sv.Path = $d.FileName; $sv.Dirty = $false
        Update-SurveyInfo
        Set-SurveyInfo "Saved to $($d.FileName). New points are now saved there automatically." $false
        return $true
    } catch { Set-SurveyInfo "Could not save: $($_.Exception.Message)" $true; return $false }
}

function Confirm-SurveyDiscard {
    # Returns $true when it is fine to replace/close the current survey (saving it first if the user asks to)
    param([string]$When)
    $sv = $script:Sv
    if (-not $sv.Dirty -or $sv.Points.Count -eq 0) { return $true }
    $r = [System.Windows.Forms.MessageBox]::Show("The survey has $($sv.Points.Count) point(s) that are not saved. Save them $When?", 'WLANMon survey', 'YesNoCancel', 'Warning')
    if ($r -eq [System.Windows.Forms.DialogResult]::Cancel) { return $false }
    if ($r -eq [System.Windows.Forms.DialogResult]::No) { return $true }
    return (Save-SurveyAs)
}

function Select-SurveyImage {
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Title = 'Choose the floor plan image'
    $d.Filter = 'Floor plan image|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff|All files|*.*'
    if ($d.ShowDialog($script:ui.Form) -eq [System.Windows.Forms.DialogResult]::OK) { return $d.FileName }
    ''
}

function Set-SurveyState {
    # Replace the current survey (the old floor plan and caches are released)
    param($State)
    $old = $script:Sv
    if ($old.Bmp) { $old.Bmp.Dispose() }
    if ($script:SvBase) { $script:SvBase.Bmp.Dispose(); $script:SvBase = $null }
    $script:Sv = $State
    $script:SvSel = -1; $script:SvMode = 'sample'; $script:SvScalePts.Clear()
    $script:ui.SvScale.Text = 'Set scale'
    Sync-SurveyReachUi
    Update-SurveyAll
}

function Open-SurveyImage {
    param([string]$Path)
    $bmp = Import-SurveyImage $Path
    $st = New-SurveyState
    $st.Bmp = $bmp; $st.ImagePath = $Path
    Set-SurveyState $st
    Set-SurveyInfo "Loaded $(Split-Path -Leaf $Path). Next: Set scale (optional), then click the map where you are standing." $false
}

function Open-SurveyFile {
    param([string]$Path)
    $doc = Read-SurveyFile $Path
    $dir = Split-Path -Parent $Path
    $img = ''
    if ($doc.Image) {
        $cand = Join-Path $dir (Split-Path -Leaf $doc.Image)   # leaf only: a survey file cannot point outside its own folder
        if (Test-Path -LiteralPath $cand) { $img = $cand }
    }
    if (-not $img) {
        [void][System.Windows.Forms.MessageBox]::Show('The floor plan image saved with this survey was not found next to it. Choose the image to use.', 'WLANMon survey', 'OK', 'Information')
        $img = Select-SurveyImage
        if (-not $img) { return }
    }
    $bmp = Import-SurveyImage $img
    $st = New-SurveyState
    $st.Bmp = $bmp; $st.ImagePath = $img; $st.Path = $Path
    $st.Unit = $doc.Unit; $st.UnitPerWidth = $doc.UnitPerWidth; $st.ReachFrac = $doc.ReachFrac
    foreach ($p in $doc.Points) { $st.Points.Add($p) }
    Set-SurveyState $st
    Set-SurveyInfo "Opened $(Split-Path -Leaf $Path): $($st.Points.Count) point(s)." $false
}

function Show-ScaleDialog {
    # Ask for the real-world length of the line just drawn. Returns @{ Dist; Unit } or $null.
    $C = $script:C
    $f = New-Ctl Form @{
        Text = 'Set scale'; FormBorderStyle = 'FixedDialog'; StartPosition = 'CenterParent'; MaximizeBox = $false; MinimizeBox = $false
        ShowInTaskbar = $false; BackColor = $C.Panel; ForeColor = $C.Text; Font = $script:Fonts.Body; AutoScaleMode = 'Dpi'
    }
    $f.AutoScaleDimensions = New-Object System.Drawing.SizeF(96, 96)
    $f.ClientSize = New-Object System.Drawing.Size(360, 120)
    $f.Controls.Add((New-Lbl 'How long is the line you just drew?' $script:Fonts.Body $C.Text @{ Location = (New-Object System.Drawing.Point(14, 14)); Size = (New-Object System.Drawing.Size(330, 20)) }))
    $tb = New-Ctl TextBox @{ Location = (New-Object System.Drawing.Point(16, 42)); Width = 120 }
    Set-DarkInput $tb
    $cb = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Location = (New-Object System.Drawing.Point(146, 42)); Width = 80 }
    Set-DarkInput $cb
    [void]$cb.Items.AddRange(@('feet', 'metres'))
    $cb.SelectedIndex = $(if ($script:Sv.Unit -eq 'm') { 1 } else { 0 })
    $ok = New-FlatButton 'OK' 80 $true; $ok.Location = New-Object System.Drawing.Point(180, 82); $ok.DialogResult = 'OK'
    $cancel = New-FlatButton 'Cancel' 80; $cancel.Location = New-Object System.Drawing.Point(266, 82); $cancel.DialogResult = 'Cancel'
    $f.Controls.AddRange(@($tb, $cb, $ok, $cancel))
    $f.AcceptButton = $ok; $f.CancelButton = $cancel
    try {
        if ($f.ShowDialog($script:ui.Form) -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
        $n = ConvertTo-SurveyNumber ($tb.Text.Trim() -replace ',', '.')
        if ($null -eq $n -or $n -le 0 -or $n -gt 100000) { return $null }
        return @{ Dist = $n; Unit = $(if ($cb.SelectedIndex -eq 1) { 'm' } else { 'ft' }) }
    } finally { $f.Dispose() }
}

function Complete-SurveyScale {
    $sv = $script:Sv
    $a = $script:SvScalePts[0]; $b = $script:SvScalePts[1]
    $dx = ($b.NX - $a.NX) * $sv.Bmp.Width; $dy = ($b.NY - $a.NY) * $sv.Bmp.Height
    $px = [math]::Sqrt($dx * $dx + $dy * $dy)
    if ($px -lt 5) { Set-SurveyInfo 'Those two points are too close together. Try again with two points further apart.' $true; $script:SvScalePts.Clear(); return }
    $r = Show-ScaleDialog
    if (-not $r) {
        Set-SurveyInfo 'Scale not set (no valid length entered).' $true
    } else {
        $sv.Unit = $r.Unit
        $sv.UnitPerWidth = $r.Dist * $sv.Bmp.Width / $px
        $sv.ReachFrac = [math]::Min(0.6, [math]::Max(0.02, $(if ($sv.Unit -eq 'm') { 10.0 } else { 30.0 }) / $sv.UnitPerWidth))   # default reach: 30 ft / 10 m
        $sv.Dirty = $true
        Save-SurveyIfPath
        Set-SurveyInfo ("Scale set: the plan is {0:0.#} {1} wide." -f $sv.UnitPerWidth, $sv.Unit) $false
    }
    $script:SvMode = 'sample'; $script:SvScalePts.Clear()
    $script:ui.SvScale.Text = 'Set scale'
    Sync-SurveyReachUi
    Update-SurveyAll
}

function Sync-SurveyReachUi {
    # The Reach box shows feet/metres once the scale is set, otherwise a percentage of the plan width
    $sv = $script:Sv; $ui = $script:ui
    $script:SvRebuilding = $true
    try {
        if ($sv.UnitPerWidth) {
            $ui.SvReachLbl.Text = "Reach ($($sv.Unit))"
            $v = [int][math]::Round($sv.ReachFrac * $sv.UnitPerWidth)
        } else {
            $ui.SvReachLbl.Text = 'Reach (% width)'
            $v = [int][math]::Round($sv.ReachFrac * 100)
        }
        $ui.SvReach.Value = [math]::Min([decimal]$ui.SvReach.Maximum, [math]::Max([decimal]$ui.SvReach.Minimum, [decimal]$v))
    } finally { $script:SvRebuilding = $false }
}

function Update-SurveyAll {
    $script:SvHeatDirty = $true
    Update-SurveyList
    Update-SurveyInfo
    $script:ui.SvMap.Invalidate()
}

function Update-SurveyInfo {
    $sv = $script:Sv
    if (-not $sv.Bmp) { Set-SurveyInfo 'Load a floor plan image (Load floor plan…) or open a saved survey to begin.' $false; return }
    $scale = $(if ($sv.UnitPerWidth) { ('plan is {0:0.#} {1} wide' -f $sv.UnitPerWidth, $sv.Unit) } else { 'scale not set' })
    $file = $(if ($sv.Path) { "  ·  saved to $(Split-Path -Leaf $sv.Path)" } elseif ($sv.Points.Count -gt 0) { '  ·  not saved yet (use Save…)' } else { '' })
    Set-SurveyInfo ("{0} × {1} px  ·  {2}  ·  {3} point(s){4}  ·  Click empty map to measure; click a pin to select it and list its nearby APs." -f $sv.Bmp.Width, $sv.Bmp.Height, $scale, $sv.Points.Count, $file) $false
}

function Update-SurveyList {
    $lv = $script:ui.SvList; $sv = $script:Sv
    $script:SvRebuilding = $true
    $lv.BeginUpdate()
    try {
        $lv.Items.Clear()
        for ($i = 0; $i -lt $sv.Points.Count; $i++) {
            $p = $sv.Points[$i]
            $best = Get-SurveyValue $p 'best' $script:SvFilter
            $cnt = Get-SurveyValue $p 'count' $script:SvFilter
            $it = New-Object System.Windows.Forms.ListViewItem("$($i + 1)")
            $cols = @(
                ([datetime]$p.Time).ToString('HH:mm:ss'), "$($p.Ssid)", "$($p.Bssid)", $(if ($null -ne $p.Channel) { "$($p.Channel)" } else { '–' }),
                $(if ($null -ne $p.Dbm) { "$(Format-SurveyNumber $p.Dbm 1)" } else { '–' }), (Format-SurveyNumber $best 0), (Format-SurveyNumber $cnt 0),
                $(if ($null -ne $p.Util) { "$($p.Util)%" } else { '–' }), $(if ($null -ne $p.PingMs) { "$(Format-SurveyNumber $p.PingMs 1) ms" } else { '–' }),
                $(if ($null -ne $p.LossPc) { "$(Format-SurveyNumber $p.LossPc 1)%" } else { '–' }), $(if ($null -ne $p.RxMbps) { "$(Format-SurveyNumber $p.RxMbps 0)" } else { '–' }), "$($p.Note)"
            )
            foreach ($cv in $cols) { [void]$it.SubItems.Add($cv) }
            $it.Tag = $i
            [void]$lv.Items.Add($it)
            if ($i -eq $script:SvSel) { $it.Selected = $true; $it.EnsureVisible() }
        }
    } finally { $lv.EndUpdate(); $script:SvRebuilding = $false }
    Update-SurveyApList
}

function Set-SurveyMaximized {
    # Hide the header, status cards, page tabs and the two tables so the map gets the whole window (the survey toolbars stay)
    param([bool]$On)
    $ui = $script:ui
    $script:SvMax = $On
    foreach ($c in $ui.Chrome) { $c.Visible = -not $On }
    $ui.SvBot.Visible = -not $On
    $ui.SvMaxBtn.Text = $(if ($On) { 'Restore (Esc)' } else { 'Maximize map' })
    $ui.SvMap.Invalidate()
}

function Find-SurveyPin {
    # Index of the pin nearest to a mouse position within Radius pixels, or -1
    param([double]$X, [double]$Y, [double]$Radius)
    $lay = $script:SvLay; $sv = $script:Sv
    $near = -1; $bestD = $Radius
    if (-not $lay) { return -1 }
    for ($i = 0; $i -lt $sv.Points.Count; $i++) {
        $d = [math]::Sqrt([math]::Pow($lay.X + $sv.Points[$i].NX * $lay.W - $X, 2) + [math]::Pow($lay.Y + $sv.Points[$i].NY * $lay.H - $Y, 2))
        if ($d -lt $bestD) { $bestD = $d; $near = $i }
    }
    $near
}

function Update-SurveyApList {
    # The access points heard at the selected point, strongest first
    $ui = $script:ui; $sv = $script:Sv
    $lv = $ui.SvApList
    if (-not $lv) { return }
    $lv.BeginUpdate()
    try {
        $lv.Items.Clear()
        if ($script:SvSel -ge 0 -and $script:SvSel -lt $sv.Points.Count) {
            $p = $sv.Points[$script:SvSel]
            $all = @($p.Aps | Where-Object { $_ })
            $aps = @($all | Where-Object { Test-SpecFilter $_ $script:SvFilter } | Sort-Object { $(if ($null -ne $_.Dbm) { [int]$_.Dbm } else { -999 }) } -Descending)
            foreach ($a in $aps) {
                $it = New-Object System.Windows.Forms.ListViewItem("$($a.Ssid)")
                foreach ($cv in @("$($a.Bssid)", "$($a.BandText)", $(if ($null -ne $a.Channel) { "$($a.Channel)" } else { '–' }), $(if ($a.Width) { "$($a.Width)" } else { '–' }), $(if ($null -ne $a.Dbm) { "$($a.Dbm)" } else { '–' }), $(if ($null -ne $a.Util) { "$($a.Util)%" } else { '–' }))) { [void]$it.SubItems.Add($cv) }
                if ("$($a.Bssid)" -ieq "$($p.Bssid)") { $it.ForeColor = $script:C.Accent }   # the AP you were connected to
                [void]$lv.Items.Add($it)
            }
            $ui.SvApTitle.Text = "Point $($script:SvSel + 1): $($aps.Count) of $($all.Count) APs heard (filter applies)  ·  blue = connected AP"
        } else {
            $ui.SvApTitle.Text = 'Nearby APs: click a pin on the map (or pick a row in the table) to list the APs heard there'
        }
    } finally { $lv.EndUpdate() }
}

function Get-SurveyApPlot {
    # Estimated AP positions on the plan. An AP has no known location, so it is placed at the average of the points
    # that heard it, weighted heavily towards where it was loudest. BSSIDs that differ only in the last octet (several
    # SSIDs on one radio) are drawn as one marker. With a point selected, only the APs heard there are returned.
    param([int]$Sel)
    $sv = $script:Sv
    $key = "$Sel|$($script:SvFilter)"
    if ($script:SvApCache -and $script:SvApCache.Key -eq $key) { return , $script:SvApCache.List }
    $groups = @{}
    for ($i = 0; $i -lt $sv.Points.Count; $i++) {
        foreach ($a in @($sv.Points[$i].Aps)) {
            if (-not $a -or $null -eq $a.Dbm -or -not $a.Bssid) { continue }
            if (-not (Test-SpecFilter $a $script:SvFilter)) { continue }
            $b = "$($a.Bssid)".ToLowerInvariant()
            $gk = $(if ($b.Length -ge 14) { $b.Substring(0, 14) } else { $b }) + '|' + $a.BandText
            $g = $groups[$gk]
            if (-not $g) { $g = @{ Obs = @{}; Ssids = @{}; Top = $a }; $groups[$gk] = $g }
            if ($a.Dbm -gt $g.Top.Dbm) { $g.Top = $a }
            $g.Ssids["$($a.Ssid)"] = $true
            if (-not $g.Obs.ContainsKey($i) -or $a.Dbm -gt $g.Obs[$i]) { $g.Obs[$i] = [double]$a.Dbm }
        }
    }
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($g in $groups.Values) {
        if ($Sel -ge 0 -and -not $g.Obs.ContainsKey($Sel)) { continue }
        $best = [double]$g.Top.Dbm
        if ($Sel -lt 0 -and $best -lt -80) { continue }   # too faint to place sensibly
        $sx = 0.0; $sy = 0.0; $sw = 0.0
        foreach ($i in $g.Obs.Keys) {
            $w = [math]::Pow(10, ($g.Obs[$i] - $best) / 5.0)   # 10 dB weaker = 100x less weight
            $sx += $w * $sv.Points[$i].NX; $sy += $w * $sv.Points[$i].NY; $sw += $w
        }
        $out.Add([pscustomobject]@{
                NX = $sx / $sw; NY = $sy / $sw; Ssid = "$($g.Top.Ssid)"; SsidCount = $g.Ssids.Count; Channel = $g.Top.Channel
                BandText = "$($g.Top.BandText)"; Best = $best; AtSel = $(if ($Sel -ge 0) { $g.Obs[$Sel] } else { $null }); Seen = $g.Obs.Count
            })
    }
    $list = @($out | Sort-Object Best -Descending | Select-Object -First 60)
    $script:SvApCache = @{ Key = $key; List = $list }
    , $list
}

function Remove-SurveySelected {
    $sv = $script:Sv
    if ($script:SvSel -lt 0 -or $script:SvSel -ge $sv.Points.Count) { Set-SurveyInfo 'Select a point first (right-click its pin, or pick it in the table).' $true; return }
    $n = $script:SvSel + 1
    $sv.Points.RemoveAt($script:SvSel)
    $script:SvSel = -1
    $sv.Dirty = $true
    Save-SurveyIfPath
    Update-SurveyAll
    Set-SurveyInfo "Deleted point $n." $false
}

# ---- Drawing ------------------------------------------------------------------------
function Get-SurveyGdi {
    if (-not $script:SvGdi) {
        $C = $script:C
        $script:SvGdi = @{
            PinOuter = New-Object System.Drawing.Pen((Get-Color '#0B1220'), 3.5)
            PinInner = New-Object System.Drawing.Pen([System.Drawing.Color]::White, 1.5)
            Sel      = New-Object System.Drawing.Pen($C.Accent, 2.5)
            Cap      = New-Object System.Drawing.Pen($C.Accent, 3)
            ScaleLn  = New-Object System.Drawing.Pen($C.Warn, 2)
            Shadow   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(170, 0, 0, 0))
            White    = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
            NoVal    = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(200, 154, 163, 175))
            Swatch   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
            Ia       = New-Object System.Drawing.Imaging.ImageAttributes
        }
        $script:SvGdi.Ia.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)   # no half-transparent seams at the bitmap edges
    }
    $script:SvGdi
}

function Get-SurveyBase {
    # The floor plan scaled once to its on-screen size (rebuilt when the panel is resized)
    param([int]$W, [int]$H)
    $b = $script:SvBase
    if ($b -and $b.W -eq $W -and $b.H -eq $H -and [object]::ReferenceEquals($b.Src, $script:Sv.Bmp)) { return $b.Bmp }
    if ($b) { $b.Bmp.Dispose() }
    $bmp = New-Object System.Drawing.Bitmap($W, $H, [System.Drawing.Imaging.PixelFormat]::Format32bppPArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.DrawImage($script:Sv.Bmp, 0, 0, $W, $H)
    } finally { $g.Dispose() }
    $script:SvBase = @{ W = $W; H = $H; Src = $script:Sv.Bmp; Bmp = $bmp }
    $bmp
}

function Format-SurveyDistance {
    param([double]$Units)
    $dec = $(if ($Units -lt 10) { 1 } else { 0 })
    ([math]::Round($Units, $dec)).ToString($(if ($dec -eq 0) { '0' } else { '0.#' }), $script:Inv)
}

function Draw-SurveyMap {
    # Floor plan, heat map, scale bar and pins into the rectangle X,Y,W,H. K scales pins and text (1 on screen, larger when exporting).
    param($g, [double]$X, [double]$Y, [double]$W, [double]$H, [double]$K, $Base)
    $sv = $script:Sv; $gd = Get-SurveyGdi; $ui = $script:ui
    if ($script:SvHeatDirty) { Update-SurveyHeat }
    $def = Get-SurveyMetricDef $script:S.SurveyMetric
    $dest = New-Object System.Drawing.Rectangle([int][math]::Round($X), [int][math]::Round($Y), [int][math]::Round($W), [int][math]::Round($H))
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    if ($Base) { $g.DrawImage($Base, $dest) }
    else { $g.DrawImage($sv.Bmp, $dest, 0, 0, $sv.Bmp.Width, $sv.Bmp.Height, [System.Drawing.GraphicsUnit]::Pixel, $gd.Ia) }

    if ($ui.SvHeat.Checked -and $script:SvHeat) {
        $ht = $script:SvHeat
        $sc = $W / $sv.Bmp.Width
        $hd = New-Object System.Drawing.Rectangle($dest.X, $dest.Y, [int][math]::Round($ht.GW * $ht.Cell * $sc), [int][math]::Round($ht.GH * $ht.Cell * $sc))
        $g.SetClip($dest)
        $g.DrawImage($ht.Bmp, $hd, 0, 0, $ht.GW, $ht.GH, [System.Drawing.GraphicsUnit]::Pixel, $gd.Ia)
        $g.ResetClip()
    }

    # Scale bar
    if ($sv.UnitPerWidth) {
        $upp = $sv.UnitPerWidth / $W   # real-world units per drawn pixel
        $raw = 130.0 * $K * $upp
        $mag = [math]::Pow(10, [math]::Floor([math]::Log10($raw)))
        $nice = $mag
        foreach ($m in 1, 2, 5, 10) { if ($m * $mag -le $raw) { $nice = $m * $mag } }
        $barPx = $nice / $upp
        $font = New-Object System.Drawing.Font('Segoe UI', [single](9 * $K))
        try {
            $txt = "$(Format-SurveyDistance $nice) $($sv.Unit)"
            $tsz = $g.MeasureString($txt, $font)
            $bx = $X + 10 * $K; $by = $Y + $H - 14 * $K
            $bw = [math]::Max($barPx, $tsz.Width) + 12 * $K
            $g.FillRectangle($gd.Shadow, [single]($bx - 6 * $K), [single]($by - $tsz.Height - 8 * $K), [single]$bw, [single]($tsz.Height + 16 * $K))
            $g.DrawLine($gd.PinInner, [single]$bx, [single]$by, [single]($bx + $barPx), [single]$by)
            $g.DrawLine($gd.PinInner, [single]$bx, [single]($by - 4 * $K), [single]$bx, [single]($by + 4 * $K))
            $g.DrawLine($gd.PinInner, [single]($bx + $barPx), [single]($by - 4 * $K), [single]($bx + $barPx), [single]($by + 4 * $K))
            $g.DrawString($txt, $font, $gd.White, [single]$bx, [single]($by - $tsz.Height - 4 * $K))
        } finally { $font.Dispose() }
    }

    # Pins, coloured by the value of the chosen metric (grey = no value for this metric)
    if ($ui.SvPins.Checked) {
        $r = 6.0 * $K
        $br = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
        try {
            for ($i = 0; $i -lt $sv.Points.Count; $i++) {
                $p = $sv.Points[$i]
                $cx = $X + $p.NX * $W; $cy = $Y + $p.NY * $H
                $v = $(if ($i -lt $script:SvVals.Count) { $script:SvVals[$i] } else { $null })
                $fill = $(if ($null -ne $v) { $br.Color = (Get-SurveyColor (Get-SurveyGoodness $def ([double]$v))); $br } else { $gd.NoVal })
                $g.DrawEllipse($gd.PinOuter, [single]($cx - $r), [single]($cy - $r), [single](2 * $r), [single](2 * $r))
                $g.FillEllipse($fill, [single]($cx - $r), [single]($cy - $r), [single](2 * $r), [single](2 * $r))
                $g.DrawEllipse($gd.PinInner, [single]($cx - $r), [single]($cy - $r), [single](2 * $r), [single](2 * $r))
                if ($K -eq 1 -and $i -eq $script:SvSel) {
                    $g.DrawEllipse($gd.Sel, [single]($cx - $r - 4), [single]($cy - $r - 4), [single](2 * $r + 8), [single](2 * $r + 8))
                }
            }
        } finally { $br.Dispose() }
    }

    # Estimated AP positions (diamonds). With a point selected: the APs heard there, joined to it by a thin line.
    if ($ui.SvAps.Checked) {
        $sel = $(if ($K -eq 1 -and $script:SvSel -ge 0 -and $script:SvSel -lt $sv.Points.Count) { $script:SvSel } else { -1 })
        $font = New-Object System.Drawing.Font('Segoe UI', [single](8 * $K))
        $ln = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(120, 255, 255, 255), [single](1 * $K))
        $br = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
        try {
            $ln.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash
            $aps = Get-SurveyApPlot $sel   # the function returns the list wrapped in a one-item array; plain assignment unwraps it
            if ($sel -ge 0) { $sx = $X + $sv.Points[$sel].NX * $W; $sy = $Y + $sv.Points[$sel].NY * $H }
            foreach ($ap in $aps) {
                $cx = $X + $ap.NX * $W; $cy = $Y + $ap.NY * $H; $r = 7.0 * $K
                if ($sel -ge 0) { $g.DrawLine($ln, [single]$sx, [single]$sy, [single]$cx, [single]$cy) }
                $br.Color = $(if ($ap.BandText -match '^2') { [System.Drawing.Color]::FromArgb(245, 158, 11) } elseif ($ap.BandText -match '^6') { [System.Drawing.Color]::FromArgb(168, 85, 247) } else { [System.Drawing.Color]::FromArgb(56, 189, 248) })
                $dia = [System.Drawing.PointF[]]@((New-Object System.Drawing.PointF([single]$cx, [single]($cy - $r))), (New-Object System.Drawing.PointF([single]($cx + $r), [single]$cy)), (New-Object System.Drawing.PointF([single]$cx, [single]($cy + $r))), (New-Object System.Drawing.PointF([single]($cx - $r), [single]$cy)))
                $g.FillPolygon($br, $dia)
                $g.DrawPolygon($gd.PinOuter, $dia)
                $g.DrawPolygon($gd.PinInner, $dia)
                $txt = "$($ap.Ssid)$(if ($ap.SsidCount -gt 1) { " +$($ap.SsidCount - 1)" })  ch $(if ($null -ne $ap.Channel) { $ap.Channel } else { '–' })$(if ($null -ne $ap.AtSel) { "  $([int]$ap.AtSel) dBm" })"
                $ts = $g.MeasureString($txt, $font)
                $g.FillRectangle($gd.Shadow, [single]($cx + $r + 2 * $K), [single]($cy - $ts.Height / 2), [single]$ts.Width, [single]$ts.Height)
                $g.DrawString($txt, $font, $gd.White, [single]($cx + $r + 2 * $K), [single]($cy - $ts.Height / 2))
            }
        } catch {
            if ($K -eq 1) { Set-SurveyInfo "AP layer error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
        } finally { $font.Dispose(); $ln.Dispose(); $br.Dispose() }
    }
}

function Draw-SurveyLegend {
    param($g, [double]$X, [double]$Y, [double]$K, $Def)
    $gd = Get-SurveyGdi; $C = $script:C
    $font = New-Object System.Drawing.Font('Segoe UI', [single](8.25 * $K))
    $bold = New-Object System.Drawing.Font('Segoe UI Semibold', [single](8.5 * $K))
    $br = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    try {
        $title = $Def.Label + $(if ($Def.Up) { '' } else { '   (lower is better)' })
        $g.DrawString($title, $bold, $gd.Swatch, [single]$X, [single]$Y)
        $by = $Y + 18 * $K; $bw = 300.0 * $K; $bh = 12.0 * $K
        $steps = 60
        for ($s = 0; $s -lt $steps; $s++) {
            $v = $Def.Lo + ($Def.Hi - $Def.Lo) * ($s / ($steps - 1.0))
            $br.Color = Get-SurveyColor (Get-SurveyGoodness $Def $v)
            $g.FillRectangle($br, [single]($X + $bw * $s / $steps), [single]$by, [single]($bw / $steps + 1), [single]$bh)
        }
        $muted = New-Object System.Drawing.SolidBrush($C.Muted)
        try {
            $g.DrawString((Format-SurveyNumber $Def.Lo $Def.Dec), $font, $muted, [single]$X, [single]($by + $bh + 1))
            $hi = "$(Format-SurveyNumber $Def.Hi $Def.Dec) $($Def.Unit)"
            $hs = $g.MeasureString($hi, $font)
            $g.DrawString($hi, $font, $muted, [single]($X + $bw - $hs.Width), [single]($by + $bh + 1))
        } finally { $muted.Dispose() }
    } finally { $font.Dispose(); $bold.Dispose(); $br.Dispose() }
}

function Draw-Survey {
    param($g, [int]$w, [int]$h)
    $C = $script:C; $fn = $script:Fonts; $gd = Get-SurveyGdi; $sv = $script:Sv
    $g.Clear($C.Bg)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $script:SvLay = $null
    $legendH = 46; $m = 8
    $aw = $w - 2 * $m; $ah = $h - $legendH - $m
    if (-not $sv.Bmp) {
        $sf = New-Object System.Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
        $g.DrawString("No floor plan loaded`nUse Load floor plan… (PNG, JPG, BMP) or open a saved survey.`nThen set the scale, stand somewhere on the plan, and click that spot on the map to measure.", $fn.Body, $gd.Swatch, (New-Object System.Drawing.RectangleF(0, 0, $w, $h)), $sf)
        return
    }
    if ($aw -lt 40 -or $ah -lt 40) { return }
    $sc = [math]::Min($aw / $sv.Bmp.Width, $ah / $sv.Bmp.Height)
    $dw = [int][math]::Max(1, [math]::Round($sv.Bmp.Width * $sc)); $dh = [int][math]::Max(1, [math]::Round($sv.Bmp.Height * $sc))
    $x = [int]($m + ($aw - $dw) / 2); $y = [int]($m + ($ah - $dh) / 2)
    $script:SvLay = @{ X = $x; Y = $y; W = $dw; H = $dh }
    Draw-SurveyMap $g $x $y $dw $dh 1.0 (Get-SurveyBase $dw $dh)

    # Scale-setting line
    if ($script:SvMode -eq 'scale' -and $script:SvScalePts.Count -gt 0) {
        $pts = @($script:SvScalePts | ForEach-Object { New-Object System.Drawing.PointF([single]($x + $_.NX * $dw), [single]($y + $_.NY * $dh)) })
        foreach ($pt in $pts) { $g.DrawEllipse($gd.ScaleLn, [single]($pt.X - 5), [single]($pt.Y - 5), [single]10, [single]10) }
        if ($pts.Count -eq 2) { $g.DrawLine($gd.ScaleLn, $pts[0], $pts[1]) }
        elseif ($script:SvHover) { $g.DrawLine($gd.ScaleLn, $pts[0], (New-Object System.Drawing.PointF([single]$script:SvHover.X, [single]$script:SvHover.Y))) }
    }

    # Measurement in progress: a ring that fills as the time runs out
    $cap = $script:SvCap
    if ($cap) {
        $cx = $x + $cap.NX * $dw; $cy = $y + $cap.NY * $dh
        $frac = [math]::Min(1.0, ([datetime]::Now - $cap.Start).TotalSeconds / [math]::Max(1, $cap.Secs))
        $g.DrawEllipse($gd.PinOuter, [single]($cx - 14), [single]($cy - 14), [single]28, [single]28)
        $g.DrawArc($gd.Cap, [single]($cx - 14), [single]($cy - 14), [single]28, [single]28, [single]-90, [single](360 * $frac))
    }

    # Legend
    $def = Get-SurveyMetricDef $script:S.SurveyMetric
    Draw-SurveyLegend $g ($m + 4) ($h - $legendH + 2) 1.0 $def
    $withVal = @($script:SvVals | Where-Object { $null -ne $_ }).Count
    $cnt = "$withVal of $($sv.Points.Count) point(s) have a value for this metric"
    $cs = $g.MeasureString($cnt, $fn.Small)
    $g.DrawString($cnt, $fn.Small, $gd.Swatch, [single]($w - $cs.Width - 12), [single]($h - $legendH + 4))

    # Hover readout for the pin under the cursor
    $hov = $script:SvHover
    if ($hov -and -not $cap) {
        $near = -1; $bestD = 14.0
        for ($i = 0; $i -lt $sv.Points.Count; $i++) {
            $p = $sv.Points[$i]
            $d = [math]::Sqrt([math]::Pow($x + $p.NX * $dw - $hov.X, 2) + [math]::Pow($y + $p.NY * $dh - $hov.Y, 2))
            if ($d -lt $bestD) { $bestD = $d; $near = $i }
        }
        if ($near -ge 0) {
            $p = $sv.Points[$near]
            $best = Get-SurveyValue $p 'best' $script:SvFilter
            $lines = @(
                ("Point {0}  ·  {1:HH:mm:ss}" -f ($near + 1), [datetime]$p.Time),
                "$($p.Ssid)  $($p.Bssid)",
                ("Ch {0} {1}  ·  {2} dBm  ·  Rx {3} / Tx {4} Mbps" -f $(if ($null -ne $p.Channel) { $p.Channel } else { '–' }), $p.Band, (Format-SurveyNumber $p.Dbm 1), (Format-SurveyNumber $p.RxMbps 0), (Format-SurveyNumber $p.TxMbps 0)),
                ("Utilization {0}%  ·  Ping {1} ms  ·  Loss {2}%" -f (Format-SurveyNumber $p.Util 0), (Format-SurveyNumber $p.PingMs 1), (Format-SurveyNumber $p.LossPc 1)),
                ("{0} APs heard  ·  strongest matching the filter: {1} dBm" -f @($p.Aps).Count, (Format-SurveyNumber $best 0))
            )
            if ($p.Note) { $lines += "$($p.Note)" }
            $tw = 0.0; $th = 0.0
            foreach ($ln in $lines) { $sz = $g.MeasureString($ln, $fn.Body); $tw = [math]::Max($tw, $sz.Width); $th += $sz.Height }
            $bx = $hov.X + 16; if (($bx + $tw + 14) -gt $w) { $bx = $hov.X - $tw - 24 }
            $by = $hov.Y + 16; if (($by + $th + 10) -gt $h) { $by = $h - $th - 10 }
            $g.FillRectangle($script:Gdi.TipBg, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
            $g.DrawRectangle($script:Gdi.TipPen, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
            $yy = $by + 4
            foreach ($ln in $lines) { $g.DrawString($ln, $fn.Body, $script:Gdi.Text, [single]($bx + 6), [single]$yy); $yy += $g.MeasureString($ln, $fn.Body).Height }
        }
    }
}

function Export-SurveyPng {
    param([string]$Path)
    $sv = $script:Sv
    $iw = $sv.Bmp.Width; $ih = $sv.Bmp.Height
    $k = [math]::Max(1.0, $iw / 1000.0)
    $strip = [int](56 * $k)
    $bmp = New-Object System.Drawing.Bitmap($iw, ($ih + $strip), [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.Clear($script:C.Bg)
        Draw-SurveyMap $g 0 0 $iw $ih $k $null
        Draw-SurveyLegend $g (12 * $k) ($ih + 6 * $k) $k (Get-SurveyMetricDef $script:S.SurveyMetric)
    } finally { $g.Dispose() }
    try { $bmp.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png) } finally { $bmp.Dispose() }
}

# ---- The page -----------------------------------------------------------------------
function Build-SurveyPage {
    param($Page)
    $C = $script:C; $ui = $script:ui
    $ui.SvTip = New-Object System.Windows.Forms.ToolTip

    # Map (fill)
    $map = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg; Cursor = 'Cross' }
    [System.Windows.Forms.Control].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($map, $true)
    $ui.SvMap = $map
    $map.Add_Paint({ param($s, $e) try { Draw-Survey $e.Graphics $s.ClientSize.Width $s.ClientSize.Height } catch { Set-StatusText "Survey error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true } })
    $map.Add_Resize({ param($s, $e) $s.Invalidate() })
    $map.Add_MouseMove({ param($s, $e) $script:SvHover = $e.Location; $s.Invalidate() })
    $map.Add_MouseLeave({ param($s, $e) $script:SvHover = $null; $s.Invalidate() })
    $map.Add_MouseDown({
            param($s, $e)
            try {
                $lay = $script:SvLay; $sv = $script:Sv
                if (-not $lay -or -not $sv.Bmp) { return }
                $nx = ($e.X - $lay.X) / [double]$lay.W; $ny = ($e.Y - $lay.Y) / [double]$lay.H
                if ($e.Button -eq 'Right') {   # select the nearest pin (or nothing)
                    $script:SvSel = Find-SurveyPin $e.X $e.Y 16.0
                    Update-SurveyList; $s.Invalidate()
                    return
                }
                if ($e.Button -ne 'Left' -or $nx -lt 0 -or $nx -gt 1 -or $ny -lt 0 -or $ny -gt 1) { return }
                if ($script:SvMode -eq 'scale') {
                    $script:SvScalePts.Add(@{ NX = $nx; NY = $ny })
                    if ($script:SvScalePts.Count -ge 2) { $s.Invalidate(); Complete-SurveyScale }
                    else { Set-SurveyInfo 'Now click the other end of the known distance.' $false; $s.Invalidate() }
                } else {
                    $hit = Find-SurveyPin $e.X $e.Y 12.0
                    if ($hit -ge 0) {   # clicking an existing pin selects it (and lists its APs) instead of measuring again
                        $script:SvSel = $hit
                        Update-SurveyList; $s.Invalidate()
                        return
                    }
                    Start-SurveyCapture $nx $ny
                }
            } catch { Set-SurveyInfo "Survey error: $($_.Exception.Message)" $true }
        })

    # Toolbars: flow panels that grow and wrap, so nothing is cut off in a narrow window
    $newBar = { New-Ctl FlowLayoutPanel @{ Dock = 'Top'; AutoSize = $true; AutoSizeMode = 'GrowAndShrink'; WrapContents = $true; BackColor = $C.Panel; Padding = (New-Pad 8 6 8 2) } }
    $bar1 = & $newBar
    $bar2 = & $newBar
    $btn = {
        param($text, $w, $primary = $false)
        $b = New-FlatButton $text $w $primary
        $b.Height = 28; $b.Margin = New-Pad 0 0 6 4
        $b
    }
    $ui.SvLoad = & $btn 'Load floor plan…' 120 $true
    $ui.SvOpen = & $btn 'Open survey…' 100
    $ui.SvSave = & $btn 'Save survey…' 100
    $ui.SvExport = & $btn 'Export PNG…' 96
    $ui.SvScale = & $btn 'Set scale' 90
    $ui.SvDelete = & $btn 'Delete point' 96
    $ui.SvClear = & $btn 'Clear points' 96
    $ui.SvMaxBtn = & $btn 'Maximize map' 110
    $ui.SvMaxBtn.Add_Click({ Set-SurveyMaximized (-not $script:SvMax) })
    $ui.SvTip.SetToolTip($ui.SvMaxBtn, "Hides the header, status cards, page tabs and the tables so the floor plan fills the window. F11 or Esc also toggles it.`nStart monitoring first: the header is hidden while maximized.")
    $bar1.Controls.AddRange(@($ui.SvLoad, $ui.SvOpen, $ui.SvSave, $ui.SvExport, $ui.SvScale, $ui.SvDelete, $ui.SvClear, $ui.SvMaxBtn))
    $ui.Form.KeyPreview = $true
    $ui.Form.Add_KeyDown({
            param($s, $e)
            if ($e.KeyCode -eq 'F11' -and $script:ui.Pages.Survey.Visible) { Set-SurveyMaximized (-not $script:SvMax); $e.Handled = $true }
            elseif ($e.KeyCode -eq 'Escape' -and $script:SvMax) { Set-SurveyMaximized $false; $e.Handled = $true }
        })

    $lbl = { param($t, $w) New-Lbl $t $script:Fonts.Body $C.Muted @{ Width = $w; Height = 24; Margin = (New-Pad 8 2 2 0); TextAlign = 'MiddleLeft' } }
    $metrics = @(Get-SurveyMetrics)
    $ui.SvMetric = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Width = 330; Margin = (New-Pad 0 3 6 0) }
    Set-DarkInput $ui.SvMetric
    foreach ($m in $metrics) { [void]$ui.SvMetric.Items.Add($m.Label) }
    $ui.SvMetric.SelectedIndex = [math]::Max(0, [array]::IndexOf(@($metrics | ForEach-Object { $_.Key }), $script:S.SurveyMetric))
    $ui.SvMetric.Add_SelectedIndexChanged({
            $script:S.SurveyMetric = (@(Get-SurveyMetrics))[$script:ui.SvMetric.SelectedIndex].Key
            Update-SurveyAll
        })
    $ui.SvColors = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Width = 150; Margin = (New-Pad 0 3 6 0) }
    Set-DarkInput $ui.SvColors
    [void]$ui.SvColors.Items.AddRange(@('Colour-blind safe', 'Red to green'))
    $ui.SvColors.SelectedIndex = $(if ($script:S.SurveyColors -eq 'classic') { 1 } else { 0 })
    $ui.SvColors.Add_SelectedIndexChanged({
            $script:S.SurveyColors = $(if ($script:ui.SvColors.SelectedIndex -eq 1) { 'classic' } else { 'safe' })
            Update-SurveyAll
        })
    $ui.SvFilter = New-Ctl TextBox @{ Width = 170; Margin = (New-Pad 0 3 6 0) }
    Set-DarkInput $ui.SvFilter
    $ui.SvFilter.Add_TextChanged({ $script:SvFilter = $script:ui.SvFilter.Text; Update-SurveyAll })
    $ui.SvTip.SetToolTip($ui.SvFilter, "Limits which access points count for the 'strongest AP' and 'APs heard' metrics.`nSame syntax as the Spectrum filter, e.g. 'ssid:corp band:5' or 'bssid:aa:bb:cc'.`nBlank = every AP heard.")
    $secs = @(2, 3, 5, 10, 15)
    $ui.SvSecs = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Width = 66; Margin = (New-Pad 0 3 6 0) }
    Set-DarkInput $ui.SvSecs
    foreach ($s in $secs) { [void]$ui.SvSecs.Items.Add("$s s") }
    $ui.SvSecs.SelectedIndex = [math]::Max(0, [array]::IndexOf($secs, [int]$script:S.SurveyCaptureSec))
    if ([array]::IndexOf($secs, [int]$script:S.SurveyCaptureSec) -lt 0) { $ui.SvSecs.SelectedIndex = 2 }
    $ui.SvSecs.Add_SelectedIndexChanged({ $script:S.SurveyCaptureSec = @(2, 3, 5, 10, 15)[$script:ui.SvSecs.SelectedIndex] })
    $ui.SvTip.SetToolTip($ui.SvSecs, 'How long to measure at each point. Signal is averaged over this time; longer gives the scan more time to find neighbouring APs.')
    $chk = { param($t, $on) New-Ctl CheckBox @{ Text = $t; Checked = $on; ForeColor = $C.Text; AutoSize = $true; Cursor = 'Hand'; Margin = (New-Pad 8 5 4 0) } }
    $ui.SvScan = & $chk 'Fresh scan at each point' ([bool]$script:S.SurveyScan)
    $ui.SvScan.Add_CheckedChanged({ $script:S.SurveyScan = $script:ui.SvScan.Checked })
    $ui.SvTip.SetToolTip($ui.SvScan, 'Asks the adapter to rescan when you click, so neighbouring APs are current. Scanning briefly takes the radio off your channel, which can cause a short latency spike or lost ping.')
    $ui.SvHeat = & $chk 'Heat map' $true
    $ui.SvHeat.Add_CheckedChanged({ $script:ui.SvMap.Invalidate() })
    $ui.SvPins = & $chk 'Pins' $true
    $ui.SvPins.Add_CheckedChanged({ $script:ui.SvMap.Invalidate() })
    $ui.SvAps = & $chk 'APs (estimated)' $false
    $ui.SvAps.Add_CheckedChanged({ $script:ui.SvMap.Invalidate() })
    $ui.SvTip.SetToolTip($ui.SvAps, "Draws access points as diamonds (amber 2.4 GHz, blue 5 GHz, purple 6 GHz). Windows cannot tell where an AP is, so each is placed at the average of the points that heard it, weighted towards where it was loudest. Treat the spots as a rough guide; more points around an AP make it better.`nWith a pin selected, shows only the APs heard at that pin, with their signal there.`nThe AP filter applies. Without a selection, APs weaker than -80 dBm everywhere are left out.")
    $ui.SvReachLbl = & $lbl 'Reach (% width)' 100
    $ui.SvReach = New-Ctl NumericUpDown @{ Width = 62; Margin = (New-Pad 0 3 6 0) }
    $ui.SvReach.Minimum = 1; $ui.SvReach.Maximum = 1000; $ui.SvReach.Value = 12
    Set-DarkInput $ui.SvReach
    $ui.SvReach.Add_ValueChanged({
            if ($script:SvRebuilding) { return }
            $sv = $script:Sv
            $v = [double]$script:ui.SvReach.Value
            $sv.ReachFrac = [math]::Min(1.0, [math]::Max(0.01, $(if ($sv.UnitPerWidth) { $v / $sv.UnitPerWidth } else { $v / 100.0 })))
            $sv.Dirty = $true
            Save-SurveyIfPath
            Update-SurveyAll
        })
    $ui.SvTip.SetToolTip($ui.SvReach, 'How far from a measured spot the colour is carried before it fades out. Raise it if your points are far apart; lower it so the map does not claim areas you did not measure.')
    $bar2.Controls.AddRange(@((& $lbl 'Show' 40), $ui.SvMetric, (& $lbl 'Colours' 56), $ui.SvColors, (& $lbl 'AP filter' 60), $ui.SvFilter, (& $lbl 'Measure for' 76), $ui.SvSecs, $ui.SvScan, $ui.SvHeat, $ui.SvPins, $ui.SvAps, $ui.SvReachLbl, $ui.SvReach))

    # Info line
    $ui.SvInfo = New-Lbl '' $script:Fonts.Body $C.Muted @{ Dock = 'Fill'; TextAlign = 'MiddleLeft'; BackColor = $C.Panel }
    $infoBar = New-Ctl Panel @{ Dock = 'Top'; Height = 26; BackColor = $C.Panel; Padding = (New-Pad 12 0 12 0) }
    $infoBar.Controls.Add($ui.SvInfo)

    # Points table (bottom)
    $ui.SvList = New-Ctl ListView @{ Dock = 'Fill'; MultiSelect = $false }
    Set-DarkListView $ui.SvList
    $lvW = @(('#', 36), ('Time', 66), ('SSID', 130), ('BSSID', 120), ('Ch', 40), ('Signal (dBm)', 86), ('Best AP (dBm)', 96), ('APs ≥ threshold', 100), ('Util', 50), ('Ping', 70), ('Loss', 56), ('Rx (Mbps)', 76), ('Note', 160))
    foreach ($cd in $lvW) { [void]$ui.SvList.Columns.Add($cd[0], $cd[1]) }
    $ui.SvList.Add_SelectedIndexChanged({
            if ($script:SvRebuilding) { return }
            $lv = $script:ui.SvList
            $script:SvSel = $(if ($lv.SelectedItems.Count -gt 0) { [int]$lv.SelectedItems[0].Tag } else { -1 })
            Update-SurveyApList
            $script:ui.SvMap.Invalidate()
        })
    $ui.SvList.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Delete') { Remove-SurveySelected; $e.Handled = $true } })

    # Dock order: Fill first, then edge controls (last added is outermost)
    # Nearby APs for the selected point (right of the points table)
    $ui.SvApList = New-Ctl ListView @{ Dock = 'Fill'; MultiSelect = $false }
    Set-DarkListView $ui.SvApList
    foreach ($cd in @(('SSID', 130), ('BSSID', 120), ('Band', 60), ('Ch', 40), ('Width', 56), ('dBm', 50), ('Util', 50))) { [void]$ui.SvApList.Columns.Add($cd[0], $cd[1]) }
    $ui.SvApTitle = New-Lbl '' $script:Fonts.Body $C.Muted @{ Dock = 'Top'; Height = 22; TextAlign = 'MiddleLeft'; BackColor = $C.Panel }
    $apBox = New-Ctl Panel @{ Dock = 'Right'; Width = 560; BackColor = $C.Panel }
    $apBox.Controls.AddRange(@($ui.SvApList, $ui.SvApTitle))
    $botSplit = New-Ctl Splitter @{ Dock = 'Right'; Width = 6; BackColor = $C.Border; MinExtra = 300; MinSize = 200 }
    $bot = New-Ctl Panel @{ Dock = 'Bottom'; Height = 160; BackColor = $C.Panel }
    $bot.Controls.AddRange(@($ui.SvList, $botSplit, $apBox))
    Update-SurveyApList

    $ui.SvBot = $bot
    $Page.Controls.AddRange(@($map, $infoBar, $bar2, $bar1, $bot))

    $script:SvTimer = New-Object System.Windows.Forms.Timer; $script:SvTimer.Interval = 250
    $script:SvTimer.Add_Tick({ try { Invoke-SurveyTick } catch { $script:SvTimer.Stop(); $script:SvCap = $null; Set-SurveyInfo "Measurement failed: $($_.Exception.Message)" $true } })

    # Buttons
    $ui.SvLoad.Add_Click({
            try {
                if (-not (Confirm-SurveyDiscard 'before loading another floor plan')) { return }
                $p = Select-SurveyImage
                if ($p) { Open-SurveyImage $p }
            } catch { Set-SurveyInfo "Could not load that image: $($_.Exception.Message)" $true }
        })
    $ui.SvOpen.Add_Click({
            try {
                if (-not (Confirm-SurveyDiscard 'before opening another survey')) { return }
                $dir = Get-SurveyFolder
                $d = New-Object System.Windows.Forms.OpenFileDialog
                $d.Title = 'Open survey'; $d.Filter = 'WLANMon survey (*.json)|*.json'
                if (Test-Path -LiteralPath $dir) { $d.InitialDirectory = $dir }
                if ($d.ShowDialog($script:ui.Form) -eq [System.Windows.Forms.DialogResult]::OK) { Open-SurveyFile $d.FileName }
            } catch { Set-SurveyInfo "Could not open that survey: $($_.Exception.Message)" $true }
        })
    $ui.SvSave.Add_Click({ [void](Save-SurveyAs) })
    $ui.SvExport.Add_Click({
            try {
                if (-not $script:Sv.Bmp) { Set-SurveyInfo 'Load a floor plan first.' $true; return }
                $d = New-Object System.Windows.Forms.SaveFileDialog
                $d.Title = 'Export heat map'; $d.Filter = 'PNG image (*.png)|*.png'; $d.DefaultExt = 'png'
                $d.FileName = $(if ($script:Sv.Path) { [IO.Path]::GetFileNameWithoutExtension($script:Sv.Path) + ' heat map.png' } else { 'Survey heat map.png' })
                if ($d.ShowDialog($script:ui.Form) -ne [System.Windows.Forms.DialogResult]::OK) { return }
                Export-SurveyPng $d.FileName
                Set-SurveyInfo "Exported $($d.FileName)" $false
            } catch { Set-SurveyInfo "Export failed: $($_.Exception.Message)" $true }
        })
    $ui.SvScale.Add_Click({
            if (-not $script:Sv.Bmp) { Set-SurveyInfo 'Load a floor plan first.' $true; return }
            if ($script:SvMode -eq 'scale') {
                $script:SvMode = 'sample'; $script:SvScalePts.Clear(); $script:ui.SvScale.Text = 'Set scale'
                Update-SurveyInfo
            } else {
                $script:SvMode = 'scale'; $script:SvScalePts.Clear(); $script:ui.SvScale.Text = 'Cancel scale'
                Set-SurveyInfo 'Click one end of a distance you know (a wall length, door to door), then the other end.' $false
            }
            $script:ui.SvMap.Invalidate()
        })
    $ui.SvDelete.Add_Click({ Remove-SurveySelected })
    $ui.SvClear.Add_Click({
            $sv = $script:Sv
            if ($sv.Points.Count -eq 0) { return }
            if ([System.Windows.Forms.MessageBox]::Show("Delete all $($sv.Points.Count) measured points from this survey?", 'WLANMon survey', 'YesNo', 'Warning') -ne [System.Windows.Forms.DialogResult]::Yes) { return }
            $sv.Points.Clear(); $script:SvSel = -1; $sv.Dirty = $true
            Save-SurveyIfPath
            Update-SurveyAll
        })
    Update-SurveyInfo
}

# --------------------------------------------------------------------------------------
# Headless mode (-Headless): same monitoring and logging, no window
# --------------------------------------------------------------------------------------
function Update-WlanHeadless {
    param([string]$IfName)
    $now = [datetime]::Now
    # Get-WlanInterfaces returns a List; do not wrap it in @() (that nests the list)
    try { $ifs = Get-WlanInterfaces } catch { Set-StatusText "netsh failed: $($_.Exception.Message)" $true; return }
    $h = $null
    if ($ifs.Count -gt 0) {
        if ($IfName) { $h = $ifs | Where-Object { (Get-Field $_ @('Name')) -eq $IfName } | Select-Object -First 1 }
        if (-not $h) { $h = $ifs[0] }
    }
    if (-not $h) { $script:Wlan = $null; return }
    $st = ConvertTo-WlanState $h
    Set-LiveSignal $st
    $script:Wlan = $st
    $script:CurrentGuid = $st.Guid.Trim('{', '}')
    if (Sync-DnsTargets) { Set-StatusText ("Ping targets: " + ((@($script:Targets | Where-Object { $_.Enabled } | ForEach-Object { "$($_.Name)" })) -join ', ')) }

    if ($st.Connected -and $st.Bssid) {
        if ($script:LastBssid -and ($script:LastBssid -ine $st.Bssid)) {
            Set-StatusText "Roam: $($script:LastBssid) -> $($st.Bssid)  (Ch $($st.Channel))"
        }
        $script:LastBssid = $st.Bssid
    }
    if ($script:WlanLog) {
        try {
            $script:WlanLog.WriteLine((Join-Csv @($now, $st.Name, $st.Description, $st.Guid, $st.Mac, $st.State, $st.Ssid, $st.Bssid, $st.NetworkType, $st.RadioType, $st.Auth, $st.Cipher, $st.Mode, $st.Band, $st.Channel, $st.RxMbps, $st.TxMbps, $st.SignalPct, $st.EstDbm, $(if ($st.DbmReal) { 'measured' } else { 'estimated' }), $st.Profile)))
            $script:LogRows++
        } catch { Set-StatusText "Log write failed: $($_.Exception.Message)" $true }
    }
    try { Update-Airtime } catch { Set-StatusText "Airtime error: $($_.Exception.Message)" $true }
}

function Start-Headless {
    param([int]$Minutes, [string]$Folder, [string]$IfName)
    $script:ui = $null
    $script:S = Import-Settings
    if ($Folder) { $script:S.LogFolder = $Folder }
    foreach ($t in $script:S.Targets) { [void](Add-PingTarget -Name $t.Name -HostName $t.Host) }
    for ($i = 0; $i -lt $script:S.Targets.Count -and $i -lt $script:Targets.Count; $i++) { $script:Targets[$i].Enabled = [bool]$script:S.Targets[$i].Enabled }

    try { Open-Logs } catch { Write-Error "Cannot open log files in '$($script:S.LogFolder)': $($_.Exception.Message)"; return }
    $script:Running = $true
    $script:LogRows = 0
    $started = [datetime]::Now
    $end = $(if ($Minutes -gt 0) { $started.AddMinutes($Minutes) } else { [datetime]::MaxValue })
    # Read the adapter once up front so the automatic DNS targets exist before we print the target list
    try { Update-WlanHeadless -IfName $IfName } catch { Set-StatusText "WLAN update error: $($_.Exception.Message)" $true }
    Write-Host "WLANMon $($script:AppVersion) running headless. Press Ctrl+C to stop$(if ($Minutes -gt 0) { " (or wait $Minutes min)" })."
    Write-Host "  WLAN log:    $($script:WlanLogPath)"
    Write-Host "  Ping log:    $($script:PingLogPath)"
    Write-Host "  Airtime log: $($script:AirLogPath)"
    Write-Host "  Targets:     $((@($script:Targets | Where-Object { $_.Enabled } | ForEach-Object { $_.Name })) -join ', ')"

    $nextWlan = [datetime]::Now.AddSeconds(1)
    $nextSummary = $started.AddSeconds(60)
    try {
        while ([datetime]::Now -lt $end) {
            $now = [datetime]::Now
            try { Invoke-PingTick } catch { Set-StatusText "Ping error: $($_.Exception.Message)" $true }
            if ($now -ge $nextWlan) {
                $nextWlan = $now.AddSeconds(1)
                try { Update-WlanHeadless -IfName $IfName } catch { Set-StatusText "WLAN update error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
            }
            if ($now -ge $nextSummary) {
                $nextSummary = $now.AddSeconds(60)
                $parts = foreach ($t in $script:Targets) {
                    if (-not $t.Enabled) { continue }
                    $s = Get-TargetStats $t $now.AddMinutes(-1)
                    $avg = $(if ($null -ne $s.Avg) { '{0:0.#} ms' -f $s.Avg } else { '-' })
                    '{0} {1}, {2:0.#}% loss' -f $t.Name, $avg, $(if ($null -ne $s.LossPc) { $s.LossPc } else { 0 })
                }
                $air = $(if ($script:AirLast) { "  |  airtime: util $(if ($null -ne $script:AirLast.Util) { "$($script:AirLast.Util)%" } else { '-' }), clients $(if ($null -ne $script:AirLast.Stations) { $script:AirLast.Stations } else { '-' })" } else { '' })
                Set-StatusText ("last 1 min: " + ($parts -join '  |  ') + $air + "  |  $($script:LogRows) WLAN rows")
            }
            Start-Sleep -Milliseconds 250
        }
    } finally {
        $script:Running = $false
        Close-Logs
        foreach ($t in $script:Targets.ToArray()) { Remove-TargetObject $t }
        Write-Host "Stopped after $([int]([datetime]::Now - $started).TotalMinutes) min; logs closed."
    }
}

# --------------------------------------------------------------------------------------
# Go
# --------------------------------------------------------------------------------------
if ($Headless) {
    Start-Headless -Minutes $Minutes -Folder $LogFolder -IfName $Interface
    return
}
Build-UI
$prevCtrlC = $null
try { $prevCtrlC = [Console]::TreatControlCAsInput; [Console]::TreatControlCAsInput = $true } catch { }
try {
    [void]$script:ui.Form.ShowDialog()
} finally {
    try { if ($null -ne $prevCtrlC) { [Console]::TreatControlCAsInput = $prevCtrlC } } catch { }
}
