"""Read-only facts about this PC for Copilot. Commands are fixed here; Copilot only picks a topic name."""

import ctypes
import json
import os
import re
import subprocess
import time
from pathlib import Path

import pygetwindow

_LIMIT = 3000
# ponytail: one JSON line per task, read back whole; fine for thousands of tasks. Upgrade path is trimming old lines.
HISTORY = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "CoPilotComputerUse" / "history.jsonl"
SHORTCUTS = HISTORY.with_name("shortcuts.jsonl")
# Screen positions change between runs, and these only observe; neither is worth replaying.
_NOT_SHORTCUT = {"click", "double_click", "right_click", "move", "drag", "scroll", "look", "focus_info", "say", "ask",
                 "done"}

_NOW = r"""
"Time: $((Get-Date).ToString('dddd yyyy-MM-dd HH:mm'))"
try { $o = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { $o = $null }
if ($o) {
  $items = $o.GetNamespace('MAPI').GetDefaultFolder(9).Items; $items.IncludeRecurrences = $true; $items.Sort('[Start]')
  $now = Get-Date; $current = @(); $next = $null
  $until = $now.Date.AddDays(14)
  foreach ($m in $items.Restrict("[End] > '$($now.ToString('g'))' AND [Start] < '$($until.ToString('g'))'")) {
    if ($m.AllDayEvent) { continue }
    if ($m.Start -le $now) { $current += $m } elseif (-not $next) { $next = $m; break } }
  if ($current) { $current | ForEach-Object { "Meeting now: {0} ({1:HH:mm}-{2:HH:mm})" -f $_.Subject, $_.Start, $_.End } } else { "Meeting now: none" }
  if ($next) { "Next meeting: {0} at {1:ddd HH:mm} (in {2:N0} min)" -f $next.Subject, $next.Start, ($next.Start - $now).TotalMinutes } else { "Next meeting: none in the next 14 days" }
} else { "Calendar: classic Outlook is not running" }
"Recently opened files:"
Get-ChildItem "$env:APPDATA\Microsoft\Windows\Recent" -Filter *.lnk -ErrorAction SilentlyContinue |
  Where-Object { $_.BaseName -notlike 'ms-*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 10 |
  ForEach-Object { "  {0:MM-dd HH:mm} {1}" -f $_.LastWriteTime, $_.BaseName }
"""


def record_history(task, answer, seconds):
    try:
        HISTORY.parent.mkdir(parents=True, exist_ok=True)
        entry = {"at": time.strftime("%Y-%m-%d %H:%M"), "task": task[:500], "answer": str(answer)[:800],
                 "seconds": round(seconds)}
        with HISTORY.open("a", encoding="utf-8") as file:
            file.write(json.dumps(entry, ensure_ascii=False) + "\n")
    except OSError:
        pass


def recent_history(count):
    try:
        lines = HISTORY.read_text(encoding="utf-8").splitlines()[-count:]
    except OSError:
        return ""
    out = []
    for line in lines:
        try:
            entry = json.loads(line)
        except ValueError:
            continue
        answer = " ".join(entry.get("answer", "").split())
        out.append(f"- {entry.get('at')}: {entry.get('task')} -> {answer[:300]}")
    return "\n".join(out)


def _words(text):
    return {w for w in re.findall(r"[a-z0-9]{3,}", str(text or "").lower())}


def record_shortcut(task, steps):
    steps = [s for s in steps if s.get("action") not in _NOT_SHORTCUT][:12]
    if not steps:
        return
    try:
        SHORTCUTS.parent.mkdir(parents=True, exist_ok=True)
        with SHORTCUTS.open("a", encoding="utf-8") as file:
            file.write(json.dumps({"task": task[:300], "steps": steps}, ensure_ascii=False) + "\n")
    except OSError:
        pass


def find_shortcuts(task, n=2):
    """Newest saved shortcuts for a similar task.

    ponytail: word-overlap match; upgrade to embeddings if it picks wrong shortcuts.
    """
    wanted = _words(task)
    if not wanted:
        return []
    try:
        lines = SHORTCUTS.read_text(encoding="utf-8").splitlines()[-500:]
    except OSError:
        return []
    found, seen = [], set()
    for line in reversed(lines):
        try:
            entry = json.loads(line)
        except ValueError:
            continue
        words = _words(entry.get("task"))
        key = entry.get("task", "").lower()
        if not words or key in seen:
            continue
        if len(wanted & words) / len(wanted | words) >= 0.5:
            seen.add(key)
            found.append(entry)
            if len(found) >= n:
                break
    return found


def _front_windows(count=3):
    """Top visible windows in z-order, skipping this app's own windows and its hidden browser."""
    import desktop
    user32, me = ctypes.windll.user32, os.getpid()
    screens, found = desktop.monitors(), []
    for window in pygetwindow.getAllWindows():
        pid = ctypes.c_ulong()
        user32.GetWindowThreadProcessId(window._hWnd, ctypes.byref(pid))
        title = window.title.strip()
        if (not title or not window.visible or window.isMinimized or pid.value == me
                or "Chrome for Testing" in title
                or title in ("Copilot Assistant", "Co-opilot", "Developer log", "Program Manager", "Windows Input Experience")):
            continue
        number = desktop.window_monitor(window, screens)
        if number:
            found.append(f"  {title}  [monitor {number}]")
        if len(found) >= count:
            break
    return found

_COMMANDS = {
    "system": r"""
$os = Get-CimInstance Win32_OperatingSystem; $cs = Get-CimInstance Win32_ComputerSystem
$cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
$up = (Get-Date) - $os.LastBootUpTime
"Computer: $env:COMPUTERNAME  User: $env:USERDOMAIN\$env:USERNAME"
"OS: $($os.Caption) $($os.Version) build $($os.BuildNumber)"
"Model: $($cs.Manufacturer) $($cs.Model)"
"CPU: $($cpu.Name)  load $($cpu.LoadPercentage)%"
"RAM: {0:N1} GB free of {1:N1} GB" -f ($os.FreePhysicalMemory/1MB), ($os.TotalVisibleMemorySize/1MB)
"Uptime: {0}d {1}h {2}m" -f $up.Days, $up.Hours, $up.Minutes
""",
    "disks": r"""
Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" | ForEach-Object {
  "{0} {1:N1} GB free of {2:N1} GB ({3:N0}% free)" -f $_.DeviceID, ($_.FreeSpace/1GB), ($_.Size/1GB), (100*$_.FreeSpace/[math]::Max($_.Size,1)) }
"Temp folder: {0:N1} GB" -f ((Get-ChildItem $env:TEMP -Recurse -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum / 1GB)
"Downloads folder: {0:N1} GB" -f ((Get-ChildItem "$env:USERPROFILE\Downloads" -Recurse -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum / 1GB)
""",
    "processes": r"""
$cores = [Environment]::ProcessorCount
"CPU right now (% of whole PC):"
Get-CimInstance Win32_PerfFormattedData_PerfProc_Process |
  Where-Object { $_.Name -notin '_Total','Idle' -and $_.PercentProcessorTime -gt 0 } |
  Sort-Object PercentProcessorTime -Descending | Select-Object -First 8 |
  ForEach-Object { "{0,-28} {1,5:N1} %" -f $_.Name, ($_.PercentProcessorTime / $cores) }
"Top by memory:"
Get-Process | Sort-Object WorkingSet64 -Descending | Select-Object -First 12 |
  ForEach-Object { "{0,-28} {1,8:N0} MB  cpu {2,8:N1}s" -f $_.ProcessName, ($_.WorkingSet64/1MB), $_.CPU }
"Top by CPU time:"
Get-Process | Sort-Object CPU -Descending | Select-Object -First 8 |
  ForEach-Object { "{0,-28} cpu {1,8:N1}s" -f $_.ProcessName, $_.CPU }
""",
    "network": r"""
Get-NetAdapter -Physical -ErrorAction SilentlyContinue | ForEach-Object { "Adapter {0} ({1}): {2} {3}" -f $_.Name, $_.InterfaceDescription, $_.Status, $_.LinkSpeed }
Get-NetIPConfiguration | Where-Object { $_.IPv4Address -and $_.NetAdapter.Status -eq 'Up' } | ForEach-Object {
  $ip = $_.IPv4Address.IPAddress -join ','
  "{0}: {1} gateway {2} dns {3} dhcp {4}" -f $_.InterfaceAlias, $ip,
    ($_.IPv4DefaultGateway.NextHop -join ','), ($_.DNSServer.ServerAddresses -join ','), $_.NetIPv4Interface.Dhcp
  if ($ip -like '169.254.*') { "  $($_.InterfaceAlias) has a 169.254 address: it got no address from the router (DHCP)." }
  foreach ($gw in $_.IPv4DefaultGateway.NextHop | Where-Object { $_ -ne '0.0.0.0' }) {
    $null = ping.exe -n 1 -w 1000 $gw; "  Router $gw answers: $($LASTEXITCODE -eq 0)" } }
"Airplane mode / radios: see ms-settings:network-airplanemode"
$null = ping.exe -n 1 -w 1500 8.8.8.8
"Internet ping 8.8.8.8: $($LASTEXITCODE -eq 0)"
try { $null = Resolve-DnsName login.microsoftonline.com -ErrorAction Stop; "DNS login.microsoftonline.com: ok" } catch { "DNS login.microsoftonline.com: failed" }
""",
    "services": r"""
"Automatic services not running:"
Get-CimInstance Win32_Service -Filter "StartMode='Auto' AND State<>'Running'" |
  Select-Object -First 25 | ForEach-Object { "{0} ({1}) {2}" -f $_.Name, $_.DisplayName, $_.State }
""",
    "events": r"""
$since = (Get-Date).AddHours(-24)
foreach ($log in 'System','Application') {
  "== $log errors, last 24h =="
  Get-WinEvent -FilterHashtable @{LogName=$log; Level=1,2; StartTime=$since} -MaxEvents 10 -ErrorAction SilentlyContinue |
    ForEach-Object { "{0:MM-dd HH:mm} {1}: {2}" -f $_.TimeCreated, $_.ProviderName, (($_.Message -split "`n")[0]) }
}
""",
    "apps": r"""
$keys = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
Get-ItemProperty $keys -ErrorAction SilentlyContinue | Where-Object DisplayName |
  Sort-Object DisplayName -Unique | ForEach-Object { "$($_.DisplayName) $($_.DisplayVersion)" }
""",
    "startup": r"""
"Startup apps:"
Get-CimInstance Win32_StartupCommand | ForEach-Object { "{0}  [{1}]" -f $_.Name, $_.Location }
""",
    "battery": r"""
$b = Get-CimInstance Win32_Battery
if (-not $b) { "No battery (desktop or docked without battery info)" } else {
  $b | ForEach-Object { "Battery: $($_.EstimatedChargeRemaining)% status $($_.BatteryStatus) (1=discharging, 2=on AC)" } }
$plan = (powercfg /getactivescheme) -replace '.*\((.*)\).*','$1'
"Power plan: $plan"
""",
    "updates": r"""
"Last installed updates:"
Get-HotFix | Sort-Object InstalledOn -Descending | Select-Object -First 10 |
  ForEach-Object { "{0} {1:yyyy-MM-dd} {2}" -f $_.HotFixID, $_.InstalledOn, $_.Description }
$pending = Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
"Restart pending for updates: $pending"
""",
    "audio": r"""
"Sound hardware:"
Get-CimInstance Win32_SoundDevice | ForEach-Object { "  {0}  status {1}" -f $_.Name, $_.Status }
"Speakers and microphones (endpoints):"
Get-PnpDevice -Class AudioEndpoint -PresentOnly -ErrorAction SilentlyContinue |
  ForEach-Object { "  {0}  {1}" -f $_.FriendlyName, $_.Status }
$svc = Get-Service Audiosrv, AudioEndpointBuilder, bthserv -ErrorAction SilentlyContinue
$svc | ForEach-Object { "Service $($_.Name): $($_.Status)" }
"Bluetooth devices (paired):"
Get-PnpDevice -Class Bluetooth -ErrorAction SilentlyContinue |
  Where-Object FriendlyName -notmatch 'Enumerator|RFCOMM|LE Generic|Microsoft Bluetooth|Transport|Device Identification' |
  Sort-Object FriendlyName -Unique | ForEach-Object { "  {0}  {1}" -f $_.FriendlyName, $(if ($_.Present) { $_.Status } else { 'not connected' }) }
""",
    "cameras": r"""
"Cameras:"
Get-PnpDevice -Class Camera, Image -PresentOnly -ErrorAction SilentlyContinue |
  ForEach-Object { "  {0}  {1}" -f $_.FriendlyName, $_.Status }
foreach ($cap in 'webcam', 'microphone') {
  $user = "HKCU:\Software\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore\$cap"
  $machine = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore\$cap"
  "$cap privacy: device $((Get-ItemProperty $machine -ErrorAction SilentlyContinue).Value), user $((Get-ItemProperty $user -ErrorAction SilentlyContinue).Value)"
  "Apps using the $cap right now:"
  Get-ChildItem $user -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
    $p = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
    if ($p.LastUsedTimeStart -and $p.LastUsedTimeStop -eq 0) { "  " + ($_.PSChildName -replace '#', '\') } }
}
""",
    "outlook": r"""
"Running: classic Outlook $([bool](Get-Process OUTLOOK -ErrorAction SilentlyContinue)), new Outlook $([bool](Get-Process olk -ErrorAction SilentlyContinue))"
Get-ChildItem "$env:LOCALAPPDATA\Microsoft\Outlook" -Filter *.ost -ErrorAction SilentlyContinue |
  ForEach-Object { "Mailbox cache {0}: {1:N1} GB, updated {2:yyyy-MM-dd HH:mm}" -f $_.Name, ($_.Length / 1GB), $_.LastWriteTime }
"Windows Search service (Outlook search): $((Get-Service WSearch -ErrorAction SilentlyContinue).Status)"
try { $o = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { $o = $null }
if (-not $o) { "Classic Outlook is not running here (new Outlook has no local API). Read Outlook on screen instead."; return }
$ns = $o.GetNamespace('MAPI'); $inbox = $ns.GetDefaultFolder(6)
"Work Offline: $($ns.Offline); Exchange connection mode $($ns.ExchangeConnectionMode) (700 = online cached, 400/500 = offline or disconnected)"
"Outbox (stuck unsent): $($ns.GetDefaultFolder(4).Items.Count)"
"Unread in Inbox: $($inbox.UnReadItemCount)"
"Latest unread:"
$all = $inbox.Items; $all.Sort('[ReceivedTime]', $true); $unread = $all.Restrict('[UnRead] = True')
for ($i = 1; $i -le [math]::Min(8, $unread.Count); $i++) {
  $m = $unread.Item($i); "  {0:MM-dd HH:mm} {1}: {2}" -f $m.ReceivedTime, $m.SenderName, $m.Subject }
"Today's meetings:"
$items = $ns.GetDefaultFolder(9).Items; $items.IncludeRecurrences = $true; $items.Sort('[Start]')
$day = (Get-Date).Date
$items.Restrict("[Start] >= '$($day.ToString('g'))' AND [Start] < '$($day.AddDays(1).ToString('g'))'") |
  ForEach-Object { "  {0:HH:mm}-{1:HH:mm} {2} ({3})" -f $_.Start, $_.End, $_.Subject, $_.Location }
""",
    "teams": r"""
$p = @(Get-Process ms-teams, Teams -ErrorAction SilentlyContinue)
if (-not $p) { "Teams is not running" } else {
  "Teams running: {0} processes, {1:N0} MB RAM, {2:N0}s CPU" -f $p.Count, (($p | Measure-Object WorkingSet64 -Sum).Sum / 1MB), (($p | Measure-Object CPU -Sum).Sum) }
$pkg = Get-AppxPackage MSTeams -ErrorAction SilentlyContinue
if ($pkg) { "New Teams version $($pkg.Version)" }
$cache = "$env:LOCALAPPDATA\Packages\MSTeams_8wekyb3d8bbwe\LocalCache"
if (Test-Path $cache) { "Cache size: {0:N0} MB" -f ((Get-ChildItem $cache -Recurse -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum / 1MB) }
"Classic Teams installed: $(Test-Path "$env:LOCALAPPDATA\Microsoft\Teams\current\Teams.exe")"
"Use inspect cameras to see whether Teams is using the camera or microphone right now."
""",
    "printers": r"""
"Print Spooler: $((Get-Service Spooler -ErrorAction SilentlyContinue).Status)"
"Windows manages the default printer: $((Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows' -ErrorAction SilentlyContinue).LegacyDefaultPrinterMode -ne 1)"
Get-CimInstance Win32_Printer | ForEach-Object {
  $jobs = @(Get-PrintJob -PrinterName $_.Name -ErrorAction SilentlyContinue)
  "{0}{1}  status {2}  port {3}  jobs {4}{5}" -f $_.Name, $(if ($_.Default) {' (default)'} else {''}), $_.PrinterStatus, $_.PortName, $jobs.Count,
    $(if ($jobs | Where-Object JobStatus -match 'Error|Blocked|Paused') { ' (a job is stuck)' } else { '' }) }
""",
    "office": r"""
$od = Get-Process OneDrive -ErrorAction SilentlyContinue
"OneDrive running: $([bool]$od)"
Get-ChildItem 'HKCU:\Software\Microsoft\OneDrive\Accounts' -ErrorAction SilentlyContinue | ForEach-Object {
  $p = Get-ItemProperty $_.PSPath
  if ($p.UserEmail) { "OneDrive account $($_.PSChildName): $($p.UserEmail), folder $($p.UserFolder), exists $(Test-Path $p.UserFolder)" } }
$kf = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -ErrorAction SilentlyContinue
"Desktop folder: $($kf.Desktop); Documents: $($kf.Personal)"
$c = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
if ($c) { "Microsoft 365 apps $($c.VersionToReport) ($($c.ProductReleaseIds)), updates enabled $($c.UpdatesEnabled -ne 'False')" } else { "Microsoft 365 apps (Click-to-Run) not found" }
$id = Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity' -ErrorAction SilentlyContinue
"Office signed in as: $(if ($id.ADUserName) { $id.ADUserName } else { 'unknown' })"
"Office apps open: $((Get-Process WINWORD, EXCEL, POWERPNT, ONENOTE, MSACCESS -ErrorAction SilentlyContinue | Select-Object -ExpandProperty ProcessName -Unique) -join ', ')"
""",
    "drives": r"""
"Mapped drives:"
Get-SmbMapping -ErrorAction SilentlyContinue | ForEach-Object { "  {0} -> {1}  {2}" -f $_.LocalPath, $_.RemotePath, $_.Status }
Get-ChildItem HKCU:\Network -ErrorAction SilentlyContinue | ForEach-Object { "  saved {0}: -> {1}" -f $_.PSChildName, (Get-ItemProperty $_.PSPath).RemotePath }
Get-PSDrive -PSProvider FileSystem | Where-Object DisplayRoot | ForEach-Object { "  {0}: -> {1}" -f $_.Name, $_.DisplayRoot }
"Network locations and shortcuts:"
Get-ChildItem "$env:APPDATA\Microsoft\Windows\Network Shortcuts" -ErrorAction SilentlyContinue | ForEach-Object { "  $($_.Name)" }
"Internal shares need the office network or GlobalProtect: VPN tunnel $((Get-ItemProperty 'HKLM:\SOFTWARE\Palo Alto Networks\GlobalProtect\DEM' -ErrorAction SilentlyContinue).'tunnel-status')"
""",
    "security": r"""
dsregcmd /status 2>$null | Select-String 'AzureAdJoined|DomainJoined|TenantName|AzureAdPrt |WorkplaceJoined' | ForEach-Object { $_.Line.Trim() }
"MDM (Intune) enrolled: $([bool](Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Enrollments' -ErrorAction SilentlyContinue | Where-Object { (Get-ItemProperty $_.PSPath).ProviderID -eq 'MS DM Server' }))"
$bl = (New-Object -ComObject Shell.Application).NameSpace('C:').Self.ExtendedProperty('System.Volume.BitLockerProtection')
"BitLocker on C: $(switch ($bl) { 1 {'on'} 3 {'on'} 2 {'off'} 5 {'suspended'} default {"unknown ($bl)"} })"
"Certificates (yours) expiring within 30 days:"
Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.NotAfter -lt (Get-Date).AddDays(30) } |
  ForEach-Object { "  {0} {1:yyyy-MM-dd}" -f $_.Subject.Substring(0, [Math]::Min(70, $_.Subject.Length)), $_.NotAfter }
"Entrust Digital ID (eecwatch, eekas, eesystry) running: $([bool](Get-Process eecwatch, eekas, eesystry -ErrorAction SilentlyContinue))"
try {
  $r = Invoke-WebRequest https://login.microsoftonline.com -Method Head -UseBasicParsing -TimeoutSec 5
  $skew = ((Get-Date).ToUniversalTime() - [datetime]::Parse($r.Headers.Date).ToUniversalTime()).TotalSeconds
  "Clock is off by {0:N0} s (more than 300 s breaks sign-in); time zone {1}" -f $skew, (Get-TimeZone).Id
} catch { "Clock check failed (offline?); time zone $((Get-TimeZone).Id)" }
""",
    "vpn": r"""
$g = 'HKLM:\SOFTWARE\Palo Alto Networks\GlobalProtect'; $dir = 'C:\Program Files\Palo Alto Networks\GlobalProtect'
$setup = Get-ItemProperty "$g\PanSetup" -ErrorAction SilentlyContinue
if (-not $setup) { "GlobalProtect is not installed on this PC."; return }
"GlobalProtect $($setup.CurrentVersion), portal $($setup.Portal)"
$svc = Get-Service PanGPS -ErrorAction SilentlyContinue
"Service PanGPS: $(if ($svc) { "$($svc.Status), start $($svc.StartType)" } else { 'missing' }); app PanGPA running: $([bool](Get-Process PanGPA -ErrorAction SilentlyContinue))"
$on = foreach ($k in 'HKCU:', 'HKLM:') {
  $v = (Get-ItemProperty "$k\Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run" -ErrorAction SilentlyContinue).GlobalProtect
  if ($v) { if ($v[0] % 2) { 'Off' } else { 'On' } } }
"Startup apps 'GlobalProtect client': $(if ($on) { $on -join ',' } else { 'On (default)' }) (the PanGPS service also starts the app)"
$vpns = @(Get-VpnConnection -ErrorAction SilentlyContinue) + @(Get-VpnConnection -AllUserConnection -ErrorAction SilentlyContinue)
"Windows VPN profiles (Settings > VPN): $(if ($vpns) { ($vpns | ForEach-Object { "$($_.Name) [$($_.ConnectionStatus)]" }) -join '; ' } else { 'none' })"
$is = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
"Proxy: manual $(if ($is.ProxyEnable) { "on $($is.ProxyServer)" } else { 'off' }), auto-detect $([bool]$is.AutoDetect), setup script $(if ($is.AutoConfigURL) { $is.AutoConfigURL } else { 'none' })"
if ($is.AutoConfigURL -match '^https?://([^/:]+)(?::(\d+))?') {
  $c = New-Object Net.Sockets.TcpClient
  try { $pac = $c.ConnectAsync($matches[1], $(if ($matches[2]) { [int]$matches[2] } else { 80 })).Wait(2000) } catch { $pac = $false } finally { $c.Close() }
  "Proxy setup script reachable: $pac (unreachable off the office network without the VPN is normal)" }
$dem = Get-ItemProperty "$g\DEM" -ErrorAction SilentlyContinue
"Tunnel: $($dem.'tunnel-status'), $($dem.'tunnel-ip'), gateway $($dem.'gateway-location')"
$pre = Get-ItemProperty "$g\PanSetup\PreLogonState" -ErrorAction SilentlyContinue
if ($pre) { "Pre-logon: state $($pre.LogonState), gateway $($pre.ConnectedGateway)" }
$a = Get-NetAdapter | Where-Object InterfaceDescription -match 'PANGP' | Select-Object -First 1
if ($a) { "VPN adapter: $($a.Status), MTU $((Get-NetIPInterface -InterfaceIndex $a.ifIndex -AddressFamily IPv4 -ErrorAction SilentlyContinue).NlMtu)" }
Get-NetAdapter | Where-Object { $_.Status -eq 'Up' -and $_.InterfaceDescription -notmatch 'PANGP|Virtual|Hyper-V' } |
  ForEach-Object { "Network: $($_.Name) ($($_.InterfaceDescription)) $($_.LinkSpeed)" }
$null = ping.exe -n 1 -w 1500 8.8.8.8
"Internet ping 8.8.8.8: $($LASTEXITCODE -eq 0)"
$tcp = New-Object Net.Sockets.TcpClient
try { $ok = $tcp.ConnectAsync($setup.Portal, 443).Wait(3000) } catch { $ok = $false } finally { $tcp.Close() }
"Portal reachable on 443: $ok"
foreach ($h in 'www.ewrs.gov.on.ca', 'intra.ontario.ca') {
  try { $ip = (Resolve-DnsName $h -DnsOnly -ErrorAction Stop | Where-Object IPAddress | Select-Object -First 1).IPAddress; "DNS $h -> $ip" }
  catch { "DNS $h failed" } }
"(www.ewrs.gov.on.ca resolving to 10.x means the VPN's internal DNS works.)"
$log = "$dir\pan_gp_event.log"
if (Test-Path $log) {
  $hour = (Get-Date).AddHours(-1)
  $lines = Get-Content $log -Tail 3000 | Where-Object { $_ -match '^\d\d/\d\d/\d{4} \d\d:\d\d' }
  $drops = @($lines | Where-Object { $_ -match 'Tunnel is down' -and
    [datetime]::ParseExact($_.Substring(0, 16), 'MM/dd/yyyy HH:mm', $null) -gt $hour }).Count
  "Tunnel drops in the last hour: $drops"
  "Recent VPN events:"
  $lines | Where-Object { $_ -match 'Tunnel is|uthenticat|rror|fail|onnected|Gateway .*:' -and $_ -notmatch 'No change for gateway route' } |
    Select-Object -Last 6 | ForEach-Object { "  " + $_.Substring(0, [Math]::Min(180, $_.Length)) } }
$trb = "$dir\pan_gp_trb.log"
if (Test-Path $trb) {
  try {
    $r = (Get-Content $trb | Where-Object { $_.Trim() } | Select-Object -Last 1) | ConvertFrom-Json
    $when = [DateTimeOffset]::FromUnixTimeSeconds([long]$r.report_time).LocalDateTime
    "Last GlobalProtect troubleshooting report ({0:yyyy-MM-dd HH:mm}): stage '{1}', error '{2}', network {3}, captive portal {4}, latency {5} ms, internal network {6}" -f `
      $when, $r.error_stage, $r.error, $r.network_type, $r.captive_portal, $r.network_latency, $r.internal_network
  } catch { "Troubleshooting report could not be read." } }
""",
}


_DISPLAYS = r"""
"Monitors Windows knows about:"
Get-PnpDevice -Class Monitor -ErrorAction SilentlyContinue | ForEach-Object { "  {0}  {1}" -f $_.FriendlyName, $(if ($_.Present) { 'connected' } else { 'not connected' }) }
"Graphics:"
Get-CimInstance Win32_VideoController | ForEach-Object { "  {0} driver {1} ({2:yyyy-MM-dd})" -f $_.Name, $_.DriverVersion, $_.DriverDate }
"Dock and USB-C/Thunderbolt:"
Get-PnpDevice -PresentOnly -ErrorAction SilentlyContinue | Where-Object FriendlyName -match 'dock|DisplayLink|Thunderbolt|USB4 Host|USB-C|ThinkPad.*Dock' |
  ForEach-Object { "  {0}  {1}" -f $_.FriendlyName, $_.Status }
$dpi = (Get-ItemProperty 'HKCU:\Control Panel\Desktop' -ErrorAction SilentlyContinue).LogPixels
"Scale (saved for this user): $(if ($dpi) { "$([math]::Round($dpi / 96 * 100))%" } else { 'Windows default (recommended)' })"
"""


def collect(topic):
    if topic == "windows":
        import desktop
        screens = desktop.monitors()
        def where(w):
            if w.isMinimized:
                return "minimized"
            number = desktop.window_monitor(w, screens)
            return f"monitor {number}" if number else "off-screen"
        # The app's own hidden Copilot browser is Chrome for Testing; leave it out.
        lines = sorted({f"{w.title.strip()}  [{where(w)}]" for w in pygetwindow.getAllWindows()
                        if w.title.strip() and w.visible and "Chrome for Testing" not in w.title})
        return _clip("\n".join(lines))
    if topic == "history":
        return _clip(recent_history(30) or "No earlier Co-opilot tasks yet.")
    if topic == "now":
        front = "\n".join(["Windows in front (top first):", *_front_windows()])
        return _clip(front + "\n" + _powershell("now", _NOW))
    if topic == "displays":
        import desktop
        shown = "\n".join(f"monitor {i}{' (main)' if p else ''}: {r - l}x{b - t} at ({l},{t})"
                          for i, (l, t, r, b, p) in enumerate(desktop.monitors(), 1))
        return _clip(shown + "\n" + _powershell("displays", _DISPLAYS))
    command = _COMMANDS.get(topic)
    if command is None:
        raise ValueError(f"unknown topic: {topic}")
    return _clip(_powershell(topic, command))


def _powershell(topic, command):
    # ponytail: the pipe is IBM437, which turns a curly quote into ". That breaks JSON. UTF-8 for this process.
    command = ("[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false; "
               "$OutputEncoding = [Console]::OutputEncoding\n" + command)
    try:
        done = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", command],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=25,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
    except subprocess.TimeoutExpired:
        return f"{topic}: timed out"
    return (done.stdout or "").strip() or (done.stderr or "").strip() or "(no output)"


def _clip(text):
    return text if len(text) <= _LIMIT else text[:_LIMIT] + "\n...(truncated)"


# Read-only diagnostics Copilot may request. The first word of each pipeline stage has to be listed.
# ponytail: a verb list, not a parser. A command that changes something is refused even if the user asks.
# Upgrade path is a real PowerShell parser if the list gets in the way of a safe check.
_PS_FIRST = {
    "get-process", "get-service", "get-computerinfo", "get-ciminstance", "get-winevent", "get-eventlog",
    "get-netadapter", "get-netipconfiguration", "get-netipaddress", "get-netroute", "get-nettcpconnection",
    "get-dnsclientserveraddress", "get-dnsclientcache", "get-pnpdevice", "get-volume", "get-disk",
    "get-physicaldisk", "get-partition", "get-hotfix", "get-itemproperty", "get-childitem", "get-item",
    "get-mpcomputerstatus", "get-mpthreatdetection", "get-bitlockervolume", "get-windowsdriver",
    "get-counter", "get-date", "resolve-dnsname", "test-netconnection", "test-connection",
}
_PS_REST = _PS_FIRST | {"measure-object", "select-object", "sort-object", "where-object", "format-table", "format-list", "out-string"}
_CMD_FIRST = {
    "ipconfig", "ping", "nslookup", "tracert", "pathping", "netstat", "route", "arp", "hostname", "whoami",
    "systeminfo", "tasklist", "driverquery", "ver", "gpresult", "dsregcmd", "nltest", "klist", "powercfg",
    "netsh", "sc", "sfc", "dism", "reg",
}
_CMD_REST = _CMD_FIRST | {"findstr", "find", "more"}
_SECRET = re.compile(r"password|credential|secret|\btoken\b|\\sam\b", re.I)
_ARGS = {
    "powercfg": re.compile(r"^powercfg(?:\s+/(?:a|availablesleepstates|q|query|lastwake|requests|waketimers|devicequery))+$", re.I),
    "sfc": re.compile(r"^sfc\s+/verifyonly$", re.I),
    "dism": re.compile(r"^dism\s+/online\s+/cleanup-image\s+/(?:checkhealth|scanhealth)$", re.I),
    "dsregcmd": re.compile(r"^dsregcmd\s+/status$", re.I),
    "klist": re.compile(r"^klist(?:\s+tickets)?$", re.I),
    "route": re.compile(r"^route\s+print$", re.I),
    "arp": re.compile(r"^arp\s+-a$", re.I),
    "sc": re.compile(r"^sc\s+(?:query|qc)(?:\s+\S+)?$", re.I),
    "reg": re.compile(r"^reg\s+query\s+\S+(?:\s+/v\s+\S+)?$", re.I),
    "gpresult": re.compile(r"^gpresult\s+/r(?:\s+/scope\s+(?:user|computer))?$", re.I),
    "nltest": re.compile(r"^nltest\s+/(?:dsgetdc:\S+|sc_query:\S+)$", re.I),
    "netsh": re.compile(r"^netsh(?:\s+\S+)*\s+show(?:\s+\S+)*$", re.I),
}


def command_ok(shell, command):
    """The command if it is one read-only check, else None."""
    command = " ".join(str(command or "").split())
    shell = str(shell or "").strip().lower()
    if shell not in ("powershell", "cmd") or not command or len(command) > 300 or _SECRET.search(command):
        return None
    if re.search(r"[;&`$<>{}\r\n]", command):
        return None
    parts = [part.strip() for part in command.split("|")]
    if not parts or any(not part for part in parts):
        return None
    first = _PS_FIRST if shell == "powershell" else _CMD_FIRST
    rest = _PS_REST if shell == "powershell" else _CMD_REST
    for index, part in enumerate(parts):
        word = part.split()[0].lower()
        if word not in (first if index == 0 else rest):
            return None
        if word == "ping" and re.search(r"(^|\s)-t(\s|$)", part, re.I):
            return None
        rule = _ARGS.get(word)
        if rule and not rule.search(part):
            return None
        if word == "netsh" and re.search(r"\b(set|add|delete|reset)\b", part, re.I):
            return None
    return command


def diagnose(command, shell, admin, stop):
    """Run one allowed check. Stop kills it. admin raises the Windows approval prompt and still cannot change anything."""
    command = command_ok(shell, command)
    if not command:
        return "Refused. That is not a read-only diagnostic, so it was not run."
    if stop is not None and stop.is_set():
        return "Stopped."
    shell = str(shell).lower()
    if admin:
        return _diagnose_admin(command, shell, stop)
    argv = (["powershell", "-NoProfile", "-NonInteractive", "-Command", command] if shell == "powershell"
            else ["cmd", "/d", "/c", command])
    proc = subprocess.Popen(argv, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                            creationflags=subprocess.CREATE_NO_WINDOW)
    note = _wait(proc, stop, 20)
    if note:
        return note
    out, _err = proc.communicate()
    return _clip(f"{shell}: {command}\n{(out or '').strip() or '(no output)'}")


def run(command, shell, stop):
    """One hidden command in the user's own account. safety.review decides whether it may run."""
    import tempfile
    shell = "cmd" if str(shell).lower() == "cmd" else "powershell"
    if stop is not None and stop.is_set():
        return "Stopped."
    argv = (["powershell", "-NoProfile", "-NonInteractive", "-Command", command] if shell == "powershell"
            else ["cmd", "/d", "/c", command])
    # A file, not a pipe: an app the command starts can keep a pipe open and hang the read.
    with tempfile.TemporaryFile() as out:
        proc = subprocess.Popen(argv, stdout=out, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                creationflags=subprocess.CREATE_NO_WINDOW)
        note = _wait(proc, stop, 60)
        out.seek(0)
        text = out.read().decode("utf-8", errors="replace").strip()
    status = note or ("" if proc.returncode == 0 else f"exit code {proc.returncode}")
    return _clip(f"{shell}: {command}\n{text or '(no output)'}" + (f"\n{status}" if status else ""))


def _wait(proc, stop, seconds):
    """None when it finished. A short reason when Stop or the clock won."""
    deadline = time.time() + seconds
    while proc.poll() is None:
        if stop is not None and stop.is_set():
            _kill(proc)
            return "Stopped."
        if time.time() > deadline:
            _kill(proc)
            return "Timed out."
        time.sleep(0.1)
    return None


def _kill(proc):
    if proc is None or proc.poll() is not None:
        return
    _kill_pid(proc.pid)
    try:
        proc.wait(timeout=3)
    except subprocess.TimeoutExpired:
        proc.kill()


def _kill_pid(pid):
    if not pid:
        return
    subprocess.run(["taskkill", "/F", "/T", "/PID", str(pid)], capture_output=True,
                   creationflags=subprocess.CREATE_NO_WINDOW)


def _diagnose_admin(command, shell, stop):
    import base64
    import tempfile
    path = Path(tempfile.gettempdir()) / f"coopilot-diag-{os.getpid()}.txt"
    try:
        path.unlink()
    except OSError:
        pass
    inner = command if shell == "powershell" else "cmd /d /c '" + command + "'"
    body = inner + " | Out-File -FilePath '" + str(path) + "' -Encoding utf8"
    encoded = base64.b64encode(body.encode("utf-16le")).decode()
    launcher = (
        "$p = Start-Process -FilePath powershell.exe -Verb RunAs -PassThru -WindowStyle Hidden "
        f"-ArgumentList '-NoProfile','-NonInteractive','-EncodedCommand','{encoded}'\n"
        "if (-not $p) { 'declined'; exit 1 }\n"
        "Write-Output $p.Id"
    )
    proc = subprocess.Popen(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", launcher],
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, creationflags=subprocess.CREATE_NO_WINDOW)
    # The Windows approval box can sit there; Stop closes our wait. The check itself then gets 20 seconds.
    note = _wait(proc, stop, 120)
    if note:
        return note
    text = (proc.stdout.read() if proc.stdout else "").strip()
    if proc.returncode != 0 or not text.isdigit():
        return "The administrator prompt was declined, so nothing ran."
    pid = int(text)
    deadline = time.time() + 20
    while True:
        if stop is not None and stop.is_set():
            _kill_pid(pid)
            return "Stopped."
        listed = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH"], capture_output=True, text=True,
                                creationflags=subprocess.CREATE_NO_WINDOW)
        if str(pid) not in (listed.stdout or ""):
            break
        if time.time() > deadline:
            _kill_pid(pid)
            return f"{shell} as administrator: {command}\nTimed out."
        time.sleep(0.2)
    try:
        written = path.read_text(encoding="utf-8", errors="replace").strip() if path.is_file() else ""
    except OSError:
        written = ""
    finally:
        try:
            path.unlink()
        except OSError:
            pass
    return _clip(f"{shell} as administrator: {command}\n{written or '(no output)'}")


def _check_diagnose():
    assert command_ok("powershell", "Get-Service Spooler") == "Get-Service Spooler"
    assert command_ok("powershell", "Get-Process | Select-Object Name, CPU")
    assert command_ok("cmd", "ipconfig /all") == "ipconfig /all"
    assert command_ok("cmd", "sfc /verifyonly") == "sfc /verifyonly"
    assert command_ok("powershell", "Remove-Item C:\\Windows") is None
    assert command_ok("powershell", "Get-Process; Remove-Item x") is None
    assert command_ok("cmd", "ping -t 8.8.8.8") is None
    assert command_ok("cmd", "dism /online /cleanup-image /restorehealth") is None
    assert command_ok("cmd", "reg delete HKLM\\x") is None
    assert command_ok("powershell", "Get-ItemProperty HKLM:\\SAM") is None
    stopped = type("S", (), {"is_set": lambda self: True})()
    assert diagnose("Get-Date", "powershell", False, stopped) == "Stopped."


def _check_history():
    global HISTORY
    import tempfile
    real, HISTORY = HISTORY, Path(tempfile.mkdtemp()) / "history.jsonl"
    try:
        assert recent_history(5) == ""
        for n in range(7):
            record_history(f"task {n}", f"answer\n{n}", n)
        lines = recent_history(5).splitlines()
        assert len(lines) == 5 and lines[0].endswith("task 2 -> answer 2") and lines[-1].endswith("task 6 -> answer 6"), lines
    finally:
        HISTORY = real


def _check_shortcuts():
    global SHORTCUTS
    import tempfile
    real, SHORTCUTS = SHORTCUTS, Path(tempfile.mkdtemp()) / "shortcuts.jsonl"
    try:
        assert find_shortcuts("open notepad") == []
        record_shortcut("Write a short poem in Notepad", [
            {"action": "open_app", "name": "Notepad"}, {"action": "click", "x": 5, "y": 5},
            {"action": "type", "text": "roses"}, {"action": "done", "summary": "ok"}])
        record_shortcut("Check disk space", [{"action": "inspect", "topic": "disks"}])
        record_shortcut("Only looked", [{"action": "look"}])
        hit = find_shortcuts("write a poem in notepad")
        assert len(hit) == 1 and hit[0]["task"].startswith("Write a short poem"), hit
        assert [s["action"] for s in hit[0]["steps"]] == ["open_app", "type"], hit
        assert find_shortcuts("book a desk for friday") == []
        assert "Only looked" not in SHORTCUTS.read_text(encoding="utf-8")
    finally:
        SHORTCUTS = real


if __name__ == "__main__":
    _check_diagnose()
    _check_history()
    _check_shortcuts()
    for name in ("system", "disks", "windows", "network", "office", "drives", "security", "printers", "displays"):
        out = collect(name)
        assert out and "unknown topic" not in out and "timed out" not in out, (name, out)
        print(f"== {name} ==\n{out}\n")
    vpn = collect("vpn")
    assert "Tunnel:" in vpn or "not installed" in vpn, vpn
    print(f"== vpn ==\n{vpn}\n")
    print("sysinfo ok")
