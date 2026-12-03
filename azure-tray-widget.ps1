<#
  Azure tray widget - tray icon and panel showing Azure cost, certificate expirations and alerts of the tenant.

  Sources (read-only, with the account signed in to the Azure CLI):
    - Key Vault certificates in every vault the account can read
    - Power Pages site authentication keys (per environment and site)
    - Entra app registration certificates and secrets
    - The certificate actually served on every HTTPS host of every Application Gateway

  Usage:
    pwsh -File azure-tray-widget.ps1              start in the taskbar tray (add -Show to open the panel at once)
    pwsh -File azure-tray-widget.ps1 -Once        print the list in the console and exit
    pwsh -File azure-tray-widget.ps1 -Install     add a shortcut to the Windows Startup folder
    pwsh -File azure-tray-widget.ps1 -Uninstall   remove that shortcut
#>
param(
    [int]$RefreshMinutes = 180,
    [int]$WarnDays = 30,
    [int]$CriticalDays = 15,
    [int]$HideExpiredOlderThanDays = 30,
    [int]$HideBeyondDays = 120,
    [switch]$Once,
    [switch]$Show,
    [switch]$Install,
    [switch]$Uninstall,
    [ValidateSet('', 'Certificates', 'Cost', 'Alerts')][string]$Tab = '',   # open on this tab
    [string]$DataDir = '',   # keep settings and cache here instead of %APPDATA%\CertWidget
    [int]$SnapshotHeight = 1150,
    [string]$Snapshot      # for testing: draw the panel from the cache into this PNG file and exit
)

$StateDir = if ($DataDir) { $DataDir } else { Join-Path $env:APPDATA 'CertWidget' }
$null = New-Item -ItemType Directory -Force $StateDir
$StateFile = Join-Path $StateDir 'state.json'
$CacheFile = Join-Path $StateDir 'cache.json'
$Shortcut = Join-Path ([Environment]::GetFolderPath('Startup')) 'CertWidget.lnk'

# Start with Windows. A scheduled task that runs at logon is preferred: Windows launches the
# Startup folder only after every other startup program, which can be minutes after logon.
# Where creating a task is not allowed, a Startup folder shortcut is used instead.
$TaskName = 'AzureTrayWidget'
function Test-Autostart {
    [bool](Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) -or (Test-Path $Shortcut)
}
function Enable-Autostart {
    $pwsh = (Get-Command pwsh).Source
    $arguments = "-NoProfile -WindowStyle Hidden -File `"$PSCommandPath`""
    try {
        $me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
        $action = New-ScheduledTaskAction -Execute $pwsh -Argument $arguments -WorkingDirectory $PSScriptRoot
        $trigger = New-ScheduledTaskTrigger -AtLogOn -User $me
        $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([timespan]::Zero) -MultipleInstances IgnoreNew
        $principal = New-ScheduledTaskPrincipal -UserId $me -LogonType Interactive -RunLevel Limited
        $null = Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force -ErrorAction Stop
        if (Test-Path $Shortcut) { Remove-Item $Shortcut -Confirm:$false }
        "Scheduled task '$TaskName' created: the widget starts at logon."
    } catch {
        $sc = (New-Object -ComObject WScript.Shell).CreateShortcut($Shortcut)
        $sc.TargetPath = $pwsh; $sc.Arguments = $arguments; $sc.WorkingDirectory = $PSScriptRoot; $sc.WindowStyle = 7; $sc.Save()
        "A scheduled task could not be created ($($_.Exception.Message)). Startup shortcut created instead: $Shortcut"
    }
}
function Disable-Autostart {
    if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) { Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false }
    if (Test-Path $Shortcut) { Remove-Item $Shortcut -Confirm:$false }
    'Start with Windows is off.'
}
if ($Install) { Enable-Autostart; return }
if ($Uninstall) { Disable-Autostart; return }

# ---------------------------------------------------------------------------------------------
# Collector: returns @{ Items = [...]; Warnings = [...] }. Runs in a background thread in the UI.
# ---------------------------------------------------------------------------------------------
$Collector = {
    $ErrorActionPreference = 'Stop'
    $warn = [System.Collections.Generic.List[string]]::new()
    $items = [System.Collections.Generic.List[object]]::new()

    function Get-Token($res) {
        $t = az account get-access-token --resource $res --query accessToken -o tsv 2>$null
        if ($LASTEXITCODE -ne 0 -or -not $t) { throw "No token for $res. Run 'az login'." }
        "$t".Trim()
    }
    function ConvertTo-Utc($v) {
        if ($null -eq $v) { return $null }
        if ($v -is [datetime]) { return $v.ToUniversalTime() }
        if ($v -is [datetimeoffset]) { return $v.UtcDateTime }
        [datetimeoffset]::Parse([string]$v, [cultureinfo]::InvariantCulture).UtcDateTime
    }
    function New-Item2($kind, $name, $detail, [datetime]$exp, $url) {
        [pscustomobject]@{ Kind = $kind; Name = $name; Detail = $detail; Expires = $exp.ToString('o'); Url = $url }
    }

    $arm = Get-Token 'https://management.azure.com/'
    # portal links open in the tenant that is being checked
    $tenant = "$(az account show --query tenantId -o tsv 2>$null)".Trim()
    $portal = 'https://portal.azure.com/#' + $(if ($tenant) { "@$tenant" } else { '' })
    $appBlade = 'https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/Credentials/appId/'

    function Invoke-GraphQuery($q) {
        $rows = @(); $skip = $null
        do {
            $opt = @{ '$top' = 1000; resultFormat = 'objectArray' }
            if ($skip) { $opt['$skipToken'] = $skip }
            $r = Invoke-RestMethod -Method Post -TimeoutSec 40 -ContentType 'application/json' `
                -Uri 'https://management.azure.com/providers/Microsoft.ResourceGraph/resources?api-version=2022-10-01' `
                -Headers @{ Authorization = "Bearer $arm" } -Body (@{ query = $q; options = $opt } | ConvertTo-Json -Depth 5)
            $rows += $r.data; $skip = $r.'$skipToken'
        } while ($skip)
        $rows
    }

    # --- 1. Key Vault certificates -------------------------------------------------------------
    try {
        $kvTok = Get-Token 'https://vault.azure.net'
        $vaults = @(Invoke-GraphQuery "resources | where type =~ 'microsoft.keyvault/vaults' | project id, name, uri = tostring(properties.vaultUri)")
        $res = $vaults | Where-Object uri | ForEach-Object -ThrottleLimit 8 -Parallel {
            $v = $_; $tok = $using:kvTok
            try {
                $out = @(); $u = "$($v.uri.TrimEnd('/'))/certificates?api-version=7.4"
                while ($u) {
                    $r = Invoke-RestMethod -Uri $u -Headers @{ Authorization = "Bearer $tok" } -TimeoutSec 12
                    $out += $r.value; $u = $r.nextLink
                }
                [pscustomobject]@{ Vault = $v.name; Id = $v.id; Ok = $true; Certs = $out }
            } catch { [pscustomobject]@{ Vault = $v.name; Ok = $false; Certs = @() } }
        }
        $bad = @($res | Where-Object { -not $_.Ok })
        if ($bad.Count) { $warn.Add("$($bad.Count) of $($vaults.Count) key vaults not readable: " + (($bad.Vault | Sort-Object) -join ', ')) }
        foreach ($v in $res) {
            foreach ($c in $v.Certs) {
                if ($c.attributes.enabled -and $c.attributes.exp) {
                    $exp = [datetimeoffset]::FromUnixTimeSeconds([long]$c.attributes.exp).UtcDateTime
                    $items.Add((New-Item2 'Key Vault certificate' ($c.id -split '/')[-1] $v.Vault $exp "$portal/resource$($v.Id)/certificates"))
                }
            }
        }
    } catch { $warn.Add("Key Vault: $($_.Exception.Message)") }

    # --- 2. Power Pages sites (to label their app registrations) --------------------------------
    $ppApps = @{}
    $ppHosts = [System.Collections.Generic.List[object]]::new()
    try {
        $bap = Get-Token 'https://api.bap.microsoft.com/'
        $pp = Get-Token 'https://api.powerplatform.com'
        $envs = (Invoke-RestMethod -TimeoutSec 40 -Headers @{ Authorization = "Bearer $bap" } `
                -Uri 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform/scopes/admin/environments?api-version=2021-04-01').value
        foreach ($e in $envs) {
            try {
                $sites = (Invoke-RestMethod -TimeoutSec 40 -Headers @{ Authorization = "Bearer $pp" } `
                        -Uri "https://api.powerplatform.com/powerpages/environments/$($e.name)/websites?api-version=2022-03-01-preview").value
                foreach ($s in $sites) {
                    if ($s.applicationUserAadAppId) { $ppApps[[string]$s.applicationUserAadAppId] = "$($s.name)" }
                    foreach ($h in @($s.customHostNames)) {
                        $hn = if ($h -is [string]) { $h } elseif ($h.hostName) { "$($h.hostName)" } elseif ($h.name) { "$($h.name)" } else { '' }
                        if ($hn) { $ppHosts.Add([pscustomobject]@{ host = $hn; site = "$($s.name)" }) }
                    }
                }
            } catch { }
        }
    } catch { $warn.Add("Power Pages: $($_.Exception.Message)") }

    # --- 2b. Power Pages custom domains: the certificate each one serves --------------------------
    try {
        if ($ppHosts.Count) {
            $live = $ppHosts | ForEach-Object -ThrottleLimit 10 -Parallel {
                $h = $_.host; $site = $_.site
                try {
                    $tcp = [Net.Sockets.TcpClient]::new()
                    if (-not $tcp.ConnectAsync($h, 443).Wait(5000)) { throw 'timeout' }
                    $ssl = [Net.Security.SslStream]::new($tcp.GetStream(), $false, { $true })
                    $ssl.AuthenticateAsClient($h)
                    $crt = [Security.Cryptography.X509Certificates.X509Certificate2]$ssl.RemoteCertificate
                    [pscustomobject]@{ Host = $h; Site = $site; Ok = $true; Exp = $crt.NotAfter.ToUniversalTime() }
                    $ssl.Dispose(); $tcp.Dispose()
                } catch { [pscustomobject]@{ Host = $h; Site = $site; Ok = $false } }
            }
            foreach ($l in $live | Where-Object Ok) { $items.Add((New-Item2 'Power Pages certificate' $l.Host $l.Site $l.Exp 'https://admin.powerplatform.microsoft.com/manage/portals')) }
            $down = @($live | Where-Object { -not $_.Ok })
            if ($down.Count) { $warn.Add("$($down.Count) Power Pages custom domains not reachable from this PC: " + (($down.Host | Sort-Object) -join ', ')) }
        }
    } catch { $warn.Add("Power Pages domains: $($_.Exception.Message)") }

    # --- 3. Entra app registrations: certificates and secrets -----------------------------------
    try {
        $g = Get-Token 'https://graph.microsoft.com'
        $u = 'https://graph.microsoft.com/v1.0/applications?$select=displayName,appId,keyCredentials,passwordCredentials&$top=999'
        while ($u) {
            $r = Invoke-RestMethod -Uri $u -Headers @{ Authorization = "Bearer $g" } -TimeoutSec 60
            foreach ($a in $r.value) {
                $site = $ppApps[[string]$a.appId]
                # the newest credential of each type is the one that decides when the app stops working
                $k = @($a.keyCredentials | ForEach-Object { ConvertTo-Utc $_.endDateTime } | Sort-Object) | Select-Object -Last 1
                $p = @($a.passwordCredentials | ForEach-Object { ConvertTo-Utc $_.endDateTime } | Sort-Object) | Select-Object -Last 1
                if ($site) {
                    if ($k) { $items.Add((New-Item2 'Power Pages site key' $site $a.displayName $k "$appBlade$($a.appId)")) }
                } else {
                    if ($k) { $items.Add((New-Item2 'App certificate' $a.displayName 'Entra app registration' $k "$appBlade$($a.appId)")) }
                    if ($p) { $items.Add((New-Item2 'App secret' $a.displayName 'Entra app registration' $p "$appBlade$($a.appId)")) }
                }
            }
            $u = $r.'@odata.nextLink'
        }
    } catch { $warn.Add("Entra apps: $($_.Exception.Message)") }

    # --- 4. Certificates served live on the Application Gateway hosts ---------------------------
    try {
        $gws = @(Invoke-GraphQuery "resources | where type =~ 'microsoft.network/applicationgateways' | project id, name, listeners = properties.httpListeners")
        $seen = @{}
        $hosts = foreach ($gw in $gws) {
            foreach ($l in @($gw.listeners)) {
                if ("$($l.properties.protocol)" -ne 'Https') { continue }
                foreach ($h in @($l.properties.hostName) + @($l.properties.hostNames)) {
                    if ($h -and -not "$h".StartsWith('*') -and -not $seen.ContainsKey("$h")) {
                        $seen["$h"] = 1
                        [pscustomobject]@{ host = "$h"; gateway = $gw.name; gwid = $gw.id }
                    }
                }
            }
        }
        $live = $hosts | ForEach-Object -ThrottleLimit 10 -Parallel {
            $h = $_.host; $gw = $_.gateway; $gid = $_.gwid
            try {
                $tcp = [Net.Sockets.TcpClient]::new()
                if (-not $tcp.ConnectAsync($h, 443).Wait(5000)) { throw 'timeout' }
                $ssl = [Net.Security.SslStream]::new($tcp.GetStream(), $false, { $true })
                $ssl.AuthenticateAsClient($h)
                $c = [Security.Cryptography.X509Certificates.X509Certificate2]$ssl.RemoteCertificate
                [pscustomobject]@{ Host = $h; Gateway = $gw; Id = $gid; Ok = $true; Exp = $c.NotAfter.ToUniversalTime() }
                $ssl.Dispose(); $tcp.Dispose()
            } catch { [pscustomobject]@{ Host = $h; Gateway = $gw; Ok = $false } }
        }
        foreach ($l in $live | Where-Object Ok) { $items.Add((New-Item2 'Served on gateway' $l.Host $l.Gateway $l.Exp "$portal/resource$($l.Id)/listeners")) }
        $down = @($live | Where-Object { -not $_.Ok })
        if ($down.Count) { $warn.Add("$($down.Count) gateway hosts not reachable from this PC: " + (($down.Host | Sort-Object) -join ', ')) }
    } catch { $warn.Add("Gateway hosts: $($_.Exception.Message)") }

    # --- 5. Azure cost: daily actual cost of every subscription, up to yesterday ----------------
    $cost = $null
    try {
        function Invoke-CostQuery($subId, [datetime]$from, [datetime]$to, $groupBy) {
            $ds = @{ granularity = 'Daily'; aggregation = @{ totalCost = @{ name = 'Cost'; function = 'Sum' } } }
            if ($groupBy) { $ds.grouping = @(@{ type = 'Dimension'; name = $groupBy }) }
            $body = @{ type = 'ActualCost'; timeframe = 'Custom'; dataset = $ds
                timePeriod = @{ from = $from.ToString('yyyy-MM-dd') + 'T00:00:00Z'; to = $to.ToString('yyyy-MM-dd') + 'T23:59:59Z' }
            } | ConvertTo-Json -Depth 8
            $uri = "https://management.azure.com/subscriptions/$subId/providers/Microsoft.CostManagement/query?api-version=2023-11-01&`$top=5000"
            $out = [System.Collections.Generic.List[object]]::new()
            while ($uri) {
                $r = $null
                for ($try = 0; -not $r; $try++) {
                    try { $r = Invoke-RestMethod -Method Post -Uri $uri -TimeoutSec 60 -ContentType 'application/json' -Headers @{ Authorization = "Bearer $arm" } -Body $body }
                    catch { if ($try -lt 2 -and "$($_.Exception.Message)" -match '429|Too many') { Start-Sleep -Seconds 20 } else { throw } }
                }
                $names = @($r.properties.columns.name)
                foreach ($row in $r.properties.rows) {
                    $o = @{}; for ($i = 0; $i -lt $names.Count; $i++) { $o[$names[$i]] = $row[$i] }
                    $out.Add($o)
                }
                $uri = $r.properties.nextLink
            }
            $out
        }
        $n = 62
        $through = [datetime]::UtcNow.Date.AddDays(-1)      # today is incomplete, so it is left out
        $from = $through.AddDays( - ($n - 1))
        $svcFrom = $through.AddDays(-13)
        $subs = @((Invoke-RestMethod -TimeoutSec 40 -Headers @{ Authorization = "Bearer $arm" } `
                    -Uri 'https://management.azure.com/subscriptions?api-version=2022-12-01').value | Where-Object state -eq 'Enabled')
        $subOut = @(); $svc = @{}; $curs = @{}; $failed = @()
        foreach ($s in $subs) {
            try {
                $daily = [double[]]::new($n)
                foreach ($row in Invoke-CostQuery $s.subscriptionId $from $through $null) {
                    $d = [datetime]::ParseExact([string]$row.UsageDate, 'yyyyMMdd', [cultureinfo]::InvariantCulture)
                    $i = [int]($d - $from).TotalDays
                    if ($i -ge 0 -and $i -lt $n) { $daily[$i] += [double]$row.Cost }
                    if ($row.Currency) { $curs["$($row.Currency)"] = 1 }
                }
                if (($daily | Measure-Object -Sum).Sum -lt 0.01) { continue }
                foreach ($row in Invoke-CostQuery $s.subscriptionId $svcFrom $through 'ServiceName') {
                    $d = [datetime]::ParseExact([string]$row.UsageDate, 'yyyyMMdd', [cultureinfo]::InvariantCulture)
                    $i = [int]($d - $svcFrom).TotalDays
                    $k = if ($row.ServiceName) { "$($row.ServiceName)" } else { 'Other' }
                    if (-not $svc.ContainsKey($k)) { $svc[$k] = @{ Name = $k; Last7 = 0.0; Prev7 = 0.0 } }
                    if ($i -ge 7) { $svc[$k].Last7 += [double]$row.Cost } elseif ($i -ge 0) { $svc[$k].Prev7 += [double]$row.Cost }
                }
                $subOut += @{ Name = "$($s.displayName)"; Url = 'https://portal.azure.com/#view/Microsoft_Azure_CostManagement/Menu/~/costanalysis/scope/' + [uri]::EscapeDataString("/subscriptions/$($s.subscriptionId)"); Daily = @($daily | ForEach-Object { [math]::Round($_, 2) }) }
            } catch { $failed += "$($s.displayName)" }
        }
        if ($failed.Count) { $warn.Add("Cost not readable for $($failed.Count) of $($subs.Count) subscriptions: " + (($failed | Sort-Object) -join ', ')) }
        if ($curs.Count -gt 1) { $warn.Add("Cost: subscriptions are billed in different currencies ($($curs.Keys -join ', ')); totals mix them") }
        if ($subOut.Count) {
            $cost = @{
                Currency = "$(@($curs.Keys)[0])"; Through = $through.ToString('yyyy-MM-dd'); Subs = @($subOut)
                Services = @($svc.Values | ForEach-Object { @{ Name = $_.Name; Last7 = [math]::Round($_.Last7, 2); Prev7 = [math]::Round($_.Prev7, 2) } })
            }
        }
    } catch { $warn.Add("Cost: $($_.Exception.Message)") }

    # --- 6. Alerts: fired Azure Monitor alerts, Service Health events, public Azure status -------
    $alerts = @{ Fired = @(); Health = @(); Status = $null }
    try {
        $subName = @{}
        (Invoke-RestMethod -TimeoutSec 40 -Headers @{ Authorization = "Bearer $arm" } -Uri 'https://management.azure.com/subscriptions?api-version=2022-12-01').value |
            ForEach-Object { $subName["$($_.subscriptionId)"] = "$($_.displayName)" }
        # the Service Health copies are left out here: those events are listed on their own below
        $q = "alertsmanagementresources | where type =~ 'microsoft.alertsmanagement/alerts' | extend e = properties.essentials " +
            "| where e.monitorCondition == 'Fired' and e.monitorService != 'ServiceHealth' and e.alertState != 'Closed' " +
            "| extend t = todatetime(e.startDateTime) " +
            "| summarize n = count(), recent = countif(t > ago(7d)), newest = max(t), oldest = min(t) by sev = tostring(e.severity), " +
            "rule = tostring(split(tostring(e.alertRule), '/')[-1]), target = tostring(e.targetResourceName), ttype = tostring(e.targetResourceType), svc = tostring(e.monitorService), tid = tostring(e.targetResource), subscriptionId"
        $alerts.Fired = @(Invoke-GraphQuery $q | ForEach-Object {
                @{ Sev = "$($_.sev)"; Rule = "$($_.rule)"; Target = "$($_.target)"; TargetType = "$($_.ttype)"; Service = "$($_.svc)"
                    Sub = $(if ($subName["$($_.subscriptionId)"]) { $subName["$($_.subscriptionId)"] } else { "$($_.subscriptionId)" })
                    Url = $(if ("$($_.tid)".StartsWith('/')) { "$portal/resource$($_.tid)/alerts" } else { 'https://portal.azure.com/#view/Microsoft_Azure_Monitoring/AzureMonitoringBrowseBlade/~/alertsV2' })
                    Count = [int]$_.n; Recent = [int]$_.recent; Last = (ConvertTo-Utc $_.newest).ToString('o'); First = (ConvertTo-Utc $_.oldest).ToString('o') }
            })
    } catch { $warn.Add("Fired alerts: $($_.Exception.Message)") }
    try {
        $q = "servicehealthresources | where type =~ 'microsoft.resourcehealth/events' | extend p = properties " +
            "| where p.Status == 'Active' or p.EventType == 'ServiceIssue' " +
            "| summarize subs = dcount(subscriptionId), upd = max(tolong(p.LastUpdateTime)), started = min(tolong(p.ImpactStartTime)), et = take_any(tostring(p.EventType)), " +
            "st = min(tostring(p.Status)), lvl = take_any(tostring(p.EventLevel)), title = take_any(tostring(p.Title)), svc = take_any(tostring(p.Impact[0].ImpactedService)), nsvc = max(array_length(p.Impact)) by tracking = name"
        $alerts.Health = @(Invoke-GraphQuery $q | ForEach-Object {
                @{ Id = "$($_.tracking)"; Type = "$($_.et)"; Status = "$($_.st)"; Level = "$($_.lvl)"; Title = [Net.WebUtility]::HtmlDecode("$($_.title)").Trim()
                    Service = "$($_.svc)"; Services = [int]$_.nsvc; Subs = [int]$_.subs
                    Started = [datetime]::new([long]$_.started, [DateTimeKind]::Utc).ToString('o'); Updated = [datetime]::new([long]$_.upd, [DateTimeKind]::Utc).ToString('o') }
            })
    } catch { $warn.Add("Service Health: $($_.Exception.Message)") }
    try {
        # the public status page: its feed has one entry per open incident and is empty when all is well
        [xml]$feed = (Invoke-WebRequest -Uri 'https://azure.status.microsoft/en-us/status/feed/' -TimeoutSec 30 -UseBasicParsing).Content
        $alerts.Status = @{ Ok = $true; Items = @($feed.SelectNodes('/rss/channel/item') | ForEach-Object {
                    @{ Title = [Net.WebUtility]::HtmlDecode("$($_.SelectSingleNode('title').InnerText)").Trim(); Published = "$($_.SelectSingleNode('pubDate').InnerText)" } }) }
    } catch { $alerts.Status = @{ Ok = $false; Items = @() }; $warn.Add("Azure status page: $($_.Exception.Message)") }

    try {
        # the public Claude status page (status.claude.com)
        $cs = Invoke-RestMethod -Uri 'https://status.claude.com/api/v2/summary.json' -TimeoutSec 30
        $alerts.Claude = @{ Ok = $true; Indicator = "$($cs.status.indicator)"; Description = "$($cs.status.description)"
            Components = @($cs.components | Where-Object { $_ -and -not $_.group_id } | ForEach-Object { @{ Name = "$($_.name)"; Status = "$($_.status)" } })
            Incidents = @(@($cs.incidents) + @($cs.scheduled_maintenances | Where-Object { $_.status -in 'in_progress', 'verifying' }) | Where-Object { $_ } | ForEach-Object {
                    @{ Name = "$($_.name)"; Status = "$($_.status)"; Impact = "$($_.impact)"; Updated = (ConvertTo-Utc $_.updated_at).ToString('o') } })
        }
    } catch { $alerts.Claude = @{ Ok = $false }; $warn.Add("Claude status page: $($_.Exception.Message)") }

    @{ Items = $items.ToArray(); Warnings = $warn.ToArray(); At = [datetime]::UtcNow.ToString('o'); Cost = $cost; Alerts = $alerts }
}

# --- cost figures used by both the console output and the panel ------------------------------
function Get-Span([double[]]$a, [int]$back, [int]$len) {
    $s = 0.0
    for ($i = $a.Length - $back - $len; $i -lt $a.Length - $back; $i++) { if ($i -ge 0) { $s += $a[$i] } }
    $s
}
function Get-Change($now, $before) { if ($before -gt 0.005) { ($now - $before) / $before * 100 } else { $null } }
function Get-CostModel($cost) {
    $subs = @(foreach ($s in @($cost.Subs)) {
            $d = [double[]]@($s.Daily)
            $l7 = Get-Span $d 0 7; $p7 = Get-Span $d 7 7; $l30 = Get-Span $d 0 30; $p30 = Get-Span $d 30 30
            [pscustomobject]@{ Name = $s.Name; Url = $s.Url; Daily = $d; L7 = $l7; L30 = $l30; Chg7 = Get-Change $l7 $p7; Chg30 = Get-Change $l30 $p30 }
        })
    $n = ($subs | ForEach-Object { $_.Daily.Length } | Measure-Object -Minimum).Minimum
    $tot = [double[]]::new($n)
    foreach ($s in $subs) { for ($i = 0; $i -lt $n; $i++) { $tot[$i] += $s.Daily[$s.Daily.Length - $n + $i] } }
    $through = [datetime]::ParseExact($cost.Through, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)
    $l7 = Get-Span $tot 0 7; $p7 = Get-Span $tot 7 7; $l30 = Get-Span $tot 0 30; $p30 = Get-Span $tot 30 30
    # month to date, forecast at the 7-day rate, and the previous full month
    $today = $through.AddDays(1)
    $mStart = [datetime]::new($today.Year, $today.Month, 1)
    $pStart = $mStart.AddMonths(-1)
    $mtd = 0.0; $prev = 0.0; $peak = 0.0; $peakDay = $through
    for ($i = 0; $i -lt $n; $i++) {
        $d = $through.AddDays($i - $n + 1)
        if ($d -ge $mStart) { $mtd += $tot[$i] } elseif ($d -ge $pStart) { $prev += $tot[$i] }
        if ($i -ge $n - 30 -and $tot[$i] -gt $peak) { $peak = $tot[$i]; $peakDay = $d }
    }
    $left = [datetime]::DaysInMonth($today.Year, $today.Month) - ($today.Day - 1)
    $forecast = $mtd + ($l7 / 7) * $left
    $en = [cultureinfo]::InvariantCulture
    [pscustomobject]@{
        Cur = $cost.Currency; Through = $through; Tot = $tot; Subs = @($subs | Sort-Object L7 -Descending)
        L7 = $l7; P7 = $p7; L30 = $l30; P30 = $p30; Chg7 = Get-Change $l7 $p7; Chg30 = Get-Change $l30 $p30
        Mtd = $mtd; Forecast = $forecast; PrevMonth = $prev; ChgMonth = Get-Change $forecast $prev
        MonthName = $mStart.ToString('MMMM', $en); PrevMonthName = $pStart.ToString('MMMM', $en)
        Peak = $peak; PeakDay = $peakDay
        Services = @(@($cost.Services) | ForEach-Object {
                [pscustomobject]@{ Name = $_.Name; Last = [double]$_.Last7 / 7; Prev = [double]$_.Prev7 / 7; Delta = ([double]$_.Last7 - [double]$_.Prev7) / 7; Chg = Get-Change ([double]$_.Last7) ([double]$_.Prev7) }
            } | Sort-Object { [math]::Abs($_.Delta) } -Descending)
    }
}
function Format-Money([double]$v, $cur) {
    $sym = switch ("$cur") { 'EUR' { [string][char]0x20AC } 'USD' { '$' } 'GBP' { [string][char]0xA3 } default { "$cur " } }
    $sym + $(if ([math]::Abs($v) -ge 100) { $v.ToString('N0') } else { $v.ToString('N2') })
}
function Format-Change($p) {
    if ($null -eq $p) { return 'n/a' }
    $arrow = if ($p -ge 0.05) { "$([char]0x25B2) " } elseif ($p -le -0.05) { "$([char]0x25BC) " } else { '' }
    $arrow + [math]::Abs($p).ToString('N1') + '%'
}

function Get-View($data, [bool]$all) {
    $now = [datetime]::UtcNow
    $rows = foreach ($i in @($data.Items)) {
        $exp = [datetime]::Parse($i.Expires, [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
        [pscustomobject]@{ Days = [int][math]::Floor(($exp - $now).TotalDays); Expires = $exp; Kind = $i.Kind; Name = $i.Name; Detail = $i.Detail; Url = $i.Url; Section = $i.Section }
    }
    $rows = @($rows | Sort-Object Days, Name)
    if (-not $all) { $rows = @($rows | Where-Object { $_.Days -ge - $HideExpiredOlderThanDays -and $_.Days -le $HideBeyondDays }) }
    $rows
}

if ($Once) {
    $data = & $Collector
    Get-View $data $false | Format-Table Days, @{ n = 'Expires'; e = { $_.Expires.ToString('yyyy-MM-dd') } }, Kind, Name, Detail -AutoSize
    "Total items: $(@($data.Items).Count)"
    if ($data.Cost) {
        $m = Get-CostModel $data.Cost
        ''
        "Azure cost up to $($m.Through.ToString('d MMM yyyy'))"
        "  last 7 days : $(Format-Money ($m.L7 / 7) $m.Cur)/day, total $(Format-Money $m.L7 $m.Cur), $(Format-Change $m.Chg7) vs previous 7 days"
        "  last 30 days: $(Format-Money ($m.L30 / 30) $m.Cur)/day, total $(Format-Money $m.L30 $m.Cur), $(Format-Change $m.Chg30) vs previous 30 days"
        "  $($m.MonthName) so far $(Format-Money $m.Mtd $m.Cur), forecast $(Format-Money $m.Forecast $m.Cur) ($(Format-Change $m.ChgMonth) vs $($m.PrevMonthName) $(Format-Money $m.PrevMonth $m.Cur))"
        $m.Subs | Format-Table Name, @{ n = 'PerDay7'; e = { Format-Money ($_.L7 / 7) $m.Cur } }, @{ n = 'Change7'; e = { Format-Change $_.Chg7 } },
            @{ n = 'PerDay30'; e = { Format-Money ($_.L30 / 30) $m.Cur } }, @{ n = 'Change30'; e = { Format-Change $_.Chg30 } } -AutoSize
    }
    $data.Warnings | ForEach-Object { "WARNING: $_" }
    return
}

# ---------------------------------------------------------------------------------------------
# Window: a tray icon in the taskbar; the panel opens when the icon is clicked
# ---------------------------------------------------------------------------------------------
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, System.Drawing

$mutex = [Threading.Mutex]::new($false, 'CertWidget.SingleInstance')
if (-not $Snapshot -and -not $mutex.WaitOne(0)) { return }   # already running

$IgnoreFile = Join-Path $StateDir 'ignore.txt'
if (-not (Test-Path $IgnoreFile)) {
    @('# One pattern per line. An item is hidden when its name or its source (vault, gateway) matches.',
      '# Wildcards are allowed, for example:  kv-old-*   or   test-*-certificate') | Set-Content $IgnoreFile -Encoding utf8
}

# Watch list: expiry dates typed in by hand, for what cannot be read automatically.
$WatchFile = Join-Path $StateDir 'watch.txt'
if (-not (Test-Path $WatchFile)) {
    @('# Watch list: things with an expiry date that the widget cannot read by itself.',
      '# One entry per line:   expiry date | name | note | link',
      '#   - the date is written year-month-day, for example 2027-03-15',
      '#   - note and link are optional; the link opens when the row is clicked',
      '# A line in square brackets puts the entries below it in that section of the Certificates tab:',
      '#   [Power Pages]   [Key Vault (AKV)]   [Served on gateways]   [Enterprise applications]',
      '# Entries above the first such line, or under any other name, appear in a section of that name',
      '# ("Watch list" when there is none).',
      '#',
      '# Example:',
      '# [Power Pages]',
      '# 2027-03-15 | portal.contoso.com | Customer Portal - PROD, SSL certificate | https://admin.powerplatform.microsoft.com/manage/portals') |
        Set-Content $WatchFile -Encoding utf8
}
$script:watchBad = 0
function Get-WatchItems {
    $script:watchBad = 0
    if (-not (Test-Path $WatchFile)) { return @() }
    $section = 'Watch list'
    $formats = [string[]]@('yyyy-MM-dd', 'yyyy-M-d', 'dd/MM/yyyy', 'd/M/yyyy', 'yyyy-MM-ddTHH:mm:ss', 'yyyy-MM-dd HH:mm')
    foreach ($line in Get-Content $WatchFile) {
        $t = "$line".Trim()
        if (-not $t -or $t.StartsWith('#')) { continue }
        if ($t -match '^\[(.+)\]$') { $section = $Matches[1].Trim(); continue }
        $f = @($t.Split('|') | ForEach-Object { $_.Trim() })
        $when = [datetime]::MinValue
        if ($f.Count -lt 2 -or -not $f[1] -or -not [datetime]::TryParseExact($f[0], $formats, [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeLocal, [ref]$when)) { $script:watchBad++; continue }
        [pscustomobject]@{
            Kind = 'Watch list entry'; Name = $f[1]; Section = $section; Expires = $when.ToUniversalTime().ToString('o')
            Detail = $(if ($f.Count -gt 2 -and $f[2]) { $f[2] } else { 'Entered by hand' })
            Url = $(if ($f.Count -gt 3 -and $f[3] -match '^https?://') { $f[3] } else { $null })
        }
    }
}

$state = @{ Tab = 'Cost'; ShowAll = $false; Pinned = $false; Collapsed = @('Served on gateways', 'Enterprise applications', 'Health advisories', 'Planned maintenance') }
if (Test-Path $StateFile) {
    try { (Get-Content $StateFile -Raw | ConvertFrom-Json).psobject.Properties | Where-Object { $state.ContainsKey($_.Name) } | ForEach-Object { $state[$_.Name] = $_.Value } } catch { }
}
if ($Tab) { $state.Tab = $Tab }
$state.Collapsed = @(@($state.Collapsed) | ForEach-Object { if ($_ -eq 'App registrations') { 'Enterprise applications' } else { $_ } })   # section renamed
function Save-State { $state | ConvertTo-Json | Set-Content $StateFile -Encoding utf8 }

# palette: the dark system colours used on macOS and iOS
$C = @{
    Red = '#FF453A'; Orange = '#FF9F0A'; Yellow = '#FFD60A'; Green = '#30D158'; Blue = '#0A84FF'
    Text = '#FFFFFF'; Text2 = '#98989F'; Card = '#FF2C2C2E'; Sep = '#FF38383A'; Sel = '#FF636366'
}

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Certificates" WindowStyle="None" AllowsTransparency="True" Background="Transparent"
        ShowInTaskbar="False" Topmost="True" ResizeMode="NoResize" Width="472" Height="700"
        FontFamily="Segoe UI Variable Display, Segoe UI" FontSize="13" UseLayoutRounding="True"
        TextOptions.TextFormattingMode="Ideal">
  <Window.Resources>
    <Style x:Key="Icon" TargetType="Button">
      <Setter Property="Width" Value="28"/><Setter Property="Height" Value="28"/><Setter Property="Margin" Value="6,0,0,0"/>
      <Setter Property="Foreground" Value="#0A84FF"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FontFamily" Value="Segoe Fluent Icons, Segoe MDL2 Assets"/><Setter Property="FontSize" Value="12"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="b" CornerRadius="14" Background="#FF2C2C2E">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Background" Value="#FF3A3A3C"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Seg" TargetType="Button">
      <Setter Property="Height" Value="24"/><Setter Property="MinWidth" Value="52"/><Setter Property="Background" Value="Transparent"/>
      <Setter Property="Foreground" Value="#FFFFFF"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FontSize" Value="12"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border CornerRadius="7" Background="{TemplateBinding Background}" Padding="10,0">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="7"/><Setter Property="MinWidth" Value="7"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Grid Background="Transparent">
              <Track x:Name="PART_Track" IsDirectionReversed="True">
                <Track.Thumb>
                  <Thumb>
                    <Thumb.Template>
                      <ControlTemplate TargetType="Thumb"><Border CornerRadius="3.5" Background="#59FFFFFF" Margin="1,0"/></ControlTemplate>
                    </Thumb.Template>
                  </Thumb>
                </Track.Thumb>
              </Track>
            </Grid>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>
  <Border Margin="20" CornerRadius="22" Background="#F21C1C1E" BorderBrush="#3DFFFFFF" BorderThickness="0.75">
    <Border.Effect><DropShadowEffect BlurRadius="32" ShadowDepth="8" Direction="270" Opacity="0.5" Color="#000000"/></Border.Effect>
    <Grid Margin="18,16,10,14">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>
      <DockPanel Grid.Row="0" Margin="0,0,8,0">
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Top" Margin="0,3,0,0">
          <Border Name="SegView" CornerRadius="9" Background="#FF2C2C2E" Padding="2" VerticalAlignment="Center">
            <StackPanel Orientation="Horizontal">
              <Button Name="BtnSoon" Style="{StaticResource Seg}" Content="Soon" ToolTip="Only what expired recently or expires soon"/>
              <Button Name="BtnAll" Style="{StaticResource Seg}" Content="All" ToolTip="Everything"/>
            </StackPanel>
          </Border>
          <Button Name="BtnRefresh" Style="{StaticResource Icon}" Content="&#xE72C;" ToolTip="Check again now"/>
          <Button Name="BtnPin" Style="{StaticResource Icon}" Content="&#xE718;" ToolTip="Keep open when I click elsewhere"/>
          <Button Name="BtnClose" Style="{StaticResource Icon}" Content="&#xE8BB;" FontSize="9" ToolTip="Hide (stays in the taskbar tray)"/>
        </StackPanel>
        <StackPanel>
          <TextBlock Name="Title" Text="Certificates" Foreground="#FFFFFF" FontSize="24" FontWeight="Bold"/>
          <TextBlock Name="Sub" Foreground="#98989F" FontSize="12" Margin="1,1,0,0" TextWrapping="Wrap"/>
        </StackPanel>
      </DockPanel>
      <Border Grid.Row="1" CornerRadius="10" Background="#FF2C2C2E" Padding="2" Margin="0,14,8,0">
        <UniformGrid Columns="3">
          <Button Name="BtnTabCost" Style="{StaticResource Seg}" Height="28" FontSize="13">
            <StackPanel Orientation="Horizontal">
              <Viewbox Width="15" Height="15" Margin="0,0,7,0" VerticalAlignment="Center">
                <Canvas Width="96" Height="96">
                  <Path Name="Az1" Fill="#0669BC" Data="M33.338 6.544h26.038l-27.03 80.087a4.152 4.152 0 0 1-3.933 2.824H8.149a4.145 4.145 0 0 1-3.928-5.47L29.404 9.368a4.152 4.152 0 0 1 3.934-2.825z"/>
                  <Path Name="Az2" Fill="#0078D4" Data="M71.175 60.261h-41.29a1.911 1.911 0 0 0-1.305 3.309l26.532 24.764a4.171 4.171 0 0 0 2.846 1.121h23.38z"/>
                  <Path Name="Az3" Fill="#3CCBF4" Data="M66.595 9.364a4.145 4.145 0 0 0-3.928-2.82H33.648a4.146 4.146 0 0 1 3.928 2.82l25.184 74.62a4.146 4.146 0 0 1-3.928 5.472h29.02a4.146 4.146 0 0 0 3.927-5.472z"/>
                </Canvas>
              </Viewbox>
              <TextBlock Text="Azure cost" VerticalAlignment="Center"/>
            </StackPanel>
          </Button>
          <Button Name="BtnTabCert" Style="{StaticResource Seg}" Height="28" FontSize="13" Content="Certificates"/>
          <Button Name="BtnTabAlert" Style="{StaticResource Seg}" Height="28" FontSize="13" Content="Alerts"/>
        </UniformGrid>
      </Border>
      <UniformGrid Name="Tiles" Grid.Row="2" Columns="3" Margin="-5,12,3,6">
        <Border CornerRadius="16" Background="#FF2C2C2E" Padding="12,11,14,11" Margin="5,0">
          <Grid>
            <Grid.RowDefinitions><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
            <Border Width="28" Height="28" CornerRadius="14" Background="#FF453A" HorizontalAlignment="Left">
              <TextBlock Text="&#xE783;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" Foreground="White" FontSize="14" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <TextBlock Name="StatExpired" Text="-" HorizontalAlignment="Right" VerticalAlignment="Center" Foreground="#FFFFFF" FontSize="27" FontWeight="Bold"/>
            <TextBlock Grid.Row="1" Name="LblExpired" Foreground="#98989F" FontSize="12.5" FontWeight="SemiBold" Margin="1,9,0,0"/>
          </Grid>
        </Border>
        <Border CornerRadius="16" Background="#FF2C2C2E" Padding="12,11,14,11" Margin="5,0">
          <Grid>
            <Grid.RowDefinitions><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
            <Border Width="28" Height="28" CornerRadius="14" Background="#FF9F0A" HorizontalAlignment="Left">
              <TextBlock Text="&#xE916;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" Foreground="White" FontSize="14" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <TextBlock Name="StatCritical" Text="-" HorizontalAlignment="Right" VerticalAlignment="Center" Foreground="#FFFFFF" FontSize="27" FontWeight="Bold"/>
            <TextBlock Grid.Row="1" Name="LblCritical" Foreground="#98989F" FontSize="12.5" FontWeight="SemiBold" Margin="1,9,0,0"/>
          </Grid>
        </Border>
        <Border CornerRadius="16" Background="#FF2C2C2E" Padding="12,11,14,11" Margin="5,0">
          <Grid>
            <Grid.RowDefinitions><RowDefinition/><RowDefinition/></Grid.RowDefinitions>
            <Border Width="28" Height="28" CornerRadius="14" Background="#FFD60A" HorizontalAlignment="Left">
              <TextBlock Text="&#xE787;" FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" Foreground="#1C1C1E" FontSize="14" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <TextBlock Name="StatSoon" Text="-" HorizontalAlignment="Right" VerticalAlignment="Center" Foreground="#FFFFFF" FontSize="27" FontWeight="Bold"/>
            <TextBlock Grid.Row="1" Name="LblSoon" Foreground="#98989F" FontSize="12.5" FontWeight="SemiBold" Margin="1,9,0,0"/>
          </Grid>
        </Border>
      </UniformGrid>
      <ScrollViewer Name="Scroll" Grid.Row="3" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
        <StackPanel Name="List" Margin="0,0,8,4"/>
      </ScrollViewer>
      <TextBlock Name="Footer" Grid.Row="4" Foreground="#98989F" FontSize="11.5" Margin="2,8,8,0" TextTrimming="CharacterEllipsis"/>
    </Grid>
  </Border>
</Window>
'@
$win = [Windows.Markup.XamlReader]::Load([System.Xml.XmlNodeReader]::new($xaml))
$ui = @{}
'BtnTabCert', 'BtnTabCost', 'BtnTabAlert', 'Az1', 'Az2', 'Az3', 'Title', 'Tiles', 'SegView', 'Scroll', 'BtnSoon', 'BtnAll', 'BtnPin', 'BtnRefresh', 'BtnClose', 'Sub', 'List', 'Footer', 'StatExpired', 'StatCritical', 'StatSoon', 'LblExpired', 'LblCritical', 'LblSoon' |
    ForEach-Object { $ui[$_] = $win.FindName($_) }
$ui.LblExpired.Text = 'Expired'
$ui.LblCritical.Text = "$CriticalDays days"
$ui.LblSoon.Text = "$WarnDays days"

$bc = [Windows.Media.BrushConverter]::new()
function Get-Brush($hex) { $bc.ConvertFromString($hex) }
$script:linkBrush = Get-Brush $C.Blue; $script:textBrush = Get-Brush $C.Text
function Get-Colour($days) {
    if ($days -lt 0) { $C.Red } elseif ($days -le $CriticalDays) { $C.Orange } elseif ($days -le $WarnDays) { $C.Yellow } else { $C.Green }
}
function Get-Tint($hex, $alpha = '33') { '#' + $alpha + $hex.TrimStart('#') }
$iconFont = [Windows.Media.FontFamily]::new('Segoe Fluent Icons, Segoe MDL2 Assets')
function New-Text($text, $hex, $size = 13, $weight = 'Normal') {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = $text; $t.Foreground = Get-Brush $hex; $t.FontSize = $size; $t.FontWeight = $weight; $t.TextTrimming = 'CharacterEllipsis'
    $t
}
function New-Pill($text, $hex) {
    $b = [Windows.Controls.Border]::new()
    $b.CornerRadius = [Windows.CornerRadius]::new(9); $b.Background = Get-Brush (Get-Tint $hex); $b.Padding = [Windows.Thickness]::new(8, 1, 8, 2)
    $b.Margin = [Windows.Thickness]::new(5, 0, 0, 0); $b.VerticalAlignment = 'Center'
    $b.Child = New-Text $text $hex 11.5 'SemiBold'
    $b
}

# --- tray icon -------------------------------------------------------------------------------
$tray = [Windows.Forms.NotifyIcon]::new()
$script:trayKey = ''
# The icon: a white cloud on an Azure-blue tile, with a status badge in the corner.
# The badge carries the number of items that need attention, in the colour of the most urgent one.
function New-TrayBitmap($hex, $text, [int]$size = 32) {
    $bmp = [Drawing.Bitmap]::new($size, $size)
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAlias'; $g.PixelOffsetMode = 'HighQuality'
    $g.ScaleTransform($size / 32, $size / 32)
    $col = { param($h) [Drawing.ColorTranslator]::FromHtml($h) }

    # tile
    $tile = [Drawing.Drawing2D.GraphicsPath]::new(); $d = 16
    $tile.AddArc(0.5, 0.5, $d, $d, 180, 90); $tile.AddArc(31.5 - $d, 0.5, $d, $d, 270, 90)
    $tile.AddArc(31.5 - $d, 31.5 - $d, $d, $d, 0, 90); $tile.AddArc(0.5, 31.5 - $d, $d, $d, 90, 90); $tile.CloseFigure()
    $grad = [Drawing.Drawing2D.LinearGradientBrush]::new([Drawing.PointF]::new(0, 0), [Drawing.PointF]::new(32, 32), (& $col '#4FD1F7'), (& $col '#0062B8'))
    $g.FillPath($grad, $tile)

    # cloud, moved up and left a little when a badge shares the tile
    $badge = "$text" -ne '..'
    $white = [Drawing.SolidBrush]::new([Drawing.Color]::White)
    $dx = if ($badge) { -2.5 } else { 0 }; $dy = if ($badge) { -3.5 } else { 0.5 }
    $g.FillEllipse($white, 6 + $dx, 12.5 + $dy, 10, 10)
    $g.FillEllipse($white, 10.5 + $dx, 7 + $dy, 13, 13)
    $g.FillEllipse($white, 18 + $dx, 12 + $dy, 10, 10)
    $g.FillRectangle($white, 11 + $dx, 16 + $dy, 12, 6.5)

    if ($badge) {
        # badge with a dark ring so that it stands off the tile
        $g.FillEllipse([Drawing.SolidBrush]::new((& $col '#1C1C1E')), 12.5, 12.5, 19.5, 19.5)
        $g.FillEllipse([Drawing.SolidBrush]::new((& $col $hex)), 14, 14, 16.5, 16.5)
        $ink = if ($hex -eq $C.Yellow) { [Drawing.Color]::Black } else { [Drawing.Color]::White }
        if ("$text" -eq 'ok') {
            $pen = [Drawing.Pen]::new($ink, 2.4); $pen.StartCap = 'Round'; $pen.EndCap = 'Round'; $pen.LineJoin = 'Round'
            $g.DrawLines($pen, [Drawing.PointF[]]@([Drawing.PointF]::new(18.4, 22.6), [Drawing.PointF]::new(21.2, 25.4), [Drawing.PointF]::new(26.2, 19.6)))
        } else {
            $font = [Drawing.Font]::new('Segoe UI', $(if ("$text".Length -ge 2) { 10.5 } else { 13 }), [Drawing.FontStyle]::Bold, [Drawing.GraphicsUnit]::Pixel)
            $sf = [Drawing.StringFormat]::new(); $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
            $g.DrawString("$text", $font, [Drawing.SolidBrush]::new($ink), [Drawing.RectangleF]::new(12.25, 13.5, 20, 17.5), $sf)
        }
    }
    $g.Dispose()
    $bmp
}
function Set-Tray($hex, $text, $tip) {
    $key = "$hex|$text"
    if ($key -ne $script:trayKey) {
        $tray.Icon = [Drawing.Icon]::FromHandle((New-TrayBitmap $hex $text).GetHicon())
        $script:trayKey = $key
    }
    $tray.Text = if ("$tip".Length -gt 62) { "$tip".Substring(0, 62) } else { "$tip" }
}

$script:data = $null
$script:job = $null
$script:lastError = $null
$script:hiddenAt = [datetime]::MinValue

function Get-IgnoreRules {
    if (Test-Path $IgnoreFile) { @(Get-Content $IgnoreFile | ForEach-Object { "$_".Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') }) } else { @() }
}

# Makes a row open a web page when clicked: hand cursor, the name turns blue under the pointer.
function Set-Link($row, $title, $url) {
    if (-not $url) { return }
    $row.Background = Get-Brush '#01FFFFFF'      # so that the whole row takes the click
    $row.Cursor = [Windows.Input.Cursors]::Hand
    $row.Tag = @{ Url = "$url"; Title = $title }
    $row.ToolTip = "$($row.ToolTip)`n`nClick to open in the browser".Trim()
    $row.Add_MouseEnter({ param($s, $e) $s.Tag.Title.Foreground = $script:linkBrush })
    $row.Add_MouseLeave({ param($s, $e) $s.Tag.Title.Foreground = $script:textBrush })
    $row.Add_MouseLeftButtonUp({ param($s, $e) $e.Handled = $true; try { Start-Process $s.Tag.Url } catch { } })
}
function New-Header($secName, $pillList) {
    $collapsed = @($state.Collapsed) -contains $secName
    $head = [Windows.Controls.Border]::new()
    $head.Background = Get-Brush '#01FFFFFF'; $head.Padding = [Windows.Thickness]::new(6, 14, 4, 7)
    $head.Cursor = [Windows.Input.Cursors]::Hand; $head.Tag = $secName
    $hp = [Windows.Controls.DockPanel]::new()
    $chev = New-Text ([string][char]$(if ($collapsed) { 0xE76C } else { 0xE70D })) $C.Blue 10 'SemiBold'
    $chev.FontFamily = $iconFont; $chev.VerticalAlignment = 'Center'; $chev.Margin = [Windows.Thickness]::new(10, 1, 2, 0)
    [Windows.Controls.DockPanel]::SetDock($chev, 'Right'); $null = $hp.Children.Add($chev)
    $pills = [Windows.Controls.StackPanel]::new(); $pills.Orientation = 'Horizontal'
    foreach ($p in @($pillList)) { if ($p) { $null = $pills.Children.Add($p) } }
    [Windows.Controls.DockPanel]::SetDock($pills, 'Right'); $null = $hp.Children.Add($pills)
    $null = $hp.Children.Add((New-Text $secName $C.Text 16 'Bold'))
    $head.Child = $hp
    $head.Add_MouseLeftButtonDown({
            param($s, $e)
            $n = [string]$s.Tag
            if (@($state.Collapsed) -contains $n) { $state.Collapsed = @(@($state.Collapsed) | Where-Object { $_ -ne $n }) }
            else { $state.Collapsed = @(@($state.Collapsed) + $n) }
            $e.Handled = $true
            Save-State
            Update-List
        })
    $head
}
function Add-Card {
    $card = [Windows.Controls.Border]::new()
    $card.Background = Get-Brush $C.Card; $card.CornerRadius = [Windows.CornerRadius]::new(14)
    $card.Margin = [Windows.Thickness]::new(0, 0, 0, 8)
    $stack = [Windows.Controls.StackPanel]::new(); $card.Child = $stack
    $null = $ui.List.Children.Add($card)
    $stack
}
function Add-Sep($stack, $indent = 14) {
    $sep = [Windows.Controls.Border]::new(); $sep.Height = 0.75; $sep.Background = Get-Brush $C.Sep
    $sep.Margin = [Windows.Thickness]::new($indent, 0, 0, 0)
    $null = $stack.Children.Add($sep)
}
function Add-Row($stack, $dotHex, $title, $subtitle, $rightTop, $rightTopHex, $rightBottom, $rightBottomHex, $tip, $url) {
    if ($stack.Children.Count) { Add-Sep $stack $(if ($dotHex) { 36 } else { 14 }) }
    $grid = [Windows.Controls.Grid]::new()
    foreach ($w in 'Auto', '*', 'Auto') {
        $cd = [Windows.Controls.ColumnDefinition]::new()
        $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::Auto }
        $grid.ColumnDefinitions.Add($cd)
    }
    if ($dotHex) {
        $dot = [Windows.Controls.Border]::new()
        $dot.Width = 10; $dot.Height = 10; $dot.CornerRadius = [Windows.CornerRadius]::new(5); $dot.Background = Get-Brush $dotHex
        $dot.Margin = [Windows.Thickness]::new(0, 0, 12, 0); $dot.VerticalAlignment = 'Center'
        [Windows.Controls.Grid]::SetColumn($dot, 0); $null = $grid.Children.Add($dot)
    }
    $sp = [Windows.Controls.StackPanel]::new(); $sp.VerticalAlignment = 'Center'
    $titleText = New-Text $title $C.Text 13.5
    $null = $sp.Children.Add($titleText)
    if ($subtitle) { $sub = New-Text $subtitle $C.Text2 11.5; $sub.Margin = [Windows.Thickness]::new(0, 1, 0, 0); $null = $sp.Children.Add($sub) }
    [Windows.Controls.Grid]::SetColumn($sp, 1); $null = $grid.Children.Add($sp)
    $right = [Windows.Controls.StackPanel]::new(); $right.Margin = [Windows.Thickness]::new(12, 0, 0, 0); $right.VerticalAlignment = 'Center'
    $rt = New-Text $rightTop $rightTopHex 13.5 'SemiBold'; $rt.HorizontalAlignment = 'Right'; $null = $right.Children.Add($rt)
    if ($rightBottom) {
        $rb = New-Text $rightBottom $rightBottomHex 11.5; $rb.HorizontalAlignment = 'Right'; $rb.Margin = [Windows.Thickness]::new(0, 1, 0, 0)
        $null = $right.Children.Add($rb)
    }
    [Windows.Controls.Grid]::SetColumn($right, 2); $null = $grid.Children.Add($right)
    $row = [Windows.Controls.Border]::new()
    $row.Padding = [Windows.Thickness]::new(14, 8, 14, 9); $row.Child = $grid
    if ($tip) { $row.ToolTip = $tip }
    Set-Link $row $titleText $url
    $null = $stack.Children.Add($row)
}
# a rising cost is the bad direction: red from +10%, orange from +3%, green from -3%
function Get-CostColour($p) {
    if ($null -eq $p) { $C.Text2 } elseif ($p -ge 10) { $C.Red } elseif ($p -ge 3) { $C.Orange } elseif ($p -le -3) { $C.Green } else { $C.Text2 }
}
function New-CostTile($caption, [double]$total, [int]$days, $chg, $cur) {
    $sp = [Windows.Controls.StackPanel]::new(); $sp.Margin = [Windows.Thickness]::new(14, 12, 12, 12)
    $null = $sp.Children.Add((New-Text $caption.ToUpper() $C.Text2 11 'SemiBold'))
    $line = [Windows.Controls.StackPanel]::new(); $line.Orientation = 'Horizontal'; $line.Margin = [Windows.Thickness]::new(0, 3, 0, 0)
    $null = $line.Children.Add((New-Text (Format-Money ($total / $days) $cur) $C.Text 24 'Bold'))
    $per = New-Text ' / day' $C.Text2 12.5; $per.VerticalAlignment = 'Bottom'; $per.Margin = [Windows.Thickness]::new(2, 0, 0, 4)
    $null = $line.Children.Add($per)
    $null = $sp.Children.Add($line)
    $null = $sp.Children.Add((New-Text "$(Format-Money $total $cur) in total" $C.Text2 12))
    $pill = New-Pill (Format-Change $chg) (Get-CostColour $chg)
    $pill.Margin = [Windows.Thickness]::new(0, 8, 0, 0); $pill.HorizontalAlignment = 'Left'
    $null = $sp.Children.Add($pill)
    $vs = New-Text "vs the $days days before" $C.Text2 11; $vs.Margin = [Windows.Thickness]::new(1, 3, 0, 0)
    $null = $sp.Children.Add($vs)
    $sp
}
function Add-CostSection {
    $secName = 'Azure cost'
    $m = $null
    if ($script:data.Cost -and @($script:data.Cost.Subs).Count) { try { $m = Get-CostModel $script:data.Cost } catch { } }
    if (-not $m) {
        $stack = Add-Card
        $none = New-Text 'Cost figures arrive with the next check' $C.Text2 12.5
        $none.Margin = [Windows.Thickness]::new(14, 11, 14, 11); $null = $stack.Children.Add($none)
        return
    }
    $cur = $m.Cur

    # 1. the two periods side by side, then the daily bars
    $stack = Add-Card
    $two = [Windows.Controls.Grid]::new()
    foreach ($i in 0, 1) { $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = [Windows.GridLength]::new(1, 'Star'); $two.ColumnDefinitions.Add($cd) }
    $t7 = New-CostTile 'Last 7 days' $m.L7 7 $m.Chg7 $cur
    $t30 = New-CostTile 'Last 30 days' $m.L30 30 $m.Chg30 $cur
    $mid = [Windows.Controls.Border]::new(); $mid.Width = 0.75; $mid.Background = Get-Brush $C.Sep; $mid.HorizontalAlignment = 'Left'
    $mid.Margin = [Windows.Thickness]::new(0, 12, 0, 12)
    [Windows.Controls.Grid]::SetColumn($t7, 0); [Windows.Controls.Grid]::SetColumn($t30, 1); [Windows.Controls.Grid]::SetColumn($mid, 1)
    $null = $two.Children.Add($t7); $null = $two.Children.Add($t30); $null = $two.Children.Add($mid)
    $null = $stack.Children.Add($two)
    Add-Sep $stack

    $chartBox = [Windows.Controls.StackPanel]::new(); $chartBox.Margin = [Windows.Thickness]::new(14, 10, 14, 12)
    $cap = [Windows.Controls.DockPanel]::new()
    $capR = New-Text "up to $($m.Through.ToString('d MMM'))" $C.Text2 11; [Windows.Controls.DockPanel]::SetDock($capR, 'Right')
    $null = $cap.Children.Add($capR)
    $null = $cap.Children.Add((New-Text 'DAILY COST, 30 DAYS' $C.Text2 11 'SemiBold'))
    $null = $chartBox.Children.Add($cap)
    $bars = [Windows.Controls.Primitives.UniformGrid]::new(); $bars.Rows = 1; $bars.Columns = 30; $bars.Height = 54
    $bars.Margin = [Windows.Thickness]::new(-1, 8, -1, 0)
    $n = $m.Tot.Length
    $max = [math]::Max(0.01, (($m.Tot[($n - 30)..($n - 1)] | Measure-Object -Maximum).Maximum))
    for ($i = $n - 30; $i -lt $n; $i++) {
        $day = $m.Through.AddDays($i - $n + 1)
        $b = [Windows.Controls.Border]::new()
        $b.Height = [math]::Max(2, $m.Tot[$i] / $max * 54); $b.VerticalAlignment = 'Bottom'
        $b.Margin = [Windows.Thickness]::new(1, 0, 1, 0); $b.CornerRadius = [Windows.CornerRadius]::new(2.5)
        $b.Background = Get-Brush $(if ($i -ge $n - 7) { $C.Blue } else { '#FF5A5A5E' })
        $b.ToolTip = "$($day.ToString('ddd d MMM')): $(Format-Money $m.Tot[$i] $cur)"
        $null = $bars.Children.Add($b)
    }
    $null = $chartBox.Children.Add($bars)
    $null = $stack.Children.Add($chartBox)

    # 2. the month
    $stack = Add-Card
    $hexMonth = Get-CostColour $m.ChgMonth
    Add-Row $stack $null "$($m.MonthName) so far" "$(($m.Through.AddDays(1)).Day - 1) full day(s)" (Format-Money $m.Mtd $cur) $C.Text $null $null $null
    Add-Row $stack $null "$($m.MonthName) forecast" "at the 7-day rate; $($m.PrevMonthName) closed at $(Format-Money $m.PrevMonth $cur)" (Format-Money $m.Forecast $cur) $C.Text (Format-Change $m.ChgMonth) $hexMonth `
        'Month so far plus the average of the last 7 days for every day that is left'
    $avg30 = $m.L30 / 30
    Add-Row $stack $null 'Most expensive day' "$($m.PeakDay.ToString('ddd d MMM')), in the last 30 days" (Format-Money $m.Peak $cur) $C.Text `
        "$(Format-Change (Get-Change $m.Peak $avg30)) vs average" $C.Text2 $null

    # 3. per subscription
    $stack = Add-Card
    foreach ($s in $m.Subs) {
        $hex = Get-CostColour $s.Chg7
        Add-Row $stack $(if ($hex -eq $C.Text2) { '#FF636366' } else { $hex }) $s.Name "30 d: $(Format-Money ($s.L30 / 30) $cur)/day   $(Format-Change $s.Chg30)" `
            "$(Format-Money ($s.L7 / 7) $cur)/day" $C.Text (Format-Change $s.Chg7) $hex `
            "$($s.Name)`nLast 7 days: $(Format-Money $s.L7 $cur) ($(Format-Change $s.Chg7) vs the 7 days before)`nLast 30 days: $(Format-Money $s.L30 $cur) ($(Format-Change $s.Chg30) vs the 30 days before)" $s.Url
    }

    # 4. the services that moved most in the last 7 days
    $movers = @($m.Services | Where-Object { [math]::Abs($_.Delta) -ge 0.5 } | Select-Object -First 5)
    if ($movers.Count) {
        $stack = Add-Card
        $t = New-Text 'BIGGEST CHANGES BY SERVICE, 7 DAYS' $C.Text2 11 'SemiBold'; $t.Margin = [Windows.Thickness]::new(14, 10, 14, 8)
        $null = $stack.Children.Add($t)
        foreach ($v in $movers) {
            $hex = if ($v.Delta -gt 0) { if ($null -eq $v.Chg -or $v.Chg -ge 10) { $C.Red } else { $C.Orange } } else { $C.Green }
            $sign = if ($v.Delta -gt 0) { '+' } else { '-' }
            Add-Row $stack $hex $v.Name "$(Format-Money $v.Prev $cur)/day before, $(Format-Money $v.Last $cur)/day now" `
                "$sign$(Format-Money ([math]::Abs($v.Delta)) $cur)/day" $hex (Format-Change $v.Chg) $C.Text2 $null
        }
    }
}

function ConvertFrom-Iso($v) {
    if ($v -is [datetime]) { return $v.ToUniversalTime() }
    [datetime]::Parse("$v", [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
}
function Format-Ago([datetime]$utc) {
    $s = [datetime]::UtcNow - $utc
    if ($s.TotalMinutes -lt 60) { "$([math]::Max(1, [int]$s.TotalMinutes)) min ago" } elseif ($s.TotalHours -lt 48) { "$([int]$s.TotalHours) h ago" } else { "$([int]$s.TotalDays) d ago" }
}
function Get-AlertModel($a, [bool]$all) {
    if (-not $a) { return $null }
    $fired = @(@($a.Fired) | Where-Object { $_ } | ForEach-Object {
            [pscustomobject]@{ Sev = $_.Sev; Rule = $_.Rule; Target = $_.Target; Service = $_.Service; Sub = $_.Sub; Url = $_.Url
                Count = [int]$_.Count; Recent = [int]$_.Recent; Last = ConvertFrom-Iso $_.Last; First = ConvertFrom-Iso $_.First }
        })
    $health = @(@($a.Health) | Where-Object { $_ } | ForEach-Object {
            [pscustomobject]@{ Id = $_.Id; Type = $_.Type; Status = $_.Status; Level = $_.Level; Title = $_.Title; Service = $_.Service
                Services = [int]$_.Services; Subs = [int]$_.Subs; Started = ConvertFrom-Iso $_.Started; Updated = ConvertFrom-Iso $_.Updated }
        })
    $week = [datetime]::UtcNow.AddDays(-7)
    $rank = @{ Critical = 0; Warning = 1; Informational = 2 }
    $byLevel = { param($t) @($health | Where-Object { $t -contains $_.Type -and $_.Status -eq 'Active' } | Sort-Object @{ e = { $rank["$($_.Level)"] } }, @{ e = { $_.Updated }; Descending = $true }) }
    [pscustomobject]@{
        Fired = @($fired | Where-Object { $all -or $_.Recent -gt 0 } | Sort-Object Sev, @{ e = { $_.Last }; Descending = $true })
        FiredRecent = [int](($fired | Measure-Object Recent -Sum).Sum)
        IssuesActive = @($health | Where-Object { $_.Type -eq 'ServiceIssue' -and $_.Status -eq 'Active' }).Count
        Status = $a.Status
        Claude = $a.Claude
        Sections = [ordered]@{
            'Service issues'      = @($health | Where-Object { $_.Type -eq 'ServiceIssue' -and ($_.Status -eq 'Active' -or $_.Updated -gt $week) } | Sort-Object Status, @{ e = { $_.Updated }; Descending = $true })
            'Security advisories' = & $byLevel @('SecurityAdvisory')
            'Health advisories'   = & $byLevel @('HealthAdvisory', 'Billing')
            'Planned maintenance' = @($health | Where-Object { $_.Type -eq 'PlannedMaintenance' -and $_.Status -eq 'Active' } | Sort-Object Started)
        }
    }
}
function Add-Note($stack, $text) {
    $t = New-Text $text $C.Text2 12.5; $t.Margin = [Windows.Thickness]::new(14, 11, 14, 11); $t.TextWrapping = 'Wrap'
    $null = $stack.Children.Add($t)
}
function Add-AlertsSection($am) {
    if (-not $am) { Add-Note (Add-Card) 'Alerts arrive with the next check'; return }
    $all = [bool]$state.ShowAll

    # 1. my own monitoring
    $name = 'Fired alerts'
    $sev0 = @($am.Fired | Where-Object Sev -eq 'Sev0').Count; $sev1 = @($am.Fired | Where-Object Sev -eq 'Sev1').Count
    $pills = @()
    if ($sev0) { $pills += New-Pill "$sev0" $C.Red }
    if ($sev1) { $pills += New-Pill "$sev1" $C.Orange }
    $pills += New-Pill "$($am.Fired.Count)" $C.Text2
    $null = $ui.List.Children.Add((New-Header $name $pills))
    if (@($state.Collapsed) -notcontains $name) {
        $stack = Add-Card
        if (-not $am.Fired.Count) { Add-Note $stack $(if ($all) { 'No alert is in the fired state' } else { 'Nothing fired in the last 7 days' }) }
        foreach ($f in $am.Fired) {
            $hex = switch ($f.Sev) { 'Sev0' { $C.Red } 'Sev1' { $C.Orange } 'Sev2' { $C.Yellow } default { $C.Blue } }
            $n = if ($all) { $f.Count } else { $f.Recent }
            $title = if ($f.Rule) { $f.Rule } else { "$($f.Service) alert" }
            Add-Row $stack $hex $title "$($f.Target)  -  $($f.Sub)" (Format-Ago $f.Last) $hex "$($f.Sev)$(if ($n -gt 1) { ", $n times" })" $C.Text2 `
                "$title`nTarget: $($f.Target)`nSubscription: $($f.Sub)`nSource: $($f.Service)`nSeverity: $($f.Sev)`nFired $($f.Count) time(s) in the last 30 days, $($f.Recent) in the last 7`nFirst $($f.First.ToLocalTime().ToString('d MMM HH:mm')), last $($f.Last.ToLocalTime().ToString('d MMM HH:mm'))" $f.Url
        }
    }

    # 2. the public Azure status page
    $name = 'Azure status'
    $items = @(); if ($am.Status) { $items = @($am.Status.Items | Where-Object { $_ }) }
    $okStatus = $am.Status -and $am.Status.Ok
    $pill = if (-not $okStatus) { New-Pill 'unknown' $C.Text2 } elseif ($items.Count) { New-Pill "$($items.Count)" $C.Red } else { New-Pill 'OK' $C.Green }
    $null = $ui.List.Children.Add((New-Header $name @($pill)))
    if (@($state.Collapsed) -notcontains $name) {
        $stack = Add-Card
        if (-not $okStatus) { Add-Note $stack 'The status page could not be read from this PC' }
        elseif (-not $items.Count) { Add-Row $stack $C.Green 'No open incident' 'azure.status.microsoft, all regions' 'OK' $C.Green $null $null $null 'https://azure.status.microsoft/status' }
        foreach ($i in $items) { Add-Row $stack $C.Red $i.Title 'azure.status.microsoft' 'Open' $C.Red "$($i.Published)" $C.Text2 $i.Title 'https://azure.status.microsoft/status' }
    }

    # 2b. the public Claude status page
    $name = 'Claude status'
    $cl = $am.Claude
    $clOk = $cl -and $cl.Ok
    $impactHex = { param($i) switch ("$i") { 'none' { $C.Green } 'operational' { $C.Green } 'minor' { $C.Yellow } 'degraded_performance' { $C.Yellow } 'maintenance' { $C.Blue } 'under_maintenance' { $C.Blue }
            'major' { $C.Orange } 'partial_outage' { $C.Orange } default { $C.Red } } }
    $words = { param($t) $w = "$t".Replace('_', ' '); if ($w) { $w.Substring(0, 1).ToUpper() + $w.Substring(1) } else { $w } }
    $pill = if (-not $clOk) { New-Pill 'unknown' $C.Text2 } elseif ($cl.Indicator -eq 'none') { New-Pill 'OK' $C.Green } else { New-Pill (& $words $cl.Indicator) (& $impactHex $cl.Indicator) }
    $null = $ui.List.Children.Add((New-Header $name @($pill)))
    if (@($state.Collapsed) -notcontains $name) {
        $stack = Add-Card
        if (-not $clOk) { Add-Note $stack 'The status page could not be read from this PC' }
        else {
            $comps = @($cl.Components | Where-Object { $_ })
            $bad = @($comps | Where-Object { $_.Status -ne 'operational' })
            $hex = & $impactHex $cl.Indicator
            Add-Row $stack $hex $cl.Description "status.claude.com, $($comps.Count - $bad.Count) of $($comps.Count) services operational" $(if ($cl.Indicator -eq 'none') { 'OK' } else { & $words $cl.Indicator }) $hex $null $null `
                (($comps | ForEach-Object { "$($_.Name): $(& $words $_.Status)" }) -join "`n") 'https://status.claude.com'
            foreach ($comp in $bad) { $h = & $impactHex $comp.Status; Add-Row $stack $h $comp.Name 'Service' (& $words $comp.Status) $h $null $null $null 'https://status.claude.com' }   # not `$c`: that would shadow the palette `$C`
            foreach ($i in @($cl.Incidents | Where-Object { $_ })) {
                $h = & $impactHex $i.Impact
                Add-Row $stack $h $i.Name "Incident, impact $($i.Impact)" (& $words $i.Status) $h "updated $(Format-Ago (ConvertFrom-Iso $i.Updated))" $C.Text2 $i.Name 'https://status.claude.com'
            }
        }
    }

    # 3. Service Health events that touch my subscriptions
    foreach ($name in $am.Sections.Keys) {
        $rows = @($am.Sections[$name])
        $pills = @()
        $nCrit = @($rows | Where-Object { $_.Level -eq 'Critical' -and $_.Status -eq 'Active' }).Count
        $nWarn = @($rows | Where-Object { $_.Level -eq 'Warning' -and $_.Status -eq 'Active' }).Count
        if ($nCrit) { $pills += New-Pill "$nCrit" $C.Red }
        if ($nWarn) { $pills += New-Pill "$nWarn" $C.Orange }
        $pills += New-Pill "$($rows.Count)" $C.Text2
        $null = $ui.List.Children.Add((New-Header $name $pills))
        if (@($state.Collapsed) -contains $name) { continue }
        $stack = Add-Card
        if (-not $rows.Count) { Add-Note $stack $(if ($name -eq 'Service issues') { 'No service issue, open or closed in the last 7 days' } else { 'Nothing active' }) }
        foreach ($h in $rows) {
            $resolved = $h.Status -ne 'Active'
            $hex = if ($resolved) { $C.Green } elseif ($h.Level -eq 'Critical') { $C.Red } elseif ($h.Level -eq 'Warning') { $C.Orange } else { '#FF636366' }
            $svc = "$($h.Service)$(if ($h.Services -gt 1) { " +$($h.Services - 1)" })"
            if ($name -eq 'Service issues') { $rt = if ($resolved) { 'Resolved' } else { 'Active' }; $rtHex = $hex; $rb = "since $($h.Started.ToLocalTime().ToString('d MMM'))" }
            else { $rt = $h.Started.ToLocalTime().ToString('d MMM yyyy'); $rtHex = $C.Text; $rb = "updated $(Format-Ago $h.Updated)" }
            $menu = switch ($h.Type) { 'ServiceIssue' { 'serviceIssues' } 'PlannedMaintenance' { 'plannedMaintenance' } 'SecurityAdvisory' { 'securityAdvisories' } default { 'healthAdvisories' } }
            $hUrl = "https://portal.azure.com/#view/Microsoft_Azure_Health/AzureHealthBrowseBlade/~/$menu/trackingId/$($h.Id)"
            Add-Row $stack $hex $h.Title "$svc  -  $($h.Id)" $rt $rtHex $rb $C.Text2 `
                "$($h.Title)`nTracking ID: $($h.Id)`nService: $svc`nLevel: $($h.Level), status: $($h.Status)`nSubscriptions affected: $($h.Subs)`nStarted $($h.Started.ToLocalTime().ToString('d MMM yyyy HH:mm')), updated $($h.Updated.ToLocalTime().ToString('d MMM yyyy HH:mm'))" $hUrl
        }
    }
}

function Update-List {
    $ui.List.Children.Clear()
    $ui.BtnSoon.Background = Get-Brush $(if ($state.ShowAll) { 'Transparent' } else { $C.Sel })
    $ui.BtnAll.Background = Get-Brush $(if ($state.ShowAll) { $C.Sel } else { 'Transparent' })
    $ui.BtnPin.Foreground = Get-Brush $(if ($state.Pinned) { $C.Orange } else { $C.Blue })
    $costTab = $state.Tab -eq 'Cost'
    $alertTab = $state.Tab -eq 'Alerts'
    $ui.BtnTabCert.Background = Get-Brush $(if ($costTab -or $alertTab) { 'Transparent' } else { $C.Sel })
    $ui.BtnTabAlert.Background = Get-Brush $(if ($alertTab) { $C.Sel } else { 'Transparent' })
    $ui.BtnSoon.Content = if ($alertTab) { 'Recent' } else { 'Soon' }
    $ui.BtnSoon.ToolTip = if ($alertTab) { 'Alerts fired in the last 7 days' } else { 'Only what expired recently or expires soon' }
    $ui.BtnTabCost.Background = Get-Brush $(if ($costTab) { '#0078D4' } else { 'Transparent' })   # Azure blue
    $ui.Az1.Fill = Get-Brush $(if ($costTab) { '#D9FFFFFF' } else { '#0669BC' })
    $ui.Az2.Fill = Get-Brush $(if ($costTab) { '#FFFFFF' } else { '#0078D4' })
    $ui.Az3.Fill = Get-Brush $(if ($costTab) { '#FFFFFF' } else { '#3CCBF4' })
    $ui.Title.Text = if ($costTab) { 'Azure cost' } elseif ($alertTab) { 'Alerts' } else { 'Certificates' }
    $ui.Tiles.Visibility = $ui.SegView.Visibility = if ($costTab) { 'Collapsed' } else { 'Visible' }
    $ui.Scroll.Margin = [Windows.Thickness]::new(0, $(if ($costTab) { 14 } else { 0 }), 0, 0)
    if (-not $script:data) {
        $ui.Sub.Text = if ($script:lastError) { $script:lastError } else { 'Checking the tenant, this takes about a minute...' }
        Set-Tray '#8E8E93' '..' 'Certificates: checking'
        return
    }
    $rules = @(Get-IgnoreRules)
    $keep = { param($r) foreach ($p in $rules) { if ($r.Name -like $p -or $r.Detail -like $p) { return $false } }; $true }
    $shown = [pscustomobject]@{ Items = @(@($script:data.Items) + @(Get-WatchItems)) }
    $allRows = @(Get-View $shown $true | Where-Object { & $keep $_ })
    $rows = @(Get-View $shown ([bool]$state.ShowAll) | Where-Object { & $keep $_ })
    $expired = @($allRows | Where-Object { $_.Days -lt 0 -and $_.Days -ge - $HideExpiredOlderThanDays }).Count
    $crit = @($allRows | Where-Object { $_.Days -ge 0 -and $_.Days -le $CriticalDays }).Count
    $soon = @($allRows | Where-Object { $_.Days -gt $CriticalDays -and $_.Days -le $WarnDays }).Count
    $ui.StatExpired.Text = "$expired"; $ui.StatCritical.Text = "$crit"; $ui.StatSoon.Text = "$soon"
    $ui.LblExpired.Text = 'Expired'; $ui.LblCritical.Text = "$CriticalDays days"; $ui.LblSoon.Text = "$WarnDays days"
    $am = $null
    if ($alertTab) {
        try { $am = Get-AlertModel $script:data.Alerts ([bool]$state.ShowAll) } catch { }
        $ui.LblExpired.Text = 'Fired, 7 days'; $ui.LblCritical.Text = 'Service issues'; $ui.LblSoon.Text = 'Security adv.'
        $ui.StatExpired.Text = if ($am) { "$($am.FiredRecent)" } else { '-' }
        $ui.StatCritical.Text = if ($am) { "$($am.IssuesActive)" } else { '-' }
        $ui.StatSoon.Text = if ($am) { "$(@($am.Sections['Security advisories']).Count)" } else { '-' }
    }

    # alerts that fired in the last 7 days count too, one per rule and target
    $firedNow = @(); if ($script:data.Alerts) { $firedNow = @(@($script:data.Alerts.Fired) | Where-Object { $_ -and [int]$_.Recent -gt 0 }) }
    $firedHigh = @($firedNow | Where-Object { $_.Sev -in 'Sev0', 'Sev1' }).Count
    $attention = $expired + $crit + $firedNow.Count
    $trayHex = if ($expired -or $firedHigh) { $C.Red } elseif ($crit -or $firedNow.Count) { $C.Orange } elseif ($soon) { $C.Yellow } else { $C.Green }
    $trayText = if ($attention -gt 99) { '99' } elseif ($attention) { "$attention" } elseif ($soon) { "$soon" } else { 'ok' }
    Set-Tray $trayHex $trayText "Alerts fired: $($firedNow.Count) | Certs: $expired expired, $crit in $CriticalDays d, $soon in $WarnDays d"

    $at = [datetime]::Parse($script:data.At, [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToLocalTime()
    $ui.Sub.Text = "Updated $($at.ToString('d MMM, HH:mm'))" + $(if ($script:job) { '  -  checking again...' } else { "  -  next at $($at.AddMinutes($RefreshMinutes).ToString('HH:mm'))" })

    $sections = [ordered]@{
        'Power Pages'             = @('Power Pages certificate')
        'Key Vault (AKV)'         = @('Key Vault certificate')
        'Served on gateways'      = @('Served on gateway')
        'Enterprise applications' = @('Power Pages site key', 'App certificate', 'App secret')
    }
    if ($costTab) { Add-CostSection }
    if ($alertTab) { Add-AlertsSection $am }
    $extra = @($allRows | Where-Object { $_.Section -and -not $sections.Contains("$($_.Section)") } | ForEach-Object { "$($_.Section)" } | Select-Object -Unique)
    foreach ($secName in $(if ($costTab -or $alertTab) { @() } else { @($sections.Keys) + $extra })) {
        $secRows = @($rows | Where-Object { if ($_.Section) { $_.Section -eq $secName } else { $sections[$secName] -contains $_.Kind } })
        $nExp = @($secRows | Where-Object { $_.Days -lt 0 }).Count
        $nCrit = @($secRows | Where-Object { $_.Days -ge 0 -and $_.Days -le $CriticalDays }).Count
        $nSoon = @($secRows | Where-Object { $_.Days -gt $CriticalDays -and $_.Days -le $WarnDays }).Count
        $collapsed = @($state.Collapsed) -contains $secName

        # section header, outside the card as in a grouped list
        $head = [Windows.Controls.Border]::new()
        $head.Background = Get-Brush '#01FFFFFF'; $head.Padding = [Windows.Thickness]::new(6, 14, 4, 7)
        $head.Cursor = [Windows.Input.Cursors]::Hand; $head.Tag = $secName
        $hp = [Windows.Controls.DockPanel]::new()
        $chev = New-Text ([string][char]$(if ($collapsed) { 0xE76C } else { 0xE70D })) $C.Blue 10 'SemiBold'
        $chev.FontFamily = $iconFont; $chev.VerticalAlignment = 'Center'; $chev.Margin = [Windows.Thickness]::new(10, 1, 2, 0)
        [Windows.Controls.DockPanel]::SetDock($chev, 'Right'); $null = $hp.Children.Add($chev)
        $pills = [Windows.Controls.StackPanel]::new(); $pills.Orientation = 'Horizontal'
        if ($nExp) { $null = $pills.Children.Add((New-Pill "$nExp" $C.Red)) }
        if ($nCrit) { $null = $pills.Children.Add((New-Pill "$nCrit" $C.Orange)) }
        if ($nSoon) { $null = $pills.Children.Add((New-Pill "$nSoon" $C.Yellow)) }
        $null = $pills.Children.Add((New-Pill "$($secRows.Count)" $C.Text2))
        [Windows.Controls.DockPanel]::SetDock($pills, 'Right'); $null = $hp.Children.Add($pills)
        $null = $hp.Children.Add((New-Text $secName $C.Text 16 'Bold'))
        $head.Child = $hp
        $head.Add_MouseLeftButtonDown({
                param($s, $e)
                $n = [string]$s.Tag
                if (@($state.Collapsed) -contains $n) { $state.Collapsed = @(@($state.Collapsed) | Where-Object { $_ -ne $n }) }
                else { $state.Collapsed = @(@($state.Collapsed) + $n) }
                $e.Handled = $true
                Save-State
                Update-List
            })
        $null = $ui.List.Children.Add($head)
        if ($collapsed) { continue }

        $card = [Windows.Controls.Border]::new()
        $card.Background = Get-Brush $C.Card; $card.CornerRadius = [Windows.CornerRadius]::new(14)
        $stack = [Windows.Controls.StackPanel]::new(); $card.Child = $stack
        $null = $ui.List.Children.Add($card)
        if (-not $secRows.Count) {
            $none = New-Text $(if ($secName -eq 'Power Pages') { 'Nothing here. Site certificates can be added by hand: Edit watch list in the tray menu' } else { 'Nothing in this view' }) $C.Text2 12.5
            $none.Margin = [Windows.Thickness]::new(14, 11, 14, 11)
            $null = $stack.Children.Add($none)
        }
        $first = $true
        foreach ($r in $secRows) {
            $hex = Get-Colour $r.Days
            if (-not $first) {
                $sep = [Windows.Controls.Border]::new(); $sep.Height = 0.75; $sep.Background = Get-Brush $C.Sep
                $sep.Margin = [Windows.Thickness]::new(36, 0, 0, 0)
                $null = $stack.Children.Add($sep)
            }
            $first = $false
            $grid = [Windows.Controls.Grid]::new()
            foreach ($w in 'Auto', '*', 'Auto') {
                $cd = [Windows.Controls.ColumnDefinition]::new()
                $cd.Width = if ($w -eq '*') { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::Auto }
                $grid.ColumnDefinitions.Add($cd)
            }
            $dot = [Windows.Controls.Border]::new()
            $dot.Width = 10; $dot.Height = 10; $dot.CornerRadius = [Windows.CornerRadius]::new(5); $dot.Background = Get-Brush $hex
            $dot.Margin = [Windows.Thickness]::new(0, 0, 12, 0); $dot.VerticalAlignment = 'Center'
            [Windows.Controls.Grid]::SetColumn($dot, 0); $null = $grid.Children.Add($dot)

            $sp = [Windows.Controls.StackPanel]::new(); $sp.VerticalAlignment = 'Center'
            $nameText = New-Text $r.Name $C.Text 13.5
            $null = $sp.Children.Add($nameText)
            $sub = New-Text $(if ($r.Section) { $r.Detail } elseif ($secName -eq 'Enterprise applications') { if ($r.Kind -eq 'Power Pages site key') { "Power Pages site key  -  $($r.Detail)" } else { $r.Kind } } else { $r.Detail }) $C.Text2 11.5
            $sub.Margin = [Windows.Thickness]::new(0, 1, 0, 0)
            $null = $sp.Children.Add($sub)
            [Windows.Controls.Grid]::SetColumn($sp, 1); $null = $grid.Children.Add($sp)

            $right = [Windows.Controls.StackPanel]::new(); $right.Margin = [Windows.Thickness]::new(12, 0, 0, 0); $right.VerticalAlignment = 'Center'
            $dt = New-Text $(if ($r.Days -lt 0) { "$(-$r.Days) d ago" } elseif ($r.Days -eq 0) { 'Today' } else { "$($r.Days) d" }) $hex 13.5 'SemiBold'
            $dt.HorizontalAlignment = 'Right'
            $dd = New-Text $r.Expires.ToLocalTime().ToString('d MMM yyyy') $C.Text2 11.5
            $dd.HorizontalAlignment = 'Right'; $dd.Margin = [Windows.Thickness]::new(0, 1, 0, 0)
            $null = $right.Children.Add($dt); $null = $right.Children.Add($dd)
            [Windows.Controls.Grid]::SetColumn($right, 2); $null = $grid.Children.Add($right)

            $row = [Windows.Controls.Border]::new()
            $row.Padding = [Windows.Thickness]::new(14, 8, 14, 9)
            $row.ToolTip = "$($r.Name)`n$($r.Kind) - $($r.Detail)`nExpires $($r.Expires.ToLocalTime().ToString('d MMM yyyy HH:mm'))"
            $row.Child = $grid
            Set-Link $row $nameText $r.Url
            $null = $stack.Children.Add($row)
        }
    }
    $w = @($script:data.Warnings)
    $bits = @()
    if ($script:lastError) { $bits += $script:lastError }
    if ($w.Count) { $bits += "$($w.Count) warning(s), hover to read" }
    if ($rules.Count) { $bits += "$($rules.Count) ignore rule(s)" }
    if ($script:watchBad) { $bits += "$($script:watchBad) watch-list line(s) not understood" }
    $ui.Footer.Text = $bits -join '   |   '
    $ui.Footer.ToolTip = if ($w.Count) { $w -join "`n" } else { $null }
}

function Start-Check {
    if ($script:job) { return }
    $script:lastError = $null
    $script:job = Start-ThreadJob -ScriptBlock $Collector
    Update-List
}

function Show-Panel {
    $wa = [Windows.SystemParameters]::WorkArea
    $win.Left = $wa.Right - $win.Width + 8
    $win.Top = $wa.Bottom - $win.Height + 10
    Update-List
    $win.Show()
    $null = $win.Activate()
}
function Switch-Panel {
    if ($win.IsVisible) { $win.Hide() }
    elseif (([datetime]::UtcNow - $script:hiddenAt).TotalMilliseconds -gt 400) { Show-Panel }
}
function Set-Startup([bool]$on) { if ($on) { $null = Enable-Autostart } else { $null = Disable-Autostart } }
function Stop-Widget {
    Save-State
    if ($script:job) { Stop-Job $script:job -ErrorAction SilentlyContinue }
    $tray.Visible = $false; $tray.Dispose()
    [Windows.Threading.Dispatcher]::CurrentDispatcher.InvokeShutdown()
}

if (Test-Path $CacheFile) { try { $script:data = Get-Content $CacheFile -Raw | ConvertFrom-Json } catch { } }

if ($Snapshot) {
    $win.Height = $SnapshotHeight; $win.Left = 0; $win.Top = 0
    Update-List
    $win.Show(); $win.UpdateLayout()
    $win.Dispatcher.Invoke([action] { }, [Windows.Threading.DispatcherPriority]::ContextIdle)
    $rtb = [Windows.Media.Imaging.RenderTargetBitmap]::new(472, $SnapshotHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($win.Content)
    $enc = [Windows.Media.Imaging.PngBitmapEncoder]::new()
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    $fs = [IO.File]::Create($Snapshot); $enc.Save($fs); $fs.Dispose()
    $win.Hide(); $tray.Dispose()
    return
}

$menu = [Windows.Forms.ContextMenuStrip]::new()
$miOpen = $menu.Items.Add('Open'); $miOpen.Add_Click({ Show-Panel })
$miRefresh = $menu.Items.Add('Check now'); $miRefresh.Add_Click({ Start-Check })
$null = $menu.Items.Add([Windows.Forms.ToolStripSeparator]::new())
$miStart = [Windows.Forms.ToolStripMenuItem]::new('Start with Windows'); $miStart.Checked = Test-Autostart
$miStart.Add_Click({ Set-Startup (-not (Test-Autostart)); $miStart.Checked = Test-Autostart })
$null = $menu.Items.Add($miStart)
$miIgnore = $menu.Items.Add('Edit ignore list'); $miIgnore.Add_Click({ Start-Process notepad.exe $IgnoreFile })
$miWatch = $menu.Items.Add('Edit watch list'); $miWatch.Add_Click({ Start-Process notepad.exe $WatchFile })
$null = $menu.Items.Add([Windows.Forms.ToolStripSeparator]::new())
$miExit = $menu.Items.Add('Exit'); $miExit.Add_Click({ Stop-Widget })
$tray.ContextMenuStrip = $menu
$tray.Add_MouseClick({ param($s, $e) if ($e.Button -eq [Windows.Forms.MouseButtons]::Left) { Switch-Panel } })
Set-Tray '#8E8E93' '..' 'Certificates: starting'
$tray.Visible = $true

# poll the background check once a second
$poll = [Windows.Threading.DispatcherTimer]::new()
$poll.Interval = [timespan]::FromSeconds(1)
$poll.Add_Tick({
        if ($script:job -and $script:job.State -in 'Completed', 'Failed', 'Stopped') {
            try {
                $r = Receive-Job $script:job -ErrorAction Stop
                if ($r -and $r.Items) {
                    $script:data = [pscustomobject]$r
                    $script:data | ConvertTo-Json -Depth 8 | Set-Content $CacheFile -Encoding utf8
                } else { $script:lastError = 'The check returned nothing. Is the Azure CLI signed in (az login)?' }
            } catch { $script:lastError = "Check failed: $($_.Exception.Message)" }
            Remove-Job $script:job -Force -ErrorAction SilentlyContinue
            $script:job = $null
            Update-List
        }
    })
$poll.Start()

$auto = [Windows.Threading.DispatcherTimer]::new()
$auto.Interval = [timespan]::FromMinutes($RefreshMinutes)
$auto.Add_Tick({ Start-Check })
$auto.Start()

$win.Add_MouseLeftButtonDown({ if ($state.Pinned) { try { $win.DragMove() } catch { } } })
$win.Add_Deactivated({ if (-not $state.Pinned -and $win.IsVisible) { $script:hiddenAt = [datetime]::UtcNow; $win.Hide() } })
$win.Add_Closing({ param($s, $e) $e.Cancel = $true; $win.Hide() })
$ui.BtnClose.Add_Click({ $win.Hide() })
$ui.BtnRefresh.Add_Click({ Start-Check })
$ui.BtnPin.Add_Click({ $state.Pinned = -not $state.Pinned; Save-State; Update-List })
$ui.BtnSoon.Add_Click({ $state.ShowAll = $false; Save-State; Update-List })
$ui.BtnAll.Add_Click({ $state.ShowAll = $true; Save-State; Update-List })
$ui.BtnTabCert.Add_Click({ $state.Tab = 'Certificates'; Save-State; $ui.Scroll.ScrollToTop(); Update-List })
$ui.BtnTabAlert.Add_Click({ $state.Tab = 'Alerts'; Save-State; $ui.Scroll.ScrollToTop(); Update-List })
$ui.BtnTabCost.Add_Click({ $state.Tab = 'Cost'; Save-State; $ui.Scroll.ScrollToTop(); Update-List })

Update-List
Start-Check
if ($Show) { Show-Panel }
[Windows.Threading.Dispatcher]::Run()
