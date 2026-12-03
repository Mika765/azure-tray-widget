# Azure tray widget

A small Windows tray tool that keeps an eye on an Azure tenant: what it costs per day, which certificates and secrets are about to expire, and which alerts are open. It sits in the taskbar tray, checks in the background, and opens a panel when you click the icon.

It is one PowerShell 7 script with a WPF interface. It only reads: nothing is ever changed in Azure.

> The screenshots below use invented data (Contoso), not a real tenant.

| Azure cost | Certificates | Alerts |
|---|---|---|
| ![Azure cost tab](docs/cost.png) | ![Certificates tab](docs/certificates.png) | ![Alerts tab](docs/alerts.png) |

## What it shows

### Azure cost

- **Last 7 days and last 30 days**: average cost per day, total, and the change in percent against the 7 or 30 days before.
- **Daily bars** for the last 30 days, with the last 7 highlighted. Hover a bar for the date and amount.
- **The month**: spent so far, a month-end forecast at the 7-day rate compared with last month, and the most expensive day.
- **Per subscription**: daily rate and change for both periods, sorted by spend.
- **Biggest changes by service**: the five services whose daily cost moved most in the last 7 days.

A rising cost is orange from +3% and red from +10%; a falling cost is green from -3%. Figures are actual cost and stop at yesterday, because today is still incomplete.

### Certificates

Expiry dates from four sources, each in its own expandable section:

- **Power Pages**: the certificate served on each custom domain of every Power Pages site. Certificates uploaded to a site cannot be read automatically; add them to the watch list.
- **Key Vault (AKV)**: certificates in every Key Vault the account can read.
- **Served on gateways**: the certificate actually presented on each HTTPS host of every Application Gateway, read with a live TLS connection.
- **Enterprise applications**: certificates and client secrets of Entra app registrations. This includes the authentication key of every Power Pages site: a site stops working when that key expires, and it does not renew by itself.

The three counters at the top show what has expired, what expires within 15 days and what expires within 30 days. **Soon** lists what expired in the last 30 days or expires in the next 120; **All** lists everything. The tray icon carries a badge with the number of items that need attention: certificates that have expired or expire within 15 days, plus alerts that fired in the last 7 days (one per rule and target). It is red when something has expired or a Sev0 or Sev1 alert fired, orange for the rest, yellow when the only thing due is a certificate within 30 days, and a green tick when nothing is due.

![Tray icon states](docs/tray-icon.png)

### Alerts

- **Fired alerts**: Azure Monitor alerts that are in the fired state, grouped by rule and target, with severity, how often they fired and when last. **Recent** covers the last 7 days, **All** the last 30.
- **Azure status**: open incidents on the public Azure status page.
- **Claude status**: the public Claude status page, with any service that is not operational and any open incident.
- **Service Health**: events that touch your own subscriptions, split into service issues, security advisories, health advisories and planned maintenance.

Hover any row for the details.

### Click to open

Rows are links. The name turns blue under the pointer, and a click opens the matching page in the browser:

| Row | Opens |
|---|---|
| Key Vault certificate | The certificates of that vault in the Azure portal |
| Gateway host | The listeners of that Application Gateway |
| Power Pages site key, app certificate, app secret | Certificates & secrets of the app registration |
| Subscription (cost tab) | Cost analysis for that subscription |
| Fired alert | The alerts of the resource the alert is about |
| Service Health event | Service Health in the portal, on that kind of event |
| Azure status, Claude status | The public status page |

## Requirements

- Windows 10 or 11
- [PowerShell 7](https://learn.microsoft.com/powershell/scripting/install/installing-powershell-on-windows) (`pwsh`)
- [Azure CLI](https://learn.microsoft.com/cli/azure/install-azure-cli-windows), signed in to the tenant you want to watch

The widget sees what your account can read. For the full picture you need:

| To see | You need |
|---|---|
| Cost | Cost Management Reader (or Reader) on the subscriptions |
| Key Vault certificates | Permission to list certificates in each vault |
| Gateway certificates | Reader on the gateways, and network access to their hosts on port 443 |
| App registration certificates and secrets | Permission to read applications in Entra ID |
| Power Pages site keys | Power Platform administrator |
| Fired alerts and Service Health | Reader on the subscriptions |

Anything the account cannot read is skipped and listed as a warning at the bottom of the panel.

## Getting started

```powershell
git clone https://github.com/Mika765/azure-tray-widget.git
cd azure-tray-widget
az login
pwsh -File azure-tray-widget.ps1 -Show
```

The first check takes about a minute. After that the panel opens instantly from the last result, and the widget checks again every three hours.

To start it with Windows:

```powershell
pwsh -File azure-tray-widget.ps1 -Install
```

This creates a scheduled task that runs at logon, so the widget is up within seconds. If your PC does not allow that, it falls back to a shortcut in the Startup folder, which Windows may launch a few minutes after logon.

On Windows 11 the tray icon may land in the overflow area. Drag it next to the clock, or switch it on under Settings > Personalisation > Taskbar > Other system tray icons.

## Using it

- **Left click** the tray icon to open or close the panel. It closes by itself when you click elsewhere, unless you pin it.
- **Right click** the tray icon for: Open, Check now, Start with Windows, Edit ignore list, Edit watch list, Exit.
- **Section headers** expand and collapse. The widget remembers this, and the tab you used last.

### Command line

```powershell
pwsh -File azure-tray-widget.ps1              # start in the tray
pwsh -File azure-tray-widget.ps1 -Show        # start and open the panel
pwsh -File azure-tray-widget.ps1 -Tab Alerts  # open on a tab: Cost, Certificates or Alerts
pwsh -File azure-tray-widget.ps1 -Once        # print certificates and cost to the console and exit
pwsh -File azure-tray-widget.ps1 -Install     # start with Windows
pwsh -File azure-tray-widget.ps1 -Uninstall   # stop starting with Windows
```

| Option | Default | Meaning |
|---|---|---|
| `-RefreshMinutes` | 180 | Minutes between background checks |
| `-CriticalDays` | 15 | Certificates expiring within this many days count as urgent |
| `-WarnDays` | 30 | Certificates expiring within this many days count as soon |
| `-HideExpiredOlderThanDays` | 30 | In the Soon view, hide what expired longer ago than this |
| `-HideBeyondDays` | 120 | In the Soon view, hide what expires later than this |
| `-DataDir` | `%APPDATA%\CertWidget` | Folder for settings and the last result |

### Ignore list

To hide certificates you no longer care about, choose **Edit ignore list** from the tray menu. Write one pattern per line; an item is hidden when its name or its source (vault, gateway) matches. Wildcards are allowed:

```
kv-old-*
test-*-certificate
```

### Watch list

Some expiry dates cannot be read automatically, for example the certificates uploaded to a Power Pages site (the Power Platform admin centre shows them, but there is no API for them) or a certificate held by a third party. Choose **Edit watch list** from the tray menu and type them in, one per line:

```
[Power Pages]
2027-03-15 | portal.contoso.com | Customer Portal - PROD, SSL certificate | https://admin.powerplatform.microsoft.com/manage/portals
2027-01-10 | idp-signing | SAML signing certificate of the identity provider
```

The fields are expiry date, name, note and link; note and link are optional. A line in square brackets puts the entries below it in that section of the Certificates tab; any other name creates a section of its own. Watch-list rows are counted and coloured like everything else, including in the tray badge.

## Local data and privacy

Settings, the last result, the ignore list and the watch list are kept in `%APPDATA%\CertWidget`, outside this repository. The script contains no tenant, subscription or resource names; everything is discovered at run time from the signed-in account.

The widget talks to Azure (Resource Manager, Resource Graph, Cost Management, Key Vault, Microsoft Graph, Power Platform) with tokens from the Azure CLI, to the hosts of your own gateways, and to two public status pages (`azure.status.microsoft` and `status.claude.com`). No tenant data is sent anywhere else.

## Troubleshooting

- **"The check returned nothing"**: the Azure CLI is not signed in, or the sign-in expired. Run `az login` and choose Check now.
- **A section is empty or a warning lists items as not readable**: the account lacks the permission in the table above.
- **Gateway hosts "not reachable from this PC"**: the host is private or blocked from your network; its certificate cannot be read from here.
- **Nothing happens on start**: the widget is already running; look for the icon in the tray overflow.

## License

MIT, see [LICENSE](LICENSE).
