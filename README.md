# Azure tray widget

A small Windows tray tool (PowerShell 7 + WPF) that keeps an eye on an Azure tenant. It sits in the taskbar tray and opens a panel when clicked.

## Tabs

- **Azure cost**: daily cost of every subscription, last 7 and last 30 days with the change against the period before, a 30-day bar chart, month-to-date and forecast, cost per subscription, and the services whose cost moved most.
- **Certificates**: expiry of Key Vault certificates, Power Pages site authentication keys, Entra app registration certificates and secrets, and the certificate actually served on each Application Gateway HTTPS host.
- **Alerts**: fired Azure Monitor alerts, Azure Service Health events for your subscriptions, the public Azure status page and the public Claude status page.

## Requirements

- Windows with PowerShell 7 (`pwsh`)
- Azure CLI, signed in with `az login`
- Read access to what you want to see: Reader and Cost Management Reader on the subscriptions, list permission on Key Vault certificates, read access to app registrations, and Power Platform admin for the Power Pages keys. Anything you cannot read is skipped and reported as a warning.

Nothing is written to Azure; every call is read-only.

## Usage

```powershell
pwsh -File CertWidget.ps1              # start in the tray
pwsh -File CertWidget.ps1 -Show        # start and open the panel
pwsh -File CertWidget.ps1 -Tab Cost    # open on a given tab: Cost, Certificates or Alerts
pwsh -File CertWidget.ps1 -Once        # print to the console and exit
pwsh -File CertWidget.ps1 -Install     # start with Windows
pwsh -File CertWidget.ps1 -Uninstall   # stop starting with Windows
```

Options: `-RefreshMinutes` (default 180), `-WarnDays` (30), `-CriticalDays` (15), `-HideExpiredOlderThanDays` (30), `-HideBeyondDays` (120).

Right-click the tray icon for: Open, Check now, Start with Windows, Edit ignore list, Exit.

## Local data

Settings, the last result and the ignore list are kept in `%APPDATA%\CertWidget`, outside this repository. The script itself contains no tenant, subscription or resource names; everything is discovered at run time from the signed-in account.

## License

MIT, see [LICENSE](LICENSE).
