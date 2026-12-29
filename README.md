<div align="center">

# Autopilot Assistant

**WPF GUI for Windows Autopilot hardware hash collection and device import**

أداة WPF لتجميع بصمات أجهزة Windows Autopilot واستيرادها إلى Intune ومتابعة نتائج الرفع.

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Platform](https://img.shields.io/badge/Platform-Windows-0F172A?style=for-the-badge)](https://www.microsoft.com/windows)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=for-the-badge)](LICENSE)
[![CI](https://github.com/mabdulkadr/Autopilot-Assistant/actions/workflows/ci.yml/badge.svg)](https://github.com/mabdulkadr/Autopilot-Assistant/actions/workflows/ci.yml)

</div>

## Overview

Autopilot Assistant is a WPF tool for Windows Autopilot onboarding. It lets you collect the hardware hash (HWID) from a device, connect to Microsoft Graph with interactive delegated sign-in, import devices into Intune Autopilot, skip uploads when a serial number is already registered, and check import status while keeping a local log of each run — all in one window.

## Features

- **Device information panel** — device model, name, manufacturer, serial number; free storage (GB) and TPM version; internet connectivity status; session details: machine, user, and elevation.
- **Method 1 — Collect HWID (no upload)** — exports a CSV in the format Autopilot expects; works without a Graph connection, so you can prepare the CSV offline.
- **Method 2 — Upload to Intune Autopilot** — sign in to Microsoft Graph in a browser window; upload from CSV or JSON, or create a single-device CSV in the tool; optional Group Tag, Assigned User (UPN), and Assigned Computer Name; checks for duplicate serial numbers before uploading; polls Intune for the import result.
- **Upload result engine** — after the upload, a results window shows one state per device: Success (imported into Autopilot), Queued (import pending in Intune), Duplicate/Skipped (serial already registered), Failed (import error; you can retry) — plus totals for all devices, successes, failures, duplicates, and queued imports.
- **Retry engine** — the tool keeps track of failed rows; "Retry Failed Uploads" submits only those rows and leaves successful ones alone.
- **Message Center** — a live log console with INFO, SUCCESS, WARN, and ERROR levels; the same messages go to `C:\AutopilotAssistant\Logs\app_YYYYMMDD.log`.

## Screenshots

![Autopilot Assistant main window with the device information panel, upload methods, and Message Center](Screenshot.png)

*Main window with the device information panel, the two upload methods, and the Message Center.*

## Requirements

| Requirement | Details |
| --- | --- |
| **OS** | Windows 10 / 11 |
| **PowerShell** | Windows PowerShell 5.1 |
| **Elevation** | Run as Administrator; required for HWID collection |
| **Modules** | `Microsoft.Graph.Authentication` + `MSAL.PS` (auto-checked) |
| **Graph permissions** | Delegated: `User.Read`, `Device.Read.All`, `DeviceManagementServiceConfig.ReadWrite.All` |

Install the modules once per system:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope AllUsers -Force
Install-Module MSAL.PS -Scope AllUsers -Force
```

The user who signs in needs enough Intune permission to import devices.

Data & logs:

```text
C:\AutopilotAssistant\
|-- HWID\        # exported Autopilot CSV files
`-- Logs\        # daily application logs
```

The tool writes no data outside this folder.

## Installation

```powershell
git clone https://github.com/mabdulkadr/Autopilot-Assistant.git
```

This repository ships source scripts only. Run `Run-GUI.bat` from File Explorer, or start the `.ps1` file from an elevated PowerShell session. If you need a standalone executable, convert the script with [PSWrap](https://github.com/mabdulkadr/PSWrap) and re-sign the result on your own machine. Prebuilt EXEs are no longer committed.

## Usage

**Option 1 — PowerShell script:**

```powershell
Set-ExecutionPolicy Bypass -Scope Process -Force
.\Autopilot Assistant.ps1
```

**Option 2 — Batch launcher:** double-click `Run-GUI.bat`.

### Typical workflow

1. Launch the tool as Administrator
2. Review the device information panel
3. Click **Connect** to sign in to Microsoft Graph
4. Choose the upload method. Provide a CSV path, or leave it empty to create one
5. Click **Upload Device to Autopilot**
6. Review the results and retry any failures

## Examples

Supported input format (CSV upload / HWID export):

```csv
Device Serial Number,Windows Product ID,Hardware Hash
"PF12345","00330-80000-00000-AAOEM","<base64HWID>"
```

## Safety

- Before each upload, the tool checks admin rights, internet access, the Graph modules, and duplicate serial numbers.
- Sign-in uses delegated Graph scopes only. There is no device-code flow and no app-only secret to manage.
- Tokens stay in memory for the session; nothing auth-related is written to disk.
- Graph requests follow the system proxy configuration.
- Uploads run in an STA runspace pool with a dispatcher timer, so the window stays responsive.
- Test Group Tag and Assigned User values on a pilot device before onboarding a full fleet.

## Logging & Exit Codes

- The Message Center logs INFO, SUCCESS, WARN, and ERROR levels to the window and to daily files at `C:\AutopilotAssistant\Logs\app_YYYYMMDD.log`.
- Autopilot Assistant is a GUI tool: it runs until the window is closed; import outcomes are reported per device in the results window (Success / Queued / Duplicate / Failed).

## Troubleshooting

| Symptom | Likely Cause | Fix |
| --- | --- | --- |
| HWID collection fails | Not running as Administrator | Right-click and choose Run as Administrator |
| Graph connect fails | No internet or a proxy is blocking access | Check network and proxy settings |
| Module not found error | MSAL.PS or Graph module missing | Run the `Install-Module` commands above |
| Upload shows "Duplicate" | Serial already exists in Autopilot | Check existing devices, or use Retry Failed |
| UI freezes during upload | Rare; background job issue | Restart the tool |

## Project Structure

```text
Autopilot-Assistant/
|
|-- Autopilot Assistant.ps1   # WPF application source
|-- Run-GUI.bat               # Double-click launcher
|-- Screenshot.png            # Documentation screenshot
|-- LICENSE
`-- README.md
```

## Changelog

See [CHANGELOG.md](CHANGELOG.md). Latest: documentation standardised to the unified layout (2026-12-29).

## Contributing

Contributions are welcome — see [CONTRIBUTING.md](CONTRIBUTING.md). Report issues at [github.com/mabdulkadr/Autopilot-Assistant/issues](https://github.com/mabdulkadr/Autopilot-Assistant/issues).

## License

This project is licensed under the [MIT License](LICENSE).

## Author

**Mohammad Abdelkader Omar** — [momar.tech](https://www.momar.tech/) · Tool page: [Autopilot Assistant on momar.tech](https://www.momar.tech/p/autopilot-assistant-tool.html) · GitHub: [@mabdulkadr](https://github.com/mabdulkadr)

---

## Disclaimer

This tool is provided as-is with no warranty of any kind. Test generated tools in a staging environment before deploying to production. The authors assume no liability for any damage or data loss resulting from their use.

<div align="center">

**If this tool saves you time, star the repo — it helps others find it.**

[![Buy Me A Coffee](https://img.shields.io/badge/Buy%20Me%20A%20Coffee-FFDD00?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://www.buymeacoffee.com/mabdulkadrx)

Built with [**PowerShell Enterprise Admin**](https://github.com/mabdulkadr/powershell-enterprise-admin)

</div>
