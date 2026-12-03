# CITS Self-Service Department Printer Installer

A native, zero-`.exe` Windows 10 and Windows 11 (64-bit) self-service network printer installer system built for **Centre for IT Services (CITS) - University of Sri Jayewardenepura**.

Each department receives a ready-to-burn CD (or `.iso` image) with **one visible launcher file** (`Double_Click_To_Install_Printers.cmd`). Staff simply double-click it, click **Install** (or **Repair**) next to the printer they use, and optionally toggle **Default Printer**.

---

## Key Features & Architecture

- **Zero `.exe` Files**: Built entirely with native Windows `.cmd`, Windows PowerShell 5.1 (`.ps1`), WinForms, and JSON so Windows Defender SmartScreen does not block execution.
- **Single-Visible-File CD Layout**: Only `Double_Click_To_Install_Printers.cmd` is visible at the CD root; `_System\` and `autorun.inf` carry the `Hidden` attribute.
- **Read-Only CD-ROM Safe**: All scripts run directly from the CD without writing to the CD directory. Logs and temporary `pnputil.exe` outputs are written exclusively to `%TEMP%` (`%TEMP%\CITS_PrinterSetup.log`).
- **One-Click Per-Printer Install / Repair**:
  - Live `● Online` / `● Offline` reachability status (non-blocking TCP port `9100` check; click to refresh).
  - Live local queue status pill: `Installed (Default)`, `Installed`, `Needs Repair`, or `Not Installed`.
  - Per-card `Default Printer` green toggle button and `Install` (blue) / `Repair` (amber) button.
- **Admin CD Builder GUI**: Parses 64-bit `.INF` driver packages (`NTamd64*` sections + `[Strings]`/`[Strings.0409]`), validates IPv4 addresses, deduplicates shared universal driver folders, monitors 700 MB CD-R capacity, and generates both the department folder and a ready-to-burn `.ISO` image.

---

## Workspace Structure

```text
USJPrinter/
├── README.md
├── CD_Package/                                 # Master template copied into each generated CD
│   ├── Double_Click_To_Install_Printers.cmd    # ONLY visible file at CD root (auto-elevates via UAC)
│   ├── autorun.inf                             # [Hidden] CD label & icon only (no open= / action=)
│   └── _System/                                # [Hidden] Supporting installer runtime & assets
│       ├── Install-Printers.ps1                # WinForms GUI + PowerShell 5.1 installation engine
│       ├── printers.json                       # Department printer list & driver mapping
│       ├── logo.png                            # CITS/University header logo
│       ├── printer_icon.png                    # Header printer icon
│       └── Drivers/
│           └── README.txt                      # Driver folder layout notes
└── Admin_Tools/                                # Stays on IT officer's PC (NOT burned to CD)
    ├── Build-DepartmentCD.cmd                  # Non-elevated hidden launcher
    └── Build-DepartmentCD.ps1                  # Admin CD & ISO Builder GUI
```

---

## Admin Guide: Building a Department CD

1. Run **`Admin_Tools\Build-DepartmentCD.cmd`** (no Administrator elevation required).
2. **Department & CD Package Settings**:
   - Optionally click **Load Existing printers.json...** to open and edit an existing department configuration.
   - Confirm **IT Unit Title** and enter the **Department Name** (for example, `Department of Mathematics`).
   - Optionally pick a custom **Logo File (PNG)** (defaults to `CD_Package\_System\logo.png`).
3. **Add / Edit Printers**:
   - Enter **Printer Location** (displayed as the card title to staff, e.g., `Department Office`, `Exam Room`), **Model Label**, and **IPv4 Address**.
   - Click **Browse .INF Driver File...** and select the 64-bit `.inf` file. The builder automatically parses 64-bit driver names into the **Driver Name** dropdown.
   - **Driver Root Folder**: Defaults to the `.inf` file's parent folder. Click **Change Root...** only if the driver package keeps shared `.dll`, `.cat`, or `.cab` files one folder level above the `.inf`.
   - Click **Add Printer** (double-click any row or click **Edit Selected** to update an existing entry).
4. **Generate CD Folder & ISO**:
   - Keep **Also generate ready-to-burn .ISO image** checked so hidden `_System\` and `autorun.inf` attributes are preserved on the burned disc.
   - Click **Generate CD Folder**. The package is created directly inside `Admin_Tools\<Department Name>\` alongside `Admin_Tools\<Department Name>.iso`.
   - Right-click the `.iso` file in Windows Explorer and choose **Burn disc image** (or **Show more options > Burn disc image** on Windows 11).

---

## Staff Guide: Installing a Printer

1. Insert the department CD (or mount/open the package folder) and double-click **`Double_Click_To_Install_Printers.cmd`**.
2. Click **Yes** on the Windows User Account Control (UAC) prompt.
3. Each configured printer card displays:
   - **Printer Location**, **Model**, **IP Address**, and live **`● Online` / `● Offline`** status (click the status text to re-check).
   - Current PC status badge (`Not Installed`, `Needs Repair`, `Installed`, or `Installed (Default)`).
4. Click **`Install`** (or **`Repair`** if already installed / needs repair) on the printer you want to set up.
   - If no active wired Ethernet adapter is detected, a warning prompt lets you cancel or proceed anyway.
   - Optionally click **`Default Printer`** (turns green when active or queued as pending default; click again to turn off).
5. When installation completes, click **Yes** on the prompt to close the window (or **No** to install another printer or change your default printer).

---

## `printers.json` Schema

Generated inside `_System\printers.json` as UTF-8 without BOM:

```json
{
  "itUnitTitle": "Centre for IT Services (CITS) - University of Sri Jayewardenepura",
  "department": "Department of Computer Science",
  "printers": [
    {
      "displayName": "Department Office Printer",
      "modelLabel": "Canon iR2425",
      "ipAddress": "10.32.184.101",
      "driverName": "Canon Generic Plus PCL6",
      "infRelativePath": "Drivers\\Canon_iR2425\\CNP60MA64.INF"
    }
  ]
}
```

> **Note**: `displayName` stores the **Printer Location** shown on the staff card and used as the Windows printer queue name.

---

## Technical Safeguards & Troubleshooting

- **Strict Queue Isolation**: Installation never inspects, clears jobs on, or modifies any printer on the user's PC other than the exact `displayName` being installed/repaired.
- **Spooler & Race Safety**: Ensures the Windows `Spooler` service is running; clears stuck jobs only for that printer name, removes any existing conflicting queue, and polls up to 5 seconds until the Spooler releases the name before calling `Add-Printer`.
- **Port Configuration**: Creates a Standard TCP/IP port (`IP_<ipAddress>`, port `9100`) without `-SNMP` so segmented campus VLANs do not cause false offline statuses.
- **Paper Size & Default Printer**: Attempts `Set-PrintConfiguration -PaperSize A4` (logged as a warning if a driver uses custom form enums) and sets `LegacyDefaultPrinterMode = 1` under `HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows` when pinning a default printer.
- **Logs**: Full timestamped execution and `pnputil.exe` output are written to **`%TEMP%\CITS_PrinterSetup.log`** and viewable directly in the GUI via the **Technician Log** link.

### Common Issues
- **`Driver INF file not found`**: Re-generate the department folder using the latest `Admin_Tools\Build-DepartmentCD.cmd` and verify `Driver Root Folder` contains the `.inf` and all dependent driver files.
- **Printer shows `● Offline`**: Confirm the printer is powered on and the computer is plugged into the campus wired LAN (or check VLAN routing to TCP port `9100`).
- **Burned CD is missing `_System` or `autorun.inf`**: Burn the generated `<Department Name>.iso` image rather than dragging visible files in Explorer, which skips hidden items by default.
