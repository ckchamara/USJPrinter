# CITS Self-Service Department Printer Installer

A native, zero-`.exe` Windows 10 and Windows 11 (64-bit) self-service network printer installer system built for **Centre for IT Services (CITS) - University of Sri Jayewardenepura**.

Each department receives a ready-to-burn **4.7 GB DVD** (or `.iso` image) with **one visible launcher file** (`Double_Click_To_Install_Printers.cmd`). Staff simply double-click it, click **Install** (or **Repair**) next to the printer they want, optionally toggle **Default Printer**, or print a **Test Page** once installed.

---

## Key Features & Architecture

- **Zero `.exe` Files**: Built entirely with native Windows `.cmd`, Windows PowerShell 5.1 (`.ps1`), WinForms, and JSON so Windows Defender SmartScreen does not block execution.
- **Single-Visible-File DVD Layout**: Only `Double_Click_To_Install_Printers.cmd` is visible at the DVD root; `_System\` and `autorun.inf` carry the `Hidden` attribute.
- **Read-Only DVD Safe**: All scripts run directly from the DVD without writing to the DVD directory. Logs and temporary `pnputil.exe` outputs are written exclusively to `%TEMP%` (`%TEMP%\CITS_PrinterSetup.log`).
- **One-Click Per-Printer Install / Repair**:
  - Live `● Online` / `● Offline` reachability status (non-blocking TCP reachability check; click to refresh).
  - Live local queue status pill: `Installed (Default)`, `Installed`, `Needs Repair`, or `Not Installed` (matches exact queue name or any existing queue pointing to the same IP) plus active default paper size (e.g., `A4`, `Letter`) alongside the IP once installed.
  - Per-card `Default Printer` green toggle button, dynamic `Test Page` button (appears automatically once installed), and `Install` (blue) / `Repair` (amber) button.
  - Bottom `This PC's Printers` link to inspect (including IP, default paper size, and driver), set default, or test-print any local printer without reinstalling.
- **Admin DVD Builder GUI**: Parses 64-bit `.INF` driver packages (`NTamd64*` sections + `[Strings]`/`[Strings.0409]`), supports **Import from This PC...** (extracts local DriverStore `.INF` packages, built-in drivers, IPv4 addresses, and ports), validates IPv4 addresses, deduplicates shared universal driver folders, monitors **4.7 GB DVD (`4,480 MB`)** capacity, and generates both the department folder and a ready-to-burn `.ISO` image.

---

## Workspace Structure

```text
USJPrinter/
├── README.md
├── CD_Package/                                 # Master template copied into each generated DVD
│   ├── Double_Click_To_Install_Printers.cmd    # ONLY visible file at DVD root (auto-elevates via UAC)
│   ├── autorun.inf                             # [Hidden] Disc label & icon only (no open= / action=)
│   └── _System/                                # [Hidden] Supporting installer runtime & assets
│       ├── Install-Printers.ps1                # WinForms GUI + PowerShell 5.1 installation engine
│       ├── printers.json                       # Department printer list & driver mapping
│       ├── logo.png                            # CITS/University header logo
│       ├── printer_icon.png                    # Header printer icon
│       └── Drivers/
│           └── README.txt                      # Driver folder layout notes
└── Admin_Tools/                                # Stays on IT officer's PC (NOT burned to DVD)
    ├── Build-DepartmentCD.cmd                  # Non-elevated hidden launcher
    └── Build-DepartmentCD.ps1                  # Admin DVD & ISO Builder GUI
```

---

## Admin Guide: Building a Department DVD

1. Run **`Admin_Tools\Build-DepartmentCD.cmd`** (no Administrator elevation required).
2. **Department & DVD Package Settings**:
   - Click **Load printers.json...** to open an existing or exported configuration, **Import from This PC...** to pull installed printers straight into the list, or **Export This PC's Drivers...** to copy selected DriverStore `.INF` folders, `printers.json`, and `Export_Summary.txt` to a portable folder (optionally auto-loading them into the Builder so you can immediately click **Generate DVD Folder**, or copying that folder via USB to a burning PC and opening `<ExportFolder>\printers.json` with **Load printers.json...**).
   - Confirm **IT Unit Title** and enter the **Department Name** (for example, `Department of Mathematics`).
   - Optionally pick a custom **Logo File (PNG)** (defaults to `CD_Package\_System\logo.png`).
3. **Add / Edit Printers**:
   - Enter **Printer Location** (displayed as the card title to staff, e.g., `Department Office`, `Exam Room`), **Model Label**, and **IPv4 Address**.
   - Click **Browse .INF Driver File...** and select the 64-bit `.inf` file (or keep `BUILTIN` when an inbox Windows driver was imported). The builder automatically parses 64-bit driver names into the **Driver Name** dropdown.
   - **Driver Root Folder**: Defaults to the `.inf` file's parent folder. Click **Change Root...** only if the driver package keeps shared `.dll`, `.cat`, or `.cab` files one folder level above the `.inf`.
   - Click **Add Printer** (double-click any row or click **Edit Selected** to update an existing entry).
4. **Generate DVD Folder & ISO**:
   - Keep **Also generate ready-to-burn .ISO image** checked so hidden `_System\` and `autorun.inf` attributes are preserved on the burned disc.
   - Click **Generate DVD Folder**. The package is created directly inside `Admin_Tools\<Department Name>\` alongside `Admin_Tools\<Department Name>.iso`.
   - Right-click the `.iso` file in Windows Explorer and choose **Burn disc image** (or **Show more options > Burn disc image** on Windows 11).

---

## Staff Guide: Installing a Printer

1. Insert the department DVD (or mount/open the package folder) and double-click **`Double_Click_To_Install_Printers.cmd`**.
2. Click **Yes** on the Windows User Account Control (UAC) prompt.
3. Each configured printer card displays:
   - **Printer Location**, **Model**, **IP Address**, and live **`● Online` / `● Offline`** status (click the status text to re-check).
   - Current PC status badge (`Not Installed`, `Needs Repair`, `Installed`, or `Installed (Default)`).
4. Click **`Install`** (or **`Repair`** if already installed / needs repair) on the printer you want to set up.
   - If no active wired Ethernet adapter is detected, a warning prompt lets you cancel or proceed anyway.
   - Once a printer is installed (matching either its card name or IP address), its card shows its active default paper size next to the IP, you can click **`Default Printer`** to make it default without reinstalling, and **`Test Page`** appears on that card to verify printing.
   - Click **`This PC's Printers`** at the bottom left to view (including IP/port and default paper size), change default, or send a test page to any printer already installed on the computer.
5. When installation completes, click **Yes** on the prompt to close the window (or **No** to install another printer, print a test page, or change your default printer).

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
- **Burned DVD is missing `_System` or `autorun.inf`**: Burn the generated `<Department Name>.iso` image rather than dragging visible files in Explorer, which skips hidden items by default.
