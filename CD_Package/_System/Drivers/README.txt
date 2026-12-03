CITS Self-Service Printer Installer - Drivers Folder
====================================================

Place each printer's extracted 64-bit Windows driver package in a subfolder
under this Drivers directory, matching the "infRelativePath" values inside
printers.json.

Example layout:
  Drivers\
    Canon_iR2425\
      CNP60MA64.INF
      (associated .cat, .dll, .cab, and architecture subfolders)
    Konica_266i\
      KOAWWJ__.inf
      (associated driver files)

Notes:
- Use the Admin_Tools\Build-DepartmentCD.cmd utility to automatically parse
  driver .INF files, validate IPv4 addresses, deduplicate shared universal
  driver folders, and generate a ready-to-burn department CD folder.
- All files in the generated CD package run read-only from the CD-ROM; no
  logs or temporary files are written back to this directory.
