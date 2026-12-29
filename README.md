# CIS Assistant

A Windows desktop tool for configuring OrCAD Capture CIS with Access, MySQL or an existing ODBC data source. This independent project does not include Cadence software, libraries or database drivers.

## Quick start

1. Run the x64 installer, then open the desktop shortcut. English is the default. Use the top-right list to switch languages. Save your work first because switching reloads the form.
2. Choose Capture 17.2 or 17.4. Both use the same workflow. Check the displayed Capture.ini. Use Detect for a nonstandard installation. Save and exit Capture before writing.
3. Pick an Access file or configure a MySQL connection. A file named Parts.accdb or Parts.mdb produces user DSN Parts and a new Parts.dbc in a separate folder under the installation's CIS directory. Using the same DSN for another file is blocked. Names must meet Windows ODBC requirements, including the 32-character limit.
4. Check symbol, PCB footprint and datasheet folders. Empty fields use installation defaults. Choose display fields by table and a schematic background color. Run Preflight, then Configure CIS. Press Z in a schematic to inspect the result.
5. Restore INI restores the settings file only. Retain earlier DBC folders. Manage DSNs separately in Windows.

## Requirements and limitations

Use 64-bit Windows with .NET Framework 4.8, a compatible Capture installation with the Benchacc_Allegro.dbc sample and write access to the destination. Install the 64-bit Access ODBC driver and ACE provider for Access, or the MySQL ANSI ODBC driver with TLS for MySQL. Tables require Part_Number, Part_Type, Schematic_Part and Value. PCB_Footprint and Datasheet are optional.

The interface offers English, 简体中文, 繁體中文, français, 日本語, Deutsch, हिन्दी, tiếng Việt and Nederlands. Some diagnostics, summaries and advanced prompts fall back to English or Chinese. The detailed Chinese manual is in Help.txt. The 17.2 selector is tested using path checks. Live Capture verification has been limited to 17.4.

## Privacy

Direct MySQL configuration saves credentials in a user DSN readable by programs running as that user. Use a least-privilege account. The optional AI feature stores API settings with Windows user encryption. Requests and optionally table names go to the configured endpoint. Review the proposed changes before applying. Never post databases, credentials, local configurations or logs in public issues.

## Build and test

From the repository directory in Windows PowerShell run the following commands.

```powershell
.\build.ps1
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /codepage:65001 /platform:x64 Smoke.cs
.\Smoke.exe
```

To also test Access creation with a local 17.4 installation and ACE, pass a new empty directory to Smoke.exe. It creates two test files there. The test does not write to Capture.ini or register data sources.

MIT license. See LICENSE.
