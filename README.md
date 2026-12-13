# Microsoft Office Custom Installer (2007 - 2024 & Microsoft 365)

A PowerShell + WPF GUI tool to customize, download, and install Microsoft Office from **Office 2007 to Office 2024 and Microsoft 365**, with multi-language selection, per-app toggles, Visio/Project add-ons, and live XML preview.

## Quick Start (One-Line PowerShell IEX)

Open **PowerShell as Administrator** and run:

```powershell
irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex
```

## Screenshots

### 1. Version, Apps & Languages
![Version, Apps & Languages](docs/screenshots/tab1-version-apps-languages.png)

### 2. Installation Options
![Installation Options](docs/screenshots/tab2-installation-options.png)

### 3. Live XML Preview & Deployment Log
![Live XML Preview & Deployment Log](docs/screenshots/tab3-xml-preview-log.png)

## Features

- **All Major Office Versions (2007 – 2024 & M365)**:
  - **Click-to-Run (Official Microsoft ODT)**: Microsoft 365, Office 2024 (LTSC/Retail), Office 2021, Office 2019, Office 2016, Office 2013
  - **Legacy MSI (`config.xml`)**: Office 2010, Office 2007 (using your local ISO / extracted `setup.exe` path, since Microsoft no longer hosts public CDN downloads for 2007/2010)
- **Multi-Language Picker**: Searchable list of 31 languages (including `he-il` עברית, `en-us`, `ar-sa`, `ru-ru`, `MatchOS`, etc.) + optional Proofing Tools
- **Granular App Selection**: Choose exact apps — Word, Excel, PowerPoint, Outlook, OneNote, Access, Publisher, Teams, OneDrive, Skype for Business, Groove, InfoPath
- **Add-ons & Companion Suites**: Install **Visio** and **Project** alongside Office
- **Deployment Options**:
  - 64-bit / 32-bit architecture
  - Update channel selector (`Current`, `MonthlyEnterprise`, `SemiAnnual`, `PerpetualVL2024`, etc.)
  - Silent or Full UI installation, `RemoveMSI`, optional MAK/Retail `PIDKEY`, Download-Only mode
  - Live `configuration.xml` / `config.xml` preview, copy, and export

## Project Structure

- `install.ps1` — Self-contained bundled script for `irm ... | iex`
- `build.ps1` — Bundles `src/` into `install.ps1`
- `src/OfficeCatalog.ps1` — Office versions, editions, apps, add-ons, and languages catalog
- `src/ConfigGenerator.ps1` — ODT `configuration.xml` and Legacy MSI `config.xml` generator
- `src/DeploymentEngine.ps1` — Official Microsoft ODT downloader/extractor and installer runner
- `src/MainWindow.xaml` — WPF dark-mode Fluent UI
- `src/GuiController.ps1` — UI bindings and background runspace execution
- `tests/OfficeInstaller.Tests.ps1` — Automated verification tests

## Running Tests

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\tests\OfficeInstaller.Tests.ps1
```
