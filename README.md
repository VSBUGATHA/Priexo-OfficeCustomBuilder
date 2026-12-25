# Priexo OfficeCustomBuilder

**A lightweight, standalone portable Windows tool (~3 MB) to customize, download, install, and package Microsoft Office offline ISOs — all in one clean 4-tab app.**

[![Release](https://img.shields.io/github/v/release/VSBUGATHA/Priexo-OfficeCustomBuilder?color=0078D4&label=Download)](https://github.com/VSBUGATHA/Priexo-OfficeCustomBuilder/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%7C%2011-0078D4)](#requirements)
[![License](https://img.shields.io/badge/License-MIT-green)](LICENSE)

---

## Why Priexo OfficeCustomBuilder?

Installing Microsoft Office shouldn't mean sitting through bloated apps you never use or hunting down third-party scripts and runtimes. **Priexo OfficeCustomBuilder** puts everything in **one portable `.exe` (~3 MB)**:

- **Custom Microsoft Office Download & Direct Install** — Pick only the apps you actually need (e.g., **Word, Excel, PowerPoint, Access**) and skip the rest.
- **Offline UDF ISO Creator** — Download official Microsoft Click-to-Run (C2R) offline files and package them into a mountable **UDF `.iso`** (supports large `> 4 GB` payloads natively via Windows `IMAPI2FS`).
- **Classic Interactive `Setup.exe` Wizard Inside Every ISO** — When you mount the ISO and run `Setup.exe`, you get a clean classic **Install Now / Customize** flow with a tree-style app selector (`Run from My Computer` drive icon vs. `Not Available` red **`X`** icon), pre-loaded with the exact product and default apps you picked.
- **Built-in M365 Online Installer Mode** — Select **M365 Online** right on Tab 1 for custom Microsoft 365 ProPlus deployment with:
  - **Visio Pro** (`VisioProRetail`), **Project Pro** (`ProjectProRetail`), and **Proofing Tools** (`ProofingTools`)
  - **`MatchOS` language with `en-US` fallback + `LanguagePack`**
  - **`MigrateArch="TRUE"`** & **`ForceAppShutdown="TRUE"`**
  - **Default file formats** (Excel `.xlsx`, PowerPoint `.pptx`)
  - Optional **Disable Office Telemetry** registry toggle
  - **Online / Offline Install** (auto-detects cached files), **Download Offline Files (x86 / x64 / both)**, and **Delete Cache**
- **100% Standalone & Portable** — Built-in Microsoft-signed Office Deployment Tool (`setup.exe`) and classic `Setup.exe` wizard embedded directly inside. **No external Office Tool Plus folder, no `.NET 10` runtime, and no installation required.**
- **Silent ISO Verification & Safe Cleanup** — Verifies built ISOs silently using `Mount-DiskImage -NoDriveLetter` (no phantom `E:\` Explorer popups) and safely cleans up temporary staging folders with retry logic.

---

## Supported Office Editions

- Microsoft 365 Apps for Enterprise (`O365ProPlusRetail`)
- Microsoft 365 Apps for Business (`O365BusinessRetail`)
- Office LTSC 2024 Professional Plus & Standard (Volume)
- Office 2024 Home & Business / Home (Retail)
- Office LTSC 2021 Professional Plus & Standard (Volume)
- Office 2021 Home & Business (Retail)
- Office 2019 Professional Plus (Volume)

Plus **64-bit (`x64`) / 32-bit (`x86`)** architecture, **multiple languages** (`en-us`, `en-gb`, `te-in`, `hi-in`, combinations), and **Update Channels** (`Current`, `MonthlyEnterprise`, `SemiAnnual`, `PerpetualVL2024/2021/2019`).

---

## Screenshots

### 1. Mode Selection (2-Column Layout)
| Custom ISO / Direct Install | M365 Online Mode |
| :---: | :---: |
| ![Mode Selection](docs/mode-custom.png) | ![M365 Online Mode](docs/mode-online.png) |

### 2. App Selection & M365 Online Installer
| Select Default Apps | 4. M365 Online Panel |
| :---: | :---: |
| ![Select Apps](docs/select-apps.png) | ![M365 Online Panel](docs/m365-online-panel.png) |

### 3. Built-in Classic `Setup.exe` Wizard (Inside Generated ISOs)
| Choose Installation Type | Customize Apps (Drive / Red X) |
| :---: | :---: |
| ![Setup Wizard Choice](docs/setup-wizard-choice.png) | ![Setup Wizard Customize](docs/setup-wizard-customize.png) |

---

## Quick Start

1. Download **`Priexo OfficeCustomBuilder.exe`** from the [**Latest Release**](https://github.com/VSBUGATHA/Priexo-OfficeCustomBuilder/releases/latest).
2. Double-click to run (no setup needed).
3. On **Tab 1 (`1. Mode`)**, choose one of:
   - **Install** — Directly install only selected Office apps on this PC.
   - **Custom** — Build a mountable offline UDF `.iso` with the built-in `Setup.exe` wizard.
   - **M365 Online** — Jump straight to **4. M365 Online** for custom online/offline installation with Visio, Project, Proofing Tools, and offline cache management.
4. Click **Preview XML** anytime to inspect the exact ODT XML configuration before running.

### Installing from a Generated ISO
1. Right-click the `.iso` file → **Mount**.
2. Double-click **`Setup.exe`** (or **`Setup.bat`**).
3. Click **Install Now** for your defaults, or **Customize** to toggle any app between *Run from My Computer* and *Not Available* (**`X`**).

---

## Technical Note

- Microsoft Click-to-Run (C2R) offline packages always download the full suite payload (`~4–5 GB`) from Microsoft's official CDN. The included `Setup.exe`, `product.ini`, and `ConfigForISO.xml` ensure only your selected applications are installed.
- `Priexo OfficeCustomBuilder` does **not** include any activation keys, cracks, or KMS scripts. Activate Office with a valid Microsoft license or subscription.

---

## Requirements

- Windows 10 or Windows 11 (x64 / x86)
- .NET Framework 4.x (built into Windows 10/11)
- Internet connection (for downloading Office packages from Microsoft CDN)

---

## Building from Source

```powershell
# Pass the path to an official Microsoft Office Deployment Tool setup.exe
.\build.ps1 -OdtSetupExe "C:\path\to\setup.exe"
```

This compiles both `OfficeIsoSetup\Setup.exe` and `Priexo OfficeCustomBuilder.exe` using Windows' built-in .NET Framework `csc.exe` (zero NuGet packages required).

---

## License

Source code is licensed under the [MIT License](LICENSE).  
Microsoft, Microsoft 365, Microsoft Office, Word, Excel, PowerPoint, Access, Visio, and Project are trademarks of Microsoft Corporation.
