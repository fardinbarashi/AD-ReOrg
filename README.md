<p align="center">
  <img src="https://raw.githubusercontent.com/fardinbarashi/AD-ReOrg/refs/heads/main/githubRepoContentDeleteIfYouWant/IMG/AD-ReOrg-banner.png" alt="AD ReOrg">
</p>

<h3 align="center">Reorganise Active Directory groups, users and OUs from one interface</h3>

<p align="center">
  <img src="https://img.shields.io/badge/PowerShell-5.1-5391FE?logo=powershell&logoColor=white" alt="PowerShell 5.1">
  <img src="https://img.shields.io/badge/platform-Windows-0078D4?logo=windows&logoColor=white" alt="Windows">
  <img src="https://img.shields.io/badge/Active%20Directory-RSAT-0078D4" alt="Active Directory">
  <img src="https://img.shields.io/badge/GUI-WPF-2EA44F" alt="WPF">
</p>

AD ReOrg is a PowerShell GUI for reorganising Active Directory. Create, rename and update groups, copy members, compare objects, take snapshots of users and groups before and after a move, and copy an OU structure or schema attributes to a test environment.

---

## Contents

| Get started | Tools | Reference |
|---|---|---|
| [Requirements](#requirements) | [Groups](#groups) | [Folder structure](#folder-structure) |
| [Quick start](#quick-start) | [Compare](#compare) | |
| | [Snapshots](#snapshots) | |
| | [Environment](#environment) | |

---

## Tools

### Groups

| Tool | What it does |
|---|---|
| **Create groups** | Creates new groups from existing ones in a target OU, with name rules and copied members, memberOf, description and attributes |
| **Rename groups** | Renames CN, sAMAccountName, displayName and description. SID, members and permissions stay. Every live run can be reverted from the report |
| **Update attributes** | Find and replace text in any attribute, for one group or whole OUs |
| **Copy members** | Copies the members of one group to another. Existing members are kept |

### Compare

| Tool | What it does |
|---|---|
| **Compare groups / users** | Two objects side by side with every attribute and differences in red. Export to HTML, CSV or JSON |

### Snapshots

| Tool | What it does |
|---|---|
| **Snapshot users** | Export users with attributes and groups, compare two exports with an SVG diagram and restore lost groups |
| **Snapshot groups** | Export groups with OU, members, memberOf and an optional attribute |

### Environment

| Tool | What it does |
|---|---|
| **OU structure** | Export an OU tree and create it in another domain. Existing OUs are skipped |
| **Schema attributes** | Export user attribute definitions and create the missing ones in a test forest |

> ⚠️ **Schema changes are permanent.** Read the warning in the tool before running the import.

The Environment tools run the scripts in [`tools/`](tools), which can also be used on their own. See [`tools/ou-structure`](tools/ou-structure/README.md) and [`tools/schema-attributes`](tools/schema-attributes/README.md).

---

## Requirements

| Component | Requirement |
|---|---|
| **PowerShell** | Windows PowerShell 5.1 in a Windows desktop session |
| **Module** | `ActiveDirectory` (RSAT) |
| **Read tools** | Read access to AD |
| **Write tools** | Rights to create, rename and update groups in the OUs you work in |
| **OU import** | Rights to create OUs in the target domain |
| **Schema import** | Schema Admins in the target forest |

---

## Quick start

**1. Download**

Download the repository (**Code > Download ZIP**) and extract it, for example to `C:\Tools\AD-ReOrg`.

**2. Start the application**

```powershell
cd C:\Tools\AD-ReOrg
powershell.exe -STA -ExecutionPolicy Bypass -File .\AD-ReOrg.ps1
```

The files are unblocked automatically at start.

**3. Connect**

Check **Root** in the top bar and click **Connect & load AD**.

**4. Pick a tool**

Choose a tool in the sidebar. The **(i)** button next to the tool name explains how it works. **Browse...** opens a searchable tree of the domain.

---

## Folder structure

<details>
<summary><b>Show folders and files</b></summary>

```text
AD-ReOrg/
├── AD-ReOrg.ps1             Start the application
├── asset/
│   ├── xaml/MainWindow.xaml The window
│   └── logo/logo.png        Logo for HTML reports
├── functions/function/      One file per tool or area
├── settings/config/
│   ├── config.json          Settings
│   └── version.json         Name and version
├── tools/
│   ├── ou-structure/        Export and import of OUs
│   └── schema-attributes/   Export and import of schema attributes
├── files/                   Reports (created when needed)
└── logs/                    Logs (created when needed)
```
</details>

---

<p align="center">
  Made by <a href="https://www.linkedin.com/in/fardin-barashi-a56310a2/">Fardin Barashi</a> · <a href="LICENSE">License</a>
</p>
