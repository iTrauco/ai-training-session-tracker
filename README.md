# ai-training-session-tracker

Google Sheets + Apps Script tool for AI training projects. Track sessions, talk time, payouts, and report issues without leaving your spreadsheet.

Built with CLASP.

## Why This Exists

AI training platforms don't have visibility into frontend nuances because they're not in the trenches. This is an engineered solution from someone who is.

Low effort submissions and bad actors drag down project quality and risk client pullout. This tool was built as a countermeasure to consolidate critical session data into a simple UI for tracking quality and reporting problems fast.

Not built for community goodwill. Built because high paying AI training projects keep getting derailed and the absence of proper tooling creates gaps in feedback loops and quality reporting.

## Quick Start

1. Copy the [template](https://docs.google.com/spreadsheets/d/11LYSZ_A_DVJzDqaTOoJyA9n-0FLsgq9uidEh223uauM/edit)
2. Fill in Config sheet
3. Run 📋 Project Tracker → 🚀 Setup Project Tracker
4. Timer auto-opens, start tracking

## Features

- Session timer with talk time balance and ramble warnings
- Hourly dashboard with payout estimates
- Config-driven TOC and Quick Links menu
- One-click issue reporting
- Auto-archive old project workbooks with status tracking
- Central registry for tracking child workbooks (dev mode)

## Architecture
```
MASTER WORKBOOK (template)
├── Config          → source of truth for new projects
├── Registry        → tracks all child workbooks (dev only)
├── Deleted         → history of removed workbooks (dev only)
└── Apps Script     → bound script, copies to children

CHILD WORKBOOKS (created via Setup)
├── Settings        → inherited from Config, editable
├── TOC             → quick links from Config
├── Dashboard       → daily/hourly session stats
├── Sessions        → logged session data
└── Apps Script     → auto-registers back to master
```

## Menu Structure

**📋 Project Tracker**
- Setup Project Tracker - creates new project workbook from Config
- Open Timer - session timer sidebar
- Sheets - setup Dashboard, TOC, Settings
- Tools - cleanup, triggers, diagnostics
- Formatting - professional styling, color coding, sparklines

**🔗 Quick Links**
- Dynamic menu built from TOC sheet
- Edit TOC, refresh spreadsheet, menu updates

**📡 Registry** (master only)
- Check archived status across all children
- Delete archived workbooks by project
- Nuclear option: delete all child workbooks

## Config Sections

| Section | Purpose |
|---------|---------|
| 📁 Workbook Settings | Project name, dates, contributor ID, protected status |
| 💰 Payout Settings | Rate per session, min duration, bonus thresholds |
| ⏱️ Timer Settings | Ramble limit, target duration |
| 🎯 Goals | Daily/weekly session targets |
| 🔗 Project Links | URLs populate TOC and Quick Links menu |

## Workflow

1. **Create** - Setup Project Tracker reads Config, creates timestamped child workbook
2. **Archive** - Existing same-name workbooks move to Archives folder, renamed with [Archived] suffix
3. **Register** - Child workbooks auto-register to master Registry on first open
4. **Track** - Registry shows Sheet ID, Script ID, Status, Type, Protected flag
5. **Cleanup** - Delete archived workbooks individually, by project, or all at once

## Registry Schema

| Field | Description |
|-------|-------------|
| Sheet ID | Google Sheet unique ID |
| Sheet Name | Workbook name with timestamp |
| Script ID | Bound Apps Script project ID |
| Status | Active / Archived / Draft / Testing / Final |
| Type | Master / Child |
| Protected | Prevents accidental deletion |

## Files

| File | Purpose |
|------|---------|
| Menu.gs | Menu creation, registry menu on master only |
| ProjectSetup.gs | Create child workbooks, register to master |
| QuickLinks.gs | Build Quick Links from TOC |
| Tracker.gs | Child-to-master registration |
| ArchiveManager.gs | Archive status, deletion, cleanup |
| Timer.gs | Session timer sidebar |
| Dashboard.gs | Daily stats formulas |
| Sessions.gs | Session logging |

## Links

📊 [Demo Template](https://docs.google.com/spreadsheets/d/11LYSZ_A_DVJzDqaTOoJyA9n-0FLsgq9uidEh223uauM/edit)
