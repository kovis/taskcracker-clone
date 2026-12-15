# TaskCracker Clone

Classic Outlook **COM add-in** — Eisenhower urgency/importance matrix for tasks.

Unofficial independent project by [Kovis](https://kovis.app/). Not affiliated with the original TaskCracker product or its authors.

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

## Features

- Rows: High / Medium / Low importance  
- Columns (TaskCracker view): Overdue · Today · Tomorrow · This Week · Next Week · Later  
- Views: TaskCracker · Today · Work Week · Week · Statuses  
- Drag-and-drop updates Outlook task **Importance** + **Due date**  
- Filters: accounts/mailboxes, categories, object types, status, MIT  
- Per-user install (`%LOCALAPPDATA%\TaskCrackerClone`) — no admin required  

## Requirements

- Windows 10/11 x64  
- Classic Outlook (desktop Win32) — **not** the new Outlook Store app  
- .NET Framework 4.8  

## Build & register

```powershell
.\build.ps1
.\register.ps1
```

Fully quit Classic Outlook, then start it again. Ribbon tab **TASKCRACKER**.

### Installer

Download **Setup.exe** from [Releases](https://github.com/kovis/taskcracker-clone/releases) (recommended).

To build locally (needs [Inno Setup](https://jrsoftware.org/isinfo.php) 6+):

```powershell
cd packaging
.\Build-Release.ps1 -Version 1.0.0
```

## Use

1. Ribbon **TASKCRACKER** → open the task pane  
2. Switch views: Today / Work Week / Week / Statuses  
3. Double-click empty cell → new task; drag between cells; context menu → Complete / Rename / Delete / Open  

## License

[MIT](LICENSE) © 2026 Kovis

## Support

- Website: [kovis.app](https://kovis.app/)  
- Email: [hello@kovis.app](mailto:hello@kovis.app)  
- Donate: [CloudTips](https://pay.cloudtips.ru/p/93c9f42e)  
