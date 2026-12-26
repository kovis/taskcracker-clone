# TaskCracker — Eisenhower matrix for Classic Outlook (unofficial fork)

**Free & open-source** COM add-in for **Microsoft Outlook** (Windows): manage tasks on an **Eisenhower urgency × importance matrix** — overdue, today, tomorrow, this week, and later.

> Неофициальный независимый проект [Kovis](https://kovis.app/). Не связан с оригинальным TaskCracker и его авторами.  
> Unofficial independent project by Kovis. **Not affiliated** with the original TaskCracker product.

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Release](https://img.shields.io/github/v/release/kovis/taskcracker)](https://github.com/kovis/taskcracker/releases)
[![Downloads](https://img.shields.io/github/downloads/kovis/taskcracker/total)](https://github.com/kovis/taskcracker/releases)

**Keywords / ключи:** Outlook add-in · COM add-in · матрица Эйзенхауэра · задачи Outlook · TaskCracker alternative · GTD · productivity · Classic Outlook · матрица задач · важность и срок

---

## Download / Скачать

→ **[Setup.exe (Windows)](https://github.com/kovis/taskcracker/releases/latest)** — per-user install, no admin.

Close Outlook before installing. Works with **Classic Outlook** (desktop Win32), not the new Outlook Store app.

Поддержите разработку: [CloudTips](https://pay.cloudtips.ru/p/93c9f42e) · сайт [kovis.app](https://kovis.app/) · [hello@kovis.app](mailto:hello@kovis.app)

---

## Features / Возможности

| EN | RU |
|----|----|
| Importance × due-date matrix | Матрица важность × срок |
| Views: TaskCracker, Today, Work Week, Week, Kanban | Виды: TaskCracker, Сегодня, Рабочая неделя, Неделя, Канбан |
| Drag-and-drop updates Importance + Due date | Drag-and-drop меняет важность и срок в Outlook |
| Filters: mailboxes, categories, types, status, MIT | Фильтры: ящики, категории, типы, статус, MIT |
| Flagged mail & calendar items (optional) | Письма с флагом и встречи (опционально) |
| Install to `%LOCALAPPDATA%` (HKCU) | Установка в профиль пользователя без админа |
| Daily update check on GitHub; Setup installs after you exit Outlook | Раз в сутки проверяет обновления на GitHub; установщик ставит их после выхода из Outlook |

---

## Requirements / Требования

- Windows 10/11 x64  
- Classic Outlook (Win32)  
- .NET Framework 4.8  

---

## Build from source

```powershell
.\build.ps1
.\register.ps1
```

Quit Outlook completely, then start it again → ribbon tab **TASKCRACKER**.

Installer (needs [Inno Setup](https://jrsoftware.org/isinfo.php) 6+):

```powershell
cd packaging
.\Build-Release.ps1 -Version 2.4.19
```

---

## Russian blurb (для каталогов и статей)

**TaskCracker** — неофициальное бесплатное открытое дополнение для классического Outlook: матрица задач по важности и сроку (метод Эйзенхауэра / GTD). Продолжает коммерческий TaskCracker for Outlook 2.3, но без сервера лицензий. Установка на пользователя, исходники на GitHub (MIT).

Поиск: аддон Outlook матрица задач, Eisenhower matrix Outlook, TaskCracker аналог, COM add-in задачи, матрица Эйзенхауэра Outlook.

Подробнее: [docs/DISCOVERABILITY.md](docs/DISCOVERABILITY.md)

---

## Version

**2.4.19** — a second «Update» click no longer fails while Setup is already waiting for Outlook, the silent update says to exit Outlook, and a long download error no longer covers «What's new». **2.4.18** — filter checkboxes, category color marks and captions scale with the screen, and each checkbox is centered on the first line of its caption. **2.4.17** — one product name, TaskCracker, everywhere (ribbon, About, Setup, Outlook add-ins list); the repository moved to `kovis/taskcracker`, and the update check keeps working if the repository or Setup file is renamed. Since 2.4.16 TaskCracker checks GitHub for a newer release once a day (and on demand in Settings → About), downloads Setup and installs it after you exit Outlook. Continues original *TaskCracker for Outlook* **2.3** → **2.4.x**. Independent MIT fork by Kovis, not affiliated with the original authors.

## License

[MIT](LICENSE) © 2026 [Kovis](https://kovis.app/)

## Links

- Releases: https://github.com/kovis/taskcracker/releases  
- Website: https://kovis.app/  
- Support: hello@kovis.app  
- Donate: https://pay.cloudtips.ru/p/93c9f42e  
