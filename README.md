# TaskCracker Clone — Eisenhower matrix for Classic Outlook

**Free & open-source** COM add-in for **Microsoft Outlook** (Windows): manage tasks on an **Eisenhower urgency × importance matrix** — overdue, today, tomorrow, this week, and later.

> Неофициальный независимый проект [Kovis](https://kovis.app/). Не связан с оригинальным TaskCracker и его авторами.  
> Unofficial independent project by Kovis. **Not affiliated** with the original TaskCracker product.

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Release](https://img.shields.io/github/v/release/kovis/taskcracker-clone)](https://github.com/kovis/taskcracker-clone/releases)
[![Downloads](https://img.shields.io/github/downloads/kovis/taskcracker-clone/total)](https://github.com/kovis/taskcracker-clone/releases)

**Keywords / ключи:** Outlook add-in · COM add-in · матрица Эйзенхауэра · задачи Outlook · TaskCracker alternative · GTD · productivity · Classic Outlook · матрица задач · важность и срок

---

## Download / Скачать

→ **[Setup.exe (Windows)](https://github.com/kovis/taskcracker-clone/releases/latest)** — per-user install, no admin.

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
.\Build-Release.ps1 -Version 2.4.16
```

---

## Russian blurb (для каталогов и статей)

**TaskCracker Clone** — бесплатное открытое дополнение для классического Outlook: матрица задач по важности и сроку (метод Эйзенхауэра / GTD). Альтернатива коммерческому TaskCracker без сервера лицензий. Установка на пользователя, исходники на GitHub (MIT).

Поиск: аддон Outlook матрица задач, Eisenhower matrix Outlook, TaskCracker аналог, COM add-in задачи, матрица Эйзенхауэра Outlook.

Подробнее: [docs/DISCOVERABILITY.md](docs/DISCOVERABILITY.md)

---

## Version

**2.4.16** — TaskCracker checks GitHub for a newer release once a day (and on demand in Settings → About), downloads Setup and installs it after you exit Outlook; dialogs and the matrix no longer drift at 125–200% display scaling. Continues original *TaskCracker for Outlook* **2.3** → **2.4.x**. Independent MIT fork by Kovis, not affiliated with the original authors.

## License

[MIT](LICENSE) © 2026 [Kovis](https://kovis.app/)

## Links

- Releases: https://github.com/kovis/taskcracker-clone/releases  
- Website: https://kovis.app/  
- Support: hello@kovis.app  
- Donate: https://pay.cloudtips.ru/p/93c9f42e  
