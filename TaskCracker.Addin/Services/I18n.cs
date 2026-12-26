using System.Globalization;

namespace TaskCracker.Addin.Services
{
    internal static class I18n
    {
        public static bool IsRu
        {
            get
            {
                string lang = AppSettings.Inst.Language;
                if (!string.IsNullOrEmpty(lang))
                    return lang.StartsWith("ru", true, CultureInfo.InvariantCulture);
                return CultureInfo.CurrentUICulture.TwoLetterISOLanguageName == "ru";
            }
        }

        public static string T(string en, string ru)
        {
            return IsRu ? ru : en;
        }

        public static string AppName { get { return "TaskCracker"; } }
        public static string PopOutWindow { get { return T("In a separate window", "В отдельном окне"); } }
        public static string PopOutTip { get { return T("Open the matrix in a floating window (e.g. on a second monitor)", "Открыть матрицу в отдельном окне (удобно на втором мониторе)"); } }
        public static string ViewTaskCracker { get { return T("Matrix", "Матрица"); } }
        public static string ViewToday { get { return T("Today", "Сегодня"); } }
        public static string ViewWorkWeek { get { return T("Work Week", "Рабочая неделя"); } }
        public static string ViewWeek { get { return T("Week", "Неделя"); } }
        public static string GoCurrentWeek { get { return T("Now", "Сейчас"); } }
        public static string GoCurrentWeekTip { get { return T("Jump to the current week", "Перейти к текущей неделе"); } }
        public static string ViewStatus { get { return T("Kanban", "Канбан"); } }
        public static string ViewEisenhower { get { return T("Eisenhower", "Эйзенхауэр"); } }
        public static string EisenhowerDo { get { return T("Do First", "Сделать"); } }
        public static string EisenhowerSchedule { get { return T("Schedule", "Запланировать"); } }
        public static string EisenhowerDelegate { get { return T("Delegate", "Делегировать"); } }
        public static string EisenhowerEliminate { get { return T("Eliminate", "Исключить"); } }
        public static string MailToMatrix { get { return T("To matrix", "В матрицу"); } }
        public static string MailToMatrixTip { get { return T("Flag selected mail as tasks for the matrix", "Пометить выбранные письма как задачи для матрицы"); } }
        public static string MailToMatrixDone { get { return T("Added {0} mail item(s) to the matrix", "В матрицу добавлено писем: {0}"); } }
        public static string MailToMatrixNone { get { return T("Select one or more mail items first", "Сначала выберите одно или несколько писем"); } }
        public static string FilterPresets { get { return T("Presets", "Пресеты"); } }
        public static string PresetAll { get { return T("All (default)", "Все (по умолчанию)"); } }
        public static string PresetFocus { get { return T("Focus (active tasks)", "Фокус (активные)"); } }
        public static string PresetMit { get { return T("MIT only", "Только MIT"); } }
        public static string PresetWaiting { get { return T("Waiting", "В ожидании"); } }
        public static string PresetMail { get { return T("Flagged mail", "Письма с флагом"); } }
        public static string SettingsWip { get { return T("WIP limits (0 = off)", "Лимиты WIP (0 = выкл.)"); } }
        public static string SettingsWipInProgress { get { return T("In progress max", "Макс. «Выполняется»"); } }
        public static string SettingsWipWaiting { get { return T("Waiting max", "Макс. «В ожидании»"); } }
        public static string SettingsWipDoFirst { get { return T("Do First max", "Макс. «Сделать»"); } }
        public static string SearchHint { get { return Search; } }
        public static string Ready { get { return T("Ready", "Готово"); } }
        public static string Loading { get { return T("Loading…", "Загрузка…"); } }
        public static string StatusCount { get { return T("{0} items", "{0} элементов"); } }
        public static string ConfirmDelete { get { return T("Delete this item?", "Удалить этот элемент?"); } }
        public static string Cancel { get { return T("Cancel", "Отмена"); } }
        public static string CatA { get { return T("A — Do now (Critical)", "A — Сделать сейчас (Критично)"); } }
        public static string CatB { get { return T("B — Schedule (Strategy)", "B — Запланировать (Стратегия)"); } }
        public static string CatC { get { return T("C — Delegate (Control)", "C — Делегировать (Контроль)"); } }
        public static string CatD { get { return T("D — Postpone (Exclude)", "D — Отложить (Исключить)"); } }
        public static string CatProjects { get { return T("Projects", "Проекты"); } }
        public static string MoveToFriday { get { return MoveToColumn(T("Friday", "Пятница")); } }
        public static string MoveToNextWeek { get { return MoveToColumn(ColNextWeek); } }
        public static string MoveToTomorrow { get { return MoveToColumn(ColTomorrow); } }
        public static string MoveToColumn(string col)
        {
            return string.Format(T("Move to column \"{0}\"", "Переместить в колонку \"{0}\""), col ?? "");
        }
        public static string RowHigh { get { return T("High importance", "Высокая важность"); } }
        public static string RowMedium { get { return T("Medium importance", "Средняя важность"); } }
        public static string RowLow { get { return T("Low importance", "Низкая важность"); } }
        public static string ColOverdue { get { return T("Overdue", "Просроченные"); } }
        public static string ColToday { get { return T("Today", "Сегодня"); } }
        public static string ColTomorrow { get { return T("Tomorrow", "Завтра"); } }
        public static string ColThisWeek { get { return T("This Week", "На этой неделе"); } }
        public static string ColNextWeek { get { return T("Next Week", "На следующей неделе"); } }
        public static string ColLater { get { return T("Later", "Позже"); } }
        public static string ColEarlier { get { return T("Earlier", "Раньше"); } }
        public static string Complete { get { return T("Complete", "Завершить"); } }
        public static string Categories { get { return T("Categories", "Категории"); } }
        public static string ToolTipCategories { get { return T("Categories", "Категории"); } }
        public static string Rename { get { return T("Rename", "Переименовать"); } }
        public static string Delete { get { return T("Delete", "Удалить"); } }
        public static string Open { get { return T("Open", "Открыть"); } }
        public static string CreateAbove { get { return T("Create task above", "Создать задачу выше"); } }
        public static string MoveTo { get { return T("Move to column", "Переместить колонку"); } }
        public static string NewTask { get { return T("New task...", "Новая задача..."); } }
        public static string Add { get { return T("Add", "Добавить"); } }
        public static string Refresh { get { return T("Refresh", "Обновить"); } }
        public static string Filter { get { return T("Filter", "Фильтр"); } }
        public static string Filters { get { return T("Filters", "Фильтры"); } }
        public static string Search { get { return T("Search (Ctrl+E)", "Поиск (Ctrl+E)"); } }
        public static string SearchTip { get { return T("Search the matrix (Ctrl+E). Esc clears.", "Поиск по матрице (Ctrl+E). Esc очищает."); } }
        public static string OpenPane { get { return T("Open TaskCracker", "Открыть TaskCracker"); } }
        public static string RibbonTab { get { return "TASKCRACKER"; } }
        public static string RibbonGroupView { get { return T("View", "Вид"); } }
        public static string RibbonGroupOpen { get { return T("Open", "Открыть"); } }
        public static string RibbonGroupSetup { get { return T("Setup", "Установка"); } }
        public static string CatHeader { get { return T("CATEGORIES", "КАТЕГОРИИ"); } }
        public static string NoCategory { get { return T("No category", "Без категории"); } }
        public static string Accounts { get { return T("ACCOUNTS", "УЧЕТНЫЕ ЗАПИСИ"); } }
        public static string Objects { get { return T("OBJECTS", "ОБЪЕКТЫ"); } }
        public static string ObjTasks { get { return T("Tasks", "Задачи"); } }
        public static string ObjMail { get { return T("Emails", "Письма"); } }
        public static string ObjMeetings { get { return T("Calendar events", "События календаря"); } }
        public static string ObjContacts { get { return T("Contacts", "Контакты"); } }
        public static string ObjNotes { get { return T("Notes", "Заметки"); } }
        public static string ObjRss { get { return T("RSS", "RSS"); } }
        public static string MineDelegated { get { return T("MINE / DELEGATED", "МОИ / ДЕЛЕГИРОВАННЫЕ"); } }
        public static string Mine { get { return T("Mine", "Мои"); } }
        public static string Delegated { get { return T("Delegated", "Делегированные"); } }
        public static string Status { get { return T("STATUS", "СТАТУС"); } }
        public static string StNotStarted { get { return T("Not started", "Не начата"); } }
        public static string StInProgress { get { return T("In progress", "Выполняется"); } }
        public static string StWaiting { get { return T("Waiting", "В ожидании"); } }
        public static string StDeferred { get { return T("Deferred", "Отложена"); } }
        public static string StCompleted { get { return T("Completed", "Завершена"); } }
        public static string FilterAll { get { return T("All", "Все"); } }
        public static string FilterNone { get { return T("None", "Ничего"); } }
        public static string PrevPeriod { get { return T("Previous", "Назад"); } }
        public static string NextPeriod { get { return T("Next", "Вперёд"); } }

        // Settings form (from original resources)
        public static string SettingsCaption { get { return T("Settings", "Настройки"); } }
        public static string SettingsAppearance { get { return T("Appearance", "Внешний вид"); } }
        public static string SettingsPerformance { get { return T("Performance", "Производительность"); } }
        public static string SettingsAdvanced { get { return T("Advanced", "Дополнительные"); } }
        public static string SettingsAbout { get { return T("About", "О программе"); } }
        public static string AboutAppName { get { return T("TaskCracker", "TaskCracker"); } }
        public static string AboutVersion { get { return T("Version {0}", "Версия {0}"); } }
        public static string AboutVersionLineage
        {
            get
            {
                return T(
                    "Community fork of TaskCracker for Outlook 2.3 → 2.4.x",
                    "Community-форк TaskCracker for Outlook 2.3 → 2.4.x");
            }
        }
        public static string AboutPublisher { get { return T("Publisher: Kovis", "Издатель: Kovis"); } }
        public static string AboutDisclaimer
        {
            get
            {
                return T(
                    "This is an unofficial open-source fork (MIT) by Kovis. It continues the idea of the original TaskCracker for Outlook after the product was abandoned. Not affiliated with the original authors; inspired by their work.",
                    "Неофициальный open-source форк (MIT) от Kovis. Продолжает идею оригинального TaskCracker for Outlook после того, как продукт был заброшен. Не связан с авторами оригинала; вдохновлён их работой.");
            }
        }
        public static string AboutWebsite { get { return T("Website", "Сайт"); } }
        public static string AboutEmail { get { return T("Support", "Поддержка"); } }
        public static string AboutDonate { get { return T("Support the project", "Поддержать проект"); } }
        public static string UpdateCheckLink { get { return T("Check for updates", "Проверить обновления"); } }
        public static string UpdateChecking { get { return T("Checking GitHub…", "Проверяю GitHub…"); } }
        public static string UpdateLatest { get { return T("You have the latest version {0}.", "У вас последняя версия {0}."); } }
        public static string UpdateCheckFailed { get { return T("Could not reach GitHub: {0}", "Не удалось связаться с GitHub: {0}"); } }
        public static string UpdateAvailable { get { return T("Version {0} is available", "Доступна версия {0}"); } }
        public static string UpdateRibbon { get { return T("Update to {0}", "Обновить до {0}"); } }
        public static string UpdateCurrent { get { return T("You have {0}.", "Сейчас стоит {0}."); } }
        public static string UpdateAfterOutlook { get { return T("It will install after you exit Outlook.", "Установится, когда вы закроете Outlook."); } }
        public static string UpdateNow { get { return T("It will install right away.", "Установится сразу."); } }
        public static string UpdateWhatsNew { get { return T("What's new", "Что нового"); } }
        public static string UpdateInstall { get { return T("Update", "Обновить"); } }
        public static string UpdateLater { get { return T("Later", "Позже"); } }
        public static string UpdateSkip { get { return T("Skip this version", "Пропустить версию"); } }
        public static string UpdatePage { get { return T("Open page", "Открыть страницу"); } }
        public static string UpdateDownloading { get { return T("Downloading Setup {0}…", "Скачиваю установщик {0}…"); } }
        public static string UpdateFailed { get { return T("Download failed: {0}", "Не удалось скачать: {0}"); } }
        public static string UpdateStarted { get { return T("Setup is running.", "Установка запущена."); } }
        public static string UpdateStartedWaiting { get { return T("Done. Exit Outlook (File → Exit): TaskCracker will update and offer to reopen Outlook.", "Готово. Закройте Outlook (Файл → Выход): TaskCracker обновится и предложит снова открыть Outlook."); } }
        public static string UpdateAlreadyRunning { get { return T("Setup is already running. Exit Outlook (File → Exit): TaskCracker will update and offer to reopen Outlook.", "Установка уже запущена. Закройте Outlook (Файл → Выход): TaskCracker обновится и предложит снова открыть Outlook."); } }
        public static string SettingsLanguage { get { return T("Language", "Язык"); } }
        public static string SettingsDisplay { get { return T("Task display settings", "Настройки отображения задач"); } }
        public static string SettingsTheme { get { return T("Theme", "Тема"); } }
        public static string SettingsDarkTheme { get { return T("Dark theme (match Outlook dark mode)", "Тёмная тема (под тёмный Outlook)"); } }
        public static string SettingsOther { get { return T("Other settings", "Другие настройки"); } }
        public static string SettingsLogging { get { return T("Logging", "Логирование"); } }
        public static string SettingsWarnings { get { return T("Warnings", "Предупреждения"); } }
        public static string SettingsShowFlag { get { return T("Show task icon", "Показывать иконку для задачи"); } }
        public static string SettingsShowPercent { get { return T("Show completion percentage", "Показывать процент завершения"); } }
        public static string SettingsShowFolder { get { return T("Show folder name", "Показывать имя папки"); } }
        public static string SettingsShowReminders { get { return T("Show reminders", "Показывать напоминания"); } }
        public static string SettingsShowCategories { get { return T("Show categories", "Показывать категории"); } }
        public static string SettingsShowRecurrence { get { return T("Show recurrence", "Показывать повторяемость"); } }
        public static string SettingsShowAssignee { get { return T("Show icon for assigned tasks", "Показывать иконку для назначенных задач"); } }
        public static string SettingsShowState { get { return T("Show task status", "Показывать статус задачи"); } }
        public static string SettingsAutoHideOverdue { get { return T("Hide Overdue column when empty", "Скрывать колонку Просроченные, когда она пустая"); } }
        public static string SettingsHideNav { get { return T("Do not open the TaskCracker pane when Outlook starts", "Не открывать панель TaskCracker при запуске Outlook"); } }
        public static string SettingsViewInFooter { get { return T("Show view switcher in the footer", "Показывать переключатель вида в подвале"); } }
        public static string SettingsLimitItems { get { return T("Limit displayed items", "Ограничить количество отображаемых объектов"); } }
        public static string SettingsCompletedLookback { get { return T("Show completed tasks for", "Показывать завершённые задачи за"); } }
        public static string SettingsCompletedWeek { get { return T("1 week", "1 неделю"); } }
        public static string SettingsCompletedTwoWeeks { get { return T("2 weeks", "2 недели"); } }
        public static string SettingsCompletedUnlimited { get { return T("Unlimited", "Без ограничений"); } }
        public static string SettingsWorkflow { get { return T("Workflow", "Рабочий процесс"); } }
        public static string SettingsEnableMit { get { return T("MIT / Focus for the day (up to 3 tasks)", "MIT / Focus на день (до 3 задач)"); } }
        public static string SettingsEnableWaitingFollowUp { get { return T("Waiting-for: «ask after» date", "В ожидании: дата «спросить после»"); } }
        public static string SettingsEnableSnooze { get { return T("Snooze / defer due date", "Snooze / отложить срок"); } }
        public static string MitToggle { get { return T("MIT today", "MIT сегодня"); } }
        public static string MitFull { get { return T("Already 3 MIT tasks. Unpin one first.", "Уже 3 MIT. Сначала снимите одну."); } }
        public static string AskAfter { get { return T("Ask after…", "Спросить после…"); } }
        public static string AskAfterPrompt { get { return T("Ask after (days from today)", "Спросить через (дней от сегодня)"); } }
        public static string AskAfterOverdue { get { return T("Follow-up overdue", "Пора спросить"); } }
        public static string Snooze { get { return T("Snooze", "Отложить"); } }
        public static string SnoozeTomorrow { get { return T("Until tomorrow", "На завтра"); } }
        public static string SnoozeMonday { get { return T("Until Monday", "До понедельника"); } }
        public static string SnoozeTwoWeeks { get { return T("For 2 weeks", "На 2 недели"); } }
        public static string FilterMitOnly { get { return T("MIT only", "Только MIT"); } }
        public static string SettingsEnableLog { get { return T("Enable detailed logging (may slow performance)", "Включить детальное логирование (это может замедлить производительность)"); } }
        public static string SettingsShowPst { get { return T("Show warning when a .pst file is inaccessible", "Показывать предупреждение, когда нет доступа к какому-либо файлу .pst"); } }
        public static string LangRu { get { return T("Russian", "Русский"); } }
        public static string LangEn { get { return T("English", "Английский"); } }
        public static string LangDe { get { return T("German", "Немецкий"); } }
        public static string LangFr { get { return T("French", "Французский"); } }
        public static string LangIt { get { return T("Italian", "Итальянский"); } }
        public static string LangEs { get { return T("Spanish", "Испанский"); } }
    }
}
