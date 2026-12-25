using System;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using Timer = System.Windows.Forms.Timer;

[assembly: AssemblyVersion("0.4.57.7")]
[assembly: AssemblyInformationalVersion(OutlookMailTicker.TickerApplicationInfo.Version)]
[assembly: AssemblyTitle("Office Mail Ticker")]
[assembly: AssemblyProduct("Office Mail Ticker")]
[assembly: AssemblyCompany("Office Tools")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]

namespace OutlookMailTicker
{
    internal static class TickerApplicationInfo
    {
        internal const string Version = "0.4.57-beta007";
    }

    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            string lifecycleToken = Environment.GetEnvironmentVariable("OFFICE_TOOLS_LIFECYCLE_TOKEN");
            Environment.SetEnvironmentVariable("OFFICE_TOOLS_LIFECYCLE_TOKEN", null);
            if (args.Length > 0 && string.Equals(args[0], "--conversation-extension", StringComparison.OrdinalIgnoreCase))
            {
                Environment.ExitCode = OutlookAddinInstaller.Manage(args, Application.ExecutablePath);
                return;
            }
            if (args.Length > 0 && string.Equals(args[0], OutlookPaneWorker.Switch, StringComparison.OrdinalIgnoreCase))
            {
                int hostProcessId = 0;
                if (!ExperimentalConversation.IsEnabled) { Environment.ExitCode=OutlookPaneWorker.PreferenceDenied; return; }
                if (args.Length == 1 || (args.Length == 2 && int.TryParse(args[1], NumberStyles.None,
                    CultureInfo.InvariantCulture, out hostProcessId) && hostProcessId > 0))
                    OutlookPaneWorker.Run(hostProcessId);
                else Environment.ExitCode=OutlookPaneWorker.InvalidArguments;
                return;
            }

            if(args.Length>0&&String.Equals(args[0],ExportRequest.Switch,StringComparison.OrdinalIgnoreCase)){
                int host;
                if(!ExperimentalConversation.IsEnabled){Environment.ExitCode=OutlookPaneWorker.PreferenceDenied;return;}
                if(args.Length==2&&int.TryParse(args[1],NumberStyles.None,CultureInfo.InvariantCulture,out host)&&host>0)
                    ConversationExport.Run(host);
                else Environment.ExitCode=OutlookPaneWorker.InvalidArguments;
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            bool demo = args.Length == 1 && string.Equals(args[0], "--demo", StringComparison.OrdinalIgnoreCase);
            bool conversationRequest = args.Length > 0 &&
                string.Equals(args[0], OutlookConversationCommand.Switch, StringComparison.OrdinalIgnoreCase);
            if (conversationRequest && !ExperimentalConversation.IsEnabled)
                return;
            MailPreview selected = conversationRequest ? OutlookConversationCommand.Parse(args) : null;
            if (conversationRequest && selected == null)
            {
                MessageBox.Show("Выбранное письмо Outlook не удалось определить.", "Почта Outlook",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            bool first;
            string instanceName = demo ? "Local\\OutlookMailTicker.Demo" : "Local\\OutlookMailTicker";
            using (var instance = new Mutex(true, instanceName, out first))
            {
                if (!first)
                {
                    if (selected != null && OutlookConversationCommand.Send(selected))
                        return;
                    Guid requestedToken;
                    if (!demo && Guid.TryParseExact(lifecycleToken, "N", out requestedToken)) return;
                    MessageBox.Show("Строка уже запущена. Найдите её значок в области уведомлений Windows.",
                        "Почта Outlook", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                using (var ticker = new TickerContext(demo, !demo && (TickerContext.HasLauncherChannel(lifecycleToken) || TickerContext.HasOutlookOwner())))
                using (var command = demo || !ExperimentalConversation.IsEnabled ? null : new OutlookConversationCommand(ticker.OpenConversationFromOutlook))
                {
                    if (selected != null)
                        ticker.OpenConversationFromOutlook(selected);
                    if (!demo && !conversationRequest) ticker.EnableLauncherLifecycle(lifecycleToken);
                    Application.Run(ticker);
                }
            }
        }
    }

    internal sealed class TickerContext : ApplicationContext
    {
        internal const int InteractionWaitMilliseconds = 15000;
        internal const int SlowOperationMilliseconds = 30000;

        private readonly bool demo;
        private readonly OutlookReader reader;
        private readonly TickerWindow window;
        private readonly NotifyIcon tray;
        private readonly TrayMailAnimation trayAnimation;
        private readonly ContextMenuStrip menu;
        private readonly ToolStripRenderer darkMenuRenderer = new TickerDarkMenuRenderer();
        private readonly ToolStripMenuItem status;
        private readonly ToolStripMenuItem toggle;
        private readonly ToolStripMenuItem open;
        private readonly Timer poll;
        private readonly Timer animation;
        private readonly Timer outlookWatch;
        private readonly Timer exitDeadline;
        private Timer launcherTimer;
        private EventWaitHandle launcherReady, launcherStop;
        private readonly bool managedByLauncher;
        private readonly Icon icon;
        private readonly Icon trayFallback;
        private readonly Font interfaceFont;
        private readonly Stopwatch animationClock;
        private readonly Stopwatch outlookClock;
        private readonly OutlookLifecycle lifecycle;
        private readonly MailPreview[] sampleMessages;

        private TickerOptions options;
        private Exception settingsError;
        private OutlookLaunchPolicy launchPolicy;
        private MailPreview[] messages;
        private MailPreview[] cachedSnapshot;
        private DateTime? lastMailScanStartedAt;
        private string snapshotStatus;
        private DateTime? lastSuccessfulRead;
        private DateTime ageFilteredAt;
        private bool snapshotIncomplete;
        private string outlookWaitStatus;
        private UnreadWindow unreadWindow;
        private UnreadWindow.ViewState unreadView;
        private ConversationWindow conversationWindow;
        private TickerSettingsDialog settingsDialog;
        private bool darkMenu;
        private bool hidden;
        private long? outlookOperationStarted;
        private bool choosingFolder;
        private bool checkingOutlook;
        private bool refreshRequested;
        private bool focusRequested;
        private bool exiting;
        private bool closeStarted;
        private bool exitFinished;
        private bool startupLaunch;
        private bool? outlookRunning;
        private string outlookIssue;
        private CancellationTokenSource scanCancellation;
        private CancellationTokenSource launchCancellation;
        private CancellationTokenSource openOutlookCancellation;
        private CancellationTokenSource conversationCancellation;
        private CancellationTokenSource previewCancellation;
        private MailPreview pendingOpen;
        private long pendingOpenSince;
        private MailPreview pendingConversation;
        private long pendingConversationSince;
        private MailPreview pendingPreview;
        private long pendingPreviewSince;
        private MailPreview previewInProgress;
        private long? pendingOutlookWindowSince;
        private Action<TickerFolder> pendingFolderPick;
        private long pendingFolderPickSince;

        private bool HasMessages { get { return messages != null && messages.Length > 0; } }
        private bool Working { get { return outlookOperationStarted.HasValue; } }

        internal TickerContext(bool demo, bool managedByLauncher = false)
        {
            this.demo = demo;
            this.managedByLauncher = managedByLauncher;
            if (demo)
                sampleMessages = CreateSampleMessages();
            else
                reader = new OutlookReader();

            if (!TickerOptions.TryLoad(demo, out options, out settingsError))
                options = new TickerOptions { Visibility = TickerVisibility.Never, LaunchOutlook = false, KeepOutlookRunning = false };
            icon = TrayMailAnimation.LoadIcon("Ticker.ico", new Size(32, 32)) ??
                Icon.ExtractAssociatedIcon(Application.ExecutablePath) ?? (Icon)SystemIcons.Information.Clone();
            window = TickerWindow.Create(demo, options);
            // Create the handle on the UI thread before an Outlook operation can complete.
            IntPtr uiHandle = window.Handle;
            window.OpenRequested += delegate(MailPreview message) { RequestOpen(message, false); };
            window.DoubleClickRequested += OnTickerDoubleClick;

            interfaceFont = new Font("Segoe UI", 10f, FontStyle.Regular, GraphicsUnit.Point);
            menu = new ContextMenuStrip { Font = interfaceFont };
            status = new ToolStripMenuItem { Enabled = false };
            toggle = new ToolStripMenuItem(VisibilityMenuText(false), null, delegate { Toggle(); });
            open = new ToolStripMenuItem("Открыть письмо", null, delegate { RequestOpen(window.Leading, false); });
            if (!demo)
            {
                menu.Items.Add("Открыть Outlook", null, delegate { RequestShowOutlook(); });
                menu.Items.Add(new ToolStripSeparator());
            }
            menu.Items.Add(status);
            menu.Items.Add("Непрочитанные письма…", null, delegate { ShowUnread(); });
            if (!demo)
            {
                menu.Items.Add(open);
            }
            menu.Items.Add(toggle);
            menu.Items.Add(new ToolStripSeparator());
            if (!demo)
            {
                menu.Items.Add("Обновить", null, delegate
                {
                    if (EnsureSettingsLoaded())
                        RequestRefresh();
                });
            }
            menu.Items.Add("Настройки…", null, delegate { Configure(); });
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Выход", null, delegate { RequestExit(); });
            foreach (ToolStripMenuItem item in menu.Items.OfType<ToolStripMenuItem>())
                item.Font = interfaceFont;
            menu.Items[demo ? 1 : 0].Font = new Font(interfaceFont, FontStyle.Bold);
            ApplyWindowColors();
            window.ContextMenuStrip = menu;
            window.SystemAppearanceChanged += OnSystemAppearanceChanged;
            window.FormClosing += delegate(object sender, FormClosingEventArgs args)
            {
                if (!exitFinished && (args.CloseReason == CloseReason.UserClosing ||
                    args.CloseReason == CloseReason.TaskManagerClosing))
                {
                    args.Cancel = true;
                    if (!exiting)
                        window.BeginInvoke(new MethodInvoker(RequestExit));
                }
            };
            menu.Opening += delegate
            {
                if (exiting)
                {
                    foreach (ToolStripItem item in menu.Items)
                        item.Enabled = false;
                    return;
                }
                open.Enabled = window.Leading != null;
            };

            tray = new NotifyIcon { ContextMenuStrip = menu, Text = "Почта Outlook" };
            // The static brand icon belongs to windows and shortcuts, not the tray status.
            trayFallback = TrayMailAnimation.LoadIcon("TrayEnvelope.ico", SystemInformation.SmallIconSize) ??
                (Icon)SystemIcons.Application.Clone();
            trayAnimation = new TrayMailAnimation(tray, trayFallback);
            tray.Visible = true;
            tray.DoubleClick += delegate { ShowUnread(); };
            window.LayoutSaveFailed += error => NotifyError("Не удалось сохранить положение или прозрачность плашки.", error);

            poll = new Timer { Interval = 15000 };
            poll.Tick += delegate
            {
                if (!Working)
                    RequestRefresh();
                else
                    UpdateCachedAge();
            };
            animation = new Timer { Interval = 25 };
            animation.Tick += delegate { Animate(); };
            animationClock = new Stopwatch();
            window.VisibleChanged += delegate { UpdateAnimation(); };
            menu.Opened += delegate { UpdateAnimation(); };
            menu.Closed += delegate { UpdateAnimation(); };

            if (!demo)
            {
                lifecycle = new OutlookLifecycle();
                outlookClock = Stopwatch.StartNew();
                outlookWatch = new Timer { Interval = 3000 };
                outlookWatch.Tick += delegate
                {
                    ExpirePendingInteractions();
                    UpdateOutlookWait();
                    WatchOutlook();
                };
                exitDeadline = new Timer { Interval = 12000 };
                exitDeadline.Tick += delegate
                {
                    FinishExit("Outlook не успел завершиться. Проверьте его окна и открытые черновики.");
                };
            }

            if (settingsError == null)
                StartMailUpdates();
            else
                SetMessages(null, "Настройки недоступны. Откройте «Настройки…» для повтора.");
        }

        private void StartMailUpdates()
        {
            if (demo)
            {
                ShowDemoMessages(true);
                return;
            }

            launchPolicy = new OutlookLaunchPolicy(!managedByLauncher && options.LaunchOutlook);
            SetMessages(null, "Подключение к Outlook");
            WatchOutlook();
            outlookWatch.Start();
            poll.Start();
        }

        private bool EnsureSettingsLoaded()
        {
            if (settingsError == null)
                return true;

            TickerOptions loaded;
            if (!TickerOptions.TryLoad(demo, out loaded, out settingsError))
            {
                string fileName = demo ? "demo-options.txt" : "options.txt";
                MessageBox.Show("Восстановите файл " + fileName + " в папке %LOCALAPPDATA%\\OutlookMailTicker " +
                    "и снова откройте «Настройки…». Пока файл недоступен, показ писем и управление Outlook приостановлены.\n\n" +
                    "Код ошибки " + ErrorCode(settingsError) + ".", "Настройки недоступны",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            options = loaded;
            window.ApplyOptions(options);
            ApplyWindowColors();
            StartMailUpdates();
            return true;
        }

        private void Configure()
        {
            if (exiting || !EnsureSettingsLoaded())
                return;

            Action<Action<TickerFolder>> pickFolder = demo ? null : (Action<Action<TickerFolder>>)RequestFolder;
            using (var settingsFont = new Font(interfaceFont.FontFamily, 11f, FontStyle.Regular, GraphicsUnit.Point))
            using (var dialog = new TickerSettingsDialog(options, window.Transparency, demo, pickFolder, settingsFont, managedByLauncher))
            {
                dialog.Icon = icon;
                dialog.RememberPlacement(demo ? "demo-settings-window.txt" : "settings-window.txt");
                settingsDialog = dialog;
                try
                {
                    if (dialog.ShowDialog() != DialogResult.OK)
                        return;
                }
                finally { settingsDialog = null; }

                bool filtersChanged = FiltersChanged(options, dialog.Result);
                if (options.Visibility != dialog.Result.Visibility)
                    hidden = false;
                options = dialog.Result;
                if (!options.KeepOutlookRunning && !startupLaunch && launchCancellation != null)
                    launchCancellation.Cancel();
                Exception saveError;
                if (!options.TrySave(demo, out saveError))
                    NotifyError("Не удалось сохранить настройки. Изменения действуют до выхода из программы.", saveError);
                window.ApplyOptions(options);
                ApplyWindowColors();
                if (window.Transparency != dialog.ResultTransparency)
                    window.ChangeTransparency(dialog.ResultTransparency);
                switch (dialog.ResultPlacement)
                {
                    case TickerSettingsDialog.PlacementAction.Stretch:
                        window.StretchToScreen();
                        break;
                    case TickerSettingsDialog.PlacementAction.StretchToTwoScreens:
                        if (!window.StretchToTwoScreens())
                            Notify("Расположите два монитора рядом в параметрах Windows. На обоих должно быть место для ленты на одной высоте.");
                        break;
                    case TickerSettingsDialog.PlacementAction.Reset:
                        window.ResetPlacement();
                        break;
                }

                if (filtersChanged)
                {
                    if (!demo && outlookRunning == true)
                    {
                        if (scanCancellation != null)
                            scanCancellation.Cancel();
                        ShowCachedMessages("Обновление списка писем");
                    }
                    RequestRefresh();
                }
                else
                {
                    UpdateVisibility();
                }
            }
        }

        private void OnSystemAppearanceChanged()
        {
            if (exiting)
                return;

            if (trayAnimation != null)
                trayAnimation.RefreshAppearance();
            bool paletteChanged = SystemColorPreference.Refresh() && options.ColorMode == TickerColorMode.System;
            window.RefreshSystemColors(paletteChanged);
            ApplyWindowColors();
            if (settingsDialog != null && !settingsDialog.IsDisposed)
                settingsDialog.RefreshSystemColorMode();
        }

        private void ApplyWindowColors()
        {
            bool dark = options.UseDarkColors && !SystemInformation.HighContrast;
            if (darkMenu != dark)
            {
                darkMenu = dark;
                if (dark)
                    menu.Renderer = darkMenuRenderer;
                else
                    menu.RenderMode = ToolStripRenderMode.ManagerRenderMode;
                menu.BackColor = dark ? DarkColors.Surface : Color.Empty;
                menu.ForeColor = dark ? DarkColors.Ink : Color.Empty;
                foreach (ToolStripItem item in menu.Items)
                    item.ForeColor = dark ? DarkColors.Ink : Color.Empty;
            }

            if (unreadWindow != null)
            {
                unreadWindow.ApplyTheme(options.Theme, options.UseDarkColors);
                unreadWindow.ApplyColumnOrder(options.UnreadColumnOrder);
            }
            if (conversationWindow != null)
            {
                conversationWindow.ApplyTheme(options.Theme, options.UseDarkColors);
                conversationWindow.SetFieldOrder(ReadTreeOrder());
            }
        }

        private static bool FiltersChanged(TickerOptions previous, TickerOptions next)
        {
            return previous.Importance != next.Importance ||
                previous.IncludeMeetingInvitations != next.IncludeMeetingInvitations ||
                previous.MinAgeMinutes != next.MinAgeMinutes ||
                previous.MaxAgeMinutes != next.MaxAgeMinutes ||
                !(previous.ExcludedSenderAddresses ?? new string[0])
                    .SequenceEqual(next.ExcludedSenderAddresses ?? new string[0], StringComparer.OrdinalIgnoreCase) ||
                !ExcludedFolderKeys(previous).SequenceEqual(ExcludedFolderKeys(next), StringComparer.OrdinalIgnoreCase);
        }

        private static System.Collections.Generic.IEnumerable<string> ExcludedFolderKeys(TickerOptions value)
        {
            return (value.ExcludedFolders ?? new TickerFolder[0])
                .Select(folder => folder.StoreId + "\n" + folder.EntryId);
        }

        private void RequestFolder(Action<TickerFolder> complete)
        {
            if (demo || exiting || settingsError != null)
            {
                complete(null);
                return;
            }

            pendingFolderPick = complete;
            pendingFolderPickSince = outlookClock.ElapsedMilliseconds;
            SuspendScanForInteraction();
            ProcessPending();
        }

        private void RequestRefresh()
        {
            if (exiting)
            {
                ProcessPending();
                return;
            }

            if (settingsError != null)
                return;

            if (demo)
            {
                ShowDemoMessages(false);
                return;
            }

            if (outlookRunning != true)
                return;

            refreshRequested = true;
            ProcessPending();
        }

        private void ShowDemoMessages(bool newMail)
        {
            DateTime now = DateTime.Now;
            SetMessages(sampleMessages.Where(message => OutlookReader.MatchesFilter(message, options, now)).ToArray(),
                newMail: newMail);
        }

        private void ProcessPending()
        {
            ExpirePendingInteractions();
            if (Working)
                return;

            if (exiting)
            {
                CloseOutlookWhenReady();
                return;
            }

            if (pendingFolderPick != null)
            {
                Action<TickerFolder> complete = pendingFolderPick;
                pendingFolderPick = null;
                choosingFolder = true;
                RunOnOutlookThread(reader.PickFolder, delegate(TickerFolder folder, Exception error)
                {
                    if (error != null)
                        NotifyError("Не удалось выбрать папку. Откройте классический Outlook.", error);
                    complete(folder);
                    ProcessPending();
                });
                return;
            }

            if (pendingOutlookWindowSince.HasValue && launchCancellation == null)
            {
                ShowPendingOutlookWindow();
                return;
            }

            if (pendingOpen != null)
            {
                OpenPending();
                return;
            }

            if (pendingConversation != null)
            {
                ReadPendingConversation();
                return;
            }

            if (pendingPreview != null)
            {
                ReadPendingPreview();
                return;
            }

            if (refreshRequested && outlookRunning == true)
            {
                refreshRequested = false;
                StartRefresh();
            }
        }

        private void StartRefresh()
        {
            TickerOptions requested = options;
            MailPreview[] previous = cachedSnapshot;
            DateTime? since = lastMailScanStartedAt;
            DateTime scanStartedAt = DateTime.Now;
            var cancellation = new CancellationTokenSource();
            CancellationToken token = cancellation.Token;
            scanCancellation = cancellation;
            RunOnOutlookThread(delegate
            {
                OutlookReadResult result = reader.ReadLatest(requested, token);
                if (result == null)
                    return null;
                MailPreview[] snapshot = result.HasMailData || previous != null ? result.MergeWith(previous) : null;
                token.ThrowIfCancellationRequested();
                DateTime filteredAt = DateTime.Now;
                MailPreview[] visible = FilterSnapshot(snapshot, requested, filteredAt);
                bool urgent = false;
                bool newMail = since.HasValue && OutlookReader.HasNewUnread(previous, visible, since.Value, out urgent);
                return new RefreshResult(snapshot, visible, result.Failure, filteredAt, newMail, urgent);
            }, delegate(RefreshResult result, Exception error)
            {
                scanCancellation = null;
                bool cancelled = token.IsCancellationRequested;
                cancellation.Dispose();
                if (!exiting && outlookRunning == true && !cancelled)
                {
                    snapshotIncomplete = error != null || result == null || result.Failure != null;
                    if (error != null)
                        ShowCachedMessages("Ошибка чтения папок Outlook (" + ErrorCode(error) + ")");
                    else if (result == null)
                        ShowCachedMessages("Ожидание подключения к Outlook");
                    else
                    {
                        cachedSnapshot = result.Snapshot;
                        if (cachedSnapshot != null && (!since.HasValue || result.Failure == null))
                            lastMailScanStartedAt = scanStartedAt;
                        ageFilteredAt = result.FilteredAt;
                        if (!snapshotIncomplete && cachedSnapshot != null)
                            lastSuccessfulRead = result.FilteredAt;
                        SetMessages(result.VisibleMessages, result.Failure == null ? null :
                            "Часть папок Outlook недоступна (" + ErrorCode(result.Failure) + ")", result.NewMail, result.Urgent);
                    }
                }

                ProcessPending();
            });
        }

        private void SuspendScanForInteraction()
        {
            if (scanCancellation == null)
                return;
            refreshRequested = true;
            scanCancellation.Cancel();
        }

        private sealed class RefreshResult
        {
            internal readonly MailPreview[] Snapshot;
            internal readonly MailPreview[] VisibleMessages;
            internal readonly Exception Failure;
            internal readonly DateTime FilteredAt;
            internal readonly bool NewMail, Urgent;

            internal RefreshResult(MailPreview[] snapshot, MailPreview[] visibleMessages, Exception failure,
                DateTime filteredAt, bool newMail, bool urgent)
            {
                Snapshot = snapshot;
                VisibleMessages = visibleMessages;
                Failure = failure;
                FilteredAt = filteredAt;
                NewMail = newMail; Urgent = urgent;
            }
        }

        internal static MailPreview[] FilterSnapshot(MailPreview[] snapshot, TickerOptions options, DateTime now)
        {
            return snapshot == null ? null : OutlookReader.ApplyFilters(snapshot, options, now);
        }

        private void UpdateCachedAge()
        {
            if (cachedSnapshot == null || (options.MinAgeMinutes <= 0 && options.MaxAgeMinutes <= 0))
                return;

            DateTime now = DateTime.Now;
            // Avoid sorting and deduplicating the cached messages while their age eligibility is unchanged.
            if (cachedSnapshot.Any(mail => OutlookReader.MatchesAge(mail.Received, options, ageFilteredAt) !=
                OutlookReader.MatchesAge(mail.Received, options, now)))
                ShowCachedMessages(snapshotStatus, now);
            else
                ageFilteredAt = now;
        }

        private void ShowCachedMessages(string statusText, DateTime? filteredAt = null)
        {
            ageFilteredAt = filteredAt ?? DateTime.Now;
            SetMessages(FilterSnapshot(cachedSnapshot, options, ageFilteredAt), statusText);
        }

        private void SetMessages(MailPreview[] result, string customStatus = null, bool newMail = false, bool urgent = false)
        {
            messages = result;
            snapshotStatus = customStatus;
            window.SetMessages(messages);
            trayAnimation.Update(messages == null ? 0 : messages.Length, newMail);
            UpdateMailStatus(true);
            UpdateVisibility();
            UpdateAnimation();
            MailNotificationSound.PlayForNewMail(newMail, HasMessages, options, null, urgent);
        }

        private void UpdateMailStatus(bool mailChanged)
        {
            string refreshStatus = GetMailStatus();
            if (unreadWindow != null)
            {
                if (mailChanged)
                    unreadWindow.SetMessages(messages, refreshStatus);
                else
                    unreadWindow.SetStatus(refreshStatus);
            }

            string text = refreshStatus ?? (demo ? "Предпросмотр" : "Писем в строке: " + messages.Length);
            status.Text = text;
            tray.Text = TrayText(messages == null ? 0 : messages.Length, refreshStatus ?? (demo ? text : null));
            window.SetMailStale(messages != null && (outlookWaitStatus != null || snapshotIncomplete));
            if (!HasMessages)
                window.SetEmptyCaption(text);
        }

        internal static string TrayText(int unreadCount, string detail)
        {
            string text = detail ?? "Почта Outlook";
            if (unreadCount > 0)
                text = "Непрочитанных: " + unreadCount + (string.IsNullOrEmpty(detail) ? "" : " · " + detail);
            return text.Length <= 63 ? text : text.Substring(0, 62) + "…";
        }

        private string GetMailStatus()
        {
            string currentStatus = outlookWaitStatus ?? snapshotStatus ??
                (snapshotIncomplete && messages != null ? "Данные Outlook устарели" : null);
            if (currentStatus != null || HasMessages)
                return currentStatus;
            if (messages == null)
                return outlookIssue ?? "Ожидание классического Outlook";
            return FiltersChanged(new TickerOptions(), options) ? "Нет писем по фильтру" : "Нет непрочитанных писем";
        }

        internal static string VisibilityMenuText(bool hidden) { return hidden ? "Показать ленту" : "Скрыть ленту"; }

        private void UpdateVisibility()
        {
            toggle.Enabled = options.Visibility != TickerVisibility.Never;
            toggle.Text = VisibilityMenuText(hidden);
            bool hasContent = HasMessages || options.Visibility == TickerVisibility.Always;
            if (exiting || hidden || !toggle.Enabled || !hasContent)
            {
                window.Hide();
                return;
            }

            window.FitToScreen();
            if (!window.Visible)
                window.Show();
            window.RenderFrame();
        }

        private void Toggle()
        {
            hidden = !hidden;
            UpdateVisibility();
        }

        private void Animate()
        {
            if (!animation.Enabled)
                return;
            long delta = animationClock.ElapsedMilliseconds;
            animationClock.Restart();
            if (window.PointerOver || window.IsDragging)
                return;
            window.Advance(Math.Min(delta, 100));
        }

        private void UpdateAnimation()
        {
            bool shouldAnimate = !exiting && window.Visible && HasMessages && !menu.Visible;
            if (shouldAnimate && !animation.Enabled)
            {
                animationClock.Restart();
                animation.Start();
            }
            else if (!shouldAnimate && animation.Enabled)
            {
                animation.Stop();
                animationClock.Stop();
            }
        }

        private void ExpirePendingInteractions()
        {
            if (exiting || (pendingFolderPick == null && pendingOpen == null &&
                pendingConversation == null && pendingPreview == null && !pendingOutlookWindowSince.HasValue))
                return;

            long now = outlookClock.ElapsedMilliseconds;
            if (pendingFolderPick != null && WaitElapsed(pendingFolderPickSince, now, InteractionWaitMilliseconds))
            {
                Action<TickerFolder> complete = pendingFolderPick;
                pendingFolderPick = null;
                complete(null);
                Notify("Outlook занят. Повторите выбор папки после завершения текущей операции.");
            }
            if (pendingOpen != null && WaitElapsed(pendingOpenSince, now, InteractionWaitMilliseconds))
            {
                pendingOpen = null;
                Notify("Outlook занят. Повторите открытие письма после завершения текущей операции.");
            }
            if (WaitElapsed(pendingOutlookWindowSince, now, InteractionWaitMilliseconds))
            {
                pendingOutlookWindowSince = null;
                Notify("Outlook занят. Повторите команду «Открыть Outlook» после завершения текущей операции.");
            }
            if (pendingConversation != null && WaitElapsed(pendingConversationSince, now, InteractionWaitMilliseconds))
            {
                pendingConversation = null;
                if (conversationWindow != null)
                    conversationWindow.SetError("Outlook занят. Повторите открытие дерева переписки.");
            }
            if (pendingPreview != null && WaitElapsed(pendingPreviewSince, now, InteractionWaitMilliseconds))
            {
                MailPreview mail = pendingPreview;
                pendingPreview = null;
                if (conversationWindow != null)
                    conversationWindow.SetPreview(mail, null, "Outlook занят. Закройте и снова откройте быстрый просмотр.");
            }
        }

        private void UpdateOutlookWait()
        {
            string waitStatus = null;
            if (outlookRunning == true && WaitElapsed(outlookOperationStarted, outlookClock.ElapsedMilliseconds,
                SlowOperationMilliseconds))
                waitStatus = FormatOutlookWait(choosingFolder, cachedSnapshot != null, lastSuccessfulRead);

            if (conversationCancellation != null && !conversationCancellation.IsCancellationRequested &&
                WaitElapsed(outlookOperationStarted, outlookClock.ElapsedMilliseconds, SlowOperationMilliseconds))
            {
                conversationCancellation.Cancel();
                if (conversationWindow != null)
                    conversationWindow.SetError("Outlook долго не отвечает. Повторите открытие дерева переписки.");
            }
            if (previewCancellation != null && !previewCancellation.IsCancellationRequested &&
                WaitElapsed(outlookOperationStarted, outlookClock.ElapsedMilliseconds, SlowOperationMilliseconds))
            {
                previewCancellation.Cancel();
                if (conversationWindow != null)
                    conversationWindow.SetPreview(previewInProgress, null, "Outlook долго не отвечает. Закройте и снова откройте быстрый просмотр.");
            }

            if (waitStatus == outlookWaitStatus)
                return;

            outlookWaitStatus = waitStatus;
            UpdateMailStatus(false);
        }

        internal static bool WaitElapsed(long? started, long now, int milliseconds)
        {
            return started.HasValue && now - started.Value >= milliseconds;
        }

        internal static string FormatOutlookWait(bool choosingFolder, bool hasSnapshot, DateTime? lastRead)
        {
            string text = choosingFolder ? "Обновление на паузе: выбор папки" : "Outlook долго не отвечает";
            if (hasSnapshot && !choosingFolder)
                text = "Данные устарели. " + text;
            return lastRead.HasValue ? text + " · " + lastRead.Value.ToString("HH:mm:ss", CultureInfo.InvariantCulture) : text;
        }

        private void WatchOutlook()
        {
            if (exiting || checkingOutlook || launchCancellation != null || openOutlookCancellation != null ||
                OneCOfficeSetup.IsInstalling)
                return;
            checkingOutlook = true;
            RunBackground(lifecycle.IsRunning, OutlookChecked, false);
        }

        private void OutlookChecked(bool running, Exception error)
        {
            checkingOutlook = false;
            if (exiting || openOutlookCancellation != null || OneCOfficeSetup.IsInstalling)
                return;
            if (error != null)
            {
                ReportOutlookIssue("Не удалось проверить запуск Outlook", error, false);
                return;
            }

            bool started = running && (outlookRunning != true || outlookIssue != null);
            bool stopped = !running && outlookRunning != false;
            outlookRunning = running;
            if (running)
                outlookIssue = null;
            if (started)
                RequestRefresh();
            else if (stopped)
            {
                if (scanCancellation != null)
                    scanCancellation.Cancel();
                cachedSnapshot = null;
                lastMailScanStartedAt = null;
                snapshotIncomplete = false;
                lastSuccessfulRead = null;
                outlookWaitStatus = null;
                refreshRequested = false;
                SetMessages(null);
            }

            if (managedByLauncher || HasOutlookOwner() || HasLauncherOutlookEndpoint()) return;
            bool launchAtStartup = launchPolicy.StartupLaunchPending;
            long now = outlookClock.ElapsedMilliseconds;
            bool launchRequired = launchPolicy.ShouldLaunch(running, options.KeepOutlookRunning, now);
            if (launchPolicy.TakeProcessObservationTimeout(now) && outlookIssue == null)
                SetMessages(null, "Классический Outlook пока не запустился");
            if (!launchRequired)
                return;

            var cancellation = new CancellationTokenSource();
            CancellationToken token = cancellation.Token;
            launchCancellation = cancellation;
            startupLaunch = launchAtStartup;
            RunBackground(delegate
            {
                using (OutlookAccess.Enter("standalone launch", 2000)) lifecycle.Launch(() => !token.IsCancellationRequested);
                return true;
            }, delegate(bool launched, Exception launchError)
            {
                launchCancellation = null;
                cancellation.Dispose();
                launchPolicy.LaunchCompleted(launched, outlookClock.ElapsedMilliseconds);
                if (exiting)
                {
                    CloseOutlookWhenReady();
                    return;
                }
                if (launchError is OperationCanceledException)
                {
                    ProcessPending();
                    return;
                }
                if (launchError != null)
                    ReportOutlookIssue("Не удалось запустить классический Outlook", launchError, true);
                else
                {
                    outlookIssue = null;
                    SetMessages(null, "Запуск классического Outlook…");
                }
                ProcessPending();
            }, false);
        }

        private void ReportOutlookIssue(string message, Exception error, bool showLaunchReason)
        {
            string text = message + " (" + ErrorCode(error) + ")";
            if (outlookIssue == text)
                return;
            outlookIssue = text;
            snapshotIncomplete = true;
            ShowCachedMessages(text);
            string detail = showLaunchReason && error is InvalidOperationException ? error.Message : message;
            NotifyError(detail, error);
        }

        internal static bool HasLauncherChannel(string token)
        {
            Guid parsed;
            if (!Guid.TryParseExact(token, "N", out parsed)) return false;
            string prefix = @"Local\OfficeTools.Lifecycle.v1." + parsed.ToString("N");
            try
            {
                using (EventWaitHandle.OpenExisting(prefix + ".Ready"))
                using (EventWaitHandle.OpenExisting(prefix + ".Stop")) return true;
            }
            catch (WaitHandleCannotBeOpenedException) { return false; }
            catch (UnauthorizedAccessException) { return false; }
        }

        internal static bool HasOutlookOwner()
        {
            try
            {
                using (var user = System.Security.Principal.WindowsIdentity.GetCurrent())
                using (EventWaitHandle.OpenExisting(@"Local\OfficeTools.OutlookOwner.v1." + user.User.Value)) return true;
            }
            catch (WaitHandleCannotBeOpenedException) { return false; }
            catch (UnauthorizedAccessException) { return true; } // fail closed
        }

        internal void EnableLauncherLifecycle(string token)
        {
            Guid parsed;
            if (demo || !Guid.TryParseExact(token, "N", out parsed)) return;
            string prefix = @"Local\OfficeTools.Lifecycle.v1." + parsed.ToString("N");
            try
            {
                launcherReady = EventWaitHandle.OpenExisting(prefix + ".Ready");
                launcherStop = EventWaitHandle.OpenExisting(prefix + ".Stop");
                launcherTimer = new Timer { Interval = 150 };
                launcherTimer.Tick += delegate
                {
                    if (!launcherStop.WaitOne(0)) return;
                    launcherTimer.Stop();
                    RequestExit(true); // Launcher may stop Ticker, never Outlook.
                };
                launcherTimer.Start();
                launcherReady.Set();
            }
            catch (Exception ex)
            {
                if (!(ex is WaitHandleCannotBeOpenedException) && !(ex is UnauthorizedAccessException) && !(ex is System.IO.IOException)) throw;
                DisposeLauncherLifecycle();
            }
        }

        private void DisposeLauncherLifecycle()
        {
            if (launcherTimer != null) { launcherTimer.Stop(); launcherTimer.Dispose(); launcherTimer = null; }
            if (launcherReady != null) { launcherReady.Dispose(); launcherReady = null; }
            if (launcherStop != null) { launcherStop.Dispose(); launcherStop = null; }
        }

        private void RequestExit() { RequestExit(false); }

        private void RequestExit(bool fromLauncher)
        {
            if (exiting)
                return;
            exiting = true;
            if (scanCancellation != null)
                scanCancellation.Cancel();
            if (launchCancellation != null)
                launchCancellation.Cancel();
            if (openOutlookCancellation != null)
                openOutlookCancellation.Cancel();
            if (conversationCancellation != null)
                conversationCancellation.Cancel();
            CancelPreview();
            poll.Stop();
            animation.Stop();
            trayAnimation.Stop();
            if (outlookWatch != null)
                outlookWatch.Stop();

            if (fromLauncher || managedByLauncher || HasOutlookOwner() || HasLauncherOutlookEndpoint() || demo || settingsError != null || !options.CloseOutlookOnExit)
            {
                FinishExit(null);
                return;
            }

            window.Hide();
            if (unreadWindow != null)
                unreadWindow.Hide();
            if (conversationWindow != null)
                conversationWindow.Hide();
            status.Text = "Закрытие Outlook…";
            tray.Text = status.Text;
            exitDeadline.Start();
            CloseOutlookWhenReady();
        }

        private void CloseOutlookWhenReady()
        {
            if (Working || launchCancellation != null || closeStarted || exitFinished)
                return;

            closeStarted = true;
            RunOnOutlookThread(lifecycle.Close, delegate(OutlookCloseResult result, Exception error)
            {
                if (error != null)
                    FinishExit("Не удалось закрыть Outlook (" + ErrorCode(error) + "). Закройте его окно вручную.");
                else if (result == OutlookCloseResult.PendingUser)
                    FinishExit("Outlook остался открыт. Проверьте его окна и ответьте на запрос сохранения, если он появился.");
                else if (result == OutlookCloseResult.TimedOut)
                    FinishExit("Outlook ещё завершает работу. Проверьте его состояние.");
                else
                    FinishExit(null);
            });
        }

        private void FinishExit(string warning)
        {
            if (exitFinished)
                return;
            exitFinished = true;
            if (exitDeadline != null)
                exitDeadline.Stop();
            if (!string.IsNullOrEmpty(warning))
                MessageBox.Show(warning, "Почта Outlook", MessageBoxButtons.OK, MessageBoxIcon.Information);
            ExitThread();
        }

        private void ShowUnread()
        {
            if (exiting)
                return;
            if (unreadWindow == null)
            {
                var unread = new UnreadWindow(demo, options.Theme,
                    delegate(MailPreview message) { RequestOpen(message, false); }, options.UseDarkColors) { Icon = icon };
                unreadWindow = unread;
                unread.RememberPlacement(demo ? "demo-unread-window.txt" : "unread-window.txt");
                unread.ApplyColumnOrder(options.UnreadColumnOrder);
                unread.RestoreView(unreadView);
                unread.ConversationRequested += ShowConversation;
                unread.FormClosed += delegate
                {
                    unreadView = unread.SaveView();
                    unreadWindow = null;
                };
                unread.SetMessages(messages, GetMailStatus());
                unread.Show();
            }
            if (unreadWindow.WindowState == FormWindowState.Minimized)
                unreadWindow.WindowState = FormWindowState.Normal;
            unreadWindow.Activate();
        }

        private ConversationField[] ReadTreeOrder()
        {
            return ConversationFields.ReadEffectiveOrder(demo ? null : ConversationFields.AddinPath,
                options.ConversationFieldOrder);
        }

        private void ShowConversation(MailPreview mail)
        {
            if (!ExperimentalConversation.IsEnabled || exiting || settingsError != null || mail == null)
                return;

            if (conversationCancellation != null)
                conversationCancellation.Cancel();
            if (conversationWindow == null)
            {
                var viewer = new ConversationWindow(demo, options.Theme,
                    item => RequestOpen(item, false), options.UseDarkColors, options.ConversationFieldOrder) { Icon = icon };
                viewer.RememberPlacement(demo ? "demo-conversation-window.txt" : "conversation-window.txt");
                viewer.PreviewRequested += RequestPreview;
                viewer.FormClosed += delegate
                {
                    if (conversationCancellation != null)
                        conversationCancellation.Cancel();
                    CancelPreview();
                    pendingConversation = null;
                    conversationWindow = null;
                };
                conversationWindow = viewer;
            }

            conversationWindow.SetFieldOrder(ReadTreeOrder());
            conversationWindow.SetLoading(mail);
            if (!conversationWindow.Visible)
                conversationWindow.Show();
            if (conversationWindow.WindowState == FormWindowState.Minimized)
                conversationWindow.WindowState = FormWindowState.Normal;
            conversationWindow.Activate();

            if (demo)
            {
                conversationWindow.SetConversation(DemoConversation(mail));
                return;
            }

            pendingConversation = mail;
            pendingConversationSince = outlookClock.ElapsedMilliseconds;
            SuspendScanForInteraction();
            ProcessPending();
        }

        internal void OpenConversationFromOutlook(MailPreview mail)
        {
            try
            {
                window.BeginInvoke(new Action(() => ShowConversation(mail)));
            }
            catch (InvalidOperationException)
            {
                // The application can exit while the request is being delivered.
            }
        }

        private void ReadPendingConversation()
        {
            MailPreview mail = pendingConversation;
            pendingConversation = null;
            ConversationWindow viewer = conversationWindow;
            var cancellation = new CancellationTokenSource();
            CancellationToken token = cancellation.Token;
            conversationCancellation = cancellation;
            RunOnOutlookThread(() => reader.ReadConversation(mail, token),
                delegate(OutlookConversationSnapshot result, Exception error)
                {
                    conversationCancellation = null;
                    bool cancelled = token.IsCancellationRequested;
                    cancellation.Dispose();
                    if (!exiting && !cancelled && viewer == conversationWindow && !viewer.IsDisposed)
                    {
                        if (error == null)
                            viewer.SetConversation(result);
                        else if (!(error is OperationCanceledException))
                        {
                            string reason = error is OutlookConversationLoadException ? error.Message :
                                "Не удалось загрузить переписку Outlook";
                            viewer.SetError(reason + " (" + ErrorCode(error) + ").");
                        }
                    }
                    ProcessPending();
                });
        }

        private void CancelPreview()
        {
            pendingPreview = null;
            if (previewCancellation != null)
                previewCancellation.Cancel();
        }

        private void RequestPreview(MailPreview mail)
        {
            CancelPreview();
            if (exiting || settingsError != null || conversationWindow == null || mail == null)
                return;

            if (demo)
            {
                conversationWindow.SetPreview(mail, "Здравствуйте!\r\n\r\n" +
                    "Это демонстрационный текст письма.\r\n\r\n" + mail.Subject, null);
                return;
            }

            pendingPreview = mail;
            pendingPreviewSince = outlookClock.ElapsedMilliseconds;
            SuspendScanForInteraction();
            ProcessPending();
        }

        private void ReadPendingPreview()
        {
            MailPreview mail = pendingPreview;
            pendingPreview = null;
            ConversationWindow viewer = conversationWindow;
            var cancellation = new CancellationTokenSource();
            CancellationToken token = cancellation.Token;
            previewCancellation = cancellation;
            previewInProgress = mail;
            RunOnOutlookThread(() => reader.ReadPreview(mail, token), delegate(string text, Exception error)
            {
                previewCancellation = null;
                previewInProgress = null;
                bool cancelled = token.IsCancellationRequested;
                cancellation.Dispose();
                if (!exiting && !cancelled && viewer == conversationWindow && !viewer.IsDisposed)
                {
                    string status = error == null ? null : "Не удалось прочитать текст письма в Outlook (" + ErrorCode(error) + ").";
                    viewer.SetPreview(mail, text, status);
                }
                ProcessPending();
            });
        }

        private static OutlookConversationSnapshot DemoConversation(MailPreview selected)
        {
            var original = new MailPreview
            {
                EntryId = "demo-original", Sender = "Ольга Соколова", Subject = selected.Subject,
                Received = selected.Received.AddHours(-2), FolderName = @"Рабочая почта\Архив"
            };
            var reply = new MailPreview
            {
                EntryId = "demo-reply", Sender = "Николай Волков", Subject = "Ответ: " + selected.Subject,
                Received = selected.Received.AddHours(-1), FolderName = @"Рабочая почта\Отправленные"
            };
            var branch = new MailPreview
            {
                EntryId = "demo-branch", Sender = "Алексей Смирнов", Subject = "Уточнение к письму",
                Received = selected.Received.AddMinutes(-20), FolderName = @"Рабочая почта\Входящие"
            };
            return new OutlookConversationSnapshot(new[]
            {
                new OutlookConversationNode(1, null, original, false, direction: OutlookMessageDirection.Incoming),
                new OutlookConversationNode(2, 1, reply, false, direction: OutlookMessageDirection.Outgoing, isReadConfirmed: true),
                new OutlookConversationNode(3, 2, selected, true, direction: OutlookMessageDirection.Incoming),
                new OutlookConversationNode(4, 1, branch, false, direction: OutlookMessageDirection.Incoming)
            }, 3, 2, OutlookReplyToStatus.Confirmed, false);
        }

        private void OnTickerDoubleClick(MailPreview message)
        {
            if (options.DoubleClick == TickerDoubleClick.UnreadList)
                ShowUnread();
            else
                RequestOpen(message, true);
        }

        private static bool HasLauncherOutlookEndpoint()
        {
            try
            {
                using (var user = System.Security.Principal.WindowsIdentity.GetCurrent())
                using (EventWaitHandle.OpenExisting(@"Local\OfficeLauncher.OpenOutlook.v1." + user.User.Value)) return true;
            }
            catch (WaitHandleCannotBeOpenedException) { return false; }
            catch (UnauthorizedAccessException) { return true; }
        }

        internal static bool TryRequestLauncherOutlook()
        {
            try
            {
                using (var user = System.Security.Principal.WindowsIdentity.GetCurrent())
                using (var request = EventWaitHandle.OpenExisting(@"Local\OfficeLauncher.OpenOutlook.v1." + user.User.Value))
                    return request.Set();
            }
            catch (WaitHandleCannotBeOpenedException) { return false; }
            catch (UnauthorizedAccessException) { return false; }
        }

        private void RequestShowOutlook()
        {
            if (demo || exiting || openOutlookCancellation != null)
                return;
            try { if (TryRequestLauncherOutlook()) return; }
            catch (Exception ex) { NotifyError("Не удалось передать запрос открытия Outlook.", ex); return; }
            if (managedByLauncher)
            {
                try
                {
                    Notify("Не удалось передать запрос. Запустите совместимый Office Launcher.");
                }
                catch (Exception ex) { NotifyError("Не удалось передать запрос открытия Outlook.", ex); }
                return;
            }

            pendingOutlookWindowSince = outlookClock.ElapsedMilliseconds;
            SuspendScanForInteraction();
            ProcessPending();
        }

        private void ShowPendingOutlookWindow()
        {
            pendingOutlookWindowSince = null;
            var cancellation = new CancellationTokenSource();
            CancellationToken token = cancellation.Token;
            openOutlookCancellation = cancellation;
            RunOnOutlookThread(() => lifecycle.Open(() => !token.IsCancellationRequested),
                delegate(OutlookOpenResult result, Exception error)
                {
                    openOutlookCancellation = null;
                    cancellation.Dispose();
                    if (!exiting)
                    {
                        if (error != null && !(error is OperationCanceledException))
                        {
                            string message = error is InvalidOperationException ? error.Message :
                                "Не удалось открыть главное окно Outlook.";
                            NotifyError(message, error);
                        }
                        else if (error == null && settingsError == null)
                        {
                            if (result == OutlookOpenResult.LaunchRequested)
                                SetMessages(null, "Запуск классического Outlook…");
                            else
                                WatchOutlook();
                        }
                    }
                    ProcessPending();
                });
        }

        private void RequestOpen(MailPreview mail, bool focus)
        {
            if (demo || exiting || settingsError != null || mail == null)
                return;

            pendingOpen = mail;
            pendingOpenSince = outlookClock.ElapsedMilliseconds;
            focusRequested = focus;
            SuspendScanForInteraction();
            ProcessPending();
        }

        private void OpenPending()
        {
            MailPreview mail = pendingOpen;
            bool focus = focusRequested;
            bool maximize = options.MessageWindow == MessageWindowMode.Maximized;
            pendingOpen = null;
            RunOnOutlookThread(delegate
            {
                return focus ? reader.Focus(mail, maximize) : reader.Open(mail, maximize);
            }, delegate(bool result, Exception error)
            {
                if (error != null)
                    NotifyError("Письмо недоступно. Проверьте, что Outlook открыт и письмо на месте.", error);
                else if (!result)
                    Notify("Письмо открыто, но Windows не передала фокус окну Outlook.");

                refreshRequested = outlookRunning == true;
                ProcessPending();
            });
        }

        private void NotifyError(string message, Exception error)
        {
            Notify(message + " (" + ErrorCode(error) + ")");
        }

        private void Notify(string message)
        {
            tray.ShowBalloonTip(4500, "Почта Outlook", message, ToolTipIcon.Info);
        }

        private void RunOnOutlookThread<T>(Func<T> operation, Action<T, Exception> complete)
        {
            outlookOperationStarted = outlookClock.ElapsedMilliseconds;
            RunBackground(delegate
            {
                using (OutlookAccess.Enter("outlook operation", 2000))
                {
                    try { return operation(); }
                    catch (Exception error) { OutlookAccess.Log("operation HRESULT " + ErrorCode(error)); throw; }
                }
            }, delegate(T result, Exception error)
            {
                outlookOperationStarted = null;
                choosingFolder = false;
                bool wasWaiting = outlookWaitStatus != null;
                outlookWaitStatus = null;
                if (wasWaiting && scanCancellation != null && cachedSnapshot != null)
                    snapshotIncomplete = true;
                complete(result, error);
                if (wasWaiting && !exiting)
                    UpdateMailStatus(false);
            }, true);
        }

        private void RunBackground<T>(Func<T> operation, Action<T, Exception> complete, bool sta)
        {
            ThreadStart work = delegate
            {
                T result = default(T);
                Exception problem = null;
                try
                {
                    result = operation();
                }
                catch (Exception error)
                {
                    problem = error;
                }

                try
                {
                    window.BeginInvoke(new Action(delegate { complete(result, problem); }));
                }
                catch (InvalidOperationException)
                {
                    // The ticker was closed while Outlook was processing the request.
                }
            };

            if (sta)
            {
                var thread = new Thread(work) { IsBackground = true };
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
            }
            else
            {
                ThreadPool.QueueUserWorkItem(delegate { work(); });
            }
        }

        private static string ErrorCode(Exception error)
        {
            return "0x" + unchecked((uint)error.GetBaseException().HResult).ToString("X8");
        }

        private static MailPreview[] CreateSampleMessages()
        {
            DateTime now = DateTime.Now;
            return new[]
            {
                new MailPreview { EntryId = "1", Sender = "Ирина Петрова", Subject = "Утверждение комплекта документации",
                    SenderAddress = "irina@example.com", Recipient = "Николай Волков; Ольга Соколова; Конструкторский отдел",
                    FolderName = @"Рабочая почта\Проекты\Документация", SizeBytes = 31000,
                    Importance = TickerImportance.High, Received = now },
                new MailPreview { EntryId = "2", Sender = "Алексей Смирнов", Subject = "Протокол встречи готов",
                    SenderAddress = "alexey@example.com", Recipient = "Проектная группа",
                    FolderName = @"Рабочая почта\Входящие", SizeBytes = 78000,
                    Importance = TickerImportance.Normal, Received = now.AddMinutes(-11) },
                new MailPreview { EntryId = "3", Sender = "Отдел материаловедения", Subject = "Результаты испытаний образцов",
                    SenderAddress = "materials@example.com", Recipient = "Николай",
                    FolderName = @"Рабочая почта\Испытания\Декабрь", SizeBytes = 11500,
                    Importance = TickerImportance.Normal, Received = now.AddHours(-2) },
                new MailPreview { EntryId = "4", Sender = "Ольга Соколова", Subject = "График согласования на неделю",
                    SenderAddress = "olga@example.com", Recipient = "Николай",
                    FolderName = @"Второй ящик\Планирование", SizeBytes = 2600000,
                    Importance = TickerImportance.Low, Received = now.AddDays(-1) }
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                exiting = true;
                DisposeLauncherLifecycle();
                if (scanCancellation != null)
                {
                    scanCancellation.Cancel();
                    scanCancellation.Dispose();
                }
                if (launchCancellation != null)
                {
                    launchCancellation.Cancel();
                    launchCancellation.Dispose();
                }
                if (openOutlookCancellation != null)
                {
                    openOutlookCancellation.Cancel();
                    openOutlookCancellation.Dispose();
                }
                if (conversationCancellation != null)
                {
                    conversationCancellation.Cancel();
                    conversationCancellation.Dispose();
                }
                poll.Dispose();
                animation.Dispose();
                if (outlookWatch != null)
                    outlookWatch.Dispose();
                if (exitDeadline != null)
                    exitDeadline.Dispose();
                tray.Visible = false;
                trayAnimation.Dispose();
                tray.Dispose();
                if (unreadWindow != null)
                    unreadWindow.Dispose();
                if (conversationWindow != null)
                    conversationWindow.Dispose();
                window.Dispose();
                menu.Dispose();
                interfaceFont.Dispose();
                trayFallback.Dispose();
                icon.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    // Shared same-user/session gate for synchronous Outlook calls and lifecycle transitions.
    internal sealed class OutlookAccess : System.IDisposable
    {
        private readonly System.Threading.Mutex mutex;
        private readonly string operation;
        private bool held;
        private OutlookAccess(System.Threading.Mutex mutex, string operation) { this.mutex = mutex; this.operation = operation; held = true; }
        internal static OutlookAccess Enter(string operation, int timeoutMilliseconds)
        {
            System.Threading.Mutex mutex;
            using (var identity = System.Security.Principal.WindowsIdentity.GetCurrent())
                mutex = new System.Threading.Mutex(false, @"Local\OfficeTools.OutlookAccess.v1." + identity.User.Value);
            try
            {
                bool acquired;
                try { acquired = mutex.WaitOne(timeoutMilliseconds); }
                catch (System.Threading.AbandonedMutexException) { acquired = true; Log("abandoned previous operation"); }
                if (!acquired) { Log(operation + ": busy"); throw new System.TimeoutException("Outlook занят другим приложением Office Tools. Повторите попытку."); }
                Log(operation + ": begin");
                return new OutlookAccess(mutex, operation);
            }
            catch { mutex.Dispose(); throw; }
        }
        internal static void Log(string message)
        {
            try
            {
                string dir = System.IO.Path.Combine(System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData), "Office Tools", "Logs");
                System.IO.Directory.CreateDirectory(dir);
                string file = System.IO.Path.Combine(dir, "Ticker-Outlook.log");
                // No subjects, addresses, folder names, paths from messages or COM exception text.
                if (System.IO.File.Exists(file) && new System.IO.FileInfo(file).Length >= 262144)
                    System.IO.File.WriteAllText(file, "");
                System.IO.File.AppendAllText(file, System.DateTime.UtcNow.ToString("o") + " " + message + System.Environment.NewLine);
            }
            catch { /* Diagnostics cannot interrupt Outlook or the application. */ }
        }
        public void Dispose()
        {
            if (!held) return;
            held = false;
            try { Log(operation + ": end"); mutex.ReleaseMutex(); }
            finally { mutex.Dispose(); }
        }
    }
}


