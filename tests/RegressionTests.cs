using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class RegressionTests
{
    private static readonly DateTime Now = new DateTime(2026, 12, 8, 12, 0, 0);

    [STAThread]
    private static void Main(string[] args)
    {
        if (args.Length == 2 && args[0] == OutlookPaneProtocol.WorkerSwitch)
        {
            OutlookPaneRecoveryTests.RunWorker();
            return;
        }

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        Run("Conversation is disabled by default; opt-in gates UI and installer", ExperimentalConversationTests.Run);
        // Existing conversation-specific fixtures explicitly run in tester mode.
        Environment.SetEnvironmentVariable(ExperimentalConversation.Variable, "1");
        Run("Sender exclusions and validation", SenderExclusions);
        Run("Deleted folders and stores during a partial read", MissingFoldersAndStores);
        Run("Unreadable branch and verified sibling", UnreadableBranch);
        Run("Unknown slots during folder and store enumeration", UnknownSlots);
        Run("Removed and restored folder exclusions", FolderExclusion);
        Run("No data and age filtering after a read error", UnreadState);
        Run("Settings load and saved exclusions", SettingsLoadRegressionTests.Run);
        Run("Color modes and independent palettes survive settings reload", ColorModeRegressionTests.Run);
        Run("Theme picker retains exclusions and the inline editor validates addresses", SettingsLoadRegressionTests.CheckThemeDialog);
        Run("Mail card appearance controls and preview use the settings draft", SettingsLoadRegressionTests.CheckCardAppearanceDialog);
        Run("Mail card text uses its field style in every view", MailCardTextStyles);
        Run("Outlook operation waits and stale status", OutlookWaitStatus);
        Run("Outlook operations exclude concurrent client", delegate {
            using (OutlookAccess.Enter("test",100)) {
                bool excluded=false;
                var other=new Thread(delegate() { try { using(OutlookAccess.Enter("test other",100)){} } catch(TimeoutException){excluded=true;} });
                other.Start();other.Join();
                if(!excluded)throw new InvalidOperationException("Concurrent Outlook operation permitted");
            }
            using(OutlookAccess.Enter("test released",100)){}
        });
        Run("Outlook launch observation and retries", OutlookLaunchObservation);
        Run("Classic Outlook opens and restores an Explorer", OutlookOpenRegressionTests.Run);
        if (new OutlookLifecycle().IsRunning())
            Console.WriteLine("SKIP Outlook reader when no Outlook is running: existing Outlook session");
        else
            Run("Outlook reader when no Outlook is running", OutlookIsAbsent);
        using (var user = System.Security.Principal.WindowsIdentity.GetCurrent())
            using (var request = new System.Threading.EventWaitHandle(false, System.Threading.EventResetMode.AutoReset, @"Local\OfficeLauncher.OpenOutlook.v1." + user.User.Value))
            {
                if (!TickerContext.TryRequestLauncherOutlook() || !request.WaitOne(0))
                    throw new InvalidOperationException("Manual Outlook command must signal Launcher");
            }
            Console.WriteLine("PASS manual Outlook request is forwarded to Launcher");
            if (TickerContext.VisibilityMenuText(false) != "Скрыть ленту" || TickerContext.VisibilityMenuText(true) != "Показать ленту")
                throw new InvalidOperationException("The visibility commands must name the ticker ribbon");
            OutlookReaderRegressionTests.RunAll();
        Run("Outlook conversation keeps native branches, selected mail and direct reply metadata", OutlookConversationTests.Run);
        Run("Outlook ribbon command forwards the selected mail and preview preserves text", OutlookConversationCommandTests.Run);
        Run("Outlook pane transports only conversation data over its private worker streams", OutlookPaneProtocolTests.Run);
        Run("Outlook pane exposes its COM control and displays the selected branch", OutlookPaneControlTests.Run);
        Run("Outlook pane follows mail in the existing Explorer and Reading Pane", OutlookPaneNavigationTests.Run);
        Run("Outlook pane recovers from interrupted conversation reads", OutlookPaneRecoveryTests.Run);
        Run("Outlook add-in and worker verify the original package and reject altered or missing files", OutlookPackageTrustTests.Run);
        Run("Outlook add-in removal cleans owned registration and verified files", OutlookAddinRemovalTests.Run);
        Run("Ticker width scales between different monitor DPIs", TickerDpiTests.WidthScaling);
        Run("Ticker finds a shared working area on two adjacent monitors", TickerDpiTests.TwoScreenAreas);
        Run("Ticker fits its full width inside side taskbars", TickerDpiTests.SideTaskbars);
        Run("Settings and unread windows use per-monitor DPI V2", TickerDpiTests.CompanionWindowAwareness);
        Run("Settings and unread windows restore independent normal bounds and expose resize grips", TickerDpiTests.CompanionPlacement);
        Run("Companion window placement scales and fits the available monitor", TickerDpiTests.CompanionPlacementScaling);
        Run("Ticker refreshes its window resources after a DPI change", TickerDpiTests.WindowTransition);
        Run("Ticker stays translucent and scrolls to the square window edges", TickerOpacityTests.Run);
        Run("Unread window changes colors without losing selection", UnreadColorTests.Run);
        Run("Unread columns sort by their values and retain folder paths and selection", UnreadColorTests.Sorting);
        Run("Conversation window expands the selected reply branch and navigates to its parent", ConversationWindowTests.Run);
        Run("Tray unread count, rendering and pulse sequence", TrayPulseRegressionTests.Run);
        Run("New mail detection for tray and sound", NewlyReceivedMail);
        Run("New mail sound fallback and playback frequency", MailNotificationSoundTests.Run);
    }

    private static void MailCardTextStyles()
    {
        var mail = new MailPreview
        {
            StoreId = "store", EntryId = "mail", Sender = "Отправитель", Subject = "Тема сообщения",
            Recipient = "Получатель", Received = DateTime.Today.AddHours(13), SizeBytes = 512,
            Importance = TickerImportance.Normal
        };
        var marquee = new MailMarquee(8, 8, 8, 8);
        var measured = new List<MailMarquee.Role>();
        var drawn = new Dictionary<MailMarquee.Role, string>();
        Action<TickerView> render = view =>
        {
            measured.Clear();
            drawn.Clear();
            marquee.SetMessages(new[] { mail }, view, (text, role) =>
            {
                measured.Add(role);
                return text.Length;
            }, false, true);
            marquee.Draw(500, 0, (importance, x, width) => { },
                (text, x, row, role, width) => drawn.Add(role, text));
            Require(measured.Count == drawn.Count && measured.All(drawn.ContainsKey),
                "Text measurement and drawing should use the same style roles.");
            Require(drawn[MailMarquee.Role.Subject].Contains(mail.Subject), "The subject should use the subject style.");
            Require(drawn[MailMarquee.Role.Received].Contains("13:00"), "The timestamp should use the time style.");
        };

        render(TickerView.Compact);
        Equal(mail.Sender, drawn[MailMarquee.Role.Sender], "Compact sender");
        Equal("512 Б", drawn[MailMarquee.Role.Size], "Compact size");
        Require(!drawn.ContainsKey(MailMarquee.Role.Recipient), "Compact view should omit the recipient.");

        mail.Importance = TickerImportance.High;
        render(TickerView.Expanded);
        Require(drawn[MailMarquee.Role.Priority].StartsWith("!") &&
            drawn[MailMarquee.Role.Priority].Contains(mail.Sender), "An important sender should use the priority style.");
        Equal("512 Б", drawn[MailMarquee.Role.Size], "Expanded size");
        Equal("Кому: " + mail.Recipient, drawn[MailMarquee.Role.Recipient], "Expanded recipient");

        render(TickerView.SingleLine);
        Require(drawn.ContainsKey(MailMarquee.Role.Priority) && !drawn.ContainsKey(MailMarquee.Role.Sender) &&
            !drawn.ContainsKey(MailMarquee.Role.Size) && !drawn.ContainsKey(MailMarquee.Role.Recipient),
            "Single-line view should show only priority sender, subject and time for an important message.");
    }

    private static void NewlyReceivedMail()
    {
        DateTime scanStartedAt = Now.AddMilliseconds(450);
        var old = new MailPreview { StoreId = "store", EntryId = "old", Received = Now.AddMinutes(-1) };
        var fresh = new MailPreview
        {
            StoreId = "store", EntryId = "fresh", Received = Now,
            InternetMessageId = "fresh@example.test", Subject = "New message", SenderAddress = "sender@example.test"
        };
        var copy = new MailPreview
        {
            StoreId = "other store", EntryId = "copy", Received = Now.AddSeconds(1),
            InternetMessageId = fresh.InternetMessageId, Subject = fresh.Subject, SenderAddress = fresh.SenderAddress
        };

        Require(!OutlookReader.HasNewUnread(null, new[] { fresh }, scanStartedAt),
            "The initial unread snapshot should be treated as existing mail.");
        Require(!OutlookReader.HasNewUnread(new MailPreview[0], new[] { old }, scanStartedAt),
            "Previously received mail revealed by an age or settings change should not pulse");
        Require(OutlookReader.HasNewUnread(new[] { old }, new[] { fresh }, scanStartedAt),
            "A new item should pulse even when the unread count is unchanged");
        Require(!OutlookReader.HasNewUnread(new[] { fresh }, new[] { fresh }, scanStartedAt),
            "An unchanged snapshot or retained item after partial reading should not pulse");
        Require(!OutlookReader.HasNewUnread(new[] { fresh }, new[] { copy }, scanStartedAt),
            "A recognized copy of a known message should not pulse again");
    }

    private static void OutlookLaunchObservation()
    {
        var startup = new OutlookLaunchPolicy(true);
        Require(startup.ShouldLaunch(false, false, 0), "A requested startup should launch Outlook once");
        startup.LaunchCompleted(true, 100);
        Require(!startup.ShouldLaunch(false, false, 30100), "Disabled hold must not relaunch Outlook");
        Require(!startup.TakeProcessObservationTimeout(30099), "A successful start still needs time to appear");
        Require(startup.TakeProcessObservationTimeout(30100), "An unobserved start must report a timeout");
        Require(!startup.TakeProcessObservationTimeout(30101), "The timeout should be reported only once");

        var hold = new OutlookLaunchPolicy(true);
        Require(hold.ShouldLaunch(false, true, 0), "Startup with hold enabled should still launch immediately");
        hold.LaunchCompleted(true, 100);
        Require(!hold.ShouldLaunch(false, true, 15099), "The retry should respect its delay");
        Require(hold.ShouldLaunch(false, true, 15100), "Hold should retry a launch that was never observed");
        hold.LaunchCompleted(true, 15200);
        Require(hold.TakeProcessObservationTimeout(30100), "A retry must not postpone the first timeout");

        var running = new OutlookLaunchPolicy(true);
        Require(running.ShouldLaunch(false, true, 0), "An absent Outlook process should be launched");
        running.LaunchCompleted(true, 100);
        Require(!running.ShouldLaunch(true, true, 5000), "An observed Outlook process must not be relaunched");
        Require(!running.TakeProcessObservationTimeout(30100), "An observed process should clear the timeout");
    }

    private static void OutlookIsAbsent()
    {
        var reader = new OutlookReader();
        var options = new TickerOptions();
        Require(reader.ReadLatest(options, CancellationToken.None) == null, "Missing Outlook is a disconnected state");
        using (var cancellation = new CancellationTokenSource())
        {
            cancellation.Cancel();
            try
            {
                reader.ReadLatest(options, cancellation.Token);
            }
            catch (OperationCanceledException)
            {
                return;
            }
        }
        throw new InvalidOperationException("A cancelled scan should exit before attempting COM lookup.");
    }

    private static void OutlookWaitStatus()
    {
        const long start = 100;
        int interactionLimit = TickerContext.InteractionWaitMilliseconds;
        int slowLimit = TickerContext.SlowOperationMilliseconds;
        Require(!TickerContext.WaitElapsed(null, long.MaxValue, slowLimit), "An idle worker must never time out");
        Require(!TickerContext.WaitElapsed(start, start + interactionLimit - 1, interactionLimit),
            "A queued request must keep its full allowed wait");
        Require(TickerContext.WaitElapsed(start, start + interactionLimit, interactionLimit),
            "A queued request must expire at its deadline");
        Require(!TickerContext.WaitElapsed(start, start + slowLimit - 1, slowLimit),
            "A regular operation must not report stale data early");
        Require(TickerContext.WaitElapsed(start, start + slowLimit, slowLimit),
            "A blocked operation must be flagged at its deadline");
        Equal("Outlook долго не отвечает", TickerContext.FormatOutlookWait(false, false, null), "No snapshot yet");
        Equal("Данные устарели. Outlook долго не отвечает · 12:00:00",
            TickerContext.FormatOutlookWait(false, true, Now), "Stale data with last complete read time");
        Equal("Обновление на паузе: выбор папки · 12:00:00",
            TickerContext.FormatOutlookWait(true, true, Now), "A live folder picker is an intentional pause");
    }

    private static void Run(string name, Action test)
    {
        test();
        Console.WriteLine("PASS " + name);
    }

    private static void SenderExclusions()
    {
        const string unicode = "Someone@пример.рф";
        const string ascii = "someone@xn--e1afmkfd.xn--p1ai";
        Equal(ascii, TickerOptions.NormalizeSenderAddress(unicode, true), "Canonical domain on strict input");
        Equal(ascii, TickerOptions.NormalizeSenderAddress(ascii, true), "Canonical domain on repeat input");
        const string legacy = "user@-host.example";
        Equal(null, TickerOptions.NormalizeSenderAddress(legacy, true), "Invalid new domain");
        Require(TickerOptions.NormalizeSenderAddresses(new[] { unicode, ascii, legacy })
            .SequenceEqual(new[] { ascii, legacy }), "Legacy values should survive while equivalent domains collapse");

        var options = new TickerOptions { ExcludedSenderAddresses = new[] { unicode } };
        var sender = Mail("store", "message", "root", "inbox");
        sender.SenderAddress = TickerOptions.NormalizeSenderAddress(ascii);
        Equal(0, OutlookReader.ApplyFilters(new[] { sender }, options, Now).Length, "Sender excluded in live snapshot");
        sender.SenderAddress = ascii;
        Require(!OutlookReader.MatchesFilter(sender, options, Now), "Sender excluded in demo or direct filtering");

        Equal("user+label@example.com", TickerOptions.NormalizeSenderAddress(" USER+Label@Example.COM ", true), "Ordinary address");
        Equal("пользователь@example.com", TickerOptions.NormalizeSenderAddress("пользователь@example.com", true), "International local part");
        Equal("user@[127.0.0.1]", TickerOptions.NormalizeSenderAddress("user@[127.0.0.1]", true), "IPv4 literal");
        Equal(null, TickerOptions.NormalizeSenderAddress("user@[127.1]", true), "Short IPv4 is not an SMTP literal");
        Equal(null, TickerOptions.NormalizeSenderAddress(new string('a', 65) + "@example.com", true), "Overlong local part");
    }

    private static void MissingFoldersAndStores()
    {
        MailPreview[] cache =
        {
            Mail("personal", "removed-folder", "root", "missing"),
            Mail("personal", "now-read", "root", "empty"),
            Mail("personal", "unreadable", "root", "broken"),
            Mail("removed-store", "removed-mailbox", "gone-root", "inbox")
        };
        var store = new Store("personal", new Folder("root", new Folder("empty"),
            new Folder("broken") { MailReadFails = true }));
        OutlookReadResult partial = Scan(store);
        Require(partial.Failure != null && partial.HasMailData, "Partial result has readable and unreadable folders");
        Ids(partial.MergeWith(cache), "unreadable");

        OutlookReadResult recovered = Scan(new Store("personal", new Folder("root", new Folder("broken"))));
        Require(recovered.Failure == null && recovered.HasMailData, "Recovery yields a verified empty selection");
        Ids(recovered.MergeWith(partial.MergeWith(cache)));
    }

    private static void UnreadableBranch()
    {
        MailPreview[] cache =
        {
            Mail("personal", "unknown-descendant", "root", "broken", "child"),
            Mail("personal", "confirmed-absent", "root", "good", "gone"),
            Mail("personal", "confirmed-empty-folder", "root", "broken")
        };
        var broken = new Folder("broken");
        broken.Folders.CountFails = true;
        OutlookReadResult partial = Scan(new Store("personal", new Folder("root", broken, new Folder("good"))));
        Require(partial.Failure != null, "Missing child collection should be reported");
        Ids(partial.MergeWith(cache), "unknown-descendant");
    }

    private static void UnknownSlots()
    {
        MailPreview[] cache =
        {
            Mail("personal", "unknown-child", "root", "not-identified"),
            Mail("personal", "known-missing", "root", "good", "gone"),
            Mail("personal", "known-empty", "root", "good"),
            Mail("unknown-store", "unreadable-store", "unknown-root", "inbox")
        };
        var root = new Folder("root", new Folder("good"), new Folder("not-identified") { IdReadFails = true });
        var session = new Session(new Store("personal", root), new Store("unknown-store", new Folder("unknown-root")));
        session.Stores.BrokenIndex = 2;
        OutlookReadResult partial = Scan(session, new TickerOptions());
        Require(partial.Failure != null, "Unavailable IDs should be reported");
        Ids(partial.MergeWith(cache), "unknown-child", "unreadable-store");

        OutlookReadResult recovered = Scan(new Store("personal", new Folder("root", new Folder("good"))));
        Ids(recovered.MergeWith(partial.MergeWith(cache)));

        session.Stores.CountFails = true;
        OutlookReadResult unavailable = Scan(session, new TickerOptions());
        Require(unavailable.Failure != null && !unavailable.HasMailData, "No mail data when the store list cannot be read");
        Ids(unavailable.MergeWith(cache), "unknown-child", "known-missing", "known-empty", "unreadable-store");
    }

    private static void FolderExclusion()
    {
        var root = new Folder("root", new Folder("hidden", new Folder("child")),
            new Folder("broken") { MailReadFails = true });
        var session = new Session(new Store("personal", root));
        var cache = new[] { Mail("personal", "hidden-child", "root", "hidden", "child") };
        var filtered = new TickerOptions
        {
            ExcludedFolders = new[] { new TickerFolder { StoreId = "personal", EntryId = "hidden" } }
        };
        Ids(Scan(session, filtered).MergeWith(cache));
        Ids(Scan(session, new TickerOptions()).MergeWith(cache));
    }

    private static void UnreadState()
    {
        const string error = "Ошибка чтения папок Outlook";
        var options = new TickerOptions { MaxAgeMinutes = 15 };
        var cached = Mail("personal", "expires", "root", "inbox");
        Equal(null, TickerContext.FilterSnapshot(null, options, Now), "Unknown data survives filtering");
        Equal(1, TickerContext.FilterSnapshot(new[] { cached }, options, Now).Length, "Mail is visible inside the age range");
        Equal(0, TickerContext.FilterSnapshot(new[] { cached }, options, Now.AddMinutes(16)).Length,
            "Cached mail expires during interruption");
        Equal("Данные Outlook ещё не получены", UnreadWindow.FormatCount(false, null, error), "Unknown count");
        Equal("0 писем", UnreadWindow.FormatCount(false, 0, null), "Verified empty count");
        Equal("2 письма · " + error, UnreadWindow.FormatCount(false, 2, error), "Cached count with read error");
    }

    private static MailPreview Mail(string store, string id, params string[] parents)
    {
        return new MailPreview
        {
            EntryId = id,
            StoreId = store,
            FolderEntryId = parents[parents.Length - 1],
            FolderAncestors = parents,
            Received = Now
        };
    }

    private static OutlookReadResult Scan(params Store[] stores)
    {
        return Scan(new Session(stores), new TickerOptions());
    }

    private static OutlookReadResult Scan(Session session, TickerOptions options)
    {
        return OutlookReader.ReadSessionSnapshot(session, options, Now, CancellationToken.None);
    }

    private static void Ids(MailPreview[] messages, params string[] expected)
    {
        string[] actual = messages.Select(message => message.EntryId).ToArray();
        Require(new HashSet<string>(actual).SetEquals(expected) && actual.Length == expected.Length,
            "Expected messages [" + string.Join(", ", expected) + "], got [" + string.Join(", ", actual) + "]");
    }

    private static void Equal<T>(T expected, T actual, string name)
    {
        Require(EqualityComparer<T>.Default.Equals(expected, actual), name + " expected " + expected + ", got " + actual);
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    public sealed class Session
    {
        public readonly Items<Store> Stores;

        public Session(params Store[] stores) { Stores = new Items<Store>(stores); }
    }

    public sealed class Items<T>
    {
        private readonly T[] items;
        public bool CountFails;
        public int BrokenIndex;

        public Items(T[] items) { this.items = items; }
        public int Count
        {
            get
            {
                if (CountFails)
                    throw Unavailable();
                return items.Length;
            }
        }

        public T this[int index]
        {
            get
            {
                if (index == BrokenIndex)
                    throw Unavailable();
                return items[index - 1];
            }
        }
    }

    public sealed class Store
    {
        private readonly Folder root;
        public readonly string StoreID;

        public Store(string id, Folder root) { StoreID = id; this.root = root; }
        public Folder GetRootFolder() { return root; }
    }

    public sealed class Folder
    {
        private readonly string id;
        public readonly Items<Folder> Folders;
        public bool MailReadFails;
        public bool IdReadFails;

        public Folder(string id, params Folder[] children)
        {
            this.id = id;
            Folders = new Items<Folder>(children);
        }

        public string EntryID
        {
            get
            {
                if (IdReadFails)
                    throw Unavailable();
                return id;
            }
        }

        public int UnReadItemCount { get { return MailReadFails ? 1 : 0; } }
        public Folder PropertyAccessor { get { return this; } }
        public int GetProperty(string name) { return 1; }
        public object GetTable(string restriction, int contents) { throw Unavailable(); }
    }

    private static COMException Unavailable()
    {
        return new COMException("Test provider is unavailable", unchecked((int)0x80004005));
    }
}


