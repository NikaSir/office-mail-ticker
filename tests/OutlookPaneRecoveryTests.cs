using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using OutlookMailTicker;

public static class OutlookPaneRecoveryTests
{
    private const BindingFlags Internal = BindingFlags.Instance | BindingFlags.NonPublic;
    private const string Store = "FF00";
    private const string TimeoutMail = "A1";
    private const string BrokenPipeMail = "A2";
    private const string LateMail = "A3";
    private const string NewMail = "A4";
    private const string EmptyMail = "A5";
    private const string EmptyStatus = "Переписка для этого письма недоступна.";

    internal static void Run()
    {
        using (var pane = new TestPane(TimeoutMail))
        {
            pane.WaitFor(() => pane.Attempts(TimeoutMail) == 1, 7000, "The selected mail should start loading.");
            var messageProcessed = false;
            pane.View.BeginInvoke(new Action(() => messageProcessed = true));
            pane.WaitFor(() => messageProcessed, 2000, "The pane must keep processing UI messages during a hung read.");
            pane.WaitFor(() => pane.HasConversation(TimeoutMail), 24000,
                "A timed-out read must restart the worker and load the same Outlook selection.");
            Require(pane.Attempts(TimeoutMail) == 2, "One timeout should cause one successful retry.");
        }

        using (var pane = new TestPane(BrokenPipeMail))
        {
            pane.WaitFor(() => pane.HasReadError, 12000, "A repeated worker failure must eventually be shown.");
            Require(pane.Attempts(BrokenPipeMail) == 3, "Two retries should be made before showing the error.");
            pane.CheckNoMoreAttempts(BrokenPipeMail, 3);
        }

        using (var pane = new TestPane(LateMail))
        {
            pane.WaitFor(() => pane.Attempts(LateMail) == 1, 7000, "The old mail should have a read in flight.");
            pane.Select(NewMail);
            pane.Release(LateMail);
            pane.WaitFor(() => pane.Attempts(NewMail) == 1, 7000, "The new selection should load after the obsolete read.");
            Require(!pane.HasConversation(LateMail), "The old conversation must not be shown for the new selection.");
            pane.Release(NewMail);
            pane.WaitFor(() => pane.HasConversation(NewMail), 7000, "The latest selected conversation must be shown.");
        }

        using (var pane = new TestPane(BrokenPipeMail))
        {
            pane.WaitFor(() => pane.Attempts(BrokenPipeMail) == 1 && pane.RetryTimerRunning, 7000,
                "The failed read should schedule a retry.");
            pane.Select(NewMail);
            pane.Release(NewMail);
            pane.WaitFor(() => pane.HasConversation(NewMail), 7000, "A pending retry must yield to the new selection.");
            pane.CheckNoMoreAttempts(BrokenPipeMail, 1);
        }

        using (var pane = new TestPane(BrokenPipeMail))
        {
            pane.WaitFor(() => pane.Attempts(BrokenPipeMail) == 1 && pane.RetryTimerRunning, 7000,
                "The failed read should schedule a retry before the pane is hidden.");
            pane.Toggle();
            pane.CheckNoMoreAttempts(BrokenPipeMail, 1);
        }

        using (var pane = new TestPane(EmptyMail))
        {
            pane.WaitFor(() => pane.Status == EmptyStatus, 7000, "A valid empty response should be shown immediately.");
            pane.CheckNoMoreAttempts(EmptyMail, 1);
        }
    }

    // The test executable doubles as a worker so the pane uses real process and pipe handling.
    internal static void RunWorker()
    {
        string directory = AppDomain.CurrentDomain.BaseDirectory;
        using (Process worker = Process.GetCurrentProcess())
            File.WriteAllText(Path.Combine(directory, worker.Id + ".pid"), "");
        using (Stream input = Console.OpenStandardInput())
        using (Stream output = Console.OpenStandardOutput())
        {
            Tuple<string, string> request;
            byte version;
            bool firstRequest = true;
            while ((request = OutlookPaneProtocol.ReadRequest(input, out version, firstRequest)) != null)
            {
                firstRequest = false;
                string entry = request.Item1;
                int attempt = CountAttempts(directory, entry) + 1;
                File.WriteAllText(Path.Combine(directory, entry + "-" + attempt + ".request"), "");
                if (entry == TimeoutMail && attempt == 1)
                    Thread.Sleep(30000);
                if (entry == BrokenPipeMail)
                    return;
                if (entry == LateMail || entry == NewMail)
                {
                    var wait = Stopwatch.StartNew();
                    while (!File.Exists(Path.Combine(directory, entry + ".release")) && wait.ElapsedMilliseconds < 12000)
                        Thread.Sleep(15);
                }

                var row = new PaneMessage(1, null, entry, request.Item2, "Sender", "Conversation " + entry,
                    "Inbox", new DateTime(2026, 12, 11), PaneDirection.Incoming, false, false, false, false);
                PaneConversation response = entry == EmptyMail ? PaneConversation.Message(EmptyStatus) :
                    new PaneConversation("", new[] { row }, 1, null, PaneReplyStatus.None, false);
                OutlookPaneProtocol.WriteConversation(output, response, version);
            }
        }
    }

    private static int CountAttempts(string directory, string entry)
    {
        return Directory.GetFiles(directory, entry + "-*.request").Length;
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    public sealed class NativePane
    {
        public bool Visible { get; set; }
        public int DockPosition { get { return 2; } }
        public int Width { get { return 315; } }
    }

    public sealed class Explorer
    {
        public Selection Selection { get; private set; }
        public Explorer() { Selection = new Selection(); }
    }

    public sealed class Selection
    {
        public string Entry;
        public int Count { get { return Entry == null ? 0 : 1; } }
        public Mail this[int index] { get { return new Mail { EntryID = Entry }; } }
    }

    public sealed class Mail
    {
        public string EntryID { get; set; }
        public int Class { get { return 43; } }
        public string MessageClass { get { return "IPM.Note"; } }
        public Folder Parent { get { return new Folder(); } }
    }

    public sealed class Folder
    {
        public string StoreID { get { return Store; } }
    }

    private sealed class TestPane : IDisposable
    {
        private readonly string directory;
        private readonly Form frame = new Form();
        private readonly Explorer explorer = new Explorer();
        private readonly Type controllerType;
        private readonly object controller;
        private readonly TreeView tree;
        private readonly Label status;
        internal readonly UserControl View;

        internal TestPane(string entry)
        {
            string package = Environment.GetEnvironmentVariable("TICKER_PANE_RECOVERY_PACKAGE");
            Require(Directory.Exists(package), "The signed recovery fixture was not built by tests/Run.ps1.");
            directory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            foreach (string name in new[] { "OfficeMailTicker.exe", "OfficeMailTicker.exe.config", "OfficeMailTicker.integrity" })
                File.Copy(Path.Combine(package, name), Path.Combine(directory, name));
            string executable = Path.Combine(directory, "OfficeMailTicker.exe");
            var addin = Assembly.LoadFile(Path.Combine(package, "OfficeMailTicker.Addin.dll"));
            var viewType = addin.GetType("NikaS.OutlookMailTicker.Addin.OutlookPaneControl", true);
            var constructor = viewType.GetConstructor(Internal, null, new[] { typeof(string) }, null);
            View = (UserControl)constructor.Invoke(new object[] { Path.Combine(directory, "settings.ini") });
            frame.Controls.Add(View);
            View.Dock = DockStyle.Fill;
            frame.Show();
            tree = (TreeView)View.Controls.Find("conversationTree", true).Single();
            status = (Label)View.Controls.Find("conversationStatus", true).Single();
            explorer.Selection.Entry = entry;
            controllerType = addin.GetType("NikaS.OutlookMailTicker.Addin.OutlookPaneController", true);
            controller = controllerType.GetConstructors(Internal).Single().Invoke(
                new object[] { new NativePane(), explorer, View, executable, new Action(() => { }), 2 });
            Toggle();
        }

        internal string Status { get { return status.Text; } }
        internal bool HasReadError { get { return Status.StartsWith("Не удалось загрузить переписку", StringComparison.Ordinal); } }
        internal bool RetryTimerRunning
        {
            get
            {
                var timer = (System.Windows.Forms.Timer)controllerType.GetField("debounce", Internal).GetValue(controller);
                return timer.Enabled;
            }
        }

        internal int Attempts(string entry) { return CountAttempts(directory, entry); }
        internal void Toggle() { controllerType.GetMethod("Toggle", Internal).Invoke(controller, null); }
        internal void Release(string entry) { File.WriteAllText(Path.Combine(directory, entry + ".release"), ""); }

        internal void Select(string entry)
        {
            explorer.Selection.Entry = entry;
            controllerType.GetMethod("ObserveSelection", Internal).Invoke(controller, null);
        }

        internal bool HasConversation(string entry)
        {
            return tree.Nodes.Count == 1 && tree.Nodes[0].Text.Contains("Conversation " + entry);
        }

        internal void WaitFor(Func<bool> condition, int milliseconds, string message)
        {
            Require(PumpUntil(condition, milliseconds), message + " Current status: " + Status);
        }

        internal void CheckNoMoreAttempts(string entry, int expected)
        {
            Require(!PumpUntil(() => Attempts(entry) > expected, 2000), "The pane made an extra request for " + entry + ".");
        }

        private static bool PumpUntil(Func<bool> condition, int milliseconds)
        {
            var wait = Stopwatch.StartNew();
            do
            {
                Application.DoEvents();
                if (condition())
                    return true;
                Thread.Sleep(15);
            } while (wait.ElapsedMilliseconds < milliseconds);
            return false;
        }

        public void Dispose()
        {
            controllerType.GetMethod("Close", Internal).Invoke(controller, new object[] { false });
            frame.Dispose();
            foreach (string marker in Directory.GetFiles(directory, "*.pid"))
            {
                try
                {
                    using (Process worker = Process.GetProcessById(int.Parse(Path.GetFileNameWithoutExtension(marker))))
                        worker.WaitForExit(5000);
                }
                catch (ArgumentException) { }
            }
            Directory.Delete(directory, true);
        }
    }
}
