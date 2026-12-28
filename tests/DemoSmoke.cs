using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

internal static class DemoSmoke
{
    private const int StartupTimeoutMilliseconds = 15000;
    private const int MessageTimeoutMilliseconds = 2000;
    private const int ExitTimeoutMilliseconds = 10000;
    private const uint MessageFlags = 0x0001 | 0x0002; // SMTO_BLOCK | SMTO_ABORTIFHUNG
    private const uint GetText = 0x000D;
    private const uint Close = 0x0010;
    private const uint LeftButtonDown = 0x0201;
    private const uint LeftButtonUp = 0x0202;
    private const uint ButtonClick = 0x00F5;
    private const int LeftButton = 0x0001;

    private static int Main(string[] args)
    {
        try
        {
            if (args.Length == 1 && args[0] == "--ci-idle") { System.Threading.Thread.Sleep(30000); return 0; }
            Require(args.Length == 1, "Expected the path of the unpacked executable.");
            Require(SetThreadDpiAwarenessContext(new IntPtr(-4)) != IntPtr.Zero,
                "The smoke test could not read physical window coordinates.");
            VerifyDemo(Path.GetFullPath(args[0]));
            Console.WriteLine("PASS Packaged normal demo hides conversation; experimental demo opens selected message, restores placement and exits without Outlook");
            return 0;
        }
        catch (Exception failure)
        {
            Console.Error.WriteLine(failure);
            return 1;
        }
    }

    private static void VerifyDemo(string executable)
    {
        Require(OutlookIsStopped(), "The demo smoke test requires a runner without Outlook running.");
        string localData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        Require(!string.IsNullOrEmpty(localData), "The demo smoke test needs local application data.");
        string directory = Path.Combine(localData, "OutlookMailTicker");
        var placements = new[] { Path.Combine(directory, "demo-unread-window.txt"),
            Path.Combine(directory, "demo-conversation-window.txt") };
        byte[][] previousPlacements = Array.ConvertAll(placements, path => File.Exists(path) ? File.ReadAllBytes(path) : null);
        try
        {
            VerifyControl(executable, "--conversation-extension status", 20);
            VerifyControl(executable, "--conversation-extension invalid", 26);
            VerifyControl(executable, "--conversation-extension enable", 26);
            string manifest = Path.Combine(Path.GetDirectoryName(executable), "OfficeMailTicker.integrity");
            byte[] bytes = File.ReadAllBytes(manifest);
            try
            {
                byte[] damaged = (byte[])bytes.Clone(); damaged[8] ^= 1;
                File.WriteAllBytes(manifest, damaged);
                VerifyControl(executable, "--conversation-extension status", 24);
                VerifyControl(executable, "--conversation-extension enable", 26);
                VerifyControl(executable, "--conversation-extension remove", 24);
            }
            finally { File.WriteAllBytes(manifest, bytes); }
            if (Environment.GetEnvironmentVariable("GITHUB_ACTIONS") == "true" &&
                Environment.GetEnvironmentVariable("TICKER_CI_EXTENSION_SMOKE") == "1")
                VerifyRegistrationLifecycle(executable);
            VerifyDisabledCommand(executable, "--outlook-conversation 00 00", 0);
            VerifyDisabledCommand(executable, "--outlook-tree-pane", 42);
            RunDemo(executable, null, false);
            WindowRectangle moved = RunDemo(executable, null, true);
            RunDemo(executable, moved, true);
        }
        finally
        {
            for (int i = 0; i < placements.Length; i++)
            {
                if (previousPlacements[i] != null)
                    File.WriteAllBytes(placements[i], previousPlacements[i]);
                else if (File.Exists(placements[i]))
                    File.Delete(placements[i]);
            }
        }
    }

    private static void VerifyRegistrationLifecycle(string executable)
    {
        const string prefix = "--conversation-extension ";
        VerifyControl(executable, prefix + "status", 20);
        string scratch = Path.Combine(Path.GetTempPath(), "ticker-control-smoke-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(scratch);
        try
        {
            foreach (string name in new[] { "OUTLOOK.exe", "OfficeMailTicker.exe" })
            {
                string helper = Path.Combine(scratch, name);
                File.Copy(typeof(DemoSmoke).Assembly.Location, helper);
                using (var running = Process.Start(new ProcessStartInfo(helper, "--ci-idle") { UseShellExecute = false }))
                {
                    try
                    {
                        VerifyControl(executable, prefix + "enable", 26, name != "OUTLOOK.exe");
                        VerifyControl(executable, prefix + "remove", 25, name != "OUTLOOK.exe");
                        VerifyControl(executable, prefix + "status", 20, name != "OUTLOOK.exe");
                    }
                    finally { if (!running.HasExited) { running.Kill(); running.WaitForExit(); } }
                }
            }
            // On the explicitly isolated CI runner, exercise the real cleanup command
            // against an owned obsolete discovery/setting registration. Do not install
            // or activate a COM class; the legacy creation path has been retired.
            const string addin = @"Software\Microsoft\Office\Outlook\Addins\NikaS.OutlookMailTicker.Addin";
            const string settings = @"Software\NikaS\OutlookMailTicker\OutlookAddin";
            const string owner = "NikaSOutlookMailTickerOwner";
            const string ownerId = "{18BB805B-78F9-46FB-81B9-B52BF73BDA16}";
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                foreach (string path in new[] { addin, settings })
                    using (var existing = root.OpenSubKey(path))
                        Require(existing == null, "CI fixture refuses to overwrite an existing registration.");
                bool fixtureAddin = false, fixtureSettings = false;
                try
                {
                    using (var key = root.CreateSubKey(addin))
                    {
                        fixtureAddin = true;
                        key.SetValue(owner, ownerId);
                        key.SetValue("LoadBehavior", 0, RegistryValueKind.DWord);
                    }
                    using (var key = root.CreateSubKey(settings))
                    {
                        fixtureSettings = true;
                        key.SetValue(owner, ownerId);
                    }
                    VerifyControl(executable, prefix + "status", 22);
                    VerifyControl(executable, prefix + "enable", 26);
                    VerifyControl(executable, prefix + "status", 22);
                    VerifyControl(executable, prefix + "remove", 0);
                    VerifyControl(executable, prefix + "status", 20);
                    VerifyControl(executable, prefix + "remove", 0);
                }
                finally
                {
                    if (fixtureAddin) root.DeleteSubKeyTree(addin, false);
                    if (fixtureSettings) root.DeleteSubKeyTree(settings, false);
                }
            }
        }
        finally { Directory.Delete(scratch, true); }
    }

    private static void VerifyControl(string executable, string arguments, int expected, bool outlookStopped = true)
    {
        using (var process = Process.Start(new ProcessStartInfo(executable, arguments) {
            WorkingDirectory = Path.GetDirectoryName(executable), UseShellExecute = false }))
        {
            Require(process.WaitForExit(ExitTimeoutMilliseconds) && process.ExitCode == expected,
                "Unexpected control command result: " + arguments);
            Require(OutlookIsStopped() == outlookStopped, "Control command changed Outlook process state.");
        }
    }

    private static void VerifyDisabledCommand(string executable, string arguments, int expected)
    {
        var launch = new ProcessStartInfo(executable, arguments)
        {
            WorkingDirectory = Path.GetDirectoryName(executable),
            UseShellExecute = false, RedirectStandardInput = true, RedirectStandardOutput = true
        };
        launch.EnvironmentVariables["OFFICE_MAIL_TICKER_TEST_CONVERSATION"] = "0";
        using (Process process = Process.Start(launch))
        {
            try
            {
                Require(process.WaitForExit(ExitTimeoutMilliseconds) && process.ExitCode == expected,
                    "Normal mode must exit immediately with an explicit refusal for experimental command " + arguments);
                Require(OutlookIsStopped(), "A disabled experimental command started Outlook.");
            }
            finally
            {
                if (!process.HasExited)
                {
                    process.Kill();
                    process.WaitForExit(ExitTimeoutMilliseconds);
                }
            }
        }
    }

    private static WindowRectangle RunDemo(string executable, WindowRectangle? expectedUnreadBounds, bool experimental)
    {
        var launch = new ProcessStartInfo(executable, "--demo")
        {
            WorkingDirectory = Path.GetDirectoryName(executable),
            UseShellExecute = false
        };
        launch.EnvironmentVariables["OFFICE_MAIL_TICKER_TEST_CONVERSATION"] = experimental ? "1" : "0";
        string token = Guid.NewGuid().ToString("N");
        string prefix = @"Local\OfficeTools.Lifecycle.v2." + token;
        using (var owner = Process.GetCurrentProcess())
        using (var ready = new System.Threading.EventWaitHandle(false, System.Threading.EventResetMode.ManualReset, prefix + ".Ready"))
        using (var stop = new System.Threading.EventWaitHandle(false, System.Threading.EventResetMode.ManualReset, prefix + ".Stop"))
        {
            launch.EnvironmentVariables["OFFICE_TOOLS_LIFECYCLE_TOKEN"] = token;
            launch.EnvironmentVariables["OFFICE_TOOLS_LAUNCHER_PID"] = owner.Id.ToString(System.Globalization.CultureInfo.InvariantCulture);
            launch.EnvironmentVariables["OFFICE_TOOLS_LAUNCHER_START"] = owner.StartTime.ToUniversalTime().Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture);
            using (Process demo = Process.Start(launch))
            {
                try
                {
                    Require(demo.WaitForInputIdle(StartupTimeoutMilliseconds), "The packaged demo did not start its message loop.");
                    IntPtr ticker = WaitForVisibleWindow(demo, "Почта Outlook — демо");
                    WindowRectangle bounds;
                    Require(GetClientRect(ticker, out bounds) && bounds.Right > 0 && bounds.Bottom > 0,
                        "The demo ticker has an empty client area.");
                    Require(MonitorFromWindow(ticker, 0) != IntPtr.Zero, "The demo ticker is outside the desktop.");

                    // Click in the client area without moving the desktop pointer or targeting another process.
                    var center = new IntPtr((bounds.Right / 2) | ((bounds.Bottom / 2) << 16));
                    Send(ticker, LeftButtonDown, LeftButton, center);
                    Send(ticker, LeftButtonUp, 0, center);
                    Send(ticker, LeftButtonDown, LeftButton, center);
                    Send(ticker, LeftButtonUp, 0, center);

                    IntPtr unread = WaitForVisibleWindow(demo, "Непрочитанные письма Outlook — демо");
                    Require(AreDpiAwarenessContextsEqual(new IntPtr(-4), GetWindowDpiAwarenessContext(unread)),
                        "The unpacked demo unread window did not use per-monitor DPI V2.");
                    List<string> labels = ReadVisibleChildText(unread);
                    Require(labels.Contains("Демо · 4 письма"), "The demo list did not show four sample messages.");
                    Require(!labels.Contains("Открыть в Outlook"), "The demo list exposes the Outlook action.");
                    Require(OutlookIsStopped(), "Outlook started while using the packaged demo.");

                    WindowRectangle actualUnreadBounds;
                    Require(GetWindowRect(unread, out actualUnreadBounds), "Could not read the demo unread window bounds.");
                    if (expectedUnreadBounds.HasValue)
                        Require(expectedUnreadBounds.Value.Equals(actualUnreadBounds),
                            "The demo should restore the unread list bounds " + expectedUnreadBounds.Value +
                            " after restarting, got " + actualUnreadBounds + ".");
                    else if (experimental)
                        actualUnreadBounds = RepositionUnread(unread, actualUnreadBounds);

                    IntPtr showConversation = FindVisibleChild(unread, "Показать в дереве переписки");
                    if (!experimental)
                        Require(showConversation == IntPtr.Zero, "Normal demo must not expose experimental conversation.");
                    else
                    {
                        Require(showConversation != IntPtr.Zero, "The unpacked demo unread list does not expose the conversation action.");
                        Send(showConversation, ButtonClick, 0, IntPtr.Zero);
                        IntPtr conversation = WaitForVisibleWindow(demo, "Переписка Outlook — демо");
                        List<string> treeLabels = ReadVisibleChildText(conversation);
                        Require(treeLabels.Contains("Ответ на") &&
                            treeLabels.Exists(label => label.StartsWith("Николай Волков ·", StringComparison.Ordinal)),
                            "The unpacked demo conversation did not show the selected mail's reply target.");
                        IntPtr showPreview = FindVisibleChild(conversation, "Быстрый просмотр");
                        Require(showPreview != IntPtr.Zero, "The unpacked demo conversation does not offer a preview.");
                        Send(showPreview, ButtonClick, 0, IntPtr.Zero);
                        var elapsed = Stopwatch.StartNew();
                        while (elapsed.ElapsedMilliseconds < MessageTimeoutMilliseconds &&
                            !ReadVisibleChildText(conversation).Exists(label => label.Contains("Это демонстрационный текст письма.")))
                            System.Threading.Thread.Sleep(20);
                        Require(ReadVisibleChildText(conversation).Exists(label => label.Contains("Это демонстрационный текст письма.")),
                            "The unpacked demo did not show the selected mail's plain-text preview.");
                        Require(OutlookIsStopped(), "Outlook started when the demo conversation was opened.");
                    }

                    Send(ticker, Close, 0, IntPtr.Zero);
                    Require(demo.WaitForExit(ExitTimeoutMilliseconds), "The demo did not exit after its window closed.");
                    Require(demo.ExitCode == 0, "The demo exited with code " + demo.ExitCode + ".");
                    Require(OutlookIsStopped(), "Outlook started when the demo exited.");
                    return actualUnreadBounds;
                }
                finally
                {
                    if (!demo.HasExited)
                    {
                        try { demo.Kill(); }
                        catch (InvalidOperationException) { if (!demo.HasExited) throw; }
                        demo.WaitForExit(ExitTimeoutMilliseconds);
                    }
                }
            }
        }
    }

    private static WindowRectangle RepositionUnread(IntPtr unread, WindowRectangle current)
    {
        const uint monitorDefaultToNearest = 2;
        var monitor = new MonitorInfo { Size = Marshal.SizeOf(typeof(MonitorInfo)) };
        Require(GetMonitorInfoW(MonitorFromWindow(unread, monitorDefaultToNearest), ref monitor),
            "Could not read the unread list's working area.");
        WindowRectangle area = monitor.WorkingArea;
        int width = Math.Min(current.Width + 37, area.Width - 48);
        int height = Math.Min(current.Height + 29, area.Height - 48);
        int left = area.Left + (current.Left == area.Left + 20 ? 38 : 20);
        int top = area.Top + (current.Top == area.Top + 24 ? 38 : 24);
        Require(width > 0 && height > 0, "The monitor is too small to reposition the demo unread list.");
        const uint noOrderOrActivation = 0x0004 | 0x0010;
        Require(SetWindowPos(unread, IntPtr.Zero, left, top, width, height, noOrderOrActivation),
            "Could not move and resize the demo unread list.");
        WindowRectangle moved;
        Require(GetWindowRect(unread, out moved) && moved.Left == left && moved.Top == top &&
            (moved.Width != current.Width || moved.Height != current.Height) &&
            moved.Right <= area.Right && moved.Bottom <= area.Bottom,
            "The demo unread list did not move and resize within its monitor.");
        return moved;
    }

    private static bool OutlookIsStopped()
    {
        Process[] processes = Process.GetProcessesByName("OUTLOOK");
        foreach (Process process in processes)
            process.Dispose();
        return processes.Length == 0;
    }

    private static IntPtr WaitForVisibleWindow(Process demo, string caption)
    {
        var timer = Stopwatch.StartNew();
        var titles = new List<string>();
        do
        {
            titles.Clear();
            IntPtr found = FindVisibleWindow(demo.Id, caption, titles);
            if (found != IntPtr.Zero)
                return found;
            if (demo.WaitForExit(50))
                throw new InvalidOperationException("The demo exited before showing " + caption + ". Exit code: " + demo.ExitCode + ".");
        } while (timer.ElapsedMilliseconds < StartupTimeoutMilliseconds);

        throw new InvalidOperationException("The demo window is not visible: " + caption +
            ". Windows owned by the demo: " + string.Join(", ", titles));
    }

    private static IntPtr FindVisibleWindow(int processId, string caption, List<string> titles)
    {
        IntPtr found = IntPtr.Zero;
        EnumWindows(delegate(IntPtr window, IntPtr state)
        {
            uint owner;
            GetWindowThreadProcessId(window, out owner);
            if (owner != (uint)processId)
                return true;

            // GetWindowText can return an empty caption for a borderless window in another process.
            string title = WindowText(window);
            bool visible = IsWindowVisible(window);
            if (title.Length > 0)
                titles.Add((visible ? "visible: " : "hidden: ") + title);
            if (!visible || !string.Equals(title, caption, StringComparison.Ordinal))
                return true;
            found = window;
            return false;
        }, IntPtr.Zero);
        return found;
    }

    private static List<string> ReadVisibleChildText(IntPtr parent)
    {
        var labels = new List<string>();
        EnumChildWindows(parent, delegate(IntPtr child, IntPtr state)
        {
            if (!IsWindowVisible(child))
                return true;

            string text = WindowText(child);
            if (text.Length != 0)
                labels.Add(text);
            return true;
        }, IntPtr.Zero);
        return labels;
    }

    private static IntPtr FindVisibleChild(IntPtr parent, string caption)
    {
        IntPtr found = IntPtr.Zero;
        EnumChildWindows(parent, delegate(IntPtr child, IntPtr state)
        {
            if (!IsWindowVisible(child) || !string.Equals(WindowText(child), caption, StringComparison.Ordinal))
                return true;
            found = child;
            return false;
        }, IntPtr.Zero);
        return found;
    }

    private static string WindowText(IntPtr window)
    {
        var buffer = new StringBuilder(128);
        UIntPtr length;
        IntPtr sent = ReadText(window, GetText, new UIntPtr((uint)buffer.Capacity), buffer,
            MessageFlags, MessageTimeoutMilliseconds, out length);
        return sent != IntPtr.Zero && length != UIntPtr.Zero ? buffer.ToString() : "";
    }

    private static void Send(IntPtr window, uint message, int buttons, IntPtr position)
    {
        UIntPtr result;
        if (SendMessageTimeout(window, message, new UIntPtr((uint)buttons), position,
            MessageFlags, MessageTimeoutMilliseconds, out result) == IntPtr.Zero)
            throw new Win32Exception(Marshal.GetLastWin32Error(), "The demo window did not process message " + message + ".");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct WindowRectangle
    {
        internal int Left;
        internal int Top;
        internal int Right;
        internal int Bottom;

        internal int Width { get { return Right - Left; } }
        internal int Height { get { return Bottom - Top; } }

        public override string ToString()
        {
            return Left + "," + Top + " " + Width + "x" + Height;
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MonitorInfo
    {
        internal int Size;
        internal WindowRectangle Bounds;
        internal WindowRectangle WorkingArea;
        internal uint Flags;
    }

    private delegate bool WindowVisitor(IntPtr window, IntPtr state);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool EnumWindows(WindowVisitor visitor, IntPtr state);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool EnumChildWindows(IntPtr parent, WindowVisitor visitor, IntPtr state);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool IsWindowVisible(IntPtr window);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool GetClientRect(IntPtr window, out WindowRectangle bounds);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool GetWindowRect(IntPtr window, out WindowRectangle bounds);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr MonitorFromWindow(IntPtr window, uint flags);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool GetMonitorInfoW(IntPtr monitor, ref MonitorInfo info);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool SetWindowPos(IntPtr window, IntPtr insertAfter, int x, int y, int width, int height, uint flags);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr window);

    [DllImport("user32.dll", ExactSpelling = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool AreDpiAwarenessContextsEqual(IntPtr first, IntPtr second);

    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", ExactSpelling = true, SetLastError = true)]
    private static extern IntPtr SendMessageTimeout(IntPtr window, uint message, UIntPtr wParam, IntPtr lParam,
        uint flags, uint timeout, out UIntPtr result);

    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", ExactSpelling = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr ReadText(IntPtr window, uint message, UIntPtr wParam, StringBuilder text,
        uint flags, uint timeout, out UIntPtr result);
}
