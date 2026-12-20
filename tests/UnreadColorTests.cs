using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class UnreadColorTests
{
    private const BindingFlags InstanceFields = BindingFlags.Instance | BindingFlags.NonPublic;
    private const string Loading = "Данные Outlook обновляются";
    private static readonly Color LightHeaderColor = Color.FromArgb(0xFF, 0xE9, 0xA8);
    private static readonly Color DarkHeaderColor = Color.FromArgb(0x49, 0x3A, 0x18);

    internal static void Run()
    {
        Application.EnableVisualStyles();
        bool highContrast = SystemInformation.HighContrast;
        MailPreview first = Preview("first", "Мария Петрова", "Согласование комплекта чертежей",
            @"Проекты\Согласования", 14, 52, TickerImportance.High);
        MailPreview second = Preview("second", "Алексей Смирнов", "Протокол встречи готов",
            @"Почта команды\Входящие", 14, 31, TickerImportance.Normal);
        MailPreview third = Preview("third", "Отдел материаловедения", "Результаты испытаний образцов",
            @"Испытания\Декабрь", 13, 49, TickerImportance.Low);
        var messages = new[] { first, second, third };
        var opened = new List<MailPreview>();
        using (var window = new UnreadWindow(false, TickerTheme.NikaS, opened.Add, true))
        {
            var grid = GetField<DataGridView>(window, "grid");
            var close = GetField<NikaSSettingsButton>(window, "closeButton");
            var open = GetField<NikaSSettingsButton>(window, "openButton");
            var count = GetField<Label>(window, "count");
            var empty = GetField<Label>(window, "emptyState");
            window.Show();
            Application.DoEvents();
            IntPtr handle = window.Handle;

            window.SetMessages(null, Loading);
            Require(!grid.Visible && !open.Enabled && empty.Visible && empty.Text == Loading &&
                count.Text == "Данные Outlook ещё не получены", "The loading state should distinguish missing mail data.");
            window.SetMessages(new MailPreview[0], null);
            Require(!grid.Visible && !open.Enabled && empty.Visible && empty.Text == "Нет непрочитанных писем" &&
                count.Text == "0 писем", "A verified empty list should be different from loading Outlook.");

            window.SetMessages(messages, null);
            grid.CurrentCell = grid.Rows[1].Cells[0];
            Require(grid.Visible && !empty.Visible && open.Enabled, "A selected message should enable the Open action.");
            AssertColor(highContrast ? SystemColors.Control : DarkColors.Surface, window.BackColor, "Dark window");
            AssertColor(highContrast ? SystemColors.Window : DarkColors.Surface, grid.DefaultCellStyle.BackColor, "Dark rows");
            AssertColor(highContrast ? SystemColors.Highlight : DarkColors.Selected,
                grid.DefaultCellStyle.SelectionBackColor, "Dark selection");

            if (!highContrast)
            {
                Control header = CheckHeader(window, DarkHeaderColor);
                Require(open.Styled && open.Dark && open.Kind == NikaSSettingsButtonKind.Primary &&
                    close.Styled && close.Dark && close.Kind == NikaSSettingsButtonKind.Neutral,
                    "The list should use NikaS primary and neutral actions in dark mode.");
                AssertRoundedPrimaryButton(open);
                CheckCaptionButtons(window, header);
            }

            window.ApplyTheme(TickerTheme.Classic, true);
            AssertColor(highContrast ? SystemColors.Control : DarkColors.Canvas, window.BackColor, "Dark Classic window");
            Require(!FindControls(window).OfType<Label>().Any(label => label.Text == window.Text && label.Visible),
                "Classic mode should use the Windows caption.");

            window.ApplyTheme(TickerTheme.NikaS, false);
            AssertColor(highContrast ? SystemColors.Control : NikaSColors.Surface, window.BackColor, "Light window");
            AssertColor(highContrast ? SystemColors.Window : NikaSColors.Surface, grid.DefaultCellStyle.BackColor, "Light rows");
            if (!highContrast)
            {
                CheckHeader(window, LightHeaderColor);
                Require(open.Styled && !open.Dark && close.Styled && !close.Dark,
                    "The actions should switch to the light NikaS theme.");
                AssertRoundedPrimaryButton(open);
            }

            Require(window.Handle == handle && grid.CurrentRow.Index == 1 && grid.RowCount == 3,
                "Switching colors should preserve the open unread window and its selection.");
            Require(grid.Columns[1].Width > grid.Columns[0].Width,
                "Message subjects should have the most room at the default window width. " +
                "Sender width: " + grid.Columns[0].Width + ", subject width: " + grid.Columns[1].Width + ".");
            CheckMinimumSize(window, grid, open, close);
            window.SetMessages(new[] { third, first, second }, Loading);
            Require(grid.CurrentRow.Index == 1 && count.Text == "3 письма · " + Loading,
                "Refreshing should preserve the selected mail and display update status next to the count.");
            open.PerformClick();
            var enter = new KeyEventArgs(Keys.Enter);
            typeof(DataGridView).GetMethod("OnKeyDown", InstanceFields).Invoke(grid, new object[] { enter });
            typeof(DataGridView).GetMethod("OnCellDoubleClick", InstanceFields).Invoke(grid,
                new object[] { new DataGridViewCellEventArgs(0, 0) });
            Require(enter.Handled && opened.SequenceEqual(new[] { second, second, first }),
                "The action button, Enter and row double-click should still open the corresponding message.");
            Require(ReferenceEquals(window.CancelButton, close), "Escape should retain the Close action.");
            close.PerformClick();
            Require(!window.Visible, "The Close action should close the unread window.");
        }

        string screenshots = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(screenshots) && !highContrast)
            CaptureUnreadScreenshots(screenshots, messages);
    }

    internal static void Sorting()
    {
        MailPreview first = Preview("one", "Adams", "Alpha", @"\\Zoo\Zulu", 11, 0, TickerImportance.Normal);
        MailPreview second = Preview("two", "Baker", "Gamma", @"\\Archive\Echo", 12, 0, TickerImportance.High);
        MailPreview third = Preview("three", "Clark", "Beta", @"\\Middle\Alpha\", 13, 0, TickerImportance.Low);
        first.Received = new DateTime(2027, 1, 2, 11, 0, 0);
        second.Received = new DateTime(2026, 12, 15, 12, 0, 0);
        third.Received = new DateTime(2027, 2, 1, 13, 0, 0);
        var snapshot = new[] { second, third, first };
        var opened = new List<MailPreview>();
        UnreadWindow.ViewState view;

        using (var window = new UnreadWindow(false, TickerTheme.NikaS, opened.Add))
        {
            window.Show();
            window.SetMessages(snapshot, null);
            var grid = GetField<DataGridView>(window, "grid");
            DataGridViewColumn[] columns = grid.Columns.Cast<DataGridViewColumn>().ToArray();
            Require(columns.Select(column => column.HeaderText).SequenceEqual(new[]
                { "Отправитель", "Тема", "Папка", "Путь", "Получено", "Важность" }) &&
                columns.All(column => column.Visible && column.SortMode == DataGridViewColumnSortMode.Programmatic),
                "All six unread columns should be visible and sortable.");
            AssertSort(grid, 4, SortOrder.Descending, "Beta", "Alpha", "Gamma");
            Require((string)grid.Rows[0].Cells[2].Value == "Alpha" &&
                (string)grid.Rows[0].Cells[3].Value == third.FolderName &&
                grid.Rows[0].Cells[3].ToolTipText == third.FolderName,
                "The folder column should show the final segment and the path column and tooltip should retain the full Outlook path.");

            grid.CurrentCell = grid.Rows[2].Cells[0];
            ClickSortableHeader(grid, 4, SortOrder.Ascending, "Gamma", "Alpha", "Beta");
            ClickSortableHeader(grid, 4, SortOrder.Descending, "Beta", "Alpha", "Gamma");
            ClickSortableHeader(grid, 0, SortOrder.Ascending, "Alpha", "Gamma", "Beta");
            Require((string)grid.CurrentRow.Cells[1].Value == "Gamma",
                "Sorting should keep the selected mail when its row index changes.");
            ClickSortableHeader(grid, 0, SortOrder.Descending, "Beta", "Gamma", "Alpha");
            ClickSortableHeader(grid, 1, SortOrder.Ascending, "Alpha", "Beta", "Gamma");
            ClickSortableHeader(grid, 2, SortOrder.Ascending, "Beta", "Gamma", "Alpha");
            ClickSortableHeader(grid, 3, SortOrder.Ascending, "Gamma", "Beta", "Alpha");
            ClickSortableHeader(grid, 5, SortOrder.Ascending, "Beta", "Alpha", "Gamma");
            Require(snapshot.SequenceEqual(new[] { second, third, first }), "Sorting should leave the shared snapshot order intact.");

            var displayedOrder = new[] { 4, 2, 0, 1, 3, 5 };
            window.ApplyColumnOrder(displayedOrder);
            Require(columns.OrderBy(column => column.DisplayIndex).Select(column => column.Index).SequenceEqual(displayedOrder),
                "The list should apply a custom order to all six columns.");
            AssertSort(grid, 5, SortOrder.Ascending, "Beta", "Alpha", "Gamma");
            Require((string)grid.CurrentRow.Cells[1].Value == "Gamma", "Column order should retain the selected mail.");
            ClickSortableHeader(grid, 2, SortOrder.Ascending, "Beta", "Gamma", "Alpha");

            MailPreview refreshed = Preview("two", "Baker", "Gamma updated", second.FolderName, 12, 0, TickerImportance.High);
            window.SetMessages(new[] { third, refreshed, first }, Loading);
            AssertSort(grid, 2, SortOrder.Ascending, "Beta", "Gamma updated", "Alpha");
            Require((string)grid.CurrentRow.Cells[1].Value == "Gamma updated",
                "Refreshing should retain both the sort and the selected mail identity.");
            GetField<NikaSSettingsButton>(window, "openButton").PerformClick();
            Require(opened.SequenceEqual(new[] { refreshed }), "Opening the selected sorted row should receive the correct current mail.");
            view = window.SaveView();
        }

        using (var reopened = new UnreadWindow(false, TickerTheme.NikaS, null))
        {
            reopened.RestoreView(view);
            reopened.Show();
            reopened.SetMessages(snapshot, null);
            var grid = GetField<DataGridView>(reopened, "grid");
            AssertSort(grid, 2, SortOrder.Ascending, "Beta", "Gamma", "Alpha");
            Require((string)grid.CurrentRow.Cells[1].Value == "Gamma",
                "Reopening should restore the selected mail as well as the sort.");

            MailPreview withoutPath = Preview("unknown", "Dunn", "Delta", "Отчёты", 10, 0, TickerImportance.Normal);
            reopened.SetMessages(new[] { withoutPath }, null);
            Require(grid.Columns[2].Visible && grid.Columns[3].Visible &&
                (string)grid.Rows[0].Cells[2].Value == "Отчёты" && (string)grid.Rows[0].Cells[3].Value == "",
                "A fallback Outlook folder name should stay visible without inventing a path.");
        }
    }

    private static void ClickSortableHeader(DataGridView grid, int column, SortOrder order, params string[] subjects)
    {
        var mouse = new MouseEventArgs(MouseButtons.Left, 1, 4, 4, 0);
        var header = new DataGridViewCellMouseEventArgs(column, -1, 4, 4, mouse);
        typeof(DataGridView).GetMethod("OnColumnHeaderMouseClick", InstanceFields).Invoke(grid, new object[] { header });
        AssertSort(grid, column, order, subjects);
    }

    private static void AssertSort(DataGridView grid, int column, SortOrder order, params string[] subjects)
    {
        string[] actual = grid.Rows.Cast<DataGridViewRow>().Select(row => (string)row.Cells[1].Value).ToArray();
        Require(actual.SequenceEqual(subjects), "Unexpected order at " + grid.Columns[column].HeaderText + ": " +
            string.Join(", ", actual) + ".");
        Require(grid.Columns.Cast<DataGridViewColumn>().All(item =>
            item.HeaderCell.SortGlyphDirection == (item.Index == column ? order : SortOrder.None)),
            "Only the active sort column should show the current direction.");
    }

    private static void CheckCaptionButtons(Form window, Control header)
    {
        Button minimize = CaptionButton(header, "Свернуть");
        Button maximize = CaptionButton(header, "Развернуть");
        Button close = CaptionButton(header, "Закрыть");
        Require(minimize.Right <= maximize.Left && maximize.Right <= close.Left,
            "Caption actions should be placed in order without overlapping.");

        bool topMost = window.TopMost;
        Point cursor = Cursor.Position;
        try
        {
            window.TopMost = true;
            window.BringToFront();
            window.Activate();
            Application.DoEvents();

            ClickCaptionAtScreenPoint(window, maximize, FormWindowState.Maximized);
            Require(maximize.AccessibleName == "Восстановить", "The maximized caption action should expose Restore.");
            Rectangle workArea = Screen.FromControl(window).WorkingArea;
            workArea.Inflate(2, 2);
            Rectangle clientOnScreen = window.RectangleToScreen(window.ClientRectangle);
            Require(workArea.Contains(clientOnScreen), "The maximized unread client " + clientOnScreen +
                " should stay within the monitor working area " + workArea + ".");

            Thread.Sleep(SystemInformation.DoubleClickTime);
            ClickCaptionAtScreenPoint(window, maximize, FormWindowState.Normal);
            Require(maximize.AccessibleName == "Развернуть", "The restored caption action should expose Maximize.");
            ClickCaptionAtScreenPoint(window, minimize, FormWindowState.Minimized);
        }
        finally
        {
            window.WindowState = FormWindowState.Normal;
            window.TopMost = topMost;
            Cursor.Position = cursor;
            Application.DoEvents();
        }
    }

    private static void ClickCaptionAtScreenPoint(Form window, Button button, FormWindowState expected)
    {
        Point center = button.PointToScreen(new Point(button.Width / 2, button.Height / 2));
        string name = button.AccessibleName;
        Require(SetCursorPos(center.X, center.Y) && Cursor.Position == center && WindowFromPoint(center) == button.Handle,
            "The caption action " + name + " must own the visible mouse target at " + center + ".");

        const uint mouse = 0;
        const uint leftDown = 0x0002;
        const uint leftUp = 0x0004;
        var click = new[]
        {
            new MouseInputRecord { Type = mouse, Mouse = new NativeMouseInput { Flags = leftDown } },
            new MouseInputRecord { Type = mouse, Mouse = new NativeMouseInput { Flags = leftUp } }
        };
        Require(SendInput((uint)click.Length, click, Marshal.SizeOf(typeof(MouseInputRecord))) == click.Length,
            "Windows did not queue the caption mouse input for " + name + ".");

        var wait = Stopwatch.StartNew();
        do
        {
            Application.DoEvents();
            if (window.WindowState == expected)
                return;
            Thread.Sleep(10);
        } while (wait.ElapsedMilliseconds < 3000);

        Require(window.WindowState == expected, "Clicking the visible caption action " + name +
            " should set the window state to " + expected + ", got " + window.WindowState + ".");
    }

    private static Control CheckHeader(Form window, Color expected)
    {
        Label title = FindControls(window).OfType<Label>().Single(label => label.Text == window.Text && label.Visible);
        Require(title.Left >= 0 && title.Height > 0 && title.Right <= title.Parent.ClientSize.Width,
            "The client title should be visible inside its header.");
        AssertColor(expected, title.Parent.BackColor, "Unread list caption");
        return title.Parent;
    }

    private static Button CaptionButton(Control header, string accessibleName)
    {
        Button button = FindControls(header).OfType<Button>().Single(control => control.AccessibleName == accessibleName);
        Require(button.Visible && button.Enabled && header.ClientRectangle.Contains(button.Bounds),
            "A caption action should be visible and clickable.");
        return button;
    }

    private static void CheckMinimumSize(Form window, DataGridView grid, Button open, Button close)
    {
        window.Size = window.MinimumSize;
        Application.DoEvents();
        Require(grid.RowCount == 3 && grid.Columns.Cast<DataGridViewColumn>().Count(column => column.Visible) == 6 &&
            grid.Columns.Cast<DataGridViewColumn>().Where(column => column.Visible).All(column =>
                grid.GetColumnDisplayRectangle(column.Index, true).Width == column.Width),
            "All columns should remain visible at minimum window width.");
        Rectangle row = grid.GetRowDisplayRectangle(2, true);
        Require(row.Height > 0 && row.Bottom <= grid.ClientSize.Height,
            "The table should still display fixture rows at minimum window height.");
        Require(open.Visible && close.Visible && open.Parent.ClientRectangle.Contains(open.Bounds) &&
            close.Parent.ClientRectangle.Contains(close.Bounds) && !open.Bounds.IntersectsWith(close.Bounds),
            "Both actions should fit at minimum window size.");
    }

    private static void AssertRoundedPrimaryButton(NikaSSettingsButton button)
    {
        using (var paint = new Bitmap(button.Width, button.Height))
        {
            button.DrawToBitmap(paint, new Rectangle(Point.Empty, paint.Size));
            AssertColor(button.Parent.BackColor, paint.GetPixel(0, 0), "Rounded primary button corner");
            Require(paint.GetPixel(button.Width / 2, 5).ToArgb() != button.Parent.BackColor.ToArgb(),
                "The rounded primary action should have a visible fill.");
        }
    }

    private static MailPreview Preview(string id, string sender, string subject, string folder,
        int hour, int minute, TickerImportance priority)
    {
        return new MailPreview
        {
            EntryId = id,
            StoreId = "fixture",
            Sender = sender,
            Subject = subject,
            FolderName = folder,
            Received = new DateTime(2026, 12, 10, hour, minute, 0),
            Importance = priority
        };
    }

    private static void CaptureUnreadScreenshots(string directory, MailPreview[] messages)
    {
        Directory.CreateDirectory(directory);
        Assembly build = Assembly.LoadFrom(Path.GetFullPath("OfficeMailTicker.exe"));
        Type windowType = build.GetType(typeof(UnreadWindow).FullName, true);
        Type themeType = build.GetType(typeof(TickerTheme).FullName, true);
        Type mailType = build.GetType(typeof(MailPreview).FullName, true);
        ConstructorInfo constructor = windowType.GetConstructors(InstanceFields).Single();
        MethodInfo setMessages = windowType.GetMethod("SetMessages", InstanceFields);
        Array fixture = CopyFixture(mailType, messages);
        using (Stream iconResource = build.GetManifestResourceStream("OutlookMailTicker.Ticker.ico"))
        using (var icon = new Icon(iconResource, new Size(32, 32)))
        {
            foreach (bool dark in new[] { false, true })
            {
                using (var window = (Form)constructor.Invoke(new[] { (object)false, Enum.Parse(themeType, "NikaS"), null, dark }))
                {
                    window.Icon = icon;
                    setMessages.Invoke(window, new object[] { fixture, null });
                    window.Show();
                    Application.DoEvents();
                    Control header = CheckHeader(window, dark ? DarkHeaderColor : LightHeaderColor);
                    CaptureUnreadWindow(window, header.BackColor, dark ? DarkColors.Surface : NikaSColors.Surface,
                        Path.Combine(directory, dark ? "Unread-Mail-Dark.png" : "Unread-Mail-Light.png"));
                }
            }
        }
    }

    private static Array CopyFixture(Type mailType, MailPreview[] messages)
    {
        Array fixture = Array.CreateInstance(mailType, messages.Length);
        for (int index = 0; index < messages.Length; index++)
        {
            object copy = Activator.CreateInstance(mailType, true);
            foreach (FieldInfo field in typeof(MailPreview).GetFields(InstanceFields))
            {
                FieldInfo target = mailType.GetField(field.Name, InstanceFields);
                object value = field.GetValue(messages[index]);
                target.SetValue(copy, field.FieldType.IsEnum ? Enum.ToObject(target.FieldType, Convert.ToInt32(value)) : value);
            }
            fixture.SetValue(copy, index);
        }
        return fixture;
    }

    private static void CaptureUnreadWindow(Form window, Color header, Color surface, string path)
    {
        window.Refresh();
        using (var bitmap = new Bitmap(window.Width, window.Height, PixelFormat.Format24bppRgb))
        {
            const uint renderFullContent = 2;
            bool captured;
            using (Graphics graphics = Graphics.FromImage(bitmap))
            {
                IntPtr device = graphics.GetHdc();
                try { captured = PrintWindow(window.Handle, device, renderFullContent); }
                finally { graphics.ReleaseHdc(device); }
            }
            if (!captured || !ContainsContent(bitmap, header, surface))
                window.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
            Require(ContainsContent(bitmap, header, surface), "The screenshot must include the painted caption and list.");
            bitmap.Save(path, ImageFormat.Png);
        }
    }

    private static bool ContainsContent(Bitmap bitmap, Color header, Color surface)
    {
        int headerArgb = header.ToArgb();
        int surfaceArgb = surface.ToArgb();
        int headerPixels = 0;
        int surfacePixels = 0;
        for (int y = 10; y < bitmap.Height - 10; y += 6)
            for (int x = 10; x < bitmap.Width - 10; x += 6)
            {
                int pixel = bitmap.GetPixel(x, y).ToArgb();
                if (pixel == headerArgb)
                    headerPixels++;
                if (pixel == surfaceArgb)
                    surfacePixels++;
            }
        return headerPixels > 40 && surfacePixels > 40;
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PrintWindow(IntPtr window, IntPtr device, uint flags);

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeMouseInput
    {
        internal int X;
        internal int Y;
        internal uint Data;
        internal uint Flags;
        internal uint Time;
        internal UIntPtr ExtraInfo;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MouseInputRecord
    {
        internal uint Type;
        internal NativeMouseInput Mouse;
    }

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern bool SetCursorPos(int x, int y);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern IntPtr WindowFromPoint(Point point);

    [DllImport("user32.dll", ExactSpelling = true)]
    private static extern uint SendInput(uint count, [In] MouseInputRecord[] input, int size);

    private static T GetField<T>(UnreadWindow window, string name)
    {
        return (T)typeof(UnreadWindow).GetField(name, InstanceFields).GetValue(window);
    }

    private static IEnumerable<Control> FindControls(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (Control descendant in FindControls(child))
                yield return descendant;
        }
    }

    private static void AssertColor(Color expected, Color actual, string label)
    {
        Require(expected.ToArgb() == actual.ToArgb(), label + " uses an unexpected color.");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
