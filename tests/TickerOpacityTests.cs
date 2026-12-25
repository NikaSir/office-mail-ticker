using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class TickerOpacityTests
{
    private const BindingFlags PrivateInstance = BindingFlags.Instance | BindingFlags.NonPublic;
    private const int Transparency = 60;
    private const int PanelAlpha = 102;
    private const string EmptyCaption = "Нет писем по фильтру";

    internal static void Run()
    {
        using (var window = TickerWindow.Create(false, new TickerOptions()))
        {
            SetFixtureSizeAndTransparency(window);
            foreach (TickerTheme theme in new[] { TickerTheme.NikaS, TickerTheme.Classic })
            {
                window.ApplyOptions(new TickerOptions { Theme = theme });
                CheckRibbon(window, 760);
                CheckRibbon(window, 225);
            }
            CheckColorMode(window);
            CheckStatusContrast(window);
        }
        CheckRibbonPreview();

        string directory = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(directory))
            CaptureBuiltRibbon(directory);
    }

    private static void CheckColorMode(TickerWindow window)
    {
        window.SetMessages(new MailPreview[0]);
        window.ApplyOptions(new TickerOptions { ColorMode = TickerColorMode.Dark });
        using (var frame = RenderFrame(window))
        {
            RequireAlpha(frame, 0, 0, PanelAlpha, "Dark ribbon");
            if (frame.GetPixel(0, 0).GetBrightness() >= 0.3f)
                throw new InvalidOperationException("The dark theme should make the default ribbon background dark.");
        }

        window.ApplyOptions(new TickerOptions { ColorMode = TickerColorMode.Light });
        using (var frame = RenderFrame(window))
        {
            RequireAlpha(frame, 0, 0, PanelAlpha, "Light ribbon");
            if (frame.GetPixel(0, 0).GetBrightness() <= 0.8f)
                throw new InvalidOperationException("The light theme should restore the light ribbon background.");
        }
    }

    private static void CheckRibbon(TickerWindow window, int width)
    {
        window.Width = width;
        window.SetMessages(new MailPreview[0]);
        window.SetEmptyCaption(null);
        using (var frame = RenderFrame(window))
        {
            for (int x = 0; x < frame.Width; x++)
                RequireAlpha(frame, x, frame.Height / 2, PanelAlpha, "Empty ribbon at x=" + x);
            RequireAlpha(frame, 0, 0, PanelAlpha, "Square top-left corner");
            RequireAlpha(frame, frame.Width - 1, frame.Height - 1, PanelAlpha, "Square bottom-right corner");
        }

        window.SetEmptyCaption(EmptyCaption);
        using (var frame = RenderFrame(window))
        {
            RequireAlpha(frame, 20, 5, PanelAlpha, "Background above the empty status");
            RequireAlpha(frame, frame.Width - 6, frame.Height / 2, PanelAlpha, "Right resize area");
        }

        var message = new MailPreview
        {
            EntryId = "one", StoreId = "store", Sender = "Ирина", Subject = new string('Ш', 180)
        };
        window.SetMessages(new[] { message });
        window.SetMailStale(true);
        using (var frame = RenderFrame(window))
        {
            int y = frame.Height / 2;
            if (frame.GetPixel(0, y).A <= PanelAlpha || frame.GetPixel(frame.Width - 1, y).A <= PanelAlpha)
                throw new InvalidOperationException("The mail card should scroll all the way to both window edges.");
        }
        if (window.Leading != message || !window.AccessibleDescription.Contains("Непрочитанных писем: 1") ||
            !window.AccessibleDescription.Contains("устарели"))
            throw new InvalidOperationException("The card, accessible count and stale status should remain available.");
        window.SetMailStale(false);
    }

    private static void CheckStatusContrast(TickerWindow window)
    {
        SetFixtureSizeAndTransparency(window, 90);
        window.SetMessages(new MailPreview[0]);
        window.SetEmptyCaption(EmptyCaption);
        Color[] panels = { Color.FromArgb(32, 32, 32), Color.FromArgb(118, 118, 118) };
        Color[] inks = { Color.White, Color.Black };
        int inset = (int)typeof(TickerWindow).GetProperty("EdgeInset", PrivateInstance).GetValue(window, null);
        int leftPadding = inset - Math.Max(1, inset / 7);
        for (int index = 0; index < panels.Length; index++)
        {
            window.ApplyOptions(new TickerOptions { PanelColor = panels[index] });
            bool highContrast = SystemInformation.HighContrast;
            Color expectedBackground = highContrast ? SystemColors.Window : panels[index];
            Color expectedInk = highContrast ? SystemColors.WindowText : inks[index];
            using (var frame = RenderFrame(window))
            {
                int y = frame.Height / 2;
                RequireAlpha(frame, 0, y, 26, "Ribbon beside the status at 90% transparency");
                if (frame.GetPixel(leftPadding, y).ToArgb() != expectedBackground.ToArgb())
                    throw new InvalidOperationException("The status should have an opaque backing independent of the desktop.");
            }
            var ink = (SolidBrush)typeof(TickerWindow).GetField("captionInk", PrivateInstance).GetValue(window);
            if (ink.Color.ToArgb() != expectedInk.ToArgb())
                throw new InvalidOperationException("The status should select readable ink for the opaque backing.");
        }
    }

    private static void CheckRibbonPreview()
    {
        foreach (TickerTheme theme in new[] { TickerTheme.NikaS, TickerTheme.Classic })
        {
            var options = new TickerOptions { Theme = theme, ColorMode = TickerColorMode.Light, PanelColor = Color.Red };
            using (var font = new Font("Segoe UI", 11f))
            using (var dialog = new TickerSettingsDialog(options, 0, true, null, font))
            {
                dialog.Show();
                var tabs = dialog.Controls.OfType<TabControl>().Single();
                tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Отображение писем");
                var sample = (Panel)typeof(TickerSettingsDialog).GetField("sample", PrivateInstance).GetValue(dialog);
                var transparency = (NumericUpDown)typeof(TickerSettingsDialog).GetField("transparency", PrivateInstance).GetValue(dialog);
                using (var preview = new Bitmap(sample.Width, sample.Height))
                {
                    var bounds = new Rectangle(Point.Empty, preview.Size);
                    sample.DrawToBitmap(preview, bounds);
                    if (preview.GetPixel(0, 0).ToArgb() != Color.Red.ToArgb())
                        throw new InvalidOperationException("The opaque preview should show the selected ribbon color.");

                    transparency.Value = 10;
                    sample.DrawToBitmap(preview, bounds);
                    Color checkerBackground = SystemInformation.HighContrast ? SystemColors.Window : NikaSColors.Surface;
                    Color actual = preview.GetPixel(0, 0);
                    RequireBlendedChannel(actual.R, Color.Red.R, checkerBackground.R);
                    RequireBlendedChannel(actual.G, Color.Red.G, checkerBackground.G);
                    RequireBlendedChannel(actual.B, Color.Red.B, checkerBackground.B);
                }
            }
        }
    }

    private static void RequireBlendedChannel(int actual, int ribbon, int backdrop)
    {
        int expected = (26 * ribbon + 229 * backdrop + 127) / 255;
        if (Math.Abs(expected - actual) > 1)
            throw new InvalidOperationException("The preview should blend the selected ribbon color at the draft transparency.");
    }

    private static void SetFixtureSizeAndTransparency(Form window, int transparency = Transparency)
    {
        window.Width = 760;
        // Avoid ChangeTransparency here because it writes the user's saved layout.
        object layout = window.GetType().GetField("layout", PrivateInstance).GetValue(window);
        layout.GetType().GetField("Transparency", PrivateInstance).SetValue(layout, transparency);
    }

    private static Bitmap RenderFrame(Form window)
    {
        var bitmap = new Bitmap(window.ClientSize.Width, window.ClientSize.Height, PixelFormat.Format32bppPArgb);
        try
        {
            using (var graphics = Graphics.FromImage(bitmap))
                window.GetType().GetMethod("DrawFrame", PrivateInstance).Invoke(window, new object[] { graphics, true });
            return bitmap;
        }
        catch
        {
            bitmap.Dispose();
            throw;
        }
    }

    private static void RequireAlpha(Bitmap frame, int x, int y, int expected, string label)
    {
        int actual = frame.GetPixel(x, y).A;
        if (actual != expected)
            throw new InvalidOperationException(label + " expected alpha " + expected + ", got " + actual + ".");
    }

    private static void CaptureBuiltRibbon(string directory)
    {
        Directory.CreateDirectory(directory);
        Assembly build = Assembly.LoadFrom(Path.GetFullPath("OfficeMailTicker.exe"));
        Type windowType = build.GetType(typeof(TickerWindow).FullName, true);
        Type optionsType = build.GetType(typeof(TickerOptions).FullName, true);
        Type messageType = build.GetType(typeof(MailPreview).FullName, true);
        object options = Activator.CreateInstance(optionsType, true);
        var create = windowType.GetMethod("Create", BindingFlags.Static | BindingFlags.NonPublic);
        using (var window = (Form)create.Invoke(null, new[] { (object)false, options }))
        {
            SetFixtureSizeAndTransparency(window);
            object message = Activator.CreateInstance(messageType, true);
            SetFixtureMailField(message, "EntryId", "sample");
            SetFixtureMailField(message, "StoreId", "demo");
            SetFixtureMailField(message, "Sender", "Ирина Соколова");
            SetFixtureMailField(message, "Subject", "Материалы к совещанию");
            SetFixtureMailField(message, "Received", DateTime.Today.AddHours(11).AddMinutes(58));
            SetFixtureMailField(message, "SizeBytes", 796365);
            Array messages = Array.CreateInstance(messageType, 1);
            messages.SetValue(message, 0);
            windowType.GetMethod("SetMessages", PrivateInstance).Invoke(window, new object[] { messages });
            using (var frame = RenderFrame(window))
            using (var image = new Bitmap(frame.Width + 24, frame.Height + 24))
            {
                using (var graphics = Graphics.FromImage(image))
                using (var grid = new SolidBrush(Color.FromArgb(130, 153, 170)))
                {
                    graphics.Clear(Color.FromArgb(218, 228, 235));
                    for (int y = 0; y < image.Height; y += 14)
                        for (int x = y / 14 % 2 * 14; x < image.Width; x += 28)
                            graphics.FillRectangle(grid, x, y, 14, 14);
                    graphics.DrawImageUnscaled(frame, 12, 12);
                }
                image.Save(Path.Combine(directory, "Ticker-Ribbon-Opacity.png"), ImageFormat.Png);
            }
        }
    }
    private static void SetFixtureMailField(object mail, string name, object value)
    {
        mail.GetType().GetField(name, PrivateInstance).SetValue(mail, value);
    }

}
