using System;
using System.Drawing;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class ExperimentalConversationTests
{
    internal static void Run()
    {
        Require(!ExperimentalConversation.Allows(null) && !ExperimentalConversation.Allows("") &&
            !ExperimentalConversation.Allows("0") && !ExperimentalConversation.Allows("true") &&
            ExperimentalConversation.Allows("1"), "Only explicit 1 enables the experiment.");
        string previous = Environment.GetEnvironmentVariable(ExperimentalConversation.Variable);
        try
        {
            foreach (bool enabled in new[] { false, true })
            {
                Environment.SetEnvironmentVariable(ExperimentalConversation.Variable, enabled ? "1" : "0");
                Require(ExperimentalConversation.IsEnabled == enabled, "Process opt-in must be explicit.");
                using (var unread = new UnreadWindow(false, TickerTheme.NikaS, null))
                using (var font = new Font("Segoe UI", 11f))
                using (var settings = new TickerSettingsDialog(new TickerOptions(), 20, false, null, font))
                {
                    unread.Show();
                    var button = Descendants(unread).OfType<Button>().Single(b => b.Text == "Показать в дереве переписки");
                    Require(button.Visible == enabled, "Unread conversation action must be hidden unless opted in.");
                    settings.Show();
                    var tabs = settings.Controls.OfType<TabControl>().Single();
                    tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(p => p.Text == "Outlook");
                    Application.DoEvents();
                    var install = Descendants(settings).OfType<Button>().Single(b => b.Text == "Установить «Дерево переписки»");
                    var remove = Descendants(settings).OfType<Button>().Single(b => b.Text == "Удалить «Дерево переписки»");
                    Require(install.Visible == enabled && install.Enabled == enabled && remove.Visible && remove.Enabled,
                        "Installation is experimental; removal must stay available in normal mode.");
                    tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(p => p.Text == "Письма");
                    Application.DoEvents();
                    var order = Descendants(settings).OfType<ListBox>().Single(b => b.AccessibleName == "Порядок полей в дереве переписки");
                    Require(order.Visible == enabled, "Conversation field ordering must be hidden in normal mode.");
                }
            }
            Environment.SetEnvironmentVariable(ExperimentalConversation.Variable, "0");
            bool rejected = false;
            try { OutlookAddinInstaller.Install("nonexistent.exe"); }
            catch (InvalidOperationException) { rejected = true; }
            Require(rejected, "Direct add-in installation must reject normal mode before touching files or registry.");
        }
        finally { Environment.SetEnvironmentVariable(ExperimentalConversation.Variable, previous); }
    }

    private static IEnumerable<Control> Descendants(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (Control nested in Descendants(child))
                yield return nested;
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
