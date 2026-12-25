using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class SettingsLoadRegressionTests
{
    private static readonly TickerImportance[] ImportanceLevels =
        { TickerImportance.High, TickerImportance.Normal, TickerImportance.Low };
    private static readonly string[] ImportanceLabels = { "высокая", "нормальная", "низкая" };
    private static readonly Color[] PreviewBackgrounds =
        { Color.FromArgb(0xFD, 0xEB, 0xE8), Color.FromArgb(0xE9, 0xF5, 0xF1), Color.FromArgb(0xE7, 0xF0, 0xFC) };
    private static readonly Color[] PreviewStripes =
        { Color.FromArgb(0xC6, 0x43, 0x39), Color.FromArgb(0x20, 0x7C, 0x76), Color.FromArgb(0x32, 0x73, 0xB9) };

    internal static void Run()
    {
        string localData = Path.Combine(Path.GetTempPath(), "ticker-settings-" + Guid.NewGuid().ToString("N"));
        string settingsDirectory = Path.Combine(localData, "OutlookMailTicker");
        string path = Path.Combine(settingsDirectory, "options.txt");
        Directory.CreateDirectory(localData);
        try
        {
            ExpectFailure(null);
            ExpectFailure(Path.Combine(localData, "missing-local-data", "OutlookMailTicker", "options.txt"));
            ExpectDefaults(path);
            Directory.CreateDirectory(settingsDirectory);
            ExpectDefaults(path);

            const string legacy = "user@-host.example";
            string exclusion = "ExcludedFolder=" + Encode("entry") + "|" + Encode("store") + "|";
            File.WriteAllLines(path, new[]
            {
                "LaunchOutlook=False",
                "KeepOutlookRunning=False",
                "Folder=" + Encode("old allow-list"),
                exclusion,
                exclusion,
                "ExcludedSender=" + Encode(legacy)
            });
            TickerOptions options;
            Exception error;
            Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
                "Legacy settings should load successfully.");
            Require(!options.LaunchOutlook && !options.KeepOutlookRunning,
                "The user's Outlook launch options should be retained.");
            Require(options.IncludeMeetingInvitations && options.PlayNewMailSound && options.NewMailSoundChoice == MailNotificationSound.DefaultAlias &&
                options.NewMailSoundPath == "", "An older settings file should use the default Windows mail sound.");
            Require(options.ExcludedFolders.Length == 1 && options.ExcludedFolders[0].EntryId == "entry" &&
                options.ExcludedFolders[0].StoreId == "store" && options.ExcludedFolders[0].Name == "",
                "Old folder allow-lists should be ignored and duplicate exclusions should be removed.");
            Require(options.ExcludedSenderAddresses.Length == 1 && options.ExcludedSenderAddresses[0] == legacy,
                "An address accepted by an older version should stay excluded.");

            using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                ExpectFailure(path);

            CheckMessageWindowSettings(path);
            CheckThemeSettings(path);
            CheckCardAppearance(path);
            CheckPriorityCardAppearance(path);
            CheckInvalidCardAppearance(path);
            CheckTwoScreenPlacementDialog();
            CheckColorModeDialog(path);
            CheckMailAgeDialog();
            CheckMailSoundDialog(path);
            CheckUnreadColumnSettings(path);
            CheckConversationFieldSettings(path);
            CheckFolderExclusionsLayout();
            CheckOutlookReopenLayout();

            foreach (string malformed in new[]
            {
                "ExcludedFolder",
                "ExcludedFolder=" + Encode("entry") + "||" + Encode("Inbox"),
                exclusion + "*",
                "ExcludedSender",
                "ExcludedSender=" + Encode("not an address"),
                "ExcludedSender=" + Convert.ToBase64String(new byte[] { 0xff })
            })
            {
                File.WriteAllLines(path, new[] { "LaunchOutlook=False", malformed });
                ExpectFailure(path);
            }
            File.WriteAllText(path, "");
            ExpectFailure(path);
        }
        finally
        {
            Directory.Delete(localData, true);
        }
    }

    private static void CheckUnreadColumnSettings(string path)
    {
        int[] defaults = { 0, 1, 2, 3, 4, 5 };
        TickerOptions current;
        Exception error;
        File.WriteAllLines(path, new[] { "View=Compact" });
        Require(TickerOptions.TryLoadFromPath(path, out current, out error) &&
            current.UnreadColumnOrder.SequenceEqual(defaults),
            "Settings from before column ordering should load the default order.");

        int[] originalOrder = { 3, 2, 0, 1, 4, 5 };
        File.WriteAllLines(path, new[] { "UnreadColumnOrder=Path,Unknown,Folder,Path,Sender," });
        Require(TickerOptions.TryLoadFromPath(path, out current, out error) &&
            current.UnreadColumnOrder.SequenceEqual(originalOrder),
            "Duplicate and unknown columns should be discarded and missing columns appended.");
        using (var font = new Font("Segoe UI", 11f))
        {
            foreach (bool saveChanges in new[] { false, true })
            using (var dialog = new TickerSettingsDialog(current, 20, true, null, font))
            {
                dialog.Show();
                var tabs = dialog.Controls.OfType<TabControl>().Single();
                var mail = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Письма");
                tabs.SelectedTab = mail;
                Control[] controls = FindControls(mail).ToArray();
                var list = controls.OfType<ListBox>()
                    .Single(item => item.AccessibleName == "Порядок столбцов списка непрочитанных");
                var up = controls.OfType<Button>().Single(button => button.AccessibleName == "Переместить столбец выше");
                var down = controls.OfType<Button>().Single(button => button.AccessibleName == "Переместить столбец ниже");
                mail.ScrollControlIntoView(list);
                Application.DoEvents();
                Require(list.Items.Cast<string>().SequenceEqual(originalOrder.Select(i => TickerOptions.UnreadColumnLabels[i])) &&
                    up.Text == "↑" && down.Text == "↓" && !up.Enabled && down.Enabled,
                    "Arrow buttons should preserve the saved columns and constrain movement.");
                down.PerformClick();
                Require(list.SelectedIndex == 1 && (string)list.SelectedItem == "Путь" && up.Enabled,
                    "Moving a column should retain selection and update the order.");

                if (saveChanges)
                {
                    dialog.AcceptButton.PerformClick();
                    int[] movedOrder = { 2, 3, 0, 1, 4, 5 };
                    Require(dialog.Result != null && dialog.Result.UnreadColumnOrder.SequenceEqual(movedOrder) &&
                        current.UnreadColumnOrder.SequenceEqual(originalOrder),
                        "Save should return the reordered settings without mutating the original.");
                    File.WriteAllLines(path, dialog.Result.Serialize());
                    TickerOptions reloaded;
                    Require(TickerOptions.TryLoadFromPath(path, out reloaded, out error) &&
                        reloaded.UnreadColumnOrder.SequenceEqual(movedOrder),
                        "The column order should survive saving and reloading.");
                }
                else
                {
                    up.PerformClick();
                    Require(list.SelectedIndex == 0 && (string)list.SelectedItem == "Путь" && !up.Enabled,
                        "The up button should return the selected column to the first position.");
                    var reset = FindControls(dialog).OfType<Button>().Single(button => button.Text == "Сбросить…");
                    reset.ContextMenuStrip.Items[0].PerformClick();
                    Require(list.Items.Cast<string>().SequenceEqual(TickerOptions.UnreadColumnLabels),
                        "Resetting the mail tab should restore the default order in the draft.");
                    dialog.CancelButton.PerformClick();
                    Require(dialog.Result == null && current.UnreadColumnOrder.SequenceEqual(originalOrder),
                        "Cancel should leave the live column order unchanged after edits and reset.");
                }
            }
        }
    }

    private static void CheckConversationFieldSettings(string path)
    {
        ConversationField[] defaults = { ConversationField.Sender, ConversationField.Received, ConversationField.Subject };
        TickerOptions current;
        Exception error;
        File.WriteAllLines(path, new[] { "View=Compact" });
        Require(TickerOptions.TryLoadFromPath(path, out current, out error) &&
            current.ConversationFieldOrder.SequenceEqual(defaults),
            "Older settings should preserve the original conversation field order.");

        ConversationField[] original = { ConversationField.Subject, ConversationField.Sender, ConversationField.Received };
        File.WriteAllLines(path, new[] { "ConversationFieldOrder=Subject,Unknown,Subject,2,Folder," });
        Require(TickerOptions.TryLoadFromPath(path, out current, out error) &&
            current.ConversationFieldOrder.SequenceEqual(original),
            "Saved order should discard unknown fields and duplicates and append missing fields.");
        var returnedOrder = current.ConversationFieldOrder;
        returnedOrder[0] = ConversationField.Received;
        Require(current.ConversationFieldOrder.SequenceEqual(original),
            "Changing a returned order should not mutate settings.");

        using (var font = new Font("Segoe UI", 11f))
        {
            foreach (bool saveChanges in new[] { false, true })
            using (var dialog = new TickerSettingsDialog(current, 20, true, null, font))
            {
                dialog.Show();
                var tabs = dialog.Controls.OfType<TabControl>().Single();
                var mail = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Письма");
                tabs.SelectedTab = mail;
                Control[] controls = FindControls(mail).ToArray();
                var list = controls.OfType<ListBox>()
                    .Single(item => item.AccessibleName == "Порядок полей в дереве переписки");
                var up = controls.OfType<Button>().Single(button => button.AccessibleName == "Переместить поле выше");
                var down = controls.OfType<Button>().Single(button => button.AccessibleName == "Переместить поле ниже");
                mail.ScrollControlIntoView(list);
                Application.DoEvents();
                Require(list.Items.Cast<string>().SequenceEqual(new[] { "Тема", "Отправитель", "Дата и время" }) &&
                    up.Text == "↑" && down.Text == "↓" && !up.Enabled && down.Enabled &&
                    controls.OfType<Label>().Any(label => label.Text == "Папка отображается последней."),
                    "Field order editor should open with the saved order and explain the final folder field.");
                down.PerformClick();
                Require(list.SelectedIndex == 1 && (string)list.SelectedItem == "Тема" && up.Enabled,
                    "Moving a conversation field should retain selection and update the order.");

                if (!saveChanges)
                {
                    CheckMailOrderLayout(dialog, mail, controls, list);
                    var reset = FindControls(dialog).OfType<Button>().Single(button => button.Text == "Сбросить…");
                    reset.ContextMenuStrip.Items[0].PerformClick();
                    Require(list.Items.Cast<string>().SequenceEqual(TickerOptions.ConversationFieldLabels),
                        "Resetting the mail tab should restore defaults in the settings draft.");
                    dialog.CancelButton.PerformClick();
                    Require(dialog.Result == null && current.ConversationFieldOrder.SequenceEqual(original),
                        "Cancel should preserve the conversation order after edits and reset.");
                    continue;
                }

                dialog.AcceptButton.PerformClick();
                ConversationField[] moved = { ConversationField.Sender, ConversationField.Subject, ConversationField.Received };
                Require(dialog.Result != null && dialog.Result.ConversationFieldOrder.SequenceEqual(moved) &&
                    current.ConversationFieldOrder.SequenceEqual(original) &&
                    dialog.Result.UnreadColumnOrder.SequenceEqual(current.UnreadColumnOrder),
                    "Save should return the field order without changing the source settings or unread columns.");
                File.WriteAllLines(path, dialog.Result.Serialize());
                TickerOptions reloaded;
                Require(TickerOptions.TryLoadFromPath(path, out reloaded, out error) &&
                    reloaded.ConversationFieldOrder.SequenceEqual(moved),
                    "The conversation field order should survive saving and reloading.");
            }
        }
    }

    private static void CheckMailOrderLayout(TickerSettingsDialog dialog, TabPage mail, Control[] controls,
        ListBox fields)
    {
        var columns = controls.OfType<ListBox>()
            .Single(item => item.AccessibleName == "Порядок столбцов списка непрочитанных");
        var down = controls.OfType<Button>().Single(button => button.AccessibleName == "Переместить поле ниже");
        Rectangle first = columns.RectangleToScreen(columns.ClientRectangle);
        Rectangle second = fields.RectangleToScreen(fields.ClientRectangle);
        Require(first.Top == second.Top && first.Right < second.Left,
            "The two order editors should have top-aligned lists at the normal window width.");

        int width = dialog.Width;
        dialog.Width = dialog.MinimumSize.Width;
        Application.DoEvents();
        mail.ScrollControlIntoView(fields.Parent);
        Application.DoEvents();
        first = columns.RectangleToScreen(columns.ClientRectangle);
        second = fields.RectangleToScreen(fields.ClientRectangle);
        Rectangle viewport = mail.RectangleToScreen(mail.ClientRectangle);
        Rectangle arrow = down.RectangleToScreen(down.ClientRectangle);
        var save = (Control)dialog.AcceptButton;
        Require(first.Left == second.Left && first.Bottom < second.Top &&
            viewport.Contains(second) && viewport.Contains(arrow) && arrow.Right <= viewport.Right &&
            arrow.Bottom < save.PointToScreen(Point.Empty).Y && !mail.HorizontalScroll.Visible,
            "At the minimum width both panels should stack and their controls should scroll above the pinned footer.");
        down.PerformClick();
        Require(fields.SelectedIndex == fields.Items.Count - 1 && !down.Enabled,
            "The narrow layout should keep the selected field movable up to the last row.");

        dialog.Width = width;
        Application.DoEvents();
        first = columns.RectangleToScreen(columns.ClientRectangle);
        second = fields.RectangleToScreen(fields.ClientRectangle);
        Require(first.Top == second.Top && first.Right < second.Left && !down.Enabled &&
            (string)fields.SelectedItem == "Тема" && (string)fields.Items[fields.Items.Count - 1] == "Тема",
            "Restoring the wide layout should keep the draft, selection and boundary state.");
    }

    private static void CheckMessageWindowSettings(string path)
    {
        TickerOptions options;
        Exception error;
        File.WriteAllLines(path, new[] { "LaunchOutlook=False" });
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.MessageWindow == MessageWindowMode.AsIs,
            "Legacy settings default to as-is message windows.");
        File.WriteAllLines(path, new[] { "MessageWindow=Maximized" });
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.MessageWindow == MessageWindowMode.Maximized &&
            options.Copy().MessageWindow == MessageWindowMode.Maximized, "Maximized window preference is independent and survives a draft copy.");
        File.WriteAllLines(path, options.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.MessageWindow == MessageWindowMode.Maximized,
            "Window preference round-trips through saved configuration.");
        File.WriteAllLines(path, new[] { "MessageWindow=invalid" });
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.MessageWindow == MessageWindowMode.AsIs,
            "Unknown message window state safely falls back.");
    }

    private static void CheckThemeSettings(string path)
    {
        Color classicPanel = Color.FromArgb(0x20, 0x30, 0x40);
        Color nikasPanel = Color.FromArgb(0xfd, 0xfa, 0xef);
        File.WriteAllLines(path, new[] { "PaletteVersion=2", "PanelColor=203040", "Theme=invalid" });
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.Theme == TickerTheme.NikaS &&
            options.PanelColor.ToArgb() == NikaSColors.Surface.ToArgb(),
            "Settings from before the theme picker and unknown themes should use the NikaS default palette.");

        TickerOptions edit = options.Copy();
        edit.PanelColor = nikasPanel;
        edit.Theme = TickerTheme.Classic;
        Require(edit.PanelColor.ToArgb() == classicPanel.ToArgb() &&
            options.PanelColor.ToArgb() == NikaSColors.Surface.ToArgb(),
            "Theme changes in a draft should preserve the other palette and leave active settings untouched.");

        File.WriteAllLines(path, edit.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && options.Theme == TickerTheme.Classic &&
            options.PanelColor.ToArgb() == classicPanel.ToArgb(),
            "Classic and its custom colors should survive a save and reload.");

        options.Theme = TickerTheme.NikaS;
        Require(options.PanelColor.ToArgb() == nikasPanel.ToArgb(),
            "Switching back to NikaS should restore its independent palette.");
    }

    private static void CheckCardAppearance(string path)
    {
        Color classicMetadata = Color.FromArgb(0x20, 0x30, 0x40);
        Color nikasMetadata = Color.FromArgb(0x40, 0x30, 0x20);
        File.WriteAllLines(path, new[]
        {
            "Theme=Classic", "PaletteVersion=2", "FontFamily=" + Encode("Arial"), "FontSize=20",
            "MetadataColor=203040", "NikaSMetadataColor=403020"
        });
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
            "Legacy typography settings should load successfully.");

        var metadata = new[] { MailMarquee.Role.Received, MailMarquee.Role.Size, MailMarquee.Role.Recipient };
        var roles = (MailMarquee.Role[])Enum.GetValues(typeof(MailMarquee.Role));
        foreach (TickerTheme theme in new[] { TickerTheme.Classic, TickerTheme.NikaS })
        {
            options.Theme = theme;
            Color expectedMetadata = theme == TickerTheme.Classic ? classicMetadata : nikasMetadata;
            foreach (MailMarquee.Role role in metadata)
                Require(options.GetCardTextColor(role).ToArgb() == expectedMetadata.ToArgb(),
                    "Each metadata field should inherit the saved color for its theme.");
            foreach (MailMarquee.Role role in roles)
            {
                bool subject = role == MailMarquee.Role.Subject;
                CheckFont(options.GetCardFont(role), "Arial", subject ? 20f : 17.2f,
                    subject ? FontStyle.Bold : FontStyle.Regular, "Legacy font for " + role + " in " + theme);
            }
        }

        options.Theme = TickerTheme.Classic;
        TickerOptions draft = options.Copy();
        for (int index = 0; index < roles.Length; index++)
        {
            draft.SetCardFont(roles[index], new MailCardFont("Tahoma", 14f + index, FontStyle.Italic));
            draft.SetCardTextColor(roles[index], Color.FromArgb(0x10, 0x20, 0x30 + index));
        }
        CheckFont(options.GetCardFont(MailMarquee.Role.Subject), "Arial", 20f, FontStyle.Bold,
            "Editing a draft should leave the active font intact.");
        Require(options.GetCardTextColor(MailMarquee.Role.Received).ToArgb() == classicMetadata.ToArgb(),
            "Editing a draft should leave the active color intact.");

        File.WriteAllLines(path, draft.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null &&
            options.Theme == TickerTheme.Classic, "Per-field settings should reload in the edited theme.");
        for (int index = 0; index < roles.Length; index++)
        {
            CheckFont(options.GetCardFont(roles[index]), "Tahoma", 14f + index, FontStyle.Italic,
                "Saved font for " + roles[index]);
            Require(options.GetCardTextColor(roles[index]).ToArgb() ==
                Color.FromArgb(0x10, 0x20, 0x30 + index).ToArgb(), "Saved color for " + roles[index]);
        }

        options.Theme = TickerTheme.NikaS;
        CheckFont(options.GetCardFont(MailMarquee.Role.Subject), "Arial", 20f, FontStyle.Bold,
            "Editing Classic should keep the saved NikaS font.");
        Require(options.GetCardTextColor(MailMarquee.Role.Received).ToArgb() == nikasMetadata.ToArgb(),
            "Editing Classic should keep the saved NikaS color.");
        options.ResetCardAppearance();
        var defaults = new TickerOptions();
        foreach (MailMarquee.Role role in roles)
        {
            MailCardFont expected = defaults.GetCardFont(role);
            CheckFont(options.GetCardFont(role), expected.Family, expected.Size, expected.Style,
                "Reset font for " + role);
            Require(options.GetCardTextColor(role).ToArgb() == defaults.GetCardTextColor(role).ToArgb(),
                "Reset color for " + role);
        }
        options.Theme = TickerTheme.Classic;
        CheckFont(options.GetCardFont(roles[0]), "Tahoma", 14f, FontStyle.Italic,
            "Resetting NikaS should keep the edited Classic font.");
        Require(options.GetCardTextColor(roles[0]).ToArgb() == Color.FromArgb(0x10, 0x20, 0x30).ToArgb(),
            "Resetting NikaS should keep the edited Classic color.");
    }

    private static void CheckFont(MailCardFont actual, string family, float size, FontStyle style, string message)
    {
        Require(actual.Family == family && Math.Abs(actual.Size - size) < 0.01f && actual.Style == style,
            message + ": expected " + family + " " + size + " " + style + ", got " +
            actual.Family + " " + actual.Size + " " + actual.Style + ".");
    }

    private static void CheckPriorityCardAppearance(string path)
    {
        Color classicPanel = Color.FromArgb(0xD4, 0xDF, 0xE1);
        Color nikasPanel = Color.FromArgb(0xFF, 0xEE, 0xDD);
        Color classicHigh = Color.FromArgb(0xAA, 0x55, 0x33);
        Color nikasHigh = Color.FromArgb(0xBB, 0x66, 0x44);
        Color normal = Color.FromArgb(33, 125, 141);
        Color low = Color.FromArgb(105, 117, 124);
        File.WriteAllLines(path, new[]
        {
            "PaletteVersion=2", "PanelColor=D4DFE1", "PriorityColor=AA5533",
            "NikaSPanelColor=FFEEDD", "NikaSPriorityColor=BB6644"
        });
        TickerOptions loaded;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out loaded, out error) && error == null,
            "Legacy appearance should load.");
        var draft = loaded.Copy();
        foreach (TickerTheme theme in new[] { TickerTheme.NikaS, TickerTheme.Classic })
        {
            bool classic = theme == TickerTheme.Classic;
            loaded.Theme = draft.Theme = theme;
            Color panel = classic ? classicPanel : nikasPanel;
            var inheritedStripes = new[] { classic ? classicHigh : nikasHigh, normal, low };
            Require(loaded.PanelColor.ToArgb() == panel.ToArgb(), "The legacy ticker background should be retained.");
            for (int i = 0; i < ImportanceLevels.Length; i++)
            {
                var importance = ImportanceLevels[i];
                CheckPriorityPair(loaded, importance, panel, inheritedStripes[i]);
                SetPriorityPair(draft, importance, classic ? PreviewBackgrounds[i] : PreviewStripes[i],
                    classic ? PreviewStripes[i] : PreviewBackgrounds[i]);
                CheckPriorityPair(loaded, importance, panel, inheritedStripes[i]);
            }
        }

        File.WriteAllLines(path, draft.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out loaded, out error) && error == null,
            "Per-priority appearance should survive a save.");
        loaded.Theme = TickerTheme.NikaS;
        for (int i = 0; i < ImportanceLevels.Length; i++)
        {
            CheckPriorityPair(loaded, ImportanceLevels[i], PreviewStripes[i], PreviewBackgrounds[i]);
            CheckDrawnPriorityPair(loaded, ImportanceLevels[i]);
        }
        CheckPriorityPair(loaded, TickerImportance.Any, PreviewStripes[1], PreviewBackgrounds[1]);
        loaded.ResetCardAppearance();
        var defaults = new TickerOptions();
        foreach (var importance in ImportanceLevels)
            CheckPriorityPair(loaded, importance, defaults.GetCardBackground(importance), defaults.GetCardStripe(importance));
        loaded.Theme = TickerTheme.Classic;
        Require(loaded.PanelColor.ToArgb() == classicPanel.ToArgb(), "NikaS reset should leave the Classic ticker background intact.");
        for (int i = 0; i < ImportanceLevels.Length; i++)
        {
            CheckPriorityPair(loaded, ImportanceLevels[i], PreviewBackgrounds[i], PreviewStripes[i]);
            CheckDrawnPriorityPair(loaded, ImportanceLevels[i]);
        }
    }

    private static void SetPriorityPair(TickerOptions options, TickerImportance importance, Color background, Color stripe)
    {
        options.SetCardBackground(importance, background);
        options.SetCardStripe(importance, stripe);
    }

    private static void CheckPriorityPair(TickerOptions options, TickerImportance importance, Color background, Color stripe)
    {
        Require(options.GetCardBackground(importance).ToArgb() == background.ToArgb() &&
            options.GetCardStripe(importance).ToArgb() == stripe.ToArgb(),
            "Expected independent background and stripe for " + options.Theme + " " + importance + ".");
    }

    private static void CheckDrawnPriorityPair(TickerOptions options, TickerImportance importance)
    {
        Color background = options.GetCardBackground(importance);
        Color stripe = options.GetCardStripe(importance);
        using (var bitmap = new Bitmap(160, 40))
        using (Graphics graphics = Graphics.FromImage(bitmap))
        {
            MailCardAppearance.Draw(graphics, new Rectangle(2, 2, 156, 36), background, stripe, 1, 255,
                options.Theme == TickerTheme.NikaS);
            Require(bitmap.GetPixel(80, 20).ToArgb() == background.ToArgb() &&
                bitmap.GetPixel(12, 20).ToArgb() == stripe.ToArgb(),
                "The ticker should draw both card colors in " + options.Theme + " for " + importance + ".");
        }
    }

    private static void CheckInvalidCardAppearance(string path)
    {
        File.WriteAllLines(path, new[]
        {
            "Theme=Classic", "PaletteVersion=2", "FontFamily=" + Encode("Arial"), "FontSize=10", "MetadataColor=203040",
            "ReceivedFontFamily=invalid-base64?", "ReceivedFontSize=NaN", "ReceivedFontStyle=99",
            "ReceivedTextColor=invalid", "SizeFontSize=1", "RecipientFontSize=100"
        });
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
            "Invalid appearance values should leave the settings usable.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Received), "Arial", 8.6f, FontStyle.Regular,
            "Invalid appearance should fall back to the inherited font.");
        Require(options.GetCardTextColor(MailMarquee.Role.Received).ToArgb() == Color.FromArgb(0x20, 0x30, 0x40).ToArgb(),
            "An invalid text color should fall back to the inherited color.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Size), "Arial", 8.6f, FontStyle.Regular,
            "A size below the minimum should be clamped.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Recipient), "Arial", 26f, FontStyle.Regular,
            "A size above the maximum should be clamped.");
        File.WriteAllLines(path, options.Serialize());
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null,
            "Repaired typography settings should reload.");
        CheckFont(options.GetCardFont(MailMarquee.Role.Received), "Arial", 8.6f, FontStyle.Regular,
            "Saving should preserve the smallest inherited font size.");
    }

    internal static void CheckThemeDialog()
    {
        using (var font = new Font("Segoe UI", 11f))
        using (var dialog = new TickerSettingsDialog(new TickerOptions { ColorMode = TickerColorMode.Light }, 20, true, null, font))
        {
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            var title = FindControls(dialog).OfType<Label>().Single(label => label.Text == dialog.Text);
            Require(title.Visible && title.Text == "Настройки почтовой ленты — демо" &&
                title.Parent.BackColor.ToArgb() == Color.FromArgb(255, 233, 168).ToArgb(),
                "The NikaS settings header should show the demo title on the existing yellow background.");
            CheckSettingsHeaderAndTabs(dialog, title.Parent);
            var display = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Общие");
            var addresses = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Исключения");
            var theme = FindControls(display).OfType<ComboBox>().Single(box => box.AccessibleName == "Оформление");
            var address = FindControls(addresses).OfType<TextBox>().Single(box => box.AccessibleName == "Адрес отправителя");
            var add = FindControls(addresses).OfType<Button>().Single(button => button.Text == "Добавить адрес");
            var remove = FindControls(addresses).OfType<Button>().Single(button => button.Text == "Убрать адрес");
            var list = FindControls(addresses).OfType<ListBox>().Single(listBox => listBox.AccessibleName != "Исключённые папки");
            var empty = FindControls(addresses).OfType<Label>().Single(label => label.Text == "Нет исключённых адресов");

            tabs.SelectedTab = addresses;
            Require(address.Visible, "The NikaS address editor should be available on the address exclusions tab.");
            Require(empty.Visible && !remove.Visible, "An empty address list should show its message and hide the remove command.");
            Require(((Button)dialog.AcceptButton).Text == "Сохранить",
                "The full settings save action should retain its label on the address tab.");
            address.Text = "not an address";
            add.PerformClick();
            Require(list.Items.Count == 0, "The inline editor should reject invalid addresses.");
            address.Text = "Mail@Example.com";
            add.PerformClick();
            address.Text = "mail@example.com";
            add.PerformClick();
            Require(list.Items.Count == 1 && (string)list.Items[0] == "mail@example.com",
                "The inline editor should normalize and deduplicate sender exclusions.");
            Require(!empty.Visible && remove.Visible,
                "Adding the first address should replace the empty list message and show the remove command.");

            int initialListHeight = list.Height;
            int initialDialogHeight = dialog.Height;
            dialog.Height += 100;
            Application.DoEvents();
            Rectangle listBounds = list.Parent.RectangleToScreen(list.Bounds);
            Rectangle removeBounds = remove.Parent.RectangleToScreen(remove.Bounds);
            Rectangle page = addresses.RectangleToScreen(addresses.ClientRectangle);
            Require(list.Visible && list.Height > initialListHeight && page.Contains(listBounds),
                "A populated address exclusion list should grow with the settings window.");
            Require(remove.Visible && listBounds.Bottom <= removeBounds.Top && page.Contains(removeBounds),
                "The address removal command should stay visible below the list when the window grows.");
            dialog.Height = initialDialogHeight;

            tabs.SelectedTab = display;
            theme.SelectedItem = "Классическое";
            Application.DoEvents();
            tabs.SelectedTab = addresses;
            Require(!title.Visible, "The Classic settings should use the Windows title bar.");
            Require(!address.Visible && list.Items.Count == 1, "Classic should keep the shared exclusions and hide the inline editor.");
            dialog.AcceptButton.PerformClick();
            Require(dialog.Result != null && dialog.Result.Theme == TickerTheme.Classic &&
                dialog.Result.ExcludedSenderAddresses.SequenceEqual(new[] { "mail@example.com" }),
                "Applying a theme should retain the edited sender exclusions.");
        }
    }

    private static void CheckSettingsHeaderAndTabs(Form dialog, Control header)
    {
        Rectangle headerBounds = header.Bounds;
        Size client = dialog.ClientSize;
        Require(headerBounds.Top > 0 && headerBounds.Left > 0 && headerBounds.Right < client.Width,
            "The settings header should keep the resize gutters.");
        var tabStrip = dialog.Controls.OfType<NikaSSettingsTabStrip>().Single();
        var active = tabStrip.Controls.OfType<Button>().Single(button => button.TabStop);
        var inactive = tabStrip.Controls.OfType<Button>().First(button => !button.TabStop);
        int gap = (int)Math.Round(6 * tabStrip.DeviceDpi / 96f);
        int underline = (int)Math.Round(3 * tabStrip.DeviceDpi / 96f);
        Require(tabStrip.Top == header.Bottom && active.Top == gap,
            "The first row of tabs should have a six-pixel DPI-scaled gap below the header.");

        Application.DoEvents();
        dialog.Refresh();
        using (var bitmap = new Bitmap(client.Width, client.Height))
        {
            const uint renderClientOnly = 1;
            using (Graphics graphics = Graphics.FromImage(bitmap))
            {
                IntPtr device = graphics.GetHdc();
                try
                {
                    Require(PrintWindow(dialog.Handle, device, renderClientOnly), "The settings client should render to a bitmap.");
                }
                finally { graphics.ReleaseHdc(device); }
            }
            int headerY = headerBounds.Top + headerBounds.Height / 2;
            int headerColor = header.BackColor.ToArgb();
            Color top = bitmap.GetPixel(client.Width / 2, headerBounds.Top / 2);
            Color left = bitmap.GetPixel(headerBounds.Left / 2, headerY);
            Color right = bitmap.GetPixel((headerBounds.Right + client.Width) / 2, headerY);
            Require(top.ToArgb() == headerColor && left.ToArgb() == headerColor && right.ToArgb() == headerColor,
                "The header background should be painted through the top and side resize gutters. " +
                "Expected " + header.BackColor + ", got top " + top + ", left " + left + ", right " + right + ".");

            Point tabOffset = tabStrip.Location;
            int surface = tabStrip.BackColor.ToArgb();
            int activeX = tabOffset.X + active.Left + 1;
            int inactiveX = tabOffset.X + inactive.Left + 1;
            int activeBottom = tabOffset.Y + active.Bottom;
            Require(bitmap.GetPixel(activeX, tabOffset.Y + active.Top + 1).ToArgb() == surface &&
                bitmap.GetPixel(inactiveX, tabOffset.Y + inactive.Top + 1).ToArgb() == surface &&
                bitmap.GetPixel(activeX, activeBottom - underline - 1).ToArgb() == surface &&
                bitmap.GetPixel(activeX, activeBottom - underline).ToArgb() == NikaSColors.Action.ToArgb() &&
                bitmap.GetPixel(inactiveX, tabOffset.Y + inactive.Bottom - 1).ToArgb() == surface,
                "The tabs should share one background with a three-pixel DPI-scaled accent only on the active tab.");
        }
    }

    private static void CheckTwoScreenPlacementDialog()
    {
        const string twoScreens = "На два монитора";
        using (var font = new Font("Segoe UI", 11f))
        using (var dialog = new TickerSettingsDialog(new TickerOptions(), 20, true, null, font))
        {
            dialog.Show();
            dialog.Size = dialog.MinimumSize;
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            var display = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Общие");
            tabs.SelectedTab = display;
            var placement = FindControls(display).OfType<ComboBox>()
                .Single(box => box.AccessibleName == "Размер и положение");
            var scroll = display.Controls.OfType<Panel>().Single();
            scroll.ScrollControlIntoView(placement);
            Application.DoEvents();

            var version = FindControls(dialog).OfType<Label>().Single(l => l.Text.StartsWith("Версия "));
            string versionText = "Версия " + System.Diagnostics.FileVersionInfo.GetVersionInfo(typeof(TickerSettingsDialog).Assembly.Location).ProductVersion;
            Require(version.Visible && version.Text == versionText && version.Parent.RectangleToScreen(version.Bounds).Top >= scroll.RectangleToScreen(scroll.ClientRectangle).Bottom,
                "The version should stay visible below the scrolling controls at minimum settings size.");
            Require(placement.Items.Cast<string>().SequenceEqual(new[]
                { "Оставить как есть", "На всю ширину экрана", twoScreens, "Сбросить размер и положение" }) &&
                placement.SelectedIndex == (int)TickerSettingsDialog.PlacementAction.Current,
                "Placement should offer both screen commands and default to keeping the current bounds.");
            int captionWidth = TextRenderer.MeasureText(twoScreens, placement.Font, Size.Empty,
                TextFormatFlags.SingleLine | TextFormatFlags.NoPadding).Width;
            Require(placement.Visible && placement.Width > captionWidth + SystemInformation.VerticalScrollBarWidth,
                "The two-screen command should fit the placement control at minimum window width.");

            placement.SelectedItem = twoScreens;
            dialog.AcceptButton.PerformClick();
            Require(dialog.ResultPlacement == TickerSettingsDialog.PlacementAction.StretchToTwoScreens,
                "Applying the two-screen choice should return its placement action.");
        }
    }

    private static void CheckColorModeDialog(string path)
    {
        var current = new TickerOptions { ColorMode = TickerColorMode.Light };
        using (var font = new Font("Segoe UI", 11f))
        using (var dialog = new TickerSettingsDialog(current, 20, true, null, font))
        {
            dialog.Show();
            var display = dialog.Controls.OfType<TabControl>().Single().TabPages.Cast<TabPage>()
                .Single(page => page.Text == "Общие");
            var controls = FindControls(display).ToArray();
            var colorMode = controls.OfType<ComboBox>().Single(box => box.AccessibleName == "Цветовой режим");
            var theme = controls.OfType<ComboBox>().Single(box => box.AccessibleName == "Оформление");
            var speed = controls.OfType<NumericUpDown>().Single(input => input.AccessibleName == "Скорость, пикселей в секунду");
            var title = FindControls(dialog).OfType<Label>().Single(label => label.Text == dialog.Text);
            Require(colorMode.Items.Cast<string>().SequenceEqual(new[] { "Системная", "Светлая", "Тёмная" }),
                "The settings should show the labels for all three color modes.");

            Require(theme.Items.Cast<string>().SequenceEqual(new[] { "Office Tools", "Классическое" }), "Unified appearance names");
            var opacity = controls.OfType<NumericUpDown>().Single(input => input.AccessibleName == "Непрозрачность фона, проценты");
            Require(opacity.Value == 80, "20 percent legacy transparency must display as 80 percent opacity");
            speed.Value++;
            colorMode.SelectedItem = "Тёмная";
            Application.DoEvents();
            if (!SystemInformation.HighContrast)
            {
                Require(dialog.BackColor.ToArgb() == DarkColors.Surface.ToArgb() &&
                    colorMode.ForeColor.ToArgb() == DarkColors.Ink.ToArgb() &&
                    speed.BackColor.ToArgb() == DarkColors.Canvas.ToArgb(),
                    "The settings surface, selection and numeric fields should use the dark palette immediately.");
                var version = FindControls(dialog).OfType<Label>().Single(l => l.Text.StartsWith("Версия "));
                Require(ContrastRatio(version.ForeColor, display.BackColor) >= 4.5,
                    "The version caption should stay readable on the dark display tab.");
                Require(title.Visible && ContrastRatio(title.ForeColor, title.Parent.BackColor) >= 4.5,
                    "The dark title text should remain readable against its accent background.");
                CheckSettingsHeaderAndTabs(dialog, title.Parent);
            }
            dialog.RefreshSystemColorMode();
            Require(speed.Value == current.Speed + 1 && current.ColorMode == TickerColorMode.Light,
                "Reapplying the system color mode should preserve settings edits until they are applied.");

            var originalHandle = theme.Handle;
            theme.DroppedDown = true;
            theme.SelectedItem = "Классическое";
            Application.DoEvents();
            theme.DroppedDown = false;
            Application.DoEvents();
            Require(theme.Handle == originalHandle && !dialog.IsDisposed && speed.Value == current.Speed + 1,
                "Switching appearance from the open native drop-down must preserve the window and draft.");
            if (!SystemInformation.HighContrast)
                Require(!title.Visible && dialog.BackColor.ToArgb() == DarkColors.Surface.ToArgb(),
                    "Classic should keep its native title and dark fields in the dark color mode.");

            var reset = FindControls(dialog).OfType<Button>().Single(button => button.Text == "Сбросить…");
            reset.ContextMenuStrip.Items[0].PerformClick();
            Require((string)colorMode.SelectedItem == "Светлая",
                "Resetting the display tab should restore the default color mode.");

            colorMode.SelectedItem = "Тёмная";
            Application.DoEvents();
            opacity.Value = 40;
            dialog.AcceptButton.PerformClick();
            Require(dialog.ResultTransparency == 60, "40% opacity must round-trip to 60% legacy transparency");
            Require(dialog.Result != null && dialog.Result.ColorMode == TickerColorMode.Dark,
                "Applying the color mode should put it in the resulting options.");
            File.WriteAllLines(path, dialog.Result.Serialize());
            TickerOptions restored;
            Exception error;
            Require(TickerOptions.TryLoadFromPath(path, out restored, out error) && error == null &&
                restored.ColorMode == TickerColorMode.Dark,
                "Reopening persisted settings should restore the selected color mode.");
        }
    }

    private static double ContrastRatio(Color first, Color second)
    {
        double a = RelativeLuminance(first);
        double b = RelativeLuminance(second);
        return (Math.Max(a, b) + 0.05) / (Math.Min(a, b) + 0.05);
    }

    private static double RelativeLuminance(Color color)
    {
        return 0.2126 * LinearChannel(color.R) + 0.7152 * LinearChannel(color.G) + 0.0722 * LinearChannel(color.B);
    }

    private static double LinearChannel(byte channel)
    {
        double srgb = channel / 255.0;
        return srgb <= 0.04045 ? srgb / 12.92 : Math.Pow((srgb + 0.055) / 1.055, 2.4);
    }

    private static void CheckMailAgeDialog()
    {
        var saved = new TickerOptions { MinAgeMinutes = 0, MaxAgeMinutes = 0 };
        using (var font = new Font("Segoe UI", 11f))
        {
            using (var dialog = new TickerSettingsDialog(saved, 20, true, null, font))
            {
                var age = OpenMailAgeControls(dialog);
                var minimum = age.Item1;
                var maximum = age.Item2;
                var unlimited = age.Item3;
                Require(minimum.Value == 0 && unlimited.Checked && !maximum.Enabled && !maximum.Visible,
                    "A stored upper age of zero should enable the unlimited option and hide the upper field.");
                dialog.Width = dialog.MinimumSize.Width;
                CheckAgeOptionFits(unlimited);

                unlimited.Checked = false;
                Require(maximum.Enabled && maximum.Visible, "Choosing a bounded age should show and enable the upper field.");
                CheckAgeOptionFits(unlimited);
                minimum.Value = 10;
                maximum.Value = 30;
                dialog.AcceptButton.PerformClick();
                saved = dialog.Result;
                Require(saved != null && saved.MinAgeMinutes == 10 && saved.MaxAgeMinutes == 30,
                    "Saving a bounded age should preserve both ends of the interval.");
            }

            using (var dialog = new TickerSettingsDialog(saved, 20, true, null, font))
            {
                var age = OpenMailAgeControls(dialog);
                Require(age.Item1.Value == 10 && age.Item2.Value == 30 && age.Item2.Enabled && !age.Item3.Checked,
                    "A saved bounded interval should reappear as an enabled range.");
                age.Item3.Checked = true;
                Require(!age.Item2.Enabled && !age.Item2.Visible, "Choosing no upper limit should hide the upper field.");
                age.Item3.Checked = false;
                Require(age.Item2.Enabled && age.Item2.Visible && age.Item2.Value == 30,
                    "Restoring the upper field should keep its draft value.");
                age.Item3.Checked = true;
                dialog.AcceptButton.PerformClick();
                Require(dialog.Result != null && dialog.Result.MinAgeMinutes == 10 &&
                    dialog.Result.MaxAgeMinutes == 0,
                    "Saving an unlimited interval should retain the minimum and store zero for the upper limit.");
            }
        }
    }

    private static void CheckAgeOptionFits(CheckBox option)
    {
        Application.DoEvents();
        Require(option.Parent.ClientRectangle.Contains(option.Bounds),
            "The entire upper-age option must fit its row at the minimum window width.");
    }

    private static void CheckMailSoundDialog(string path)
    {
        string wavePath = Path.Combine(Path.GetDirectoryName(path), "Сигнал = почта.wav");
        int custom = MailNotificationSound.Choices.Count - 1;
        Require(MailNotificationSound.Choices[custom].Value == MailNotificationSound.CustomWave &&
            MailNotificationSound.Choices[0].Value == MailNotificationSound.DefaultAlias && custom > 1,
            "The sound list should offer the default event, other Windows events and a custom waveform.");
        using (var font = new Font("Segoe UI", 11f))
        {
            foreach (TickerColorMode mode in new[] { TickerColorMode.Light, TickerColorMode.Dark })
            {
                var options = new TickerOptions
                {
                    ColorMode = mode, PlayNewMailSound = false, NewMailSoundChoice = MailNotificationSound.CustomWave,
                    NewMailSoundPath = wavePath
                };
                using (var dialog = new TickerSettingsDialog(options, 20, true, null, font))
                {
                    dialog.Show();
                    dialog.Size = dialog.MinimumSize;
                    var tabs = dialog.Controls.OfType<TabControl>().Single();
                    var mail = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Оповещения");
                    tabs.SelectedTab = mail;
                    Control[] controls = FindControls(mail).ToArray();
                    Require(tabs.TabPages.Cast<TabPage>().Select(t => t.Text).SequenceEqual(new[] {
                        "Общие", "Письма", "Исключения", "Отображение писем", "Outlook", "Оповещения" }), "UI v1.2 sections");
                    var heading = controls.OfType<Label>().Single(label => label.Text == "Уведомления");
                    var sound = controls.OfType<CheckBox>().Single(box => box.Text == "Звук при новом письме");
                    var choice = controls.OfType<ComboBox>().Single(box => box.AccessibleName == "Сигнал нового письма");
                    var wave = controls.OfType<TextBox>().Single(box => box.AccessibleName == "Путь к WAV-файлу");
                    var browse = controls.OfType<Button>().Single(button => button.AccessibleName == "Выбрать WAV-файл");
                    var preview = controls.OfType<Button>()
                        .Single(button => button.AccessibleName == "Воспроизвести");
                    mail.ScrollControlIntoView(browse);
                    Application.DoEvents();

                    Rectangle choiceBounds = choice.Parent.RectangleToScreen(choice.Bounds);
                    Rectangle previewBounds = preview.Parent.RectangleToScreen(preview.Bounds);
                    Rectangle headingBounds = heading.Parent.RectangleToScreen(heading.Bounds);
                    Rectangle viewport = mail.RectangleToScreen(mail.ClientRectangle);
                    Require(heading.Font.Bold && headingBounds.Bottom <= sound.Parent.RectangleToScreen(sound.Bounds).Top &&
                        viewport.Contains(choiceBounds) && viewport.Contains(previewBounds) &&
                        choiceBounds.Right <= previewBounds.Left && choiceBounds.Top < previewBounds.Bottom &&
                        previewBounds.Top < choiceBounds.Bottom && viewport.Contains(browse.Parent.RectangleToScreen(browse.Bounds)),
                        "The signal selector, preview and file browser should fit at minimum window width.");
                    int previewCaptionWidth = TextRenderer.MeasureText(preview.Text, preview.Font, Size.Empty,
                        TextFormatFlags.SingleLine | TextFormatFlags.NoPadding).Width;
                    int previewInset = (int)Math.Round(10 * preview.DeviceDpi / 96f);
                    Require(preview.ClientSize.Width >= previewCaptionWidth + 2 * previewInset,
                        "The full sound preview caption should fit inside the button.");
                    Require(!sound.Checked && !preview.Enabled && wave.Visible && wave.Text == wavePath &&
                        choice.SelectedIndex == custom, "A configured WAV should load and missing files must disable playback even when notifications are off.");
                    var stop = controls.OfType<Button>().Single(button => button.AccessibleName == "Остановить");
                    Require(!stop.Enabled && stop.Size == preview.Size, "Idle transport state and matching sizes");
                    choice.SelectedIndex = 1;
                    Require(!wave.Visible && !browse.Visible, "A Windows event should hide the file selector.");
                    choice.SelectedIndex = custom;
                    Require(wave.Visible && wave.Text == wavePath, "Switching sources should retain the selected path.");

                    var reset = FindControls(dialog).OfType<Button>().Single(button => button.Text == "Сбросить…");
                    reset.ContextMenuStrip.Items[0].PerformClick();
                    Require(sound.Checked && choice.SelectedIndex == 0 && wave.TextLength == 0,
                        "Resetting the mail tab should restore the default event and clear the path.");
                    choice.SelectedIndex = custom;
                    dialog.AcceptButton.PerformClick();
                    Require(dialog.Result == null && !preview.Enabled,
                        "An enabled custom sound requires a file before settings can be saved.");
                    choice.SelectedIndex = 1;
                    wave.Text = wavePath;
                    if (mode == TickerColorMode.Dark)
                        choice.SelectedIndex = custom;
                    string selected = MailNotificationSound.Choices[choice.SelectedIndex].Value;
                    sound.Checked = mode == TickerColorMode.Dark;
                    var invitations = FindControls(dialog).OfType<CheckBox>().Single(box => box.Name == "MeetingInvitations");
                    Require(invitations.Checked, "Meeting invitations must default on");
                    invitations.Checked = false;
                    dialog.AcceptButton.PerformClick();
                    Require(dialog.Result != null && !dialog.Result.IncludeMeetingInvitations && options.IncludeMeetingInvitations && dialog.Result.PlayNewMailSound == sound.Checked &&
                        dialog.Result.NewMailSoundChoice == selected && dialog.Result.NewMailSoundPath == wavePath &&
                        !options.PlayNewMailSound && options.NewMailSoundChoice == MailNotificationSound.CustomWave,
                        "Saving the mail tab should commit the edited sound preference without changing the original options.");
                    File.WriteAllLines(path, dialog.Result.Serialize());
                    TickerOptions reloaded;
                    Exception error;
                    Require(TickerOptions.TryLoadFromPath(path, out reloaded, out error) && error == null &&
                        !reloaded.IncludeMeetingInvitations && reloaded.PlayNewMailSound == sound.Checked && reloaded.NewMailSoundChoice == selected &&
                        reloaded.NewMailSoundPath == wavePath, "The sound preference and Unicode path should survive a restart.");
                }
            }
        }
        File.WriteAllLines(path, new[] { "NewMailSoundChoice=Unknown", "NewMailSoundPath=invalid*" });
        TickerOptions fallback;
        Exception failure;
        Require(TickerOptions.TryLoadFromPath(path, out fallback, out failure) && failure == null &&
            fallback.NewMailSoundChoice == MailNotificationSound.DefaultAlias && fallback.NewMailSoundPath == "",
            "An unknown event or damaged saved path should not prevent settings from loading.");
    }

    private static Tuple<NumericUpDown, NumericUpDown, CheckBox> OpenMailAgeControls(TickerSettingsDialog dialog)
    {
        dialog.Show();
        var tabs = dialog.Controls.OfType<TabControl>().Single();
        tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Письма");
        Control[] controls = FindControls(tabs.SelectedTab).ToArray();
        var priority = controls.OfType<ComboBox>().Single(box => box.AccessibleName == "Приоритет");
        var priorityHeading = controls.OfType<Label>().Single(label => label.Text == "Важность письма");
        var ageHeading = controls.OfType<Label>().Single(label => label.Text == "Возраст письма");
        Require(priorityHeading.Font.Bold && priorityHeading.Bottom <= priority.Top && priority.Bottom <= ageHeading.Top,
            "The priority filter should have a heading above its field and be separate from the age filters.");
        var minimum = controls.OfType<NumericUpDown>().Single(input => input.AccessibleName == "Возраст письма от");
        var maximum = controls.OfType<NumericUpDown>().Single(input => input.AccessibleName == "Возраст письма до");
        var unlimited = controls.OfType<CheckBox>().Single(box => box.Text == "Без ограничения");
        return Tuple.Create(minimum, maximum, unlimited);
    }

    private static void CheckFolderExclusionsLayout()
    {
        using (var font = new Font("Segoe UI", 11f))
        using (var dialog = new TickerSettingsDialog(new TickerOptions(), 20, true, null, font))
        {
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Исключения");
            Control[] controls = FindControls(tabs.SelectedTab).ToArray();
            var folders = controls.OfType<ListBox>().Single(list => list.AccessibleName == "Исключённые папки");
            var add = controls.OfType<Button>().Single(button => button.Text == "Добавить папку…");
            var initialHeight = folders.Height;

            dialog.Height += 100;
            Application.DoEvents();

            Rectangle listBounds = folders.Parent.RectangleToScreen(folders.Bounds);
            Rectangle toolbar = add.Parent.Parent.RectangleToScreen(add.Parent.Bounds);
            Rectangle page = tabs.SelectedTab.RectangleToScreen(tabs.SelectedTab.ClientRectangle);
            Require(folders.Height > initialHeight && page.Contains(listBounds),
                "The folder list should grow with the settings window.");
            Require(add.Visible && listBounds.Bottom <= toolbar.Top && page.Contains(toolbar),
                "The folder toolbar should stay below the list and visible when the window grows.");
        }
    }

    private static void CheckOutlookReopenLayout()
    {
        using (var font = new Font("Segoe UI", 11f))
        using (var dialog = new TickerSettingsDialog(new TickerOptions(), 20, true, null, font))
        {
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Outlook");
            Control[] controls = FindControls(tabs.SelectedTab).ToArray();
            var option = controls.OfType<CheckBox>().Single(box => box.Text == "Открывать Outlook снова");
            var note = controls.OfType<Label>().Single(label => label.Text == "(если он закрылся в этом сеансе)");
            Rectangle optionBounds = option.Parent.RectangleToScreen(option.Bounds);
            Rectangle noteBounds = note.Parent.RectangleToScreen(note.Bounds);
            Require(option.Visible && note.Visible && noteBounds.Left >= optionBounds.Right &&
                noteBounds.Top < optionBounds.Bottom && optionBounds.Top < noteBounds.Bottom,
                "The Outlook reopen help should sit on the same row as its checkbox.");
            Require(!controls.OfType<Button>().Any(button => button.Text.Contains("1С")),
                "Standalone Outlook settings must not install Office extensions.");
        }
        foreach (var theme in new[] { TickerTheme.NikaS, TickerTheme.Classic })
        foreach (bool reset in new[] { false, true })
        using (var font = new Font("Segoe UI", 11f))
        using (var dialog = new TickerSettingsDialog(new TickerOptions { Theme = theme,
            LaunchOutlook = false, KeepOutlookRunning = false, CloseOutlookOnExit = true }, 20, false, null, font, true))
        {
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            Require(tabs.TabPages.Cast<TabPage>().Select(page => page.Text).SequenceEqual(
                new[] { "Общие", "Письма", "Исключения", "Отображение писем", "Оповещения" }) &&
                !FindControls(dialog).OfType<Button>().Any(b => b.Text.Contains("1С") || b.Text == "Outlook"),
                "Launcher owns Outlook settings in both styles.");
            FindControls(dialog).OfType<CheckBox>().Single(b => b.Text == "Поверх окон").Checked = false;
            if (reset) dialog.ResetConfirmed();
            dialog.AcceptButton.PerformClick();
            Require(dialog.Result != null && dialog.Result.AlwaysOnTop == reset, "Visible setting saved or reset");
            string scratch = Path.GetTempFileName();
            try
            {
                File.WriteAllLines(scratch, dialog.Result.Serialize());
                TickerOptions loaded;
                Exception error;
                Require(TickerOptions.TryLoadFromPath(scratch, out loaded, out error), "Reload isolated profile");
                using (var standalone = new TickerSettingsDialog(loaded, 20, false, null, font))
                {
                    standalone.Show();
                    var pages = standalone.Controls.OfType<TabControl>().Single();
                    pages.SelectedTab = pages.TabPages.Cast<TabPage>().Single(p => p.Text == "Outlook");
                    var boxes = FindControls(pages.SelectedTab).OfType<CheckBox>().ToArray();
                    Require(boxes.Length == 3 && boxes.Count(b => b.Checked) == 1 &&
                        boxes.Single(b => b.Checked).Text.StartsWith("Запрашивать закрытие Outlook"),
                        "Managed save and reset must retain all three standalone choices");
                }
            }
            finally { File.Delete(scratch); }
        }
    }

    internal static void CheckCardAppearanceDialog()
    {
        var current = new TickerOptions { PanelColor = Color.LightGoldenrodYellow };
        var defaults = new TickerOptions();
        string[] labels = { "Отправитель", "Тема", "Время получения", "Размер письма", "Кому", "Отправитель важного письма" };
        for (int i = 0; i < ImportanceLevels.Length; i++)
            SetPriorityPair(current, ImportanceLevels[i], PreviewBackgrounds[i], PreviewStripes[i]);
        foreach (MailMarquee.Role role in MailMarquee.Roles)
        {
            int index = (int)role;
            current.SetCardFont(role, new MailCardFont("Tahoma", 16f + index, FontStyle.Italic));
            current.SetCardTextColor(role, Color.FromArgb(0x20, 0x30, 0x40 + index));
        }

        using (var font = new Font("Segoe UI", 11f))
        using (var dialog = new TickerSettingsDialog(current, 0, true, null, font))
        {
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Отображение писем");
            Control[] controls = FindControls(tabs.SelectedTab).ToArray();
            Button[] buttons = controls.OfType<Button>().ToArray();
            Label[] captions = controls.OfType<Label>().ToArray();
            Label textHeading = captions.Single(label => label.Text == "Шрифт и цвет текстов");
            Require(textHeading.Visible && textHeading.Font.Bold,
                "The per-field font and color controls should have one shared heading.");
            Require(!captions.Any(label => label.Text == "Шрифт" || label.Text == "Цвет"),
                "The per-field rows should use accessible button names without repeated column captions.");
            Control palette = captions.Single(label => label.Text == "Цвета писем").Parent;
            Label previewHeading = captions.Single(label => label.Text == "Предпросмотр");
            Control preview = previewHeading.Parent;
            Button ribbon = buttons.Single(button => button.AccessibleName == "Цвет — фон ленты");
            CheckColorPanelLayout(palette, preview, ribbon, stacked: false);
            Rectangle pageBounds = tabs.SelectedTab.RectangleToScreen(tabs.SelectedTab.ClientRectangle);
            Require(!tabs.SelectedTab.VerticalScroll.Visible &&
                pageBounds.Contains(ribbon.Parent.RectangleToScreen(ribbon.Parent.ClientRectangle)),
                "The full ribbon background palette should fit without scrolling at the default window size.");
            foreach (MailMarquee.Role role in MailMarquee.Roles)
            {
                string label = labels[(int)role];
                Button fieldFont = buttons.Single(button => button.AccessibleName == "Шрифт — " + label);
                Button fieldColor = buttons.Single(button => button.AccessibleName == "Цвет — " + label);
                Require(fieldFont.Text.Contains("Tahoma") && fieldFont.Text.Contains("курсив") &&
                    fieldColor.BackColor.ToArgb() == current.GetCardTextColor(role).ToArgb(),
                    "Each field should show its current appearance for " + label + ".");
            }

            var sample = controls.OfType<Panel>().Single(panel => panel.AccessibleName == "Пример плашки письма");
            var group = controls.OfType<NikaSSettingsSegments>().Single();
            CheckPreviewCentering(previewHeading, group, sample);
            RadioButton[] selectors = group.Controls.OfType<RadioButton>().ToArray();
            Require(selectors.Select(selector => selector.Text).SequenceEqual(new[] { "Высокая", "Нормальная", "Низкая" }) &&
                selectors.Count(selector => selector.Checked) == 1 && selectors[0].Checked &&
                group.Parent == sample.Parent && group.Bottom <= sample.Top,
                "The preview should keep the three exclusive choices in one group above the sample.");
            for (int i = 1; i < selectors.Length; i++)
                Require(selectors[i].Top == selectors[i - 1].Top && selectors[i].Left == selectors[i - 1].Right,
                    "The importance choices should form one contiguous row.");
            for (int i = 0; i < ImportanceLevels.Length; i++)
            {
                string importanceLabel = ImportanceLabels[i] + " важность";
                var background = buttons.Single(button => button.AccessibleName == "Фон — " + importanceLabel);
                var stripe = buttons.Single(button => button.AccessibleName == "Полоса — " + importanceLabel);
                Require(background.Visible && stripe.Visible &&
                    background.BackColor.ToArgb() == PreviewBackgrounds[i].ToArgb() &&
                    stripe.BackColor.ToArgb() == PreviewStripes[i].ToArgb(),
                    "The settings should show distinct color swatches for " + importanceLabel + ".");
                Require(selectors[i] == FindPreviewSelector(controls, i),
                    "The joined importance choices should retain their individual accessible names.");
                selectors[i].Checked = true;
                Require(selectors.Count(selector => selector != null && selector.Checked) == 1,
                    "The preview should select only one priority at a time.");
                CheckSampleColors(sample, PreviewBackgrounds[i], PreviewStripes[i]);
            }

            var reset = FindControls(dialog).OfType<Button>().Single(button => button.Text == "Сбросить…");
            Require(reset.ContextMenuStrip != null &&
                reset.ContextMenuStrip.Items.Cast<ToolStripItem>().Select(item => item.Text)
                    .SequenceEqual(new[] { "Эту вкладку", "Все настройки…" }),
                "The reset menu should distinguish the active tab from the whole configuration.");
            var save = (Button)dialog.AcceptButton;
            var cancel = (Button)dialog.CancelButton;
            Require(tabs.SelectedTab.AutoScroll && sample.Visible,
                "The appearance page should show the preview and allow scrolling.");
            CheckSettingsFooter(dialog, reset, cancel, save);
            Size initialSize = dialog.Size;
            dialog.Size = dialog.MinimumSize;
            Application.DoEvents();
            CheckColorPanelLayout(palette, preview, ribbon, stacked: true);
            CheckPreviewCentering(previewHeading, group, sample);
            Require(group.Right <= preview.ClientSize.Width,
                "The joined importance choices should fit the preview at minimum settings width.");
            CheckSettingsFooter(dialog, reset, cancel, save);
            dialog.Size = initialSize;

            reset.ContextMenuStrip.Items[0].PerformClick();
            for (int i = 0; i < ImportanceLevels.Length; i++)
            {
                var importance = ImportanceLevels[i];
                selectors[i].Checked = true;
                CheckSampleColors(sample, defaults.GetCardBackground(importance), defaults.GetCardStripe(importance));
                CheckPriorityPair(current, importance, PreviewBackgrounds[i], PreviewStripes[i]);
            }
            Require(current.PanelColor.ToArgb() == Color.LightGoldenrodYellow.ToArgb() &&
                current.GetCardFont(MailMarquee.Role.Subject).Family == "Tahoma",
                "Preview and reset should leave the active settings untouched until applied.");
            dialog.AcceptButton.PerformClick();
            Require(dialog.Result != null && dialog.Result.PanelColor.ToArgb() == defaults.PanelColor.ToArgb() &&
                dialog.Result.GetCardFont(MailMarquee.Role.Subject).Matches(defaults.GetCardFont(MailMarquee.Role.Subject)),
                "Applying the appearance reset should return the defaults from the draft.");
            foreach (var importance in ImportanceLevels)
                CheckPriorityPair(dialog.Result, importance, defaults.GetCardBackground(importance), defaults.GetCardStripe(importance));
        }

        string screenshots = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(screenshots))
            CaptureSettingsScreenshots(screenshots);
    }

    private static void CheckColorPanelLayout(Control palette, Control preview, Button ribbon, bool stacked)
    {
        Rectangle paletteBounds = palette.RectangleToScreen(palette.ClientRectangle);
        Rectangle previewBounds = preview.RectangleToScreen(preview.ClientRectangle);
        Require(stacked
            ? previewBounds.Left == paletteBounds.Left && previewBounds.Top >= paletteBounds.Bottom
            : previewBounds.Top == paletteBounds.Top && previewBounds.Left >= paletteBounds.Right,
            "The priority colors and preview should align at the top or stack at minimum settings width.");
        var ribbonHeading = palette.Controls.OfType<Label>().Single(label => label.Text == "Фон" && label.Font.Bold);
        var ribbonCaption = palette.Controls.OfType<Label>().Single(label => label.Text == "Лента");
        var priorityCaption = palette.Controls.OfType<Label>().Single(label => label.Text == "Высокая");
        var prioritySwatch = palette.Controls.OfType<Button>()
            .Single(button => button.AccessibleName == "Фон — высокая важность");
        Require(ribbon.Parent == palette && ribbonHeading.Bottom <= ribbon.Top &&
            ribbonCaption.Left == priorityCaption.Left && ribbon.Left == prioritySwatch.Left,
            "The ribbon background should share the priority colors' label and background columns.");
    }

    private static void CheckPreviewCentering(Label previewHeading, Control group, Control sample)
    {
        int previewCenter = previewHeading.Parent.ClientSize.Width;
        foreach (Control part in new[] { (Control)previewHeading, group, sample })
            Require(Math.Abs(part.Left + part.Right - previewCenter) <= 2,
                "The preview heading, choice and sample should share the same horizontal axis.");
        Require(sample.Width <= previewCenter && sample.Width <= (int)Math.Round(440 * sample.DeviceDpi / 96f),
            "The sample should fit the preview and stay within its maximum logical width.");
    }

    private static void CheckSettingsFooter(Form dialog, Button reset, Button cancel, Button save)
    {
        Rectangle resetBounds = reset.Parent.RectangleToScreen(reset.Bounds);
        Rectangle cancelBounds = cancel.Parent.RectangleToScreen(cancel.Bounds);
        Rectangle saveBounds = save.Parent.RectangleToScreen(save.Bounds);
        Rectangle client = dialog.RectangleToScreen(dialog.ClientRectangle);
        Require(client.Contains(resetBounds) && client.Contains(cancelBounds) &&
            client.Contains(saveBounds) && resetBounds.Right <= cancelBounds.Left &&
            cancelBounds.Right <= saveBounds.Left,
            "The settings footer should keep its reset and commit actions visible and separate.");
    }

    private static RadioButton FindPreviewSelector(System.Collections.Generic.IEnumerable<Control> controls, int index)
    {
        string label = ImportanceLabels[index];
        string name = char.ToUpperInvariant(label[0]) + label.Substring(1) + " важность в предпросмотре";
        return controls.OfType<RadioButton>().Single(button => button.AccessibleName == name);
    }

    private static void CheckSampleColors(Panel sample, Color background, Color stripe)
    {
        using (var preview = new Bitmap(sample.Width, sample.Height))
        {
            sample.DrawToBitmap(preview, new Rectangle(0, 0, preview.Width, preview.Height));
            Require(preview.GetPixel(preview.Width / 2, preview.Height - preview.Height / 8).ToArgb() == background.ToArgb(),
                "The preview should paint the current draft background.");
            Require(Enumerable.Range(0, preview.Width / 4).Any(x =>
                preview.GetPixel(x, preview.Height / 2).ToArgb() == stripe.ToArgb()),
                "The preview should paint the current draft stripe.");
        }
    }

    private static void CaptureSettingsScreenshots(string directory)
    {
        Directory.CreateDirectory(directory);
        Application.EnableVisualStyles();
        Assembly build = Assembly.LoadFrom(Path.GetFullPath("OfficeMailTicker.exe"));
        var fixture = new TickerOptions
        {
            MinAgeMinutes = 15,
            MaxAgeMinutes = 0,
            LaunchOutlook = true,
            KeepOutlookRunning = true,
            CloseOutlookOnExit = false,
            ExcludedSenderAddresses = new[] { "notifications@example.com", "reports@example.com", "workflow@example.com" },
            ExcludedFolders = new[]
            {
                new TickerFolder { Name = @"\\Почта команды\Входящие\Проекты\Согласования", StoreId = "team", EntryId = "reviews" },
                new TickerFolder { Name = @"\\Почта команды\Входящие\Рассылки", StoreId = "team", EntryId = "news" },
                new TickerFolder { Name = @"\\Демонстрационная почта\Архив\Уведомления", StoreId = "demo", EntryId = "notices" }
            }
        };
        for (int i = 0; i < ImportanceLevels.Length; i++)
            SetPriorityPair(fixture, ImportanceLevels[i], PreviewBackgrounds[i], PreviewStripes[i]);
        foreach (MailMarquee.Role role in MailMarquee.Roles)
        {
            bool subject = role == MailMarquee.Role.Subject;
            fixture.SetCardFont(role, new MailCardFont("Segoe UI", subject ? 14.67f : 13.33f,
                subject ? FontStyle.Bold : FontStyle.Regular));
        }

        using (var font = new Font("Segoe UI", 11f))
        using (Stream iconResource = build.GetManifestResourceStream("OutlookMailTicker.Ticker.ico"))
        using (var icon = new Icon(iconResource, new Size(32, 32)))
        using (Form dialog = OpenBuiltSettingsDialog(build, fixture, directory, font))
        {
            Require(dialog.Text == "Настройки почтовой ленты", "The built settings should show the title without the demo suffix.");
            dialog.Icon = icon;
            dialog.Show();
            var tabs = dialog.Controls.OfType<TabControl>().Single();
            var appearance = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == "Отображение писем");
            FindPreviewSelector(FindControls(appearance), 0).Checked = true;
            CaptureSettingsTab(dialog, tabs, directory, "Общие", "Settings-Display.png");
            CaptureSettingsTab(dialog, tabs, directory, "Письма", "Settings-Mail.png");
            TabPage mail = tabs.SelectedTab;
            int width = dialog.Width;
            dialog.Width = dialog.MinimumSize.Width;
            Application.DoEvents();
            var fields = FindControls(mail).OfType<ListBox>()
                .Single(item => item.AccessibleName == "Порядок полей в дереве переписки");
            mail.ScrollControlIntoView(fields.Parent);
            CaptureSettingsWindow(dialog, Path.Combine(directory, "Settings-Mail-Narrow.png"));
            dialog.Width = width;
            mail.AutoScrollPosition = Point.Empty;
            tabs.SelectedIndex = tabs.TabCount - 1;
            var soundChoice = FindControls(tabs.SelectedTab).OfType<ComboBox>()
                .Single(box => box.AccessibleName == "Сигнал нового письма");
            soundChoice.SelectedIndex = soundChoice.Items.Count - 1;
            CaptureSettingsTab(dialog, tabs, directory, "Оповещения", "Settings-Mail-Custom.png");
            CaptureSettingsTab(dialog, tabs, directory, "Исключения", "Settings-Folder-Exclusions.png");
            CaptureSettingsTab(dialog, tabs, directory, "Исключения", "Settings-Address-Exclusions.png");
            CaptureSettingsTab(dialog, tabs, directory, "Отображение писем", "Settings-Font-And-Color.png");
            CaptureSettingsTab(dialog, tabs, directory, "Outlook", "Settings-Outlook.png");
        }
    }

    private static Form OpenBuiltSettingsDialog(Assembly build, TickerOptions fixture, string directory, Font font)
    {
        Type optionsType = build.GetType(typeof(TickerOptions).FullName, true);
        MethodInfo load = optionsType.GetMethod("TryLoadFromPath", BindingFlags.Static | BindingFlags.NonPublic);
        string path = Path.Combine(directory, "fixture-" + Guid.NewGuid().ToString("N") + ".txt");
        var loadArguments = new object[] { path, null, null };
        try
        {
            File.WriteAllLines(path, fixture.Serialize());
            Require((bool)load.Invoke(null, loadArguments), "The built executable should load the screenshot fixture.");
        }
        finally
        {
            File.Delete(path);
        }

        Type dialogType = build.GetType(typeof(TickerSettingsDialog).FullName, true);
        ConstructorInfo constructor = dialogType.GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic).Single();
        Type folderType = build.GetType(typeof(TickerFolder).FullName, true);
        MethodInfo cancelPick = typeof(SettingsLoadRegressionTests)
            .GetMethod("CancelFixtureFolderPick", BindingFlags.Static | BindingFlags.NonPublic).MakeGenericMethod(folderType);
        Delegate pickFolder = Delegate.CreateDelegate(constructor.GetParameters()[3].ParameterType, cancelPick);
        return (Form)constructor.Invoke(new object[] { loadArguments[1], 20, false, pickFolder, font, false });
    }

    private static void CancelFixtureFolderPick<T>(Action<T> complete) where T : class
    {
        complete(null);
    }

    private static void CaptureSettingsTab(Form dialog, TabControl tabs, string directory, string tabName, string fileName)
    {
        tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(tab => tab.Text == tabName);
        CaptureSettingsWindow(dialog, Path.Combine(directory, fileName));
    }

    private static void CaptureSettingsWindow(Form dialog, string path)
    {
        Application.DoEvents();
        dialog.Refresh();
        using (var bitmap = new Bitmap(dialog.Width, dialog.Height))
        {
            const uint renderFullContent = 2;
            bool captured;
            using (Graphics graphics = Graphics.FromImage(bitmap))
            {
                IntPtr device = graphics.GetHdc();
                try { captured = PrintWindow(dialog.Handle, device, renderFullContent); }
                finally { graphics.ReleaseHdc(device); }
            }
            if (!captured || !ContainsContent(bitmap))
                dialog.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
            Require(ContainsContent(bitmap), "The settings screenshot should contain painted controls.");
            bitmap.Save(path, ImageFormat.Png);
        }
    }

    private static bool ContainsContent(Bitmap bitmap)
    {
        int light = 0;
        int dark = 0;
        for (int y = 10; y < bitmap.Height - 10; y += 6)
            for (int x = 10; x < bitmap.Width - 10; x += 6)
            {
                Color pixel = bitmap.GetPixel(x, y);
                if (pixel.GetBrightness() > 0.9f)
                    light++;
                else if (pixel.GetBrightness() < 0.45f)
                    dark++;
            }
        return light > 50 && dark > 20;
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PrintWindow(IntPtr window, IntPtr device, uint flags);

    private static System.Collections.Generic.IEnumerable<Control> FindControls(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (Control descendant in FindControls(child))
                yield return descendant;
        }
    }

    private static void ExpectDefaults(string path)
    {
        TickerOptions options;
        Exception error;
        Require(TickerOptions.TryLoadFromPath(path, out options, out error) && error == null &&
            options.Theme == TickerTheme.NikaS && options.ExcludedFolders.Length == 0 &&
            options.ExcludedSenderAddresses.Length == 0,
            "An absent options file should be treated as a first run.");
    }

    private static void ExpectFailure(string path)
    {
        TickerOptions options;
        Exception error;
        Require(!TickerOptions.TryLoadFromPath(path, out options, out error) && options == null && error != null,
            "Inaccessible or malformed settings should not produce permissive defaults.");
    }

    private static string Encode(string value)
    {
        return Convert.ToBase64String(Encoding.UTF8.GetBytes(value));
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}

