using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OutlookMailTicker;

internal static class ConversationWindowTests
{
    internal static void Run()
    {
        MailPreview first = Preview("first", "Ольга", "Запрос уточнений", 9);
        MailPreview parent = Preview("parent", "Алексей", "Уточнение по срокам", 10);
        MailPreview selected = Preview("selected", "Анна", "Подтверждение сроков", 11);
        MailPreview sibling = Preview("sibling", "Мария", "Другая ветка", 12);
        first.FolderName = @"\\Почта\Входящие";
        parent.FolderName = @"\\Почта\Отправленные";
        selected.FolderName = @"\\Почта\Проекты";
        var snapshot = new OutlookConversationSnapshot(new[]
        {
            new OutlookConversationNode(1, null, first, false, direction: OutlookMessageDirection.Incoming),
            new OutlookConversationNode(2, 1, parent, false, direction: OutlookMessageDirection.Outgoing, isReadConfirmed: true),
            new OutlookConversationNode(3, 2, selected, true, direction: OutlookMessageDirection.Incoming),
            new OutlookConversationNode(4, 1, sibling, false, direction: OutlookMessageDirection.Outgoing)
        }, 3, 2, OutlookReplyToStatus.Confirmed, false);

        CheckTree(snapshot, first, parent, selected);
        CheckMeetingIcons();
        CheckPreview(snapshot, parent, selected);
        CheckStableLayout();
        CheckHorizontalScrollOnOpen();
        CheckPlacement();
        CheckDemo(snapshot);
        CheckRequestFromList(selected, sibling);

        string screenshots = Environment.GetEnvironmentVariable("TICKER_SETTINGS_SCREENSHOT_DIR");
        if (!string.IsNullOrWhiteSpace(screenshots) && !SystemInformation.HighContrast)
            CaptureScreenshots(screenshots, snapshot);
    }

    private static void CheckTree(OutlookConversationSnapshot snapshot, MailPreview first, MailPreview parent,
        MailPreview selected)
    {
        var opened = new List<MailPreview>();
        using (var window = new ConversationWindow(false, TickerTheme.NikaS, opened.Add))
        {
            window.Show();
            window.SetLoading(selected);
            Application.DoEvents();
            var tree = Controls<TreeView>(window).Single();
            var status = window.Controls.Find("conversationStatus", true).OfType<Label>().Single();
            var reply = window.Controls.Find("replyLink", true).OfType<LinkLabel>().Single();
            Button open = FindButton(window, "Открыть в Outlook");
            Require(status.Visible && status.Text.Contains("Загрузка переписки Outlook") && !open.Enabled,
                "A pending Outlook request should be identified and should not open a stale mail.");

            window.SetConversation(snapshot);
            Application.DoEvents();
            TreeNode root = FindNode(tree, 1);
            TreeNode expectedParent = FindNode(tree, 2);
            TreeNode expectedSelection = FindNode(tree, 3);
            TreeNode sibling = FindNode(tree, 4);
            Require(root.Parent == null && expectedParent.Parent == root && expectedSelection.Parent == expectedParent &&
                sibling.Parent == root, "The tree should preserve the explicit reply hierarchy and its separate branch.");
            Require(tree.SelectedNode == expectedSelection && root.IsExpanded && expectedParent.IsExpanded &&
                expectedSelection.IsVisible, "Opening the conversation from a selected mail should expand its ancestors and reveal it.");
            Require(tree.ImageList.Images.Count == ConversationMeeting.ImageCount + 2 && root.ImageIndex != expectedSelection.ImageIndex &&
                root.ImageIndex != sibling.ImageIndex && sibling.ImageIndex != expectedParent.ImageIndex &&
                expectedParent.ImageIndex != root.ImageIndex && expectedParent.SelectedImageIndex == expectedParent.ImageIndex,
                "Incoming, outgoing and confirmed outgoing letters should display distinct icons on selection as well.");
            if (!SystemInformation.HighContrast)
            {
                CheckDirectionColors(tree.ImageList, root.ImageIndex, expectedSelection.ImageIndex, sibling.ImageIndex, expectedParent.ImageIndex);
                window.ApplyTheme(TickerTheme.NikaS, true);
                CheckDirectionColors(tree.ImageList, root.ImageIndex, expectedSelection.ImageIndex, sibling.ImageIndex, expectedParent.ImageIndex);
                window.ApplyTheme(TickerTheme.NikaS, false);
            }
            Require(root.ToolTipText.StartsWith("Входящее письмо · ", StringComparison.Ordinal) &&
                sibling.ToolTipText.StartsWith("Исходящее письмо · ", StringComparison.Ordinal) &&
                !sibling.ToolTipText.Contains("Прочтение подтверждено") &&
                expectedParent.ToolTipText.Contains("Прочтение подтверждено") && tree.AccessibleDescription == "Входящее письмо · Не прочитано",
                "Direction and confirmed reading should also have textual descriptions.");
            Require(reply.Visible && reply.Enabled && reply.Text.Contains(parent.Subject) && !reply.Text.Contains(first.Subject) &&
                Controls<Label>(window).Any(label => label.Visible && label.Text == "Ответ на"),
                "Reply to should point to the selected mail's direct ancestor.");
            Require(expectedSelection.Text == "Непрочитано · Анна · 11.12.2026 11:00 · Подтверждение сроков · Проекты" &&
                reply.Text == "Алексей · 11.12.2026 10:00 · Уточнение по срокам · Отправленные",
                "The default order should retain the three fields with the folder display name at the end.");

            window.SetFieldOrder(new[] { ConversationField.Subject, ConversationField.Received, ConversationField.Sender });
            Require(expectedSelection.Text == "Непрочитано · Подтверждение сроков · 11.12.2026 11:00 · Анна · Проекты" &&
                expectedSelection.ToolTipText.EndsWith("Подтверждение сроков · 11.12.2026 11:00 · Анна · Проекты", StringComparison.Ordinal) &&
                sibling.Text == "Другая ветка · 11.12.2026 12:00 · Мария" &&
                reply.Text == "Уточнение по срокам · 11.12.2026 10:00 · Алексей · Отправленные" &&
                tree.SelectedNode == expectedSelection && root.IsExpanded && expectedParent.IsExpanded,
                "A changed field order should update titles, tips and reply links without moving the selection or collapsing the tree.");
            Require(open.Enabled, "A selected message should enable Open.");
            open.PerformClick();

            var replyArgs = new LinkLabelLinkClickedEventArgs(reply.Links[0]);
            typeof(LinkLabel).GetMethod("OnLinkClicked", BindingFlags.Instance | BindingFlags.NonPublic)
                .Invoke(reply, new object[] { replyArgs });
            Require(tree.SelectedNode == expectedParent && expectedParent.IsVisible &&
                tree.AccessibleDescription == "Исходящее письмо · Прочтение подтверждено" &&
                Controls<Label>(window).Any(label => label.Visible && label.Text == "Родитель в Outlook"),
                "Activating Reply to should select and reveal that exact parent in the tree.");
            open.PerformClick();
            Require(opened.SequenceEqual(new[] { selected, parent }), "Open should receive the selected mail at each step.");

            root.Collapse();
            Require(!root.IsExpanded && !expectedSelection.IsVisible, "A collapsed tree branch should hide its descendants.");
            root.Expand();
            expectedParent.Expand();
            Require(root.IsExpanded && expectedParent.IsExpanded && expectedSelection.IsVisible,
                "Expanding the branch should reveal its descendants again.");

            const string partialReason = "Не удалось открыть некоторые элементы переписки в Outlook.";
            window.SetConversation(new OutlookConversationSnapshot(new[]
            {
                new OutlookConversationNode(3, null, selected, true)
            }, 3, null, OutlookReplyToStatus.Unavailable, true, partialReason));
            Application.DoEvents();
            TreeNode unknown = FindNode(tree, 3);
            const string unknownDirection = "Направление письма не определено";
            Require(unknown.ImageIndex == 0 && unknown.SelectedImageIndex == 0 &&
                !FindGlyphColor(tree.ImageList, unknown.ImageIndex, pixel => true, 128).IsEmpty &&
                unknown.ToolTipText.StartsWith(unknownDirection + " · ", StringComparison.Ordinal) &&
                tree.AccessibleDescription == unknownDirection,
                "A selected message with unknown direction should show the neutral envelope and explain its status.");
            Require(status.Visible && status.Text == partialReason,
                "The conversation window should display the reason given by the provider.");
            Require(Controls<Label>(window).Any(label => label.Visible && label.Text.Contains("Исходное письмо недоступно")) &&
                (!reply.Visible || !reply.Enabled), "A missing parent should be explained without a working link.");

            const string error = "Не удалось загрузить переписку Outlook.";
            window.SetError(error);
            Application.DoEvents();
            Require(status.Visible && status.Text.Contains(error) && tree.Nodes.Count == 0 && !open.Enabled,
                "An unavailable conversation should clear stale rows and leave Open disabled.");
        }
    }

    private static void CheckMeetingIcons()
    {
        MailPreview meeting = Preview("meeting", "Анна", "Совещание", 10);
        MailPreview accepted = Preview("accepted", "Ольга", "Принято: Совещание", 11);
        MailPreview declined = Preview("declined", "Алексей", "Отклонено: Совещание", 12);
        meeting.MeetingStatus = ConversationMeetingStatus.Meeting;
        accepted.MeetingStatus = ConversationMeetingStatus.Accepted;
        declined.MeetingStatus = ConversationMeetingStatus.Declined;
        var snapshot = new OutlookConversationSnapshot(new[]
        {
            new OutlookConversationNode(1, null, meeting, false, direction: OutlookMessageDirection.Outgoing),
            new OutlookConversationNode(2, 1, accepted, false, direction: OutlookMessageDirection.Incoming),
            new OutlookConversationNode(3, 1, declined, false)
        }, 2, 1, OutlookReplyToStatus.Confirmed, false);

        using (var window = new ConversationWindow(false, TickerTheme.NikaS, null))
        {
            window.SetConversation(snapshot);
            window.Show();
            Application.DoEvents();
            var tree = Controls<TreeView>(window).Single();
            TreeNode invitation = FindNode(tree, 1);
            TreeNode confirmation = FindNode(tree, 2);
            TreeNode refusal = FindNode(tree, 3);
            Require(invitation.ImageIndex >= 4 && confirmation.ImageIndex >= 4 && refusal.ImageIndex >= 4 &&
                invitation.ImageIndex != confirmation.ImageIndex && invitation.ImageIndex != refusal.ImageIndex &&
                confirmation.ImageIndex != refusal.ImageIndex && confirmation.SelectedImageIndex == confirmation.ImageIndex,
                "A meeting and its accepted or declined responses should have distinct calendar icons instead of mail arrows.");
            Require(HasMeetingDescription(invitation, meeting) && HasMeetingDescription(confirmation, accepted) &&
                HasMeetingDescription(refusal, declined) && tree.AccessibleDescription ==
                ConversationMeeting.Describe(accepted.MeetingStatus) + " · Входящее письмо",
                "Meeting status and message direction should also be available as text.");
            tree.SelectedNode = refusal;
            Require(tree.AccessibleDescription == ConversationMeeting.Describe(declined.MeetingStatus),
                "An undetermined direction should not replace a known meeting status.");
        }
    }

    private static bool HasMeetingDescription(TreeNode node, MailPreview mail)
    {
        string description = ConversationMeeting.Describe(mail.MeetingStatus);
        return !string.IsNullOrEmpty(description) && node.ToolTipText.StartsWith(description + " · ", StringComparison.Ordinal);
    }

    private static void CheckDirectionColors(ImageList images, int read, int unread, int outgoing, int confirmed)
    {
        Func<Color, bool> blue = pixel => pixel.B > pixel.G && pixel.B > pixel.R;
        Func<Color, bool> green = pixel => pixel.G - pixel.B >= 45 && pixel.G - pixel.R >= 45;
        Require(!FindGlyphColor(images, read, green).IsEmpty &&
            !FindGlyphColor(images, unread, blue).IsEmpty, "Read and unread envelopes use distinct colors.");
        Require(FindGlyphColor(images, outgoing, green).IsEmpty && !FindGlyphColor(images, confirmed, green).IsEmpty,
            "Confirmed reading adds green checkmarks.");
    }

    private static Color SampleGlyph(ImageList images, int index, double x, double y)
    {
        using (var bitmap = (Bitmap)images.Images[index])
            return bitmap.GetPixel((int)(bitmap.Width * x / 28.0), (int)(bitmap.Height * y / 18.0));
    }

    private static double RelativeLuminance(Color color)
    {
        return 0.2126 * LinearChannel(color.R) + 0.7152 * LinearChannel(color.G) + 0.0722 * LinearChannel(color.B);
    }

    private static double LinearChannel(byte channel)
    {
        double value = channel / 255.0;
        return value <= 0.04045 ? value / 12.92 : Math.Pow((value + 0.055) / 1.055, 2.4);
    }

    private static Color FindGlyphColor(ImageList images, int index, Func<Color, bool> matches, int minimumAlpha = 240)
    {
        using (var bitmap = (Bitmap)images.Images[index])
            for (int y = 0; y < bitmap.Height; y++)
                for (int x = 0; x < bitmap.Width; x++)
                {
                    Color pixel = bitmap.GetPixel(x, y);
                    if (pixel.A > minimumAlpha && matches(pixel))
                        return pixel;
                }
        return Color.Empty;
    }

    private static void CheckPreview(OutlookConversationSnapshot snapshot, MailPreview parent, MailPreview selected)
    {
        var requests = new List<MailPreview>();
        using (var window = new ConversationWindow(false, TickerTheme.NikaS, null))
        {
            window.PreviewRequested += requests.Add;
            window.SetConversation(snapshot);
            window.Show();
            Application.DoEvents();
            var split = Controls<SplitContainer>(window).Single();
            var tree = Controls<TreeView>(window).Single();
            var body = window.Controls.Find("conversationPreviewText", true).OfType<TextBox>().Single();
            var status = window.Controls.Find("conversationPreviewStatus", true).OfType<Label>().Single();
            var toggle = FindButton(window, "Быстрый просмотр");
            Require(split.Panel2Collapsed && requests.Count == 0 && !body.Visible,
                "A new conversation should keep the preview closed and should not request message bodies.");

            toggle.PerformClick();
            MailPreview firstRequest = requests.Single();
            Require(!split.Panel2Collapsed && split.Panel2.Height > 0 && split.Panel1.Height > 0 &&
                firstRequest.EntryId == selected.EntryId && status.Text.Contains("Загрузка письма"),
                "Opening the lower preview should keep the tree visible and request only the selected mail.");
            const string text = "Текст выбранного письма.\r\nВторая строка.";
            window.SetPreview(firstRequest, text, null);
            Require(body.Visible && body.ReadOnly && body.Multiline && body.Text == text && !status.Visible,
                "The lower pane should show the body as selectable, read-only plain text.");

            tree.SelectedNode = FindNode(tree, 2);
            Require(requests.Count == 2 && requests[1].EntryId == parent.EntryId && !body.Visible,
                "Selecting another message should request its body and clear the previous text.");
            tree.SelectedNode = FindNode(tree, 3);
            Require(requests.Count == 3 && requests[2].EntryId == selected.EntryId &&
                !ReferenceEquals(firstRequest, requests[2]), "Returning to a mail should start a fresh preview request.");
            window.SetPreview(firstRequest, "Устаревший текст", null);
            Require(!body.Visible && status.Text.Contains("Загрузка письма"),
                "An older request for the reselected message should not overwrite its current preview.");
            window.SetPreview(requests[2], null, "Нет доступа к письму.");
            Require(status.Visible && status.Text == "Нет доступа к письму." && !body.Visible,
                "The preview should report read errors without showing stale text.");

            toggle.PerformClick();
            Require(split.Panel2Collapsed && requests.Count == 4 && requests[3] == null && !body.Visible &&
                tree.SelectedNode == FindNode(tree, 3), "Closing the preview should cancel its request and preserve selection.");
            toggle.PerformClick();
            window.SetPreview(requests[4], "", null);
            Require(status.Visible && status.Text == "В письме нет текста." && !body.Visible,
                "An empty message body should have its own preview status.");
        }
    }

    private static void CheckDemo(OutlookConversationSnapshot snapshot)
    {
        bool opened = false;
        using (var window = new ConversationWindow(true, TickerTheme.NikaS, delegate { opened = true; }))
        {
            window.SetConversation(snapshot);
            window.Show();
            Application.DoEvents();
            var tree = Controls<TreeView>(window).Single();
            Button open = FindButton(window, "Открыть в Outlook");
            Require(tree.SelectedNode == FindNode(tree, 3) && (!open.Visible || !open.Enabled),
                "The demo tree should select its fixture letter and keep Outlook actions unavailable.");
            open.PerformClick();
            Require(!opened, "The demo action should never call Outlook.");
        }
    }

    private static void CheckPlacement()
    {
        const int enterSizeMove = 0x0231;
        const int exitSizeMove = 0x0232;
        string fileName = "test-conversation-placement-" + Guid.NewGuid().ToString("N") + ".txt";
        string path = SettingsFile.GetPath(fileName);
        Require(path != null, "The conversation placement test needs local application data.");

        try
        {
            using (var window = new ConversationWindow(false, TickerTheme.NikaS, null))
            {
                window.RememberPlacement(fileName);
                window.Show();
                Application.DoEvents();
                Rectangle area = Screen.FromControl(window).WorkingArea;
                int width = Math.Max(window.MinimumSize.Width, Math.Min(area.Width - 90, 700));
                int height = Math.Max(window.MinimumSize.Height, Math.Min(area.Height - 90, 420));
                SendMessage(window.Handle, enterSizeMove, IntPtr.Zero, IntPtr.Zero);
                window.Bounds = TickerLayout.Fit(area, new Rectangle(area.Left + 42, area.Top + 35, width, height), width);
                SendMessage(window.Handle, exitSizeMove, IntPtr.Zero, IntPtr.Zero);
                Rectangle moved = window.Bounds;

                using (var reopened = new ConversationWindow(false, TickerTheme.NikaS, null))
                {
                    reopened.RememberPlacement(fileName);
                    reopened.Show();
                    Application.DoEvents();
                    Require(reopened.Bounds == moved,
                        "The next conversation window should restore its position and size even before the moved window closes.");
                }

                window.Location = new Point(area.Right - window.Width, area.Bottom - window.Height);
                Rectangle lastBounds = window.Bounds;
                int dpi = window.DeviceDpi;
                Size minimumSize = window.MinimumSize;
                FindButton(window, "Закрыть").PerformClick();
                DialogPlacement saved = DialogPlacement.Load(fileName);
                Require(window.IsDisposed && saved != null && saved.Restore(area, dpi, minimumSize) == lastBounds,
                    "Closing the conversation should still save its latest normal position and size.");
            }
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static void CheckStableLayout()
    {
        MailPreview first = Preview("long-parent", "Алексей", new string('Я', 250), 10);
        MailPreview forward = Preview("forward", "Анна", "FW: Рабочий план", 11);
        MailPreview unresolvedForward = Preview("unresolved-forward", "Мария", "\u200EFW\uFF1A Рабочий план", 12);
        MailPreview unresolvedReply = Preview("unresolved-reply", "Анна", "Re: Рабочий план", 13);
        MailPreview inferredForward = Preview("inferred-forward", "Мария", "FW: Рабочий план", 14);
        var items = new[]
        {
            new OutlookConversationNode(2, 1, forward, true),
            new OutlookConversationNode(1, null, first, false),
            new OutlookConversationNode(3, null, unresolvedForward, false),
            new OutlookConversationNode(4, null, unresolvedReply, false),
            new OutlookConversationNode(5, 1, inferredForward, false, parentInferred: true)
        };
        using (var window = new ConversationWindow(false, TickerTheme.NikaS, null))
        {
            window.SetConversation(new OutlookConversationSnapshot(items, 2, 1, OutlookReplyToStatus.Outlook, true));
            window.Show();
            Application.DoEvents();
            var split = Controls<SplitContainer>(window).Single();
            var tree = Controls<TreeView>(window).Single();
            var reply = window.Controls.Find("replyLink", true).OfType<LinkLabel>().Single();
            FindButton(window, "Быстрый просмотр").PerformClick();
            Application.DoEvents();
            var splitBounds = split.Bounds;
            var treeBounds = tree.Bounds;
            var splitter = split.SplitterDistance;
            TreeNode root = FindNode(tree, 1);
            Require(tree.SelectedNode == FindNode(tree, 2) && tree.SelectedNode.Parent == root && root.IsExpanded &&
                tree.Nodes.Count == 3 && tree.Nodes[0] == root,
                "A forward listed before its source should appear nested and keep the original roots in order.");
            Require(reply.Visible && reply.TabStop && reply.AccessibleName.Contains(first.Subject) &&
                Controls<Label>(window).Any(label => label.Visible && label.Text == "Переслано из"),
                "A forward with a known source should retain the full clickable source without growing its row.");

            tree.SelectedNode = root;
            Application.DoEvents();
            Require(!reply.Visible && !reply.TabStop && split.Bounds == splitBounds && tree.Bounds == treeBounds &&
                !split.Panel2Collapsed && split.SplitterDistance == splitter &&
                !Controls<Label>(window).Any(label => label.Visible && label.Text == "Связь не определена."),
                "Selecting a root message should leave the tree and its open preview in place.");

            foreach (int id in new[] { 3, 4 })
            {
                tree.SelectedNode = FindNode(tree, id);
                Application.DoEvents();
                Require(!reply.Visible && !reply.TabStop &&
                    Controls<Label>(window).Any(label => label.Visible && label.Text == "Исходное письмо") &&
                    Controls<Label>(window).Any(label => label.Visible && label.Text == "Связь не определена.") &&
                    split.Bounds == splitBounds && tree.Bounds == treeBounds && split.SplitterDistance == splitter,
                    "A reply or forward subject without a confirmed source should explain the missing link in the same row.");
            }

            TreeNode inferred = FindNode(tree, 5);
            Require(inferred.ToolTipText.Contains("Связь предположена по теме и участникам переписки."),
                "The node tooltip should distinguish an inferred link before the node is selected.");
            tree.SelectedNode = inferred;
            Application.DoEvents();
            RequireInferredLink(window, tree, reply, first.Subject);

            window.SetConversation(new OutlookConversationSnapshot(items, 5, 1, OutlookReplyToStatus.Inferred, false));
            Application.DoEvents();
            RequireInferredLink(window, tree, reply, first.Subject);

            window.SetConversation(new OutlookConversationSnapshot(items, 3, null, OutlookReplyToStatus.Unavailable, false));
            Application.DoEvents();
            Require(Controls<Label>(window).Any(label => label.Visible && label.Text == "Исходное письмо недоступно.") &&
                split.Bounds == splitBounds && tree.Bounds == treeBounds && split.SplitterDistance == splitter,
                "An unavailable reference and a hidden Outlook status should not move the tree or splitter.");
        }
    }

    private static void RequireInferredLink(ConversationWindow window, TreeView tree, LinkLabel reply, string subject)
    {
        const string hint = "Связь предположена по теме и участникам переписки.";
        Require(reply.Visible && reply.TabStop && reply.AccessibleName.Contains(subject) &&
            reply.AccessibleName.Contains(hint) && tree.AccessibleDescription.Contains(hint) &&
            Controls<Label>(window).Any(label => label.Visible && label.Text == "Вероятный источник"),
            "An inferred original should remain clickable and expose the uncertainty both visually and to accessibility tools.");
    }

    private static void CheckHorizontalScrollOnOpen()
    {
        const int selectedId = 32;
        var items = new OutlookConversationNode[selectedId];
        for (int id = 1; id <= selectedId; id++)
        {
            string subject = id == selectedId ? new string('Ш', 260) : "Письмо";
            MailPreview mail = Preview(id.ToString(CultureInfo.InvariantCulture), "Алексей", subject, 10);
            items[id - 1] = new OutlookConversationNode(id, id == 1 ? (int?)null : id - 1, mail, false);
        }
        var snapshot = new OutlookConversationSnapshot(items, selectedId, selectedId - 1, OutlookReplyToStatus.Outlook, false);
        using (var window = new ConversationWindow(false, TickerTheme.NikaS, null))
        {
            window.ClientSize = new Size(540, 360);
            window.SetConversation(snapshot);
            window.Show();
            Application.DoEvents();
            var tree = Controls<TreeView>(window).Single();
            RequireOpenedAtLeft(tree, selectedId);

            const int wmHorizontalScroll = 0x0114;
            const int scrollRight = 7;
            SendMessage(tree.Handle, wmHorizontalScroll, new IntPtr(scrollRight), IntPtr.Zero);
            window.Refresh();
            Application.DoEvents();
            ScrollInfo manual = ReadHorizontalScroll(tree);
            Require(manual.Position > manual.Minimum, "Manual scrolling should stay available after opening a conversation.");

            window.SetLoading(items[selectedId - 1].Message);
            window.SetConversation(snapshot);
            Application.DoEvents();
            RequireOpenedAtLeft(tree, selectedId);
        }
    }

    private static void RequireOpenedAtLeft(TreeView tree, int selectedId)
    {
        ScrollInfo horizontal = ReadHorizontalScroll(tree);
        TreeNode selected = FindNode(tree, selectedId);
        TreeNode visible = tree.TopNode;
        for (int remaining = tree.VisibleCount; remaining > 0 && visible != null && visible != selected; remaining--)
            visible = visible.NextVisibleNode;
        Require(horizontal.Maximum > horizontal.Minimum && horizontal.Position == horizontal.Minimum &&
            tree.SelectedNode == selected && selected.Parent.IsExpanded && visible == selected,
            "Opening the tree should preserve its left edge and reveal the selected mail vertically.");
    }

    private static ScrollInfo ReadHorizontalScroll(TreeView tree)
    {
        const uint rangeAndPosition = 0x0005;
        const int horizontalBar = 0;
        var info = new ScrollInfo { Size = (uint)Marshal.SizeOf(typeof(ScrollInfo)), Mask = rangeAndPosition };
        Require(GetScrollInfo(tree.Handle, horizontalBar, ref info), "The long fixture should have a native horizontal scrollbar.");
        return info;
    }

    private static void CheckRequestFromList(MailPreview selected, MailPreview newer)
    {
        using (var window = new UnreadWindow(false, TickerTheme.NikaS, null))
        {
            MailPreview requested = null;
            window.ConversationRequested += mail => requested = mail;
            window.Show();
            var grid = Controls<DataGridView>(window).Single();
            Button conversation = FindButton(window, "Показать в дереве переписки");
            Require(!conversation.Enabled, "The list should not request a conversation before receiving mail.");
            window.SetMessages(new[] { selected, newer }, null);
            grid.CurrentCell = grid.Rows[1].Cells[0];
            Require((string)grid.CurrentRow.Cells[1].Value == selected.Subject && conversation.Enabled,
                "The context action should refer to the current letter in the newest-first list.");
            conversation.PerformClick();
            Require(ReferenceEquals(requested, selected), "The list should pass the selected mail, including its identity.");
        }
    }

    private static void CaptureScreenshots(string directory, OutlookConversationSnapshot snapshot)
    {
        Directory.CreateDirectory(directory);
        foreach (bool dark in new[] { false, true })
        {
            using (var window = new ConversationWindow(true, TickerTheme.NikaS, null, dark))
            {
                window.SetConversation(snapshot);
                window.Show();
                Application.DoEvents();
                window.Refresh();

                Color header = dark ? Color.FromArgb(0x49, 0x3A, 0x18) : Color.FromArgb(0xFF, 0xE9, 0xA8);
                Color surface = Controls<TreeView>(window).Single().BackColor;
                using (var bitmap = new Bitmap(window.Width, window.Height, PixelFormat.Format24bppRgb))
                {
                    const uint renderFullContent = 2;
                    bool printed;
                    using (Graphics graphics = Graphics.FromImage(bitmap))
                    {
                        IntPtr device = graphics.GetHdc();
                        try { printed = PrintWindow(window.Handle, device, renderFullContent); }
                        finally { graphics.ReleaseHdc(device); }
                    }
                    if (!printed || !HasPaintedSurfaces(bitmap, header, surface))
                        window.DrawToBitmap(bitmap, new Rectangle(Point.Empty, bitmap.Size));
                    Require(HasPaintedSurfaces(bitmap, header, surface),
                        "The conversation screenshot should include its painted header and content.");
                    bitmap.Save(Path.Combine(directory, dark ? "Conversation-Dark.png" : "Conversation-Light.png"), ImageFormat.Png);
                }
            }
        }
    }

    private static bool HasPaintedSurfaces(Bitmap bitmap, Color header, Color surface)
    {
        int headerPixels = 0;
        int surfacePixels = 0;
        int headerArgb = header.ToArgb();
        int surfaceArgb = surface.ToArgb();
        for (int y = 10; y < bitmap.Height - 10; y += 6)
            for (int x = 10; x < bitmap.Width - 10; x += 6)
            {
                int pixel = bitmap.GetPixel(x, y).ToArgb();
                if (y < 80 && pixel == headerArgb)
                    headerPixels++;
                if (y >= 80 && pixel == surfaceArgb)
                    surfacePixels++;
            }
        return headerPixels > 40 && surfacePixels > 100;
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PrintWindow(IntPtr window, IntPtr device, uint flags);

    [StructLayout(LayoutKind.Sequential)]
    private struct ScrollInfo
    {
        internal uint Size;
        internal uint Mask;
        internal int Minimum;
        internal int Maximum;
        internal uint PageSize;
        internal int Position;
        internal int TrackPosition;
    }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetScrollInfo(IntPtr handle, int bar, ref ScrollInfo info);

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr handle, int message, IntPtr wParam, IntPtr lParam);

    private static MailPreview Preview(string id, string sender, string subject, int hour)
    {
        return new MailPreview
        {
            EntryId = id,
            StoreId = "fixture",
            Sender = sender,
            Subject = subject,
            Received = new DateTime(2026, 12, 11, hour, 0, 0)
        };
    }

    private static TreeNode FindNode(TreeView tree, int id)
    {
        return tree.Nodes.Find(id.ToString(CultureInfo.InvariantCulture), true).Single();
    }

    private static Button FindButton(Control root, string text)
    {
        return Controls<Button>(root).Single(button => button.Text == text);
    }

    private static IEnumerable<T> Controls<T>(Control root) where T : Control
    {
        foreach (Control child in root.Controls)
        {
            T match = child as T;
            if (match != null)
                yield return match;
            foreach (T nested in Controls<T>(child))
                yield return nested;
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
