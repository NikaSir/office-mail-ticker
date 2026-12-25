using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

internal static class OutlookPaneControlTests
{
    private const BindingFlags Internal = BindingFlags.Instance | BindingFlags.NonPublic;
    private const int WmLeftButtonDoubleClick = 0x0203;
    private const int MouseLeftButtonDown = 0x0001;

    internal static void Run()
    {
        string options = Path.GetTempFileName();
        try
        {
            CheckPane(options);
        }
        finally
        {
            File.Delete(options);
        }
        Console.WriteLine("PASS Outlook conversation pane UI and COM control interfaces");
    }

    private static void CheckPane(string options)
    {
        var assembly = Assembly.LoadFrom(Path.GetFullPath("OfficeMailTicker.Addin.dll"));
        CheckUnverifiedLaunches(assembly);
        CheckStoredPaneLayout(assembly);
        var controlType = assembly.GetType("NikaS.OutlookMailTicker.Addin.OutlookPaneControl", true);
        var constructor = controlType.GetConstructor(Internal, null, new[] { typeof(string) }, null);
        File.WriteAllLines(options, new[] { "Speed=58", "ConversationFieldOrder=Subject,Received,Sender" });
        using (var pane = (UserControl)constructor.Invoke(new object[] { options }))
        using (var frame = new Form { ClientSize = new Size(420, 400) })
        {
            CheckComInterface(pane, "00020400-0000-0000-C000-000000000046", "IDispatch");
            CheckComInterface(pane, "00000112-0000-0000-C000-000000000046", "IOleObject");

            pane.Dock = DockStyle.Fill;
            frame.Controls.Add(pane);
            frame.Show();
            Application.DoEvents();

            var content = pane.Controls.Find("conversationContent", false).OfType<Panel>().Single();
            var tree = pane.Controls.Find("conversationTree", true).OfType<TreeView>().Single();
            var status = pane.Controls.Find("conversationStatus", true).OfType<Label>().Single();
            Require(pane.Controls.Count == 1 && content.Controls.Count == 2 &&
                tree.Parent == content && status.Parent == content,
                "Only the tree and its status belong inside the Outlook pane frame.");
            MethodInfo setDockPosition = controlType.GetMethod("SetDockPosition", Internal);
            CheckDockSeparator(pane, content, setDockPosition, 0, DockStyle.Right);
            CheckDockSeparator(pane, content, setDockPosition, 1, DockStyle.Bottom);
            CheckHorizontalInsetPaint(pane, content.Bottom, pane.ClientSize.Height);
            CheckDockSeparator(pane, content, setDockPosition, 2, DockStyle.Left);
            CheckDockSeparator(pane, content, setDockPosition, 4, DockStyle.Top);
            CheckDockSeparator(pane, content, setDockPosition, 3, DockStyle.Top);
            CheckHorizontalInsetPaint(pane, 0, content.Top);

            Require(status.Visible && status.Text.Contains("Выделите письмо или встречу") && !tree.Visible,
                "The empty pane should explain how to select a message or meeting.");

            MethodInfo refresh = controlType.GetMethod("RefreshFieldOrder", Internal);
            refresh.Invoke(pane, null);
            object conversation = ConversationFor(assembly);
            MethodInfo setConversation = controlType.GetMethod("SetConversation", Internal);
            setConversation.Invoke(pane, new[] { conversation });
            Application.DoEvents();
            Require(tree.Visible && tree.Nodes.Count == 1, "The original should appear as the root of the conversation.");
            TreeNode original = tree.Nodes[0];
            TreeNode selected = original.Nodes[0];
            Require(original.IsExpanded && selected.IsVisible && selected == tree.SelectedNode,
                "The pane should show the selected Outlook message under its original.");
            Require(original.ImageIndex != selected.ImageIndex && original.ToolTipText.Contains("прочтение подтверждено"),
                "The direction and read confirmation should have native icons and readable tooltips.");
            Require(!status.Visible && tree.Bounds == content.DisplayRectangle,
                "A confirmed reply should appear only in the tree without an extra source row above it.");
            Require(selected.Text == "Второе письмо · 11.12.2026 12:40 · Анна · Входящие",
                "The pane should apply the field order from the saved Ticker settings.");
            CheckInactiveSelection(frame, pane, tree, selected);

            DateTime previousWrite = File.GetLastWriteTimeUtc(options);
            File.WriteAllText(options, "ConversationFieldOrder=Received,Unknown,Sender,Received,Subject");
            File.SetLastWriteTimeUtc(options, previousWrite.AddSeconds(3));
            refresh.Invoke(pane, null);
            Require(selected.Text == "11.12.2026 12:40 · Анна · Второе письмо · Входящие" &&
                selected.ToolTipText.EndsWith(selected.Text, StringComparison.Ordinal) &&
                tree.SelectedNode == selected && original.IsExpanded,
                "A saved change should update visible text and tooltips in place without resetting the branch.");

            CheckMailActions(controlType, pane, tree, original);

            CheckUnknownDirectionGlyph(tree, original.Nodes[1]);

            const string partialReason = "Outlook не открыл все записи переписки.";
            setConversation.Invoke(pane, new[] { ConversationFor(assembly, partialReason, true) });
            Application.DoEvents();
            Require(status.Visible && status.Text == partialReason && status.Bottom == tree.Top &&
                status.BackColor == SystemColors.Window && status.ForeColor == SystemColors.WindowText,
                "A partial conversation should show its exact reason in the window-colored row above the tree.");
            Require(tree.Visible && tree.Nodes.Count == 1 && tree.Nodes[0].IsExpanded &&
                tree.Nodes[0].Nodes.Count == 2 && tree.SelectedNode == tree.Nodes[0].Nodes[0],
                "A partial conversation should keep the available branch and select the requested message.");
            TreeNode partialSelection = tree.SelectedNode;
            const string navigationError = "Outlook не удалось выбрать это письмо.";
            MethodInfo showNavigationError = controlType.GetMethod("ShowNavigationError", Internal);
            showNavigationError.Invoke(pane, new object[] { navigationError });
            Require(status.Visible && status.Text == navigationError && tree.Visible && tree.SelectedNode == partialSelection,
                "A failed Outlook navigation should explain the failure without clearing the selected branch.");
            showNavigationError.Invoke(pane, new object[] { null });
            Require(status.Visible && status.Text == partialReason && tree.SelectedNode == partialSelection,
                "Clearing a navigation error should restore the conversation's previous status and selection.");
            setConversation.Invoke(pane, new[] { conversation });
            Application.DoEvents();
            Require(!status.Visible && tree.Visible && tree.Bounds == content.DisplayRectangle,
                "A complete conversation should clear its earlier reason and reclaim the status row.");

            CheckMeetingNodes(assembly, controlType, pane, tree);
            controlType.GetMethod("SetStatus", Internal).Invoke(pane, new object[] { "Загрузка…" });
            Require(!tree.Visible && tree.SelectedNode == null && status.Visible && status.Text == "Загрузка…",
                "Loading another conversation should clear the previous tree and selection.");
        }
    }

    private static void CheckUnverifiedLaunches(Assembly assembly)
    {
        string missing = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"), "OfficeMailTicker.exe");
        Type connect = assembly.GetType("NikaS.OutlookMailTicker.Addin.Connect", true);
        MethodInfo fallback = connect.GetMethod("StartTicker", BindingFlags.NonPublic | BindingFlags.Static);
        string message;
        try
        {
            fallback.Invoke(null, new object[] { missing, "AB12", "CD34" });
            throw new InvalidOperationException("The separate Outlook window launched without a verified package.");
        }
        catch (TargetInvocationException error)
        {
            Require(error.InnerException != null && error.InnerException.GetType().Name == "OutlookPackageTrustException",
                "The separate Outlook window must verify its package before starting a process.");
            message = error.InnerException.Message;
        }

        Type worker = assembly.GetType("NikaS.OutlookMailTicker.Addin.PaneWorkerClient", true);
        var constructor = worker.GetConstructor(Internal, null, new[] { typeof(string) }, null);
        using (var client = (IDisposable)constructor.Invoke(new object[] { missing }))
        {
            MethodInfo read = worker.GetMethod("ReadAsync", Internal);
            var pending = (Task)read.Invoke(client, new object[] { "AB12", "CD34" });
            Require(pending.Wait(5000), "The pane worker must fail promptly on an unverified package.");
            object result = read.ReturnType.GetProperty("Result").GetValue(pending, null);
            Require(!(bool)result.GetType().GetField("CanRetry", Internal).GetValue(result),
                "A failed package trust check must not be retried as a temporary Outlook failure.");
            object conversation = result.GetType().GetField("Conversation", Internal).GetValue(result);
            string status = (string)conversation.GetType().GetField("Status", Internal).GetValue(conversation);
            Require(status == message && !string.IsNullOrEmpty(status),
                "The pane worker and separate Outlook window must give the same verification guidance.");
        }
    }

    private static void CheckMailActions(Type controlType, UserControl pane, TreeView tree, TreeNode clicked)
    {
        Tuple<string, string> opened = null;
        Tuple<string, string> revealed = null;
        Action<string, string> open = (entryId, storeId) => opened = Tuple.Create(entryId, storeId);
        Action<string, string> reveal = (entryId, storeId) => revealed = Tuple.Create(entryId, storeId);
        controlType.GetEvent("OpenMail", Internal).GetAddMethod(true).Invoke(pane, new object[] { open });
        controlType.GetEvent("SelectMail", Internal).GetAddMethod(true).Invoke(pane, new object[] { reveal });

        TreeNode selected = clicked.Nodes[0];
        Require(tree.SelectedNode == selected, "The right-click target should start out separate from the selection.");
        Point hitPoint = LabelPoint(clicked);
        TreeViewHitTestInfo hit = tree.HitTest(hitPoint.X, hitPoint.Y);
        Require(hit.Node == clicked && (hit.Location & TreeViewHitTestLocations.Label) != 0,
            "The mouse regression should hit the actual message caption.");
        int iconX = Enumerable.Range(0, hitPoint.X).First(x =>
            (tree.HitTest(x, hitPoint.Y).Location & TreeViewHitTestLocations.Image) != 0);
        int doubleClicks = 0;
        tree.NodeMouseDoubleClick += delegate { doubleClicks++; };
        foreach (int clickX in new[] { hitPoint.X, iconX })
            SendMessage(tree.Handle, WmLeftButtonDoubleClick, new IntPtr(MouseLeftButtonDown),
                new IntPtr((hitPoint.Y << 16) | clickX));
        Require(doubleClicks == 0 && clicked.IsExpanded && tree.SelectedNode == selected && opened == null && revealed == null,
            "Native left double-clicks on a message caption or icon should leave both Outlook and the tree unchanged.");

        var menu = (ContextMenuStrip)controlType.GetField("mailMenu", Internal).GetValue(pane);
        var showInOutlook = (ToolStripMenuItem)menu.Items["selectInOutlook"];
        var openInWindow = (ToolStripMenuItem)menu.Items["openInWindow"];
        Require(menu.Name == "conversationMenu" && menu.Items.Count == 2 &&
            showInOutlook.Text == "Показать в списке Outlook" && openInWindow.Text == "Открыть в отдельном окне",
            "The message menu should offer the two explicit Outlook actions.");
        RightClickMessage(tree, clicked, hitPoint);
        Require(menu.Visible && tree.SelectedNode == selected && opened == null && revealed == null,
            "Right-clicking another message should open its menu without navigating or changing the tree selection.");
        showInOutlook.PerformClick();
        menu.Close();
        Require(revealed != null && revealed.Item1 == "AA" && revealed.Item2 == "CC" && opened == null,
            "The Show in Outlook action should use the clicked message and its store.");

        RightClickMessage(tree, clicked, hitPoint);
        openInWindow.PerformClick();
        menu.Close();
        Require(opened != null && opened.Item1 == "AA" && opened.Item2 == "CC" && tree.SelectedNode == selected,
            "The separate-window action should open the clicked message without selecting it in the tree.");

        MethodInfo keyDown = typeof(TreeView).GetMethod("OnKeyDown", Internal);
        foreach (Keys key in new[] { Keys.Shift | Keys.F10, Keys.Apps })
        {
            revealed = null;
            var menuKey = new KeyEventArgs(key);
            keyDown.Invoke(tree, new object[] { menuKey });
            Require(menuKey.Handled && menu.Visible, "The keyboard context-menu command should open the message menu.");
            showInOutlook.PerformClick();
            menu.Close();
            Require(revealed != null && revealed.Item1 == "BB" && revealed.Item2 == "CC",
                "The keyboard message menu should target the selected message.");
        }
        var enter = new KeyEventArgs(Keys.Enter);
        keyDown.Invoke(tree, new object[] { enter });
        Require(enter.Handled && opened != null && opened.Item1 == "BB" && opened.Item2 == "CC",
            "Enter should still open the selected message in its actual store.");
    }

    private static Point LabelPoint(TreeNode node)
    {
        Rectangle bounds = node.Bounds;
        return new Point(bounds.Left + Math.Min(8, bounds.Width / 2), bounds.Top + bounds.Height / 2);
    }

    private static void RightClickMessage(TreeView tree, TreeNode clicked, Point location)
    {
        var click = new TreeNodeMouseClickEventArgs(clicked, MouseButtons.Right, 1, location.X, location.Y);
        typeof(TreeView).GetMethod("OnNodeMouseClick", Internal).Invoke(tree, new object[] { click });
    }

    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);

    private static void CheckInactiveSelection(Form frame, UserControl pane, TreeView tree, TreeNode selected)
    {
        using (var outlookContent = new Button { Size = new Size(1, 1) })
        {
            frame.Controls.Add(outlookContent);
            outlookContent.BringToFront();
            frame.ActiveControl = outlookContent;
            Application.DoEvents();
            Require(frame.ActiveControl == outlookContent && !tree.Focused && tree.SelectedNode == selected,
                "Moving focus outside the tree should preserve its selected message.");
            Require(tree.DrawMode == TreeViewDrawMode.OwnerDrawText && !tree.HideSelection,
                "The pane should retain native folder lines and icons while drawing the selected caption.");

            Rectangle bounds = selected.Bounds;
            using (var bitmap = new Bitmap(bounds.Right, bounds.Bottom))
            using (Graphics graphics = Graphics.FromImage(bitmap))
            {
                var args = new DrawTreeNodeEventArgs(graphics, selected, bounds, TreeNodeStates.Selected);
                graphics.Clear(tree.BackColor);
                typeof(TreeView).GetMethod("OnDrawNode", Internal).Invoke(tree, new object[] { args });
                if (SystemInformation.HighContrast)
                {
                    Require(args.DrawDefault, "High contrast should keep the native selection colors.");
                    return;
                }

                Color background = (Color)pane.GetType().GetProperty("SelectionBackground", Internal).GetValue(pane, null);
                if (tree.BackColor.GetBrightness() >= 0.4f)
                    Require(background == Color.FromArgb(0xC5, 0xE3, 0xF7),
                        "A light pane should use a light-blue selection like the Outlook mail list.");

                int painted = 0;
                for (int y = bounds.Top; y < bounds.Bottom; y++)
                    for (int x = bounds.Left; x < bounds.Right; x++)
                        if (bitmap.GetPixel(x, y).ToArgb() == background.ToArgb())
                            painted++;
                Require(!args.DrawDefault && background != tree.BackColor && painted > bounds.Width * bounds.Height / 2,
                    "The actual selected caption should keep its selection fill while the tree is unfocused.");
            }
        }
    }

    private static void CheckStoredPaneLayout(Assembly assembly)
    {
        var type = assembly.GetType("NikaS.OutlookMailTicker.Addin.OutlookPaneController+PaneLayout", true);
        MethodInfo parse = type.GetMethod("Parse", BindingFlags.Static | BindingFlags.NonPublic);
        MethodInfo serialize = type.GetMethod("Serialize", Internal);
        foreach (string value in new[] { "0,270,0", "1,0,180", "2,315,0", "3,0,260", "4,400,270" })
        {
            object layout = parse.Invoke(null, new object[] { value });
            Require(layout != null && (string)serialize.Invoke(layout, null) == value,
                "The saved Outlook pane should retain the docking side and the applicable dimensions.");
        }
        foreach (string value in new[] { null, "3,0,0", "3,200,260", "2,9000,0", "5,300,200" })
        {
            Require(parse.Invoke(null, new object[] { value }) == null,
                "Missing or invalid pane dimensions should use the default placement.");
        }
    }

    private static void CheckDockSeparator(UserControl pane, Panel content, MethodInfo setDockPosition,
        int position, DockStyle gapEdge)
    {
        setDockPosition.Invoke(pane, new object[] { position });
        pane.PerformLayout();

        var gap = new Padding(content.Left, content.Top, pane.ClientSize.Width - content.Right,
            pane.ClientSize.Height - content.Bottom);
        int size = gap.Horizontal + gap.Vertical;
        var expected = new Padding(gapEdge == DockStyle.Left ? size : 0, gapEdge == DockStyle.Top ? size : 0,
            gapEdge == DockStyle.Right ? size : 0, gapEdge == DockStyle.Bottom ? size : 0);
        Require(size == pane.LogicalToDeviceUnits(6) && gap == expected,
            "The pane's six-DIP separator should face Outlook. Dock position: " + position);
    }

    private static void CheckHorizontalInsetPaint(UserControl pane, int start, int end)
    {
        using (var bitmap = new Bitmap(pane.ClientSize.Width, pane.ClientSize.Height))
        {
            pane.DrawToBitmap(bitmap, pane.ClientRectangle);
            int x = bitmap.Width / 2;
            int background = SystemColors.Window.ToArgb();
            Require(bitmap.GetPixel(x, start).ToArgb() == background &&
                bitmap.GetPixel(x, start + (end - start) / 2).ToArgb() == background &&
                bitmap.GetPixel(x, end - 1).ToArgb() == background,
                "The Outlook-facing inset should use one window color across both edges and its center.");
        }
    }

    private static object ConversationFor(Assembly assembly, string status = "", bool partial = false)
    {
        var nodeType = assembly.GetType("OutlookMailTicker.PaneMessage", true);
        var direction = assembly.GetType("OutlookMailTicker.PaneDirection", true);
        object notMeeting = Enum.Parse(assembly.GetType("OutlookMailTicker.ConversationMeetingStatus", true), "None");
        var nodes = Array.CreateInstance(nodeType, 3);
        var date = new DateTime(2026, 12, 11, 12, 30, 0);
        nodes.SetValue(Create(nodeType, 2, 1, "BB", "CC", "Анна", "Второе письмо", "Входящие",
            date.AddMinutes(10), Enum.Parse(direction, "Incoming"), true, false, true, false, notMeeting, false), 0);
        nodes.SetValue(Create(nodeType, 1, null, "AA", "CC", "Олег", "Первое письмо", "Отправленные",
            date, Enum.Parse(direction, "Outgoing"), false, true, false, false, notMeeting, false), 1);
        nodes.SetValue(Create(nodeType, 3, 1, "DD", "CC", "Ирина", "Письмо из архива", "Архив",
            date.AddMinutes(20), Enum.Parse(direction, "Unknown"), false, false, false, false, notMeeting, false), 2);
        var type = assembly.GetType("OutlookMailTicker.PaneConversation", true);
        var replyStatus = assembly.GetType("OutlookMailTicker.PaneReplyStatus", true);
        return Create(type, status, nodes, 2, 1, Enum.Parse(replyStatus, "Confirmed"), partial);
    }

    private static void CheckUnknownDirectionGlyph(TreeView tree, TreeNode message)
    {
        tree.SelectedNode = message;
        Require(tree.SelectedNode == message && message.IsVisible &&
            message.ImageIndex == 0 && message.SelectedImageIndex == 0 &&
            message.ToolTipText.Contains("Направление письма не определено"),
            "The selected ordinary message without direction evidence should use the neutral glyph.");

        Color background = tree.ForeColor.ToArgb() == Color.Magenta.ToArgb() ? Color.Cyan : Color.Magenta;
        using (var neutral = DrawGlyph(tree.ImageList, message.SelectedImageIndex, background))
        using (var arrow = DrawGlyph(tree.ImageList, 1, background))
        using (var calendar = DrawGlyph(tree.ImageList, 4, background))
        {
            int painted = 0;
            bool differsFromArrow = false;
            bool differsFromCalendar = false;
            for (int y = 0; y < neutral.Height; y++)
                for (int x = 0; x < neutral.Width; x++)
                {
                    int pixel = neutral.GetPixel(x, y).ToArgb();
                    if (pixel != background.ToArgb())
                        painted++;
                    differsFromArrow |= pixel != arrow.GetPixel(x, y).ToArgb();
                    differsFromCalendar |= pixel != calendar.GetPixel(x, y).ToArgb();
                }
            Require(painted > 0 && painted < neutral.Width * neutral.Height && differsFromArrow && differsFromCalendar,
                "The native image list should paint a distinct neutral glyph with a transparent background.");
        }
    }

    private static Bitmap DrawGlyph(ImageList icons, int index, Color background)
    {
        var bitmap = new Bitmap(icons.ImageSize.Width, icons.ImageSize.Height);
        using (Graphics graphics = Graphics.FromImage(bitmap))
        {
            graphics.Clear(background);
            icons.Draw(graphics, 0, 0, index);
        }
        return bitmap;
    }

    private static void CheckMeetingNodes(Assembly assembly, Type controlType, UserControl pane, TreeView tree)
    {
        var addin = assembly.GetType("NikaS.OutlookMailTicker.Addin.Connect", true);
        var acceptsItem = addin.GetMethod("IsConversationItem", BindingFlags.Static | BindingFlags.NonPublic);
        Func<string> invitationClass = () => "IPM.Schedule.Meeting.Request";
        Func<string> responseClass = () => "IPM.Schedule.Meeting.Resp.Pos";
        Func<string> mailClass = () => "IPM.Note";
        Require((bool)acceptsItem.Invoke(null, new object[] { 53, invitationClass }) &&
            (bool)acceptsItem.Invoke(null, new object[] { 56, responseClass }) &&
            !(bool)acceptsItem.Invoke(null, new object[] { 53, mailClass }) &&
            !(bool)acceptsItem.Invoke(null, new object[] { 40, null }),
            "The Outlook command should allow selection of invitations and responses.");

        var nodeType = assembly.GetType("OutlookMailTicker.PaneMessage", true);
        var meetingType = assembly.GetType("OutlookMailTicker.ConversationMeetingStatus", true);
        object unknownDirection = Enum.Parse(assembly.GetType("OutlookMailTicker.PaneDirection", true), "Unknown");
        var nodes = Array.CreateInstance(nodeType, 3);
        string[] statuses = { "Meeting", "Accepted", "Declined" };
        for (int i = 0; i < statuses.Length; i++)
            nodes.SetValue(Create(nodeType, i, i == 0 ? (int?)null : 0, "AA", "BB", "Ирина",
                "Встреча", "Входящие", DateTime.MinValue, unknownDirection, false, false, false, false,
                Enum.Parse(meetingType, statuses[i]), false), i);

        var type = assembly.GetType("OutlookMailTicker.PaneConversation", true);
        object noReply = Enum.Parse(assembly.GetType("OutlookMailTicker.PaneReplyStatus", true), "None");
        controlType.GetMethod("SetConversation", Internal).Invoke(pane,
            new[] { Create(type, "", nodes, 1, 0, noReply, false) });

        TreeNode meeting = tree.Nodes[0];
        TreeNode accepted = meeting.Nodes[0];
        TreeNode declined = meeting.Nodes[1];
        Require(tree.ImageList.Images.Count == 9 && meeting.ImageIndex == 4 && accepted.ImageIndex == 5 &&
            accepted.SelectedImageIndex == 5 && declined.ImageIndex == 6 &&
            accepted.ToolTipText.Contains("Встреча принята") && declined.ToolTipText.Contains("Встреча отклонена"),
            "Invitations and both meeting responses need distinct calendar glyphs and readable tooltips.");
    }

    private static object Create(Type type, params object[] arguments)
    {
        return type.GetConstructors(Internal).Single().Invoke(arguments);
    }

    private static void CheckComInterface(UserControl pane, string iid, string name)
    {
        IntPtr unknown = Marshal.GetIUnknownForObject(pane);
        IntPtr handle = IntPtr.Zero;
        try
        {
            Guid id = new Guid(iid);
            int result = Marshal.QueryInterface(unknown, ref id, out handle);
            Require(result == 0 && handle != IntPtr.Zero, "Office task panes require " + name + ".");
        }
        finally
        {
            if (handle != IntPtr.Zero)
                Marshal.Release(handle);
            Marshal.Release(unknown);
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
