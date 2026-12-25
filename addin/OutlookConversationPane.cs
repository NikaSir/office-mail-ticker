using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OutlookMailTicker;

namespace NikaS.OutlookMailTicker.Addin
{
    [ComVisible(true), Guid("7A3AB40E-9844-4D0A-AB88-EEC48ECB3685"),
        ProgId(OutlookPaneControl.ProgId), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class OutlookPaneControl : UserControl
    {
        internal const string ProgId = "NikaS.OutlookMailTicker.TreePane";
        private const int NeutralEnvelope = 0;
        private const int Incoming = 1;
        private const int Outgoing = 2;
        private const int ReadConfirmed = 3;
        private const int IncomingRead = 7;
        private const int Delivered = 8;
        private const int IconWidth = 28;
        private const int IconHeight = 18;
        private const int PaneInset = 6;
        private const int DockLeft = 0;
        private const int DockTop = 1;
        private const int DockRight = 2;
        private const int WmHorizontalScroll = 0x0114;
        private const int ScrollLeft = 6;

        private readonly Panel content = new Panel
        {
            Name = "conversationContent", Dock = DockStyle.Fill, Margin = Padding.Empty
        };
        private readonly TreeView tree = new ConversationTreeView
        {
            Name = "conversationTree", AccessibleName = "Дерево переписки",
            AccessibleDescription = "Правый щелчок или Shift+F10 открывает меню письма. Enter открывает письмо в отдельном окне.",
            Dock = DockStyle.Fill, HideSelection = false, ShowNodeToolTips = true,
            Margin = Padding.Empty, BorderStyle = BorderStyle.None, RightToLeft = RightToLeft.No,
            DrawMode = TreeViewDrawMode.OwnerDrawText
        };
        private readonly ContextMenuStrip mailMenu = new ContextMenuStrip { Name = "conversationMenu" };
        private readonly Label status = new Label
        {
            Name = "conversationStatus", Dock = DockStyle.Top, AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft, Height = 27, Padding = new Padding(6, 0, 6, 0)
        };
        private readonly ToolTip tips = new ToolTip();
        private readonly Dictionary<int, TreeNode> nodes = new Dictionary<int, TreeNode>();
        private readonly Timer optionsPoll = new Timer { Interval = 1000 };
        private readonly string optionsPath;
        private readonly string addinOrderPath;
        private readonly Font unreadFont;
        private ConversationField[] fieldOrder = ConversationFields.Normalize(null);
        private DateTime? lastOptionsWrite;
        private DateTime? lastAddinOrderWrite;
        private TreeNode menuNode;
        private string conversationStatusText;
        private ImageList icons;
        private int dockPosition = DockRight;

        internal event Action<string, string> OpenMail;
        internal event Action<string, string> SelectMail;

        internal Color SelectionBackground
        {
            get
            {
                return tree.BackColor.GetBrightness() < 0.4f
                    ? Color.FromArgb(0x24, 0x4C, 0x67)
                    : Color.FromArgb(0xC5, 0xE3, 0xF7);
            }
        }

        public OutlookPaneControl() : this(SettingsFile.GetPath(SettingsFile.OptionsFileName), ConversationFields.AddinPath)
        {
        }

        internal OutlookPaneControl(string optionsPath) : this(optionsPath, null) { }

        private OutlookPaneControl(string optionsPath, string addinOrderPath)
        {
            this.optionsPath = optionsPath;
            this.addinOrderPath = addinOrderPath;
            optionsPoll.Tick += delegate { RefreshFieldOrder(); };
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            AccessibleName = "Дерево переписки Outlook";
            Font = SystemFonts.MessageBoxFont;
            unreadFont = new Font(Font, FontStyle.Bold);

            content.Controls.Add(tree);
            content.Controls.Add(status);
            Controls.Add(content);

            tree.DrawNode += DrawTreeNode;
            mailMenu.Items.Add(new ToolStripMenuItem("Показать в списке Outlook", null,
                delegate { InvokeMailAction(menuNode, SelectMail); }) { Name = "selectInOutlook" });
            mailMenu.Items.Add(new ToolStripMenuItem("Открыть в отдельном окне", null,
                delegate { InvokeMailAction(menuNode, OpenMail); }) { Name = "openInWindow" });
            tree.NodeMouseClick += delegate(object sender, TreeNodeMouseClickEventArgs args)
            {
                if (args.Button == MouseButtons.Right)
                    ShowMailMenu(args.Node, args.Location);
            };
            tree.PreviewKeyDown += delegate(object sender, PreviewKeyDownEventArgs args)
            {
                if (args.KeyData == Keys.Enter || IsMenuKey(args.KeyData))
                    args.IsInputKey = true;
            };
            tree.KeyDown += delegate(object sender, KeyEventArgs args)
            {
                if (args.KeyData == Keys.Enter)
                {
                    args.Handled = true;
                    args.SuppressKeyPress = true;
                    InvokeMailAction(tree.SelectedNode, OpenMail);
                }
                else if (IsMenuKey(args.KeyData))
                {
                    args.SuppressKeyPress = true;
                    TreeNode node = tree.SelectedNode;
                    if (node != null && node.IsVisible)
                    {
                        Rectangle row = node.Bounds;
                        int left = Math.Max(0, Math.Min(tree.ClientSize.Width - 1, row.Left));
                        ShowMailMenu(node, new Point(left, row.Bottom));
                    }
                }
            };
            UpdateInset();
            ApplySystemColors();
            SetStatus("Выделите письмо или встречу в Outlook.");
        }

        internal void SetFieldOrderTracking(bool active)
        {
            optionsPoll.Enabled = active;
            if (active)
            {
                lastOptionsWrite = null;
                RefreshFieldOrder();
            }
        }

        internal void RefreshFieldOrder()
        {
            if (string.IsNullOrEmpty(optionsPath))
                return;

            ConversationField[] next;
            try
            {
                DateTime stamp = File.GetLastWriteTimeUtc(optionsPath);
                DateTime? addinStamp = addinOrderPath == null ? (DateTime?)null : File.GetLastWriteTimeUtc(addinOrderPath);
                if (stamp == lastOptionsWrite && addinStamp == lastAddinOrderWrite)
                    return;
                next = ConversationFields.ReadEffectiveOrder(addinOrderPath, ConversationFields.ReadSavedOrder(optionsPath));
                lastAddinOrderWrite = addinStamp;
                lastOptionsWrite = stamp;
            }
            catch (Exception error)
            {
                if (!SettingsFile.IsAccessError(error) && !(error is DecoderFallbackException))
                    throw;
                return;
            }

            if (fieldOrder.SequenceEqual(next))
                return;

            fieldOrder = next;
            tree.BeginUpdate();
            try
            {
                foreach (TreeNode node in nodes.Values)
                {
                    var message = (PaneMessage)node.Tag;
                    node.Text = DescribeMessage(message);
                    node.ToolTipText = MessageTip(message, node.Text);
                }
            }
            finally
            {
                tree.EndUpdate();
            }
        }

        internal void SetDockPosition(int position)
        {
            dockPosition = position;
            UpdateInset();
        }

        private void UpdateInset()
        {
            int gap = LogicalToDeviceUnits(PaneInset);
            switch (dockPosition)
            {
                case DockLeft: Padding = new Padding(0, 0, gap, 0); break;
                case DockTop: Padding = new Padding(0, 0, 0, gap); break;
                case DockRight: Padding = new Padding(gap, 0, 0, 0); break;
                default: Padding = new Padding(0, gap, 0, 0); break;
            }
            Invalidate();
        }

        internal void SetStatus(string text)
        {
            ShowConversation(null, text ?? "");
        }

        internal void SetConversation(PaneConversation value)
        {
            string statusText = value == null ? "" : value.Status ?? "";
            if (statusText.Length == 0)
            {
                if (value == null || value.Nodes.Length == 0)
                    statusText = "Переписка не найдена.";
                else if (value.IsPartial)
                    statusText = "Outlook не подтвердил полноту переписки.";
            }
            ShowConversation(value, statusText);
        }

        private void ShowConversation(PaneConversation value, string statusText)
        {
            mailMenu.Close();
            menuNode = null;
            conversationStatusText = statusText;
            ShowNavigationError(null);
            tree.BeginUpdate();
            try
            {
                tree.Nodes.Clear();
                nodes.Clear();
                if (value != null)
                {
                    var ordered = new List<TreeNode>(value.Nodes.Length);
                    foreach (PaneMessage message in value.Nodes)
                    {
                        if (nodes.ContainsKey(message.Id))
                            continue;
                        int icon = ImageFor(message);
                        string description = DescribeMessage(message);
                        var node = new TreeNode(description)
                        {
                            Name = message.Id.ToString(CultureInfo.InvariantCulture), Tag = message,
                            ImageIndex = icon, SelectedImageIndex = icon,
                            NodeFont = message.IsUnread ? unreadFont : null,
                            ToolTipText = MessageTip(message, description)
                        };
                        nodes.Add(message.Id, node);
                        ordered.Add(node);
                    }
                    // The provider can return an original after its reply.
                    foreach (TreeNode node in ordered)
                    {
                        var message = (PaneMessage)node.Tag;
                        TreeNode parent;
                        if (message.ParentId.HasValue && nodes.TryGetValue(message.ParentId.Value, out parent) &&
                            !WouldCreateCycle(node, parent))
                            parent.Nodes.Add(node);
                        else
                            tree.Nodes.Add(node);
                    }
                    tree.Visible = nodes.Count > 0;
                    TreeNode selected;
                    if (value.SelectedId.HasValue && nodes.TryGetValue(value.SelectedId.Value, out selected))
                        SelectNode(selected);
                }
            }
            finally
            {
                tree.EndUpdate();
            }
            tree.Visible = nodes.Count > 0;
            if (tree.IsHandleCreated)
                SendMessage(tree.Handle, WmHorizontalScroll, new IntPtr(ScrollLeft), IntPtr.Zero);
        }

        private static bool WouldCreateCycle(TreeNode node, TreeNode parent)
        {
            for (TreeNode ancestor = parent; ancestor != null; ancestor = ancestor.Parent)
                if (ReferenceEquals(node, ancestor))
                    return true;
            return false;
        }

        private void SelectNode(TreeNode node)
        {
            for (TreeNode ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
                ancestor.Expand();
            tree.SelectedNode = node;
            node.EnsureVisible();
        }

        internal void ShowNavigationError(string message)
        {
            string text = string.IsNullOrEmpty(message) ? conversationStatusText ?? "" : message;
            status.Text = text;
            status.Visible = text.Length > 0;
            tips.SetToolTip(status, text);
        }

        private static bool IsMenuKey(Keys key)
        {
            return key == Keys.Apps || key == (Keys.Shift | Keys.F10);
        }

        private void ShowMailMenu(TreeNode node, Point location)
        {
            if (OpenableMessage(node) == null)
                return;

            menuNode = node;
            mailMenu.Show(tree, location);
        }

        private static void InvokeMailAction(TreeNode node, Action<string, string> handler)
        {
            var message = OpenableMessage(node);
            if (handler != null && message != null)
                handler(message.EntryId, message.StoreId);
        }

        private static PaneMessage OpenableMessage(TreeNode node)
        {
            var message = node == null ? null : node.Tag as PaneMessage;
            return message != null && !string.IsNullOrEmpty(message.EntryId) && !string.IsNullOrEmpty(message.StoreId)
                ? message : null;
        }

        private static int ImageFor(PaneMessage message)
        {
            int meetingImage = ConversationMeeting.ImageIndex(message.MeetingStatus);
            if (meetingImage != 0)
                return meetingImage;
            if (message.Direction == PaneDirection.Incoming)
                return message.IsUnread ? Incoming : IncomingRead;
            if (message.Direction == PaneDirection.Outgoing)
                return message.IsReadConfirmed ? ReadConfirmed : message.IsDeliveryConfirmed ? Delivered : Outgoing;
            return NeutralEnvelope;
        }

        private string DescribeMessage(PaneMessage message)
        {
            return ConversationFields.Format(fieldOrder, message.Sender, message.Date, message.Subject, message.Folder);
        }

        private static string MessageTip(PaneMessage message, string description)
        {
            var parts = new List<string>();
            string meeting = ConversationMeeting.Describe(message.MeetingStatus);
            if (meeting.Length > 0)
                parts.Add(meeting);
            if (message.Direction == PaneDirection.Incoming)
                parts.Add(message.IsUnread ? "Входящее, не прочитано" : "Входящее, прочитано");
            else if (message.Direction == PaneDirection.Outgoing)
                parts.Add(meeting.Length == 0 && message.IsReadConfirmed
                    ? "Исходящее, прочтение подтверждено" : message.IsDeliveryConfirmed
                        ? "Исходящее, доставка подтверждена" : "Исходящее, нет подтверждения доставки");
            else if (meeting.Length == 0)
                parts.Add("Направление письма не определено");
            if (message.IsUnread)
                parts.Add("Непрочитанное");
            if (message.ParentInferred)
                parts.Add("Вероятная связь с исходным письмом");
            parts.Add(description);
            return string.Join(" · ", parts);
        }

        private void DrawTreeNode(object sender, DrawTreeNodeEventArgs args)
        {
            if (SystemInformation.HighContrast || args.Node != tree.SelectedNode || args.Bounds.Width <= 0 ||
                args.Bounds.Height <= 0)
            {
                args.DrawDefault = true;
                return;
            }

            Color background = SelectionBackground;
            using (var fill = new SolidBrush(background))
                args.Graphics.FillRectangle(fill, args.Bounds);
            Color ink = tree.ForeColor;
            TextRenderer.DrawText(args.Graphics, args.Node.Text, args.Node.NodeFont ?? tree.Font, args.Bounds, ink,
                TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine |
                TextFormatFlags.VerticalCenter | TextFormatFlags.PreserveGraphicsClipping);
            if (tree.Focused)
                ControlPaint.DrawFocusRectangle(args.Graphics, args.Bounds, ink, background);
        }

        protected override void OnDpiChangedAfterParent(EventArgs args)
        {
            base.OnDpiChangedAfterParent(args);
            UpdateInset();
            if (tree != null)
                UpdateIcons();
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            if (tree != null)
                ApplySystemColors();
        }

        private void ApplySystemColors()
        {
            BackColor = content.BackColor = tree.BackColor = SystemColors.Window;
            ForeColor = tree.ForeColor = SystemColors.WindowText;
            UpdateIcons();
            Invalidate();
        }

        private void UpdateIcons()
        {
            float scale = DeviceDpi / 96f;
            var size = new Size((int)Math.Round(IconWidth * scale), (int)Math.Round(IconHeight * scale));
            tree.Indent = (int)Math.Round(18 * scale);
            tree.ItemHeight = Math.Max(tree.Font.Height + 4, (int)Math.Round(24 * scale));
            bool highContrast = SystemInformation.HighContrast;
            bool dark = tree.BackColor.GetBrightness() < 0.4f;
            Color incoming = highContrast ? tree.ForeColor : dark ? Color.FromArgb(104, 239, 254) : Color.FromArgb(0, 141, 174);
            Color outgoing = highContrast ? tree.ForeColor : dark ? Color.FromArgb(111, 131, 255) : Color.FromArgb(46, 45, 165);
            Color confirmed = highContrast ? tree.ForeColor : dark ? Color.FromArgb(93, 219, 145) : Color.FromArgb(17, 129, 63);
            Color declined = highContrast ? tree.ForeColor : dark ? Color.FromArgb(255, 139, 137) : Color.FromArgb(179, 46, 49);
            var next = new ImageList { ColorDepth = ColorDepth.Depth32Bit, ImageSize = size };
            try
            {
                using (var strip = new Bitmap((Delivered + 1) * size.Width, size.Height, PixelFormat.Format32bppArgb))
                using (var graphics = Graphics.FromImage(strip))
                {
                    graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    graphics.ScaleTransform(size.Width / (float)IconWidth, size.Height / (float)IconHeight);
                    for (int i = 0; i < 4; i++) DrawMessageGlyph(graphics, i, i, tree.ForeColor, incoming, outgoing, confirmed);
                    DrawMessageGlyph(graphics, IncomingRead, IncomingRead, tree.ForeColor, incoming, outgoing, confirmed);
                    DrawMessageGlyph(graphics, Delivered, Delivered, tree.ForeColor, incoming, outgoing, confirmed);
                    ConversationMeeting.DrawGlyphs(graphics, tree.ForeColor, confirmed, declined);
                    // Force creation of the native list so it copies pixels before the bitmap is disposed.
                    if (next.Handle != IntPtr.Zero)
                        next.Images.AddStrip(strip);
                }
                tree.ImageList = next;
            }
            catch
            {
                next.Dispose();
                throw;
            }
            if (icons != null)
                icons.Dispose();
            icons = next;
        }

        private static void DrawMessageGlyph(Graphics g,int index,int direction,Color ink,Color incoming,Color outgoing,Color confirmed)
        {
            var state=g.Save();
            g.TranslateTransform(index*IconWidth,0);
            using(var pen=GlyphPen(direction==IncomingRead?confirmed:direction==Incoming?incoming:direction>=Outgoing?outgoing:ink))
            {
                if(direction>=Outgoing && direction!=IncomingRead){
                    // Outgoing: contour paper plane.
                    g.DrawLines(pen,new[]{new PointF(2,7),new PointF(16,2),new PointF(11,16),new PointF(8,10),new PointF(2,7)});
                    g.DrawLine(pen,8,10,16,2);
                }else{
                    // Incoming: contour envelope; unknown remains neutral gray.
                    if (direction == IncomingRead)
                    {
                        g.DrawLines(pen, new[] { new Point(5, 9), new Point(5, 2),
                            new Point(15, 2), new Point(15, 9) });
                        g.DrawLine(pen, 8, 5, 12, 5);
                    }
                    g.DrawLines(pen, new[] { new Point(2, 7), new Point(2, 16),
                        new Point(18, 16), new Point(18, 7), new Point(10, 12), new Point(2, 7) });
                }
                if(direction==ReadConfirmed || direction==Delivered){
                    pen.Color=confirmed;
                    float x=18;
                    float y=9;
                    g.DrawLines(pen,new[]{new PointF(x,y),new PointF(x+2,y+2),new PointF(x+5,y-3)});
                    if (direction==ReadConfirmed) g.DrawLines(pen,new[]{new PointF(x+4,y),new PointF(x+6,y+2),new PointF(x+9,y-3)});
                }
            }
            g.Restore(state);
        }

        private static Pen GlyphPen(Color color)
        {
            return new Pen(color, 2.6f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                optionsPoll.Dispose();
                mailMenu.Dispose();
                if (icons != null)
                    icons.Dispose();
                tips.Dispose();
                if (unreadFont != null)
                    unreadFont.Dispose();
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr handle, int message, IntPtr wParam, IntPtr lParam);
    }

    internal sealed class ConversationTreeView : TreeView
    {
        private const int WmLeftButtonDoubleClick = 0x0203;

        protected override void WndProc(ref Message message)
        {
            if (message.Msg == WmLeftButtonDoubleClick)
            {
                long position = message.LParam.ToInt64();
                int x = unchecked((short)position);
                int y = unchecked((short)(position >> 16));
                var location = HitTest(x, y).Location;
                // Keep branch toggling on the expand/collapse button and keyboard.
                if ((location & (TreeViewHitTestLocations.Label | TreeViewHitTestLocations.Image)) != 0)
                    return;
            }
            base.WndProc(ref message);
        }
    }
}
