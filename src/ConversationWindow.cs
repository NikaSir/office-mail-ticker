using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class ConversationWindow : NikaSWindow
    {
        private const int NoDirectionImage = 0;
        private const int IncomingImage = 1;
        private const int OutgoingImage = 2;
        private const int ReadConfirmedImage = 3;
        private const int IncomingReadImage = 7;
        private const int DeliveredImage = 8;
        private const int GlyphWidth = 28;
        private const int GlyphHeight = 18;
        private const float GlyphStroke = 2.6f;
        private const int WmHorizontalScroll = 0x0114;
        private const int ScrollLeft = 6;
        private const string InferredSourceHint = "Связь предположена по теме и участникам переписки.";

        private readonly bool demo;
        private readonly Action<MailPreview> openMessage;
        private readonly Font interfaceFont = new Font("Segoe UI", 10.5f);
        private readonly Font emphasisFont = new Font("Segoe UI Semibold", 10.5f);
        private readonly ToolTip tips = new ToolTip();
        private readonly Dictionary<int, TreeNode> nodes = new Dictionary<int, TreeNode>();
        private readonly Label status = new Label
        {
            Name = "conversationStatus", Dock = DockStyle.Fill, AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft
        };
        private readonly Label requestedMessage = new Label
        {
            Dock = DockStyle.Top, AutoEllipsis = true, Height = 34, TextAlign = ContentAlignment.MiddleLeft
        };
        private readonly TreeView tree = new TreeView
        {
            Dock = DockStyle.Fill, HideSelection = false, ShowNodeToolTips = true,
            DrawMode = TreeViewDrawMode.OwnerDrawText, AccessibleName = "Дерево переписки"
        };
        private readonly SplitContainer content = new SplitContainer
        {
            Dock = DockStyle.Fill, Orientation = Orientation.Horizontal, Margin = Padding.Empty,
            Size = new Size(450, 180), FixedPanel = FixedPanel.Panel2, SplitterWidth = 6,
            Panel1MinSize = 42, Panel2MinSize = 54, Panel2Collapsed = true
        };
        private readonly Label previewStatus = new Label
        {
            Name = "conversationPreviewStatus", Dock = DockStyle.Fill, Padding = new Padding(8, 0, 8, 0),
            AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft
        };
        private readonly TextBox previewText = new TextBox
        {
            Name = "conversationPreviewText", AccessibleName = "Текст выбранного письма",
            Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical
        };
        private readonly Label replyCaption = new Label
        {
            Text = "Ответ на", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 3, 10, 3)
        };
        private readonly LinkLabel replyLink = new LinkLabel
        {
            Name = "replyLink", Dock = DockStyle.Fill, AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft, LinkBehavior = LinkBehavior.HoverUnderline
        };
        private readonly Label replyStatus = new Label
        {
            Dock = DockStyle.Fill, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft
        };
        private readonly TableLayoutPanel replyRow;
        private readonly NikaSSettingsButton openButton = new NikaSSettingsButton
        {
            Text = "Открыть в Outlook", AutoSize = true, MinimumSize = new Size(156, 36),
            Kind = NikaSSettingsButtonKind.Primary, Margin = Padding.Empty
        };
        private readonly NikaSSettingsButton closeButton = new NikaSSettingsButton
        {
            Text = "Закрыть", AutoSize = true, MinimumSize = new Size(100, 36), Margin = new Padding(0, 0, 8, 0)
        };
        private readonly NikaSSettingsButton previewButton = new NikaSSettingsButton
        {
            Text = "Быстрый просмотр", AutoSize = true, MinimumSize = new Size(145, 36), Margin = new Padding(0, 0, 8, 0)
        };
        private TickerTheme theme;
        private bool dark;
        private ImageList treeImages;
        private ConversationField[] fieldOrder;
        private Color selectedFill;
        private Color selectedInk;
        private MailPreview requestedMail;
        private MailPreview previewSelection;
        private MailPreview previewRequest;
        private int previewHeight = 128;
        private bool replacingNodes;
        private int? requestedId;
        private int? replyToId;
        private OutlookReplyToStatus replyToStatus;
        private TreeNode replyTarget;

        internal event Action<MailPreview> PreviewRequested;

        internal ConversationWindow(bool demo, TickerTheme theme, Action<MailPreview> openMessage, bool dark = false,
            ConversationField[] fieldOrder = null)
        {
            this.demo = demo;
            this.openMessage = openMessage;
            this.fieldOrder = ConversationFields.NormalizeLayout(fieldOrder);
            Text = demo ? "Переписка Outlook — демо" : "Переписка Outlook";
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(790, 445);
            MinimumSize = new Size(488, 300);
            Font = interfaceFont;
            replyCaption.Font = openButton.Font = emphasisFont;

            var layout = new TableLayoutPanel
            {
                ColumnCount = 1, RowCount = 4, Dock = DockStyle.Fill, Padding = new Padding(16, 5, 16, 0)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            // Reserve both rows when their content is hidden. WinForms scales these heights with the form DPI.
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(status, 0, 0);

            replyRow = new TableLayoutPanel
            {
                ColumnCount = 2, RowCount = 1, Dock = DockStyle.Fill, Margin = Padding.Empty
            };
            replyRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            replyRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var replyContent = new Panel { Dock = DockStyle.Fill };
            replyContent.Controls.Add(replyStatus);
            replyContent.Controls.Add(replyLink);
            replyRow.Controls.Add(replyCaption, 0, 0);
            replyRow.Controls.Add(replyContent, 1, 0);
            layout.Controls.Add(replyRow, 0, 1);

            content.Panel1.Controls.Add(tree);
            content.Panel1.Controls.Add(requestedMessage);
            content.Panel2.Controls.Add(previewStatus);
            content.Panel2.Controls.Add(previewText);
            layout.Controls.Add(content, 0, 2);

            var actions = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft, WrapContents = false, Dock = DockStyle.Fill,
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = new Padding(0, 9, 0, 0), Padding = new Padding(0, 7, 0, 5)
            };
            actions.Controls.Add(openButton);
            actions.Controls.Add(closeButton);
            actions.Controls.Add(previewButton);
            layout.Controls.Add(actions, 0, 3);
            Controls.Add(layout);

            tree.DrawNode += DrawNode;
            tree.AfterSelect += delegate { if (!replacingNodes) UpdateSelection(); };
            tree.NodeMouseDoubleClick += delegate(object sender, TreeNodeMouseClickEventArgs args)
            {
                if (args.Button == MouseButtons.Left &&
                    (tree.HitTest(args.Location).Location & TreeViewHitTestLocations.Label) != 0)
                    Open(args.Node);
            };
            tree.PreviewKeyDown += delegate(object sender, PreviewKeyDownEventArgs args)
            {
                if (args.KeyCode == Keys.Enter)
                    args.IsInputKey = true;
            };
            tree.KeyDown += delegate(object sender, KeyEventArgs args)
            {
                if (args.KeyData == Keys.Enter)
                {
                    args.SuppressKeyPress = true;
                    Open(tree.SelectedNode);
                }
            };
            replyLink.LinkClicked += delegate
            {
                if (replyTarget == null)
                    return;
                SelectNode(replyTarget);
                tree.Focus();
            };
            openButton.Click += delegate { Open(tree.SelectedNode); };
            closeButton.Click += delegate { Close(); };
            previewButton.Click += delegate { TogglePreview(); };
            CancelButton = closeButton;

            InitializeNikaSChrome();
            ApplyTheme(theme, dark);
            SetState("Переписка для этого письма недоступна.");
            Populate(null);
        }

        internal void SetLoading(MailPreview selected)
        {
            requestedMail = selected;
            UpdateRequestedMessage();
            SetState("Загрузка переписки Outlook…");
            Populate(null);
        }

        private void UpdateRequestedMessage()
        {
            requestedMessage.Text = requestedMail == null ? "" : FormatMessage(requestedMail);
            tips.SetToolTip(requestedMessage, requestedMessage.Text);
        }

        internal void SetFieldOrder(ConversationField[] fieldOrder)
        {
            this.fieldOrder = ConversationFields.NormalizeLayout(fieldOrder);
            UpdateRequestedMessage();
            tree.BeginUpdate();
            try
            {
                foreach (TreeNode node in nodes.Values)
                    UpdateNodeCaption(node, (OutlookConversationNode)node.Tag);
            }
            finally
            {
                tree.EndUpdate();
            }
            UpdateSelection();
        }

        internal void SetConversation(OutlookConversationSnapshot snapshot)
        {
            Populate(snapshot);
            SetState(nodes.Count == 0 ? "Переписка для этого письма недоступна." :
                snapshot.PartialStatus);
            if (nodes.Count > 0 && ContainsFocus)
                tree.Focus();
            ResetHorizontalScroll();
        }

        protected override void OnShown(EventArgs args)
        {
            base.OnShown(args);
            ResetHorizontalScroll();
        }

        private void ResetHorizontalScroll()
        {
            // EnsureVisible and keyboard focus can move the native horizontal scrollbar.
            if (nodes.Count > 0 && tree.IsHandleCreated)
                SendMessage(tree.Handle, WmHorizontalScroll, new IntPtr(ScrollLeft), IntPtr.Zero);
        }

        internal void SetError(string status)
        {
            SetState(string.IsNullOrWhiteSpace(status) ? "Не удалось загрузить переписку Outlook." : status);
            Populate(null);
        }

        private void SetState(string message)
        {
            status.Text = message;
            status.Visible = message.Length > 0;
            tips.SetToolTip(status, message);
        }

        private void Populate(OutlookConversationSnapshot snapshot)
        {
            requestedId = snapshot == null ? null : snapshot.SelectedId;
            replyToId = snapshot == null ? null : snapshot.ReplyToId;
            replyToStatus = snapshot == null ? OutlookReplyToStatus.None : snapshot.ReplyToStatus;
            replacingNodes = true;
            tree.BeginUpdate();
            try
            {
                tree.Nodes.Clear();
                nodes.Clear();
                if (snapshot != null)
                {
                    var orderedNodes = new List<TreeNode>(snapshot.Nodes.Length);
                    foreach (OutlookConversationNode item in snapshot.Nodes)
                    {
                        if (item.Message == null || nodes.ContainsKey(item.Id))
                            continue;
                        int image = MessageImage(item);
                        var node = new TreeNode
                        {
                            Name = item.Id.ToString(CultureInfo.InvariantCulture), Tag = item,
                            ImageIndex = image, SelectedImageIndex = image,
                            NodeFont = item.IsUnread ? emphasisFont : interfaceFont
                        };
                        UpdateNodeCaption(node, item);
                        nodes.Add(item.Id, node);
                        orderedNodes.Add(node);
                    }

                    foreach (TreeNode node in orderedNodes)
                    {
                        var item = (OutlookConversationNode)node.Tag;
                        TreeNode parent;
                        if (item.ParentId.HasValue && item.ParentId.Value != item.Id &&
                            nodes.TryGetValue(item.ParentId.Value, out parent))
                            parent.Nodes.Add(node);
                        else
                            tree.Nodes.Add(node);
                    }
                }

                tree.Visible = nodes.Count > 0;
                requestedMessage.Visible = nodes.Count == 0 && requestedMessage.Text.Length > 0;
                TreeNode selected;
                if (requestedId.HasValue && nodes.TryGetValue(requestedId.Value, out selected))
                    SelectNode(selected);
            }
            finally
            {
                tree.EndUpdate();
                replacingNodes = false;
            }
            UpdateSelection();
        }

        private void SelectNode(TreeNode node)
        {
            for (TreeNode ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
                ancestor.Expand();
            tree.SelectedNode = node;
            node.EnsureVisible();
        }

        private void UpdateNodeCaption(TreeNode node, OutlookConversationNode item)
        {
            string caption = FormatMessage(item.Message);
            node.Text = item.IsUnread ? "Непрочитано · " + caption : caption;
            node.ToolTipText = WithInferredSourceHint(DescribeMessage(item, caption), item.ParentInferred);
        }

        private void UpdateSelection()
        {
            TreeNode node = tree.SelectedNode;
            var item = node == null ? null : node.Tag as OutlookConversationNode;
            tree.AccessibleDescription = item == null ? "" :
                WithInferredSourceHint(DescribeMessageType(item), item.ParentInferred);
            openButton.Enabled = !demo && openMessage != null && item != null &&
                !string.IsNullOrEmpty(item.Message.EntryId);
            RequestPreview(item);
            replyTarget = node == null ? null : node.Parent;
            bool isRequested = item != null && requestedId == item.Id;
            if (isRequested)
            {
                replyTarget = null;
                if (replyToId.HasValue)
                    nodes.TryGetValue(replyToId.Value, out replyTarget);
            }

            bool canJump = replyTarget != null;
            bool unavailable = !canJump && isRequested &&
                (replyToStatus == OutlookReplyToStatus.Unavailable || replyToId.HasValue);
            ConversationSubjectKind kind = item == null ? ConversationSubjectKind.Original :
                ConversationSubject.Kind(item.Message.Subject);
            bool unresolved = !canJump && !unavailable && kind != ConversationSubjectKind.Original && node.Parent == null;
            replyRow.Visible = canJump || unavailable || unresolved;
            replyStatus.Visible = unavailable || unresolved;
            replyStatus.Text = unavailable ? "Исходное письмо недоступно." : "Связь не определена.";
            replyLink.Visible = canJump;
            replyLink.TabStop = canJump;
            bool nativeRelation = canJump &&
                (isRequested ? replyToStatus == OutlookReplyToStatus.Outlook : !item.ParentFromHeader);
            bool inferredRelation = canJump &&
                (isRequested ? replyToStatus == OutlookReplyToStatus.Inferred : item.ParentInferred);
            if (unresolved)
                replyCaption.Text = "Исходное письмо";
            else if (inferredRelation)
                replyCaption.Text = "Вероятный источник";
            else if (canJump && kind == ConversationSubjectKind.Forward)
                replyCaption.Text = "Переслано из";
            else if (canJump && kind == ConversationSubjectKind.Reply)
                replyCaption.Text = "Ответ на";
            else
                replyCaption.Text = nativeRelation ? "Родитель в Outlook" : "Ответ на";
            if (canJump)
            {
                var parent = (OutlookConversationNode)replyTarget.Tag;
                replyLink.Text = FormatMessage(parent.Message);
                string description = WithInferredSourceHint(DescribeMessage(parent, replyLink.Text), inferredRelation);
                replyLink.AccessibleName = replyCaption.Text + " " + description;
                tips.SetToolTip(replyLink, description);
            }
        }

        private static string WithInferredSourceHint(string description, bool inferred)
        {
            if (!inferred)
                return description;
            return description.Length == 0 ? InferredSourceHint : InferredSourceHint + " " + description;
        }

        private void Open(TreeNode node)
        {
            var item = node == null ? null : node.Tag as OutlookConversationNode;
            if (!demo && openMessage != null && item != null && !string.IsNullOrEmpty(item.Message.EntryId))
                openMessage(item.Message);
        }

        private void TogglePreview()
        {
            bool show = content.Panel2Collapsed;
            if (!show)
                previewHeight = (int)Math.Round(content.Panel2.Height * 96.0 / DeviceDpi);
            content.Panel2Collapsed = !show;
            if (show)
            {
                int wanted = content.Height - content.SplitterWidth - (int)Math.Round(previewHeight * DeviceDpi / 96.0);
                int limit = content.Height - content.SplitterWidth - content.Panel2MinSize;
                if (limit >= content.Panel1MinSize)
                    content.SplitterDistance = Math.Max(content.Panel1MinSize, Math.Min(wanted, limit));
            }
            previewButton.Text = show ? "Скрыть просмотр" : "Быстрый просмотр";
            TreeNode node = tree.SelectedNode;
            if (show && node != null)
                node.EnsureVisible();
            RequestPreview(node == null ? null : node.Tag as OutlookConversationNode);
        }

        private void RequestPreview(OutlookConversationNode item)
        {
            bool hasMessage = item != null && !string.IsNullOrEmpty(item.Message.EntryId);
            previewButton.Enabled = hasMessage || !content.Panel2Collapsed;
            MailPreview selected = hasMessage && !content.Panel2Collapsed ? item.Message : null;
            if (ReferenceEquals(previewSelection, selected))
                return;

            previewSelection = selected;
            // A new instance distinguishes repeated requests for the same selected message.
            previewRequest = selected == null ? null : selected.WithIdentity(selected.EntryId, selected.StoreId);
            ShowPreviewState(selected == null ? "Выберите письмо." : "Загрузка письма Outlook…", "");
            var handler = PreviewRequested;
            if (handler != null)
                handler(previewRequest);
        }

        internal void SetPreview(MailPreview message, string text, string error)
        {
            if (message == null || !ReferenceEquals(previewRequest, message) || content.Panel2Collapsed)
                return;

            if (!string.IsNullOrWhiteSpace(error))
                ShowPreviewState(error, "");
            else if (string.IsNullOrWhiteSpace(text))
                ShowPreviewState("В письме нет текста.", "");
            else
                ShowPreviewState("", text);
        }

        private void ShowPreviewState(string status, string text)
        {
            bool hasText = status.Length == 0;
            previewStatus.Text = status;
            tips.SetToolTip(previewStatus, status);
            previewStatus.Visible = !hasText;
            previewText.Text = text;
            previewText.Visible = hasText;
            if (hasText)
            {
                previewText.Select(0, 0);
                previewText.ScrollToCaret();
            }
        }

        private string FormatMessage(MailPreview mail)
        {
            return ConversationFields.Format(fieldOrder, mail.Sender, mail.Received, mail.Subject,
                TickerFolder.DisplayName(mail.FolderName));
        }

        private static string DescribeMessage(OutlookConversationNode item, string caption)
        {
            string description = DescribeMessageType(item);
            return description.Length == 0 ? caption : description + " · " + caption;
        }

        private static int MessageImage(OutlookConversationNode item)
        {
            int meeting = ConversationMeeting.ImageIndex(item.Message.MeetingStatus);
            if (meeting != NoDirectionImage)
                return meeting;
            if (item.Direction == OutlookMessageDirection.Incoming)
                return item.IsUnread ? IncomingImage : IncomingReadImage;
            if (item.Direction == OutlookMessageDirection.Outgoing)
                return item.IsReadConfirmed ? ReadConfirmedImage : item.IsDeliveryConfirmed ? DeliveredImage : OutgoingImage;
            return NoDirectionImage;
        }

        private static string DescribeMessageType(OutlookConversationNode item)
        {
            string meeting = ConversationMeeting.Describe(item.Message.MeetingStatus);
            string direction = DescribeDirection(item);
            if (string.IsNullOrEmpty(meeting))
                return direction.Length == 0 ? "Направление письма не определено" : direction;
            return direction.Length == 0 ? meeting : meeting + " · " + direction;
        }

        private static string DescribeDirection(OutlookConversationNode item)
        {
            if (item.Direction == OutlookMessageDirection.Incoming)
                return item.Message.MeetingStatus != ConversationMeetingStatus.None ? "Входящее письмо" :
                    item.IsUnread ? "Входящее письмо · Не прочитано" : "Входящее письмо · Прочитано";
            if (item.Direction == OutlookMessageDirection.Outgoing)
                return item.IsReadConfirmed && item.Message.MeetingStatus == ConversationMeetingStatus.None
                    ? "Исходящее письмо · Прочтение подтверждено" : item.IsDeliveryConfirmed ? "Исходящее письмо · Доставка подтверждена" : "Исходящее письмо · Нет подтверждения доставки";
            return "";
        }

        internal void ApplyTheme(TickerTheme theme, bool dark)
        {
            this.theme = theme;
            this.dark = dark;
            bool highContrast = SystemInformation.HighContrast;
            bool styled = theme == TickerTheme.NikaS && !highContrast;
            bool useDark = dark && !highContrast;
            Color surface = highContrast ? SystemColors.Window : useDark ? DarkColors.Surface : NikaSColors.Surface;
            Color ink = highContrast ? SystemColors.WindowText : useDark ? DarkColors.Ink : NikaSColors.Ink;
            Color line = highContrast ? SystemColors.WindowText : useDark ? DarkColors.Border : NikaSColors.Border;
            BackColor = highContrast ? SystemColors.Control : useDark ? DarkColors.Canvas :
                styled ? NikaSColors.Surface : Color.FromArgb(245, 248, 251);
            ForeColor = ink;
            tree.BackColor = surface;
            tree.ForeColor = ink;
            tree.LineColor = highContrast ? ink : useDark ? DarkColors.Secondary : NikaSColors.Secondary;
            content.BackColor = line;
            content.Panel1.BackColor = BackColor;
            content.Panel2.BackColor = previewText.BackColor = surface;
            previewText.ForeColor = ink;
            status.ForeColor = replyStatus.ForeColor = previewStatus.ForeColor = highContrast ? SystemColors.ControlText :
                useDark ? DarkColors.Secondary : NikaSColors.Secondary;
            replyLink.LinkColor = replyLink.VisitedLinkColor = replyLink.ActiveLinkColor = highContrast ? SystemColors.HotTrack :
                useDark ? Color.FromArgb(174, 207, 255) : Color.FromArgb(37, 99, 166);
            selectedFill = useDark ? DarkColors.Selected : styled ? NikaSColors.Selected : Color.FromArgb(219, 236, 250);
            selectedInk = ink;
            SetTreeMetrics(DeviceDpi);
            openButton.Styled = closeButton.Styled = previewButton.Styled = styled || useDark;
            openButton.Dark = closeButton.Dark = previewButton.Dark = useDark;
            ApplyNikaSChrome(styled, useDark, line);
            Invalidate(true);
        }

        private void DrawNode(object sender, DrawTreeNodeEventArgs args)
        {
            if (SystemInformation.HighContrast || args.Node != tree.SelectedNode || args.Bounds.Width <= 0)
            {
                args.DrawDefault = true;
                return;
            }

            using (var fill = new SolidBrush(selectedFill))
                args.Graphics.FillRectangle(fill, args.Bounds);
            TextRenderer.DrawText(args.Graphics, args.Node.Text, args.Node.NodeFont ?? tree.Font, args.Bounds,
                selectedInk, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix |
                TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter);
            if (tree.Focused)
                ControlPaint.DrawFocusRectangle(args.Graphics, args.Bounds, selectedInk, selectedFill);
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            if (replyRow != null)
                ApplyTheme(theme, dark);
        }

        protected override void OnDpiChanged(DpiChangedEventArgs args)
        {
            base.OnDpiChanged(args);
            if (tree != null)
                SetTreeMetrics(args.DeviceDpiNew);
        }

        private void SetTreeMetrics(int dpi)
        {
            tree.Indent = (int)Math.Round(22 * dpi / 96.0);
            tree.ItemHeight = (int)Math.Round(28 * dpi / 96.0);
            int width = (int)Math.Round(GlyphWidth * dpi / 96.0);
            int height = (int)Math.Round(GlyphHeight * dpi / 96.0);
            bool highContrast = SystemInformation.HighContrast;
            Color incoming = highContrast ? tree.ForeColor : dark ? Color.FromArgb(104, 239, 254) : Color.FromArgb(0, 141, 174);
            Color outgoing = highContrast ? tree.ForeColor : dark ? Color.FromArgb(111, 131, 255) : Color.FromArgb(46, 45, 165);
            Color confirmed = highContrast ? tree.ForeColor : dark ? Color.FromArgb(93, 219, 145) : Color.FromArgb(17, 129, 63);
            Color declined = highContrast ? tree.ForeColor : dark ? Color.FromArgb(255, 139, 137) : Color.FromArgb(179, 46, 49);
            var images = new ImageList { ColorDepth = ColorDepth.Depth32Bit, ImageSize = new Size(width, height) };
            try
            {
                using (var strip = new Bitmap((DeliveredImage + 1) * width, height, PixelFormat.Format32bppArgb))
                {
                    using (var graphics = Graphics.FromImage(strip))
                    using (var incomingPen = NewGlyphPen(incoming))
                    using (var outgoingPen = NewGlyphPen(outgoing))
                    using (var confirmedPen = NewGlyphPen(confirmed))
                    {
                        graphics.SmoothingMode = SmoothingMode.AntiAlias;
                        graphics.ScaleTransform(width / (float)GlyphWidth, height / (float)GlyphHeight);
                        ConversationMeeting.DrawNeutralEnvelope(graphics, tree.ForeColor);
                        DrawIncomingGlyph(graphics, incomingPen, IncomingImage, false);
                        DrawIncomingGlyph(graphics, confirmedPen, IncomingReadImage, true);
                        DrawOutgoingGlyph(graphics, outgoingPen, DeliveredImage);
                        DrawChecks(graphics, confirmedPen, DeliveredImage, false);
                        DrawOutgoingGlyph(graphics, outgoingPen, OutgoingImage);
                        DrawOutgoingGlyph(graphics, outgoingPen, ReadConfirmedImage);
                        DrawChecks(graphics, confirmedPen, ReadConfirmedImage, true);
                        ConversationMeeting.DrawGlyphs(graphics, tree.ForeColor, confirmed, declined);
                    }
                    // Copy the strip into the native list before disposing its bitmap.
                    if (images.Handle != IntPtr.Zero)
                        images.Images.AddStrip(strip);
                }
                tree.ImageList = images;
            }
            catch
            {
                images.Dispose();
                throw;
            }

            if (treeImages != null)
                treeImages.Dispose();
            treeImages = images;
        }

        private static Pen NewGlyphPen(Color color)
        {
            return new Pen(color, GlyphStroke) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
        }

        private static void DrawIncomingGlyph(Graphics graphics, Pen pen, int index, bool opened)
        {
            int x = index * GlyphWidth;
            if (opened)
            {
                graphics.DrawLines(pen, new[] { new Point(x + 5, 9), new Point(x + 5, 2),
                    new Point(x + 15, 2), new Point(x + 15, 9) });
                graphics.DrawLine(pen, x + 8, 5, x + 12, 5);
            }
            graphics.DrawLines(pen, new[] { new Point(x + 2, 7), new Point(x + 2, 16),
                new Point(x + 18, 16), new Point(x + 18, 7), new Point(x + 10, 12), new Point(x + 2, 7) });
        }

        private static void DrawChecks(Graphics graphics, Pen pen, int index, bool read)
        {
            int x = index * GlyphWidth + 18;
            graphics.DrawLines(pen, new[] { new Point(x, 9), new Point(x + 2, 11), new Point(x + 5, 6) });
            if (read) graphics.DrawLines(pen, new[] { new Point(x + 4, 9), new Point(x + 6, 11), new Point(x + 9, 6) });
        }

        private static void DrawOutgoingGlyph(Graphics graphics, Pen pen, int index)
        {
            int x = index * GlyphWidth;
            graphics.DrawLine(pen, x + 4, 14, x + 14, 4);
            graphics.DrawLines(pen, new[] { new Point(x + 7, 4), new Point(x + 14, 4), new Point(x + 14, 11) });
        }

        protected override void OnResizeEnd(EventArgs args)
        {
            base.OnResizeEnd(args);
            SavePlacement(final: false);
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                if (treeImages != null)
                    treeImages.Dispose();
                tips.Dispose();
                interfaceFont.Dispose();
                emphasisFont.Dispose();
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr handle, int message, IntPtr wParam, IntPtr lParam);
    }
}
