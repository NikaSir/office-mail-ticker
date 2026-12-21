using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class UnreadWindow : NikaSWindow
    {
        private static readonly MailPreview[] Empty = new MailPreview[0];
        private const int FolderColumn = 2;
        private const int PathColumn = 3;
        private const int ReceivedColumn = 4;
        private const int ImportanceColumn = 5;
        private static readonly int[] ColumnMinimumWidths = { 101, 112, 75, 90, 111, 85 };
        private static readonly float[] ColumnWeights = { 18, 27, 13, 23, 11, 8 };
        private static readonly Color ClassicCanvas = Color.FromArgb(245, 248, 251);
        private static readonly Color ClassicInk = Color.FromArgb(25, 39, 54);
        private static readonly Color ClassicAccent = Color.FromArgb(32, 90, 133);
        private static readonly Color ClassicSelection = Color.FromArgb(219, 236, 250);

        private readonly bool demo;
        private readonly Action<MailPreview> openMessage;
        private readonly Label count;
        private readonly Label emptyState;
        private readonly Panel content;
        private readonly DataGridView grid;
        private readonly NikaSSettingsButton openButton;
        private readonly NikaSSettingsButton conversationButton;
        private readonly NikaSSettingsButton closeButton;
        private readonly Font interfaceFont;
        private readonly Font emphasisFont;
        private TickerTheme theme;
        private bool dark;
        private MailPreview[] sourceMessages = Empty;
        private MailPreview[] messages = Empty;
        private MailPreview restoredSelection;
        private int sortColumn = ReceivedColumn;
        private bool sortDescending = true;
        private bool hasSnapshot;
        private string refreshStatus;

        internal event Action<MailPreview> ConversationRequested;

        internal sealed class ViewState
        {
            internal readonly int Column;
            internal readonly bool Descending;
            internal readonly MailPreview Selection;

            internal ViewState(int column, bool descending, MailPreview selection)
            {
                Column = column;
                Descending = descending;
                Selection = selection;
            }
        }

        internal UnreadWindow(bool demo, TickerTheme theme, Action<MailPreview> openMessage, bool dark = false)
        {
            this.demo = demo;
            this.openMessage = openMessage;

            Text = demo ? "Непрочитанные письма Outlook — демо" : "Непрочитанные письма Outlook";
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(854, 402);
            MinimumSize = new Size(653, 310);
            interfaceFont = new Font("Segoe UI", 10.5f);
            emphasisFont = new Font("Segoe UI Semibold", 10.5f);
            Font = interfaceFont;

            var layout = new TableLayoutPanel
            {
                ColumnCount = 1,
                RowCount = 3,
                Dock = DockStyle.Fill,
                Padding = new Padding(16, 5, 16, 0)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);

            count = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                Font = emphasisFont,
                AccessibleName = "Количество писем"
            };
            layout.Controls.Add(count, 0, 0);

            content = new Panel { Dock = DockStyle.Fill, Padding = new Padding(1), Margin = Padding.Empty };
            layout.Controls.Add(content, 0, 1);

            grid = CreateGrid();
            for (int index = 0; index < ColumnWeights.Length; index++)
                grid.Columns.Add(Column(TickerOptions.UnreadColumnLabels[index], ColumnWeights[index]));
            grid.Columns[1].DefaultCellStyle.Font = emphasisFont;
            grid.ColumnHeadersDefaultCellStyle.Font = emphasisFont;
            grid.ColumnHeaderMouseClick += SortByHeader;
            UpdateSortGlyph();
            grid.RowHeightInfoNeeded += delegate(object sender, DataGridViewRowHeightInfoNeededEventArgs args)
            {
                args.Height = grid.RowTemplate.Height;
            };
            ApplyGridMetrics(DeviceDpi);
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.CellValueNeeded += SupplyValue;
            grid.CellToolTipTextNeeded += SupplyToolTip;
            grid.CellDoubleClick += delegate(object sender, DataGridViewCellEventArgs args)
            {
                if (args.RowIndex >= 0)
                    OpenAt(args.RowIndex);
            };
            grid.KeyDown += delegate(object sender, KeyEventArgs args)
            {
                if (args.KeyCode != Keys.Enter || args.Modifiers != Keys.None)
                    return;
                args.Handled = true;
                args.SuppressKeyPress = true;
                OpenAt(SelectedIndex());
            };
            grid.SelectionChanged += delegate { UpdateActions(); };
            content.Controls.Add(grid);

            emptyState = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter
            };
            content.Controls.Add(emptyState);

            var actions = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = new Padding(0, 9, 0, 0),
                Padding = new Padding(0, 7, 0, 5),
                TabIndex = 1
            };
            layout.Controls.Add(actions, 0, 2);
            actions.Paint += delegate(object sender, PaintEventArgs args)
            {
                if (UsesNikaSLayout)
                    using (var rule = new Pen(content.BackColor))
                        args.Graphics.DrawLine(rule, 0, 0, actions.ClientSize.Width, 0);
            };

            closeButton = new NikaSSettingsButton
            {
                Text = "Закрыть", AutoSize = true, MinimumSize = new Size(100, 36), TabIndex = 1,
                Margin = new Padding(0, 0, 8, 0)
            };
            closeButton.Click += delegate { Close(); };
            openButton = new NikaSSettingsButton
            {
                Text = "Открыть в Outlook",
                AutoSize = true,
                MinimumSize = new Size(156, 36),
                Font = emphasisFont,
                Enabled = false,
                Visible = !demo,
                Kind = NikaSSettingsButtonKind.Primary,
                Margin = Padding.Empty,
                TabIndex = 0
            };
            openButton.Click += delegate { OpenAt(SelectedIndex()); };
            conversationButton = new NikaSSettingsButton
            {
                Text = "Показать в дереве переписки",
                Visible = ExperimentalConversation.IsEnabled,
                AutoSize = true,
                MinimumSize = new Size(0, 36),
                Enabled = false,
                Margin = new Padding(0, 0, 8, 0),
                TabIndex = 1
            };
            conversationButton.Click += delegate
            {
                MailPreview mail = MessageAt(messages, SelectedIndex());
                if (ExperimentalConversation.IsEnabled && mail != null && ConversationRequested != null)
                    ConversationRequested(mail);
            };
            closeButton.TabIndex = 2;
            actions.Controls.Add(openButton);
            actions.Controls.Add(conversationButton);
            actions.Controls.Add(closeButton);
            CancelButton = closeButton;

            InitializeNikaSChrome();
            ApplyTheme(theme, dark);
            UpdateStatus();
        }

        private bool UsesNikaSLayout { get { return theme == TickerTheme.NikaS && !SystemInformation.HighContrast; } }

        internal void ApplyTheme(TickerTheme appearance, bool dark = false)
        {
            theme = appearance;
            this.dark = dark;
            bool nikas = theme == TickerTheme.NikaS;
            bool highContrast = SystemInformation.HighContrast;
            Color ink = highContrast ? SystemColors.ControlText :
                dark ? DarkColors.Ink : nikas ? NikaSColors.Ink : ClassicInk;
            Color surface = highContrast ? SystemColors.Window :
                dark ? DarkColors.Surface : nikas ? NikaSColors.Surface : Color.White;
            Color canvas = highContrast ? SystemColors.Control : nikas ? surface :
                dark ? DarkColors.Canvas : ClassicCanvas;
            Color selection = highContrast ? SystemColors.Highlight :
                dark ? DarkColors.Selected : nikas ? NikaSColors.Selected : ClassicSelection;
            Color border = highContrast ? SystemColors.WindowText :
                dark ? DarkColors.Border : nikas ? NikaSColors.Border : Color.FromArgb(230, 238, 245);
            Color header = highContrast ? SystemColors.Control : dark ? DarkColors.Canvas : nikas ?
                NikaSColors.Canvas : Color.FromArgb(226, 238, 248);
            Color alternatingRows = highContrast || dark ? surface : nikas ?
                Color.FromArgb(248, 249, 251) : Color.FromArgb(248, 251, 254);

            BackColor = canvas;
            ForeColor = ink;
            content.BackColor = border;
            count.ForeColor = highContrast ? ink :
                dark ? DarkColors.Secondary : nikas ? NikaSColors.Secondary : ClassicAccent;
            emptyState.BackColor = surface;
            emptyState.ForeColor = highContrast ? SystemColors.WindowText : ink;
            grid.BackgroundColor = surface;
            grid.GridColor = border;
            grid.ColumnHeadersDefaultCellStyle.BackColor = header;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = ink;
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = header;
            grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = ink;
            grid.DefaultCellStyle.BackColor = surface;
            grid.DefaultCellStyle.ForeColor = highContrast ? SystemColors.WindowText : ink;
            grid.DefaultCellStyle.SelectionBackColor = selection;
            grid.DefaultCellStyle.SelectionForeColor = highContrast ? SystemColors.HighlightText : ink;
            grid.AlternatingRowsDefaultCellStyle.BackColor = alternatingRows;
            openButton.Styled = conversationButton.Styled = closeButton.Styled = !highContrast && (nikas || dark);
            openButton.Dark = conversationButton.Dark = closeButton.Dark = dark;
            openButton.Kind = nikas ? NikaSSettingsButtonKind.Primary : NikaSSettingsButtonKind.Neutral;
            ApplyNikaSChrome(UsesNikaSLayout, dark && !highContrast, border);
            Invalidate(true);
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            if (openButton != null)
                ApplyTheme(theme, dark);
        }

        protected override void OnDpiChanged(DpiChangedEventArgs args)
        {
            base.OnDpiChanged(args);
            if (grid != null)
                ApplyGridMetrics(args.DeviceDpiNew);
        }

        private void ApplyGridMetrics(int dpi)
        {
            float scale = dpi / 96f;
            grid.RowTemplate.Height = (int)Math.Round(34 * scale);
            if (grid.RowCount > 0)
                grid.UpdateRowHeightInfo(0, true);
            grid.ColumnHeadersHeight = (int)Math.Round(34 * scale);
            var inset = new Padding((int)Math.Round(8 * scale), 0, (int)Math.Round(5 * scale), 0);
            grid.DefaultCellStyle.Padding = inset;
            grid.ColumnHeadersDefaultCellStyle.Padding = inset;
            for (int index = 0; index < grid.Columns.Count; index++)
                grid.Columns[index].MinimumWidth = (int)Math.Round(ColumnMinimumWidths[index] * scale);
        }

        internal void SetMessages(MailPreview[] replacement, string status)
        {
            hasSnapshot = replacement != null;
            refreshStatus = status;
            sourceMessages = replacement ?? Empty;
            MailPreview selection = restoredSelection;
            if (hasSnapshot)
                restoredSelection = null;
            ShowRows(SortedMessages(), selection, preserveScroll: true);
        }

        internal void ApplyColumnOrder(int[] order)
        {
            int[] columns = TickerOptions.NormalizeUnreadColumnOrder(order);
            grid.SuspendLayout();
            try
            {
                for (int index = 0; index < columns.Length; index++)
                    grid.Columns[columns[index]].DisplayIndex = index;
            }
            finally
            {
                grid.ResumeLayout();
            }
        }

        internal ViewState SaveView()
        {
            return new ViewState(sortColumn, sortDescending, MessageAt(messages, SelectedIndex()));
        }

        internal void RestoreView(ViewState view)
        {
            if (view == null)
                return;
            sortColumn = view.Column;
            sortDescending = view.Descending;
            restoredSelection = view.Selection;
            UpdateSortGlyph();
        }

        private void SortByHeader(object sender, DataGridViewCellMouseEventArgs args)
        {
            if (args.ColumnIndex < 0 || args.Button != MouseButtons.Left)
                return;
            sortDescending = sortColumn == args.ColumnIndex && !sortDescending;
            sortColumn = args.ColumnIndex;
            UpdateSortGlyph();
            ShowRows(SortedMessages(), null, preserveScroll: false);
        }

        private void UpdateSortGlyph()
        {
            foreach (DataGridViewColumn column in grid.Columns)
                column.HeaderCell.SortGlyphDirection = column.Index != sortColumn ? SortOrder.None :
                    sortDescending ? SortOrder.Descending : SortOrder.Ascending;
        }

        private MailPreview[] SortedMessages()
        {
            if (sourceMessages.Length < 2)
                return sourceMessages;
            switch (sortColumn)
            {
                case ReceivedColumn:
                    return SortBy(mail => mail.Received);
                case ImportanceColumn:
                    return SortBy(mail => mail.Importance);
                default:
                    return SortBy(mail => DisplayValue(mail, sortColumn), StringComparer.CurrentCultureIgnoreCase);
            }
        }

        private MailPreview[] SortBy<TKey>(Func<MailPreview, TKey> key, IComparer<TKey> comparer = null)
        {
            var sorted = sortDescending ? sourceMessages.OrderByDescending(key, comparer) : sourceMessages.OrderBy(key, comparer);
            return sorted.ThenByDescending(mail => mail.Received).ToArray();
        }

        private void ShowRows(MailPreview[] incoming, MailPreview preferredSelection, bool preserveScroll)
        {
            MailPreview[] previous = messages;
            int previousSelection = SelectedIndex();
            int previousTop = preserveScroll && grid.IsHandleCreated ? grid.FirstDisplayedScrollingRowIndex : -1;
            messages = incoming;

            if (SameRows(previous, incoming))
            {
                UpdateStatusText();
                return;
            }

            int selection = FindMessage(incoming, preferredSelection ?? MessageAt(previous, previousSelection));
            int top = FindMessage(incoming, MessageAt(previous, previousTop));

            grid.SuspendLayout();
            try
            {
                grid.RowCount = incoming.Length;
                if (incoming.Length > 0)
                {
                    if (selection < 0)
                        selection = 0;
                    if (SelectedIndex() != selection)
                    {
                        int column = grid.CurrentCell == null
                            ? grid.Columns.GetFirstColumn(DataGridViewElementStates.Visible).Index : grid.CurrentCell.ColumnIndex;
                        grid.CurrentCell = grid.Rows[selection].Cells[column];
                    }
                    if (grid.IsHandleCreated && previousTop > 0 && top >= 0)
                        grid.FirstDisplayedScrollingRowIndex = top;
                }
            }
            finally
            {
                grid.ResumeLayout();
            }

            grid.Invalidate();
            UpdateStatus();
        }

        internal void SetStatus(string status)
        {
            if (refreshStatus == status)
                return;

            refreshStatus = status;
            UpdateStatusText();
        }

        protected override void OnShown(EventArgs args)
        {
            base.OnShown(args);
            if (messages.Length > 0)
                grid.Focus();
            else
                closeButton.Focus();
        }

        private static DataGridView CreateGrid()
        {
            return new DataGridView
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                RowHeadersVisible = false,
                EnableHeadersVisualStyles = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                AutoGenerateColumns = false,
                ReadOnly = true,
                VirtualMode = true,
                ScrollBars = ScrollBars.Both,
                AccessibleName = "Список непрочитанных писем"
            };
        }

        private static DataGridViewColumn Column(string label, float weight)
        {
            return new DataGridViewTextBoxColumn
            {
                HeaderText = label,
                SortMode = DataGridViewColumnSortMode.Programmatic,
                FillWeight = weight
            };
        }

        private void UpdateStatus()
        {
            int length = messages.Length;
            UpdateStatusText();
            grid.Visible = length > 0;
            emptyState.Visible = length == 0;
            UpdateActions();
        }

        private void UpdateStatusText()
        {
            count.Text = FormatCount(demo, hasSnapshot ? (int?)messages.Length : null, refreshStatus);
            emptyState.Text = refreshStatus ?? (hasSnapshot ? "Нет непрочитанных писем" : "Ожидание классического Outlook");
        }

        internal static string FormatCount(bool demo, int? messageCount, string status)
        {
            string prefix = demo ? "Демо · " : "";
            if (!messageCount.HasValue)
                return prefix + "Данные Outlook ещё не получены";

            int length = messageCount.Value;
            string text = prefix + length + " " + Plural(length);
            return length > 0 && !string.IsNullOrEmpty(status) ? text + " · " + status : text;
        }

        private void UpdateActions()
        {
            bool selected = SelectedIndex() >= 0;
            if (openButton != null)
                openButton.Enabled = !demo && selected;
            if (conversationButton != null)
                conversationButton.Enabled = ExperimentalConversation.IsEnabled && selected;
        }

        private int SelectedIndex()
        {
            DataGridViewRow row = grid.CurrentRow;
            return row != null && row.Index < messages.Length ? row.Index : -1;
        }

        private void OpenAt(int row)
        {
            MailPreview mail = MessageAt(messages, row);
            if (!demo && mail != null && openMessage != null)
                openMessage(mail);
        }

        private void SupplyValue(object sender, DataGridViewCellValueEventArgs args)
        {
            args.Value = DisplayValue(MessageAt(messages, args.RowIndex), args.ColumnIndex);
        }

        private void SupplyToolTip(object sender, DataGridViewCellToolTipTextNeededEventArgs args)
        {
            if (args.RowIndex >= 0)
            {
                MailPreview item = MessageAt(messages, args.RowIndex);
                string path = args.ColumnIndex == FolderColumn ? DisplayValue(item, PathColumn) : "";
                args.ToolTipText = path.Length > 0 ? path : DisplayValue(item, args.ColumnIndex);
            }
        }

        private static string DisplayValue(MailPreview item, int column)
        {
            if (item == null)
                return "";
            switch (column)
            {
                case 0:
                    return SingleLine(item.Sender, "Отправитель не указан");
                case 1:
                    return SingleLine(item.Subject, "(Без темы)");
                case FolderColumn:
                    return TickerFolder.DisplayName(item.FolderName);
                case PathColumn:
                    // OutlookReader falls back to Folder.Name when Outlook cannot provide FolderPath.
                    return item.FolderName != null && item.FolderName.IndexOf('\\') >= 0 ? item.FolderName : "";
                case ReceivedColumn:
                    return item.Received == DateTime.MinValue ? "" : item.Received.ToString("dd.MM.yyyy HH:mm");
                case ImportanceColumn:
                    if (item.Importance == TickerImportance.High)
                        return "Высокая";
                    if (item.Importance == TickerImportance.Low)
                        return "Низкая";
                    return "Обычная";
                default:
                    return "";
            }
        }

        private static string Plural(int value)
        {
            int lastTwo = value % 100;
            if (lastTwo >= 11 && lastTwo <= 14)
                return "писем";
            int last = value % 10;
            return last == 1 ? "письмо" : last >= 2 && last <= 4 ? "письма" : "писем";
        }

        private static string SingleLine(string value, string empty)
        {
            return string.IsNullOrWhiteSpace(value)
                ? empty
                : value.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ').Trim();
        }

        private static MailPreview MessageAt(MailPreview[] list, int index)
        {
            return index >= 0 && index < list.Length ? list[index] : null;
        }

        private static int FindMessage(MailPreview[] list, MailPreview sample)
        {
            return sample == null ? -1 : Array.FindIndex(list, entry => SameId(entry, sample));
        }

        private static bool SameId(MailPreview first, MailPreview second)
        {
            return first.EntryId == second.EntryId && first.StoreId == second.StoreId;
        }

        private static bool SameRows(MailPreview[] previous, MailPreview[] incoming)
        {
            if (ReferenceEquals(previous, incoming))
                return true;
            if (previous.Length != incoming.Length)
                return false;

            for (int index = 0; index < previous.Length; index++)
            {
                var old = previous[index];
                var current = incoming[index];
                if (!SameId(old, current) || old.Sender != current.Sender || old.Subject != current.Subject ||
                    old.FolderName != current.FolderName || old.Importance != current.Importance ||
                    old.Received != current.Received)
                    return false;
            }
            return true;
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                interfaceFont.Dispose();
                emphasisFont.Dispose();
            }
        }
    }
}
