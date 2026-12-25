using System;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal sealed class TickerSettingsDialog : NikaSWindow
    {
        internal enum PlacementAction { Current, Stretch, StretchToTwoScreens, Reset }

        private const float PointsPerPixel = 0.75f;
        private readonly Action<Action<TickerFolder>> pickFolder;
        private TickerOptions draft;
        private readonly NikaSSettingsPages tabs = new NikaSSettingsPages { Dock = DockStyle.Fill };
        private readonly NikaSSettingsTabStrip tabStrip;
        private readonly TabPage displayTab;
        private readonly TabPage mailTab;
        private readonly TabPage foldersTab;
        private readonly TabPage addressesTab;
        private readonly TabPage cardAppearanceTab;
        private readonly TabPage outlookTab;
        private readonly Font tabFont;
        private readonly Font settingsTabFont;
        private readonly TableLayoutPanel footer;
        private readonly ToolStripRenderer darkMenuRenderer = new TickerDarkMenuRenderer();
        private readonly Label displayVersion = new Label
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            Padding = new Padding(18, 5, 18, 6),
            TextAlign = ContentAlignment.MiddleLeft
        };
        private Label outlookReopenHint;
        private bool settingsDark, appearancePosted;
        private readonly NikaSSettingsButton cancel = new NikaSSettingsButton
        {
            Text = "Отмена", AutoSize = true, DialogResult = DialogResult.Cancel
        };

        private readonly NikaSSettingsChoice theme = Choice("Office Tools", "Классическое");
        private static readonly TickerColorMode[] DisplayColorModes = { TickerColorMode.System, TickerColorMode.Light, TickerColorMode.Dark };
        private readonly NikaSSettingsChoice colorMode = Choice("Системная", "Светлая", "Тёмная");
        private readonly NikaSSettingsChoice visibility = Choice("При непрочитанных", "Всегда", "Скрыта");
        private readonly NikaSSettingsChoice view = Choice("Компактный", "Подробный", "Одна строка");
        private readonly NikaSSettingsChoice doubleClick = Choice("Список непрочитанных", "Перейти к письму в Outlook");
        private readonly NikaSSettingsChoice messageWindow = Choice("Как есть", "Развернуть на весь экран");
        private readonly NikaSSettingsChoice placement = Choice("Оставить как есть", "На всю ширину экрана",
            "На два монитора", "Сбросить размер и положение");
        private readonly NikaSSettingsChoice importance = Choice("Любой", "Низкий", "Обычный", "Высокий");
        private readonly NikaSSettingsCheckBox meetingInvitations = new NikaSSettingsCheckBox
        {
            Name = "MeetingInvitations", Text = "Приглашения на совещания", AutoSize = true,
            AccessibleDescription = "Показывать непрочитанные приглашения, изменения и отмены встреч",
            Anchor = AnchorStyles.Left, Margin = new Padding(8, 4, 3, 5)
        };
        private readonly NumericUpDown speed = Number(TickerOptions.MinimumSpeed, TickerOptions.MaximumSpeed);
        private readonly NumericUpDown transparency = Number(100 - TickerLayout.MaximumTransparency, 100);
        private readonly NumericUpDown minimumAge = Number(0, TickerOptions.MaximumAge);
        private readonly NumericUpDown maximumAge = Number(1, TickerOptions.MaximumAge);
        private readonly ListBox unreadColumns = new ListBox
        {
            AccessibleName = "Порядок столбцов списка непрочитанных",
            AccessibleDescription = "Сверху вниз соответствует порядку столбцов слева направо.",
            Dock = DockStyle.Fill, IntegralHeight = false, Height = 126, MinimumSize = new Size(0, 126)
        };
        private readonly ListBox conversationFields = new ListBox
        {
            AccessibleName = "Порядок полей в дереве переписки",
            AccessibleDescription = "Сверху вниз соответствует порядку полей слева направо. Папка отображается последней.",
            Dock = DockStyle.Fill, IntegralHeight = false, Height = 80, MinimumSize = new Size(0, 80)
        };
        private readonly NikaSSettingsButton moveColumnUp = MakeOrderButton("↑", "Переместить столбец выше");
        private readonly NikaSSettingsButton moveColumnDown = MakeOrderButton("↓", "Переместить столбец ниже");
        private readonly NikaSSettingsButton moveFieldUp = MakeOrderButton("↑", "Переместить поле выше");
        private readonly NikaSSettingsButton moveFieldDown = MakeOrderButton("↓", "Переместить поле ниже");
        private readonly NikaSSettingsCheckBox unlimitedAge = new NikaSSettingsCheckBox
        {
            Text = "Без ограничения", AutoSize = true
        };
        private readonly NikaSSettingsCheckBox newMailSound = new NikaSSettingsCheckBox
        {
            Text = "Звук при новом письме", AutoSize = true, Anchor = AnchorStyles.Left,
            Margin = new Padding(8, 4, 3, 5)
        };
        private readonly NikaSSettingsChoice mailSoundChoice = Choice();
        private Label mailSoundFileCaption;
        private readonly TextBox mailSoundFile = new TextBox
        {
            AccessibleName = "Путь к WAV-файлу", ReadOnly = true, Anchor = AnchorStyles.Left | AnchorStyles.Right
        };
        private readonly NikaSSettingsButton browseMailSound = new NikaSSettingsButton
        {
            Text = "Обзор…", AccessibleName = "Выбрать WAV-файл",
            AutoSize = true, Anchor = AnchorStyles.Left, MinimumSize = new Size(0, 34),
            Padding = new Padding(10, 0, 10, 0), Kind = NikaSSettingsButtonKind.Neutral
        };
        private readonly NikaSSettingsButton previewMailSound = AudioButton("▶", "Воспроизвести");
        private readonly NikaSSettingsButton stopSound = AudioButton("■", "Остановить");
        private readonly OfficeSoundPreview preview = new OfficeSoundPreview();
        private readonly NikaSSettingsChoice soundEvent = Choice();
        private readonly TabPage soundTab;
        private readonly string[] signals = new string[2], paths = new string[2];
        private int currentEvent;
        private static NikaSSettingsButton AudioButton(string glyph, string title)
        {
            return new NikaSSettingsButton { Text = glyph, AccessibleName = title, Enabled = false,
                Size = new Size(44, 36), MinimumSize = new Size(44, 36), Anchor = AnchorStyles.Left,
                Kind = NikaSSettingsButtonKind.Neutral };
        }
        private readonly Label mailSoundStatus = new Label
        {
            AutoSize = true, Visible = false, Margin = new Padding(8, 1, 3, 6)
        };
        private readonly NikaSSettingsCheckBox alwaysOnTop = new NikaSSettingsCheckBox { Text = "Поверх окон", AutoSize = true };
        private readonly NikaSSettingsCheckBox autoDock = new NikaSSettingsCheckBox
        {
            Text = "Растягивать у верхнего и нижнего края экрана",
            AutoSize = true
        };
        private readonly NikaSSettingsCheckBox launchOutlook = new NikaSSettingsCheckBox
        {
            Text = "Запускать Outlook вместе с трекером", AutoSize = true
        };
        private readonly NikaSSettingsCheckBox keepOutlookRunning = new NikaSSettingsCheckBox
        {
            Text = "Открывать Outlook снова", AutoSize = true,
            AccessibleDescription = "После закрытия, если Outlook уже работал в этом сеансе трекера."
        };
        private readonly NikaSSettingsCheckBox closeOutlookOnExit = new NikaSSettingsCheckBox
        {
            Text = "Запрашивать закрытие Outlook при выходе из трекера", AutoSize = true
        };
        private readonly ListBox folders = new ListBox
        {
            AccessibleName = "Исключённые папки",
            Dock = DockStyle.Fill,
            BorderStyle = BorderStyle.FixedSingle,
            HorizontalScrollbar = true,
            IntegralHeight = false,
            FormattingEnabled = true
        };
        private readonly NikaSSettingsButton addFolder = MakeExceptionButton("Добавить папку…");
        private readonly NikaSSettingsButton removeFolder = MakeExceptionButton("Убрать папку");
        private readonly NikaSSettingsButton clearFolders = MakeExceptionButton("Очистить исключения папок");
        private readonly ListBox excludedSenders = new ListBox
        {
            AccessibleName = "Исключённые адреса отправителей",
            BorderStyle = BorderStyle.FixedSingle,
            HorizontalScrollbar = true,
            IntegralHeight = false,
            Dock = DockStyle.Fill
        };
        private readonly Label emptyAddresses = new Label
        {
            Text = "Нет исключённых адресов",
            AutoSize = true,
            Dock = DockStyle.Top
        };
        private readonly ContextMenuStrip senderMenu = new ContextMenuStrip();
        private readonly TextBox senderAddress = new TextBox
        {
            AccessibleName = "Адрес отправителя",
            Anchor = AnchorStyles.Left | AnchorStyles.Right
        };
        private readonly Label senderAddressError = new Label { AutoSize = true, Visible = false };
        private readonly NikaSSettingsButton saveAddress = MakeExceptionButton("Добавить адрес");
        private readonly NikaSSettingsButton addAddress = MakeExceptionButton("Добавить адрес…");
        private readonly NikaSSettingsButton removeAddress = MakeExceptionButton("Убрать адрес");
        private readonly TableLayoutPanel addressEditor = new TableLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            Margin = new Padding(0, 5, 0, 7)
        };
        private readonly NikaSSettingsButton apply = new NikaSSettingsButton { Text = "ОК", AutoSize = true };
        private readonly NikaSSettingsButton resetButton = new NikaSSettingsButton
        {
            Text = "Сбросить…",
            Kind = NikaSSettingsButtonKind.Neutral,
            AccessibleDescription = "Открывает команды сброса настроек.",
            AutoSize = true
        };
        private readonly ContextMenuStrip resetMenu = new ContextMenuStrip();
        private readonly NikaSSettingsButton[] cardFonts = new NikaSSettingsButton[MailMarquee.Roles.Length];
        private readonly NikaSSettingsButton[] cardColors = new NikaSSettingsButton[MailMarquee.Roles.Length];
        private readonly NikaSSettingsButton panelColor = MakeSwatch("Цвет — фон ленты");
        private readonly NikaSSettingsButton[] cardBackgrounds = new NikaSSettingsButton[TickerOptions.CardImportanceLevels.Length];
        private readonly NikaSSettingsButton[] cardStripes = new NikaSSettingsButton[TickerOptions.CardImportanceLevels.Length];
        private readonly NikaSSettingsSegments previewSelectors = new NikaSSettingsSegments
        {
            Anchor = AnchorStyles.None,
            AccessibleName = "Важность письма в предпросмотре",
            Margin = new Padding(0, 1, 0, 6)
        };
        private readonly NikaSSettingsSegment[] previewLevels =
            new NikaSSettingsSegment[TickerOptions.CardImportanceLevels.Length];
        private TickerImportance previewImportance = TickerImportance.High;
        private readonly Panel sample = new Panel
        {
            AccessibleName = "Пример плашки письма",
            AccessibleDescription = "Фон вокруг письма показывает цвет и прозрачность ленты.",
            Anchor = AnchorStyles.None,
            Height = 95,
            Margin = new Padding(3, 4, 3, 3)
        };

        internal TickerOptions Result { get; private set; }
        internal int ResultTransparency { get; private set; }
        internal PlacementAction ResultPlacement { get; private set; }

        internal TickerSettingsDialog(TickerOptions current, int currentTransparency, bool demo,
            Action<Action<TickerFolder>> pickFolder, Font interfaceFont, bool managedByLauncher = false)
        {
            this.pickFolder = pickFolder;
            draft = current.Copy();
            Font = interfaceFont;
            tabFont = new Font(interfaceFont.FontFamily, 11f, FontStyle.Bold, GraphicsUnit.Point);
            Text = demo ? "Настройки почтовой ленты — демо" : "Настройки почтовой ленты";
            ClientSize = draft.Theme == TickerTheme.NikaS ? new Size(870, 642) : new Size(690, 545);
            MinimumSize = new Size(520, 510);
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = false;
            MinimizeBox = false;
            MaximizeBox = false;

            displayTab = BuildDisplayTab();
            mailTab = BuildMailTab();
            foldersTab = BuildFoldersTab();
            addressesTab = foldersTab;
            var split = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            split.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            split.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            split.Controls.Add(foldersTab.Controls[0], 0, 0);
            using (var section = BuildAddressesTab()) split.Controls.Add(section.Controls[0], 1, 0);
            split.Dock = DockStyle.Top;
            split.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            var folderSection = split.GetControlFromPosition(0, 0);
            var addressSection = split.GetControlFromPosition(1, 0);
            foldersTab.SizeChanged += delegate
            {
                bool narrow = foldersTab.ClientSize.Width < 680 * DeviceDpi / 96;
                split.SuspendLayout();
                split.RowCount = narrow ? 2 : 1;
                if (narrow && split.RowStyles.Count == 1) split.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
                if (!narrow && split.RowStyles.Count == 2) split.RowStyles.RemoveAt(1);
                split.SetCellPosition(addressSection, new TableLayoutPanelCellPosition(narrow ? 0 : 1, narrow ? 1 : 0));
                split.SetColumnSpan(folderSection, narrow ? 2 : 1);
                split.SetColumnSpan(addressSection, narrow ? 2 : 1);
                split.Height = Math.Max(foldersTab.ClientSize.Height, (narrow ? 640 : 320) * DeviceDpi / 96);
                split.ResumeLayout();
            };
            foldersTab.Controls.Add(split);
            foldersTab.Text = "Исключения";
            soundTab = BuildSounds();
            cardAppearanceTab = BuildCardAppearanceTab();
            tabs.TabPages.AddRange(new[] { displayTab, mailTab, foldersTab, cardAppearanceTab });
            if (!managedByLauncher)
            {
                outlookTab = BuildOutlookTab();
                tabs.TabPages.Add(outlookTab);
            }
            else
            {
                Disposed += delegate { launchOutlook.Dispose(); keepOutlookRunning.Dispose(); closeOutlookOnExit.Dispose(); };
            }
            tabs.TabPages.Add(soundTab);
            settingsTabFont = new Font(interfaceFont.FontFamily, 12f, FontStyle.Bold, GraphicsUnit.Point);
            tabs.Font = settingsTabFont;
            tabs.Multiline = true;
            tabs.Padding = new Point(9, 7);
            tabs.DrawMode = TabDrawMode.OwnerDrawFixed;
            tabs.DrawItem += DrawTab;
            tabs.SelectedIndexChanged += delegate
            {
                preview.Stop();
                tabs.Invalidate();
                StyleApplyButton();
            };
            tabStrip = new NikaSSettingsTabStrip(tabs) { Dock = DockStyle.Top };

            resetMenu.Font = Font;
            resetMenu.Items.Add("Эту вкладку", null, RestoreActiveTab);
            resetMenu.Items.Add("Все настройки…", null, RestoreAll);
            resetButton.ContextMenuStrip = resetMenu;
            resetButton.Click += delegate { resetMenu.Show(resetButton, Point.Empty, ToolStripDropDownDirection.AboveRight); };
            apply.Click += Apply;
            footer = BuildFooter();
            Controls.Add(tabs);
            Controls.Add(footer);
            Controls.Add(tabStrip);
            InitializeNikaSChrome();
            AcceptButton = apply;
            CancelButton = cancel;

            theme.SelectedIndexChanged += delegate
            {
                draft.Theme = theme.SelectedIndex == 1 ? TickerTheme.Classic : TickerTheme.NikaS;
                QueueAppearance();
            };
            colorMode.SelectedIndexChanged += delegate
            {
                if (colorMode.SelectedIndex < 0)
                    return;
                draft.ColorMode = DisplayColorModes[colorMode.SelectedIndex];
                QueueAppearance();
            };
            theme.DropDownClosed += delegate { QueueAppearance(); };
            colorMode.DropDownClosed += delegate { QueueAppearance(); };
            transparency.ValueChanged += delegate { sample.Invalidate(); };
            LoadDraft(currentTransparency);
        }

        private TableLayoutPanel BuildFooter()
        {
            var bar = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Padding = new Padding(15, 8, 15, 8)
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var commit = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Right,
                Margin = Padding.Empty, WrapContents = false };
            cancel.MinimumSize = new Size(94, 36);
            apply.MinimumSize = new Size(108, 36);
            apply.Font = tabFont;
            resetButton.MinimumSize = new Size(96, 36);
            resetButton.Anchor = AnchorStyles.Left;
            commit.Controls.Add(cancel);
            commit.Controls.Add(apply);
            displayVersion.Dock = DockStyle.None;
            displayVersion.Anchor = AnchorStyles.Left;
            bar.RowCount = 2;
            bar.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            bar.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            displayVersion.Padding = new Padding(3, 0, 3, 3);
            bar.Controls.Add(displayVersion, 0, 0);
            bar.SetColumnSpan(displayVersion, 2);
            bar.Controls.Add(resetButton, 0, 1);
            bar.Controls.Add(commit, 1, 1);
            bar.Paint += (sender, args) =>
            {
                if (UsesStyledControls)
                    using (var rule = new Pen(SettingsBorder))
                        args.Graphics.DrawLine(rule, 0, 0, bar.ClientSize.Width, 0);
            };
            return bar;
        }

        private bool UsesNikaSPalette
        {
            get { return draft.Theme == TickerTheme.NikaS && !SystemInformation.HighContrast; }
        }

        private bool UsesStyledControls { get { return UsesNikaSPalette || settingsDark; } }
        private Color SettingsSurface { get { return settingsDark ? DarkColors.Surface : NikaSColors.Surface; } }
        private Color SettingsInk { get { return settingsDark ? DarkColors.Ink : NikaSColors.Ink; } }
        private Color SettingsBorder { get { return settingsDark ? DarkColors.Border : NikaSColors.Border; } }
        private Color SettingsSecondary { get { return settingsDark ? DarkColors.Secondary : NikaSColors.Secondary; } }

        private void ApplyDialogTheme()
        {
            bool useNikaS = draft.Theme == TickerTheme.NikaS;
            settingsDark = draft.UseDarkColors && !SystemInformation.HighContrast;
            bool palette = UsesStyledControls;
            BackColor = palette ? SettingsSurface : SystemColors.Control;
            ForeColor = palette ? SettingsInk : SystemColors.ControlText;
            ApplyNikaSChrome(UsesNikaSPalette, settingsDark, SettingsBorder);
            tabs.Styled = palette;
            tabStrip.Dark = settingsDark;
            tabStrip.Visible = palette;
            footer.BackColor = palette ? SettingsSurface : Color.Empty;
            displayVersion.ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : SettingsSecondary;
            foreach (TabPage page in tabs.TabPages)
            {
                page.BackColor = palette ? SettingsSurface : Color.Empty;
                page.UseVisualStyleBackColor = !palette;
            }
            ApplyExceptionListTheme(palette);
            foreach (NikaSSettingsChoice choice in new[]
                { theme, colorMode, visibility, view, doubleClick, messageWindow, placement, importance, soundEvent, mailSoundChoice })
            {
                choice.Dark = settingsDark;
                choice.Styled = palette;
            }
            foreach (NikaSSettingsCheckBox checkbox in new[]
                { alwaysOnTop, autoDock, unlimitedAge, newMailSound, meetingInvitations, launchOutlook, keepOutlookRunning, closeOutlookOnExit })
            {
                checkbox.Dark = settingsDark;
                checkbox.Styled = palette;
            }
            foreach (Control input in new Control[]
                { speed, transparency, minimumAge, maximumAge, senderAddress, folders, excludedSenders, mailSoundFile, unreadColumns,
                    conversationFields })
                ApplyInputColors(input);
            foreach (ContextMenuStrip menu in new[] { resetMenu, senderMenu })
                ApplyMenuColors(menu);

            addressEditor.Visible = useNikaS;
            addAddress.Visible = !useNikaS;
            RefreshAddressList();
            senderAddressError.ForeColor = settingsDark ? Color.FromArgb(0xFF, 0xAD, 0xAA) :
                palette ? Color.FromArgb(151, 34, 31) : SystemColors.ControlText;
            if (outlookReopenHint != null) outlookReopenHint.ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : SettingsSecondary;
            mailSoundStatus.ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : SettingsSecondary;
            saveAddress.Kind = NikaSSettingsButtonKind.Neutral;
            ApplyButtonTheme(saveAddress);
            ApplyButtonTheme(previewMailSound);
            ApplyButtonTheme(stopSound);
            ApplyButtonTheme(browseMailSound);
            ApplyButtonTheme(moveColumnUp);
            ApplyButtonTheme(moveColumnDown);
            ApplyButtonTheme(moveFieldUp);
            ApplyButtonTheme(moveFieldDown);
            ApplyButtonTheme(cancel);
            ApplyButtonTheme(resetButton);
            foreach (NikaSSettingsButton font in cardFonts)
                ApplyButtonTheme(font);
            foreach (NikaSSettingsButton color in cardColors)
                ApplyButtonTheme(color);
            ApplyButtonTheme(panelColor);
            foreach (NikaSSettingsButton background in cardBackgrounds)
                ApplyButtonTheme(background);
            foreach (NikaSSettingsButton stripe in cardStripes)
                ApplyButtonTheme(stripe);
            StylePreviewLevels();
            StyleApplyButton();
            Invalidate(true);
        }

        private void ApplyInputColors(Control input)
        {
            input.BackColor = settingsDark ? DarkColors.Canvas : Color.Empty;
            input.ForeColor = settingsDark ? DarkColors.Ink : Color.Empty;
        }

        private void ApplyMenuColors(ContextMenuStrip menu)
        {
            if (settingsDark)
                menu.Renderer = darkMenuRenderer;
            else
                menu.RenderMode = ToolStripRenderMode.ManagerRenderMode;
            menu.ForeColor = settingsDark ? DarkColors.Ink : Color.Empty;
        }

        private void ApplyButtonTheme(NikaSSettingsButton button)
        {
            button.Dark = settingsDark;
            button.Styled = UsesStyledControls;
        }

        private void QueueAppearance()
        {
            if (IsDisposed || Disposing) return;
            if (!IsHandleCreated || !Visible) { RefreshSystemColorMode(); return; }
            if (appearancePosted) return;
            appearancePosted = true;
            BeginInvoke((Action)delegate
            {
                appearancePosted = false;
                if (IsDisposed || Disposing || theme.DroppedDown || colorMode.DroppedDown) return;
                RefreshSystemColorMode();
            });
        }

        internal void RefreshSystemColorMode()
        {
            if (footer == null || IsDisposed || Disposing)
                return;
            if (theme.DroppedDown || colorMode.DroppedDown) { QueueAppearance(); return; }
            ApplyDialogTheme();
            RefreshCardAppearance();
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            RefreshSystemColorMode();
        }

        private void StyleApplyButton()
        {
            apply.Text = "Сохранить";
            apply.Kind = NikaSSettingsButtonKind.Primary;
            ApplyButtonTheme(apply);
        }

        private void DrawTab(object sender, DrawItemEventArgs args)
        {
            if (args.Index < 0 || args.Index >= tabs.TabCount)
                return;

            bool selected = args.Index == tabs.SelectedIndex;
            bool highContrast = SystemInformation.HighContrast;
            Color background = selected
                ? (highContrast ? SystemColors.Highlight : Color.FromArgb(30, 86, 155))
                : (highContrast ? SystemColors.Control : Color.FromArgb(240, 244, 249));
            Color foreground = selected
                ? (highContrast ? SystemColors.HighlightText : Color.White)
                : (highContrast ? SystemColors.ControlText : Color.FromArgb(30, 44, 60));
            using (var fill = new SolidBrush(background))
                args.Graphics.FillRectangle(fill, args.Bounds);
            TextRenderer.DrawText(args.Graphics, tabs.TabPages[args.Index].Text, settingsTabFont, args.Bounds, foreground,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);

            if ((args.State & DrawItemState.Focus) != 0)
                ControlPaint.DrawFocusRectangle(args.Graphics, Rectangle.Inflate(args.Bounds, -4, -4),
                    foreground, background);
        }

        private TabPage BuildDisplayTab()
        {
            TableLayoutPanel table = MakeTable();
            table.Padding = new Padding(18, 12, 18, 12);
            theme.AccessibleName = "Оформление";
            colorMode.AccessibleName = "Цветовой режим";
            AddWideRow(table, AppearanceHeading("Внешний вид"));
            AddRow(table, theme.AccessibleName, theme);
            AddRow(table, colorMode.AccessibleName, colorMode);
            AddRow(table, "Показывать строку", visibility);
            AddRow(table, "Вид строки", view);
            AddRow(table, "Двойной щелчок", doubleClick);
            messageWindow.Name = "MessageWindow";
            messageWindow.AccessibleName = "Состояние окна письма";
            AddRow(table, messageWindow.AccessibleName, messageWindow);
            alwaysOnTop.Margin = new Padding(8, 3, 3, 3);
            AddWideRow(table, alwaysOnTop);
            AddWideRow(table, AppearanceHeading("Скорость и фон"));
            speed.AccessibleName = "Скорость, пикселей в секунду";
            transparency.AccessibleName = "Непрозрачность фона, проценты";
            AddRow(table, "Скорость", WithUnit(speed, "пикс/с"));
            AddRow(table, "Непрозрачность фона", WithUnit(transparency, "%"));
            AddWideRow(table, AppearanceHeading("Размер и положение"));
            placement.AccessibleName = "Размер и положение";
            AddRow(table, "Размещение", placement);
            autoDock.Margin = new Padding(8, 3, 3, 3);
            AddWideRow(table, autoDock);

            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            scroll.Controls.Add(table);
            var page = new TabPage("Общие") { Font = Font };
            var versionFont = new Font(Font.FontFamily, 9f, FontStyle.Regular, GraphicsUnit.Point);
            displayVersion.Font = versionFont;
            displayVersion.Disposed += delegate { versionFont.Dispose(); };
            displayVersion.Text = "Версия " + System.Diagnostics.FileVersionInfo.GetVersionInfo(typeof(TickerSettingsDialog).Assembly.Location).ProductVersion;
            page.Controls.Add(scroll);

            return page;
        }

        private TabPage BuildMailTab()
        {
            TableLayoutPanel table = MakeTable();
            table.Padding = new Padding(18, 12, 18, 12);
            var tips = new ToolTip();
            table.Disposed += delegate { tips.Dispose(); };
            AddWideRow(table, AppearanceHeading("Важность письма"));
            importance.AccessibleName = "Приоритет";
            AddRow(table, "Приоритет", importance);
            AddWideRow(table, AppearanceHeading("Возраст письма"));
            minimumAge.AccessibleName = "Возраст письма от";
            maximumAge.AccessibleName = "Возраст письма до";
            minimumAge.Width = maximumAge.Width = 96;
            AddRow(table, "От", WithUnit(minimumAge, "мин"));
            AddRow(table, "До", WithUnit(maximumAge, "мин", unlimitedAge));
            AddWideRow(table, meetingInvitations);
            var ordering = new TableLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Top,
                ColumnCount = 2, RowCount = 2, MaximumSize = new Size(720, 0), Margin = Padding.Empty
            };
            ordering.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            ordering.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            ordering.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            ordering.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            TableLayoutPanel columns = BuildOrderingSettings("Столбцы непрочитанных", unreadColumns,
                moveColumnUp, moveColumnDown, tips);
            TableLayoutPanel fields = BuildOrderingSettings("Поля дерева переписки", conversationFields,
                moveFieldUp, moveFieldDown, tips, "Папка отображается последней.");
            ordering.Controls.Add(columns, 0, 0);
            ordering.Controls.Add(fields, 1, 0);
            bool treeEnabled = ExperimentalConversation.IsEnabled;
            if (!treeEnabled)
            {
                fields.Visible = false;
                ordering.SetCellPosition(fields, new TableLayoutPanelCellPosition(0, 1));
                ordering.SetColumnSpan(columns, 2);
            }
            AddWideRow(table, ordering);

            TabPage page = MakePage("Письма", table);
            if (treeEnabled)
            {
                page.SizeChanged += delegate { ArrangeOrderingSettings(page, table, ordering, columns, fields); };
                page.DpiChangedAfterParent += delegate { ArrangeOrderingSettings(page, table, ordering, columns, fields); };
            }
            return page;
        }

        private static NikaSSettingsButton MakeOrderButton(string glyph, string action)
        {
            return new NikaSSettingsButton
            {
                Text = glyph, AccessibleName = action, Size = new Size(36, 36), MinimumSize = new Size(36, 36),
                Margin = new Padding(0, 0, 0, 3), Enabled = false
            };
        }

        private static void ArrangeOrderingSettings(TabPage page, Control content, TableLayoutPanel ordering,
            Control columns, Control fields)
        {
            int gap = (int)Math.Round(16 * page.DeviceDpi / 96f);
            int minimumPanelWidth = (int)Math.Round(244 * page.DeviceDpi / 96f);
            int available = page.ClientSize.Width - content.Padding.Horizontal;
            bool stacked = available < 2 * minimumPanelWidth + gap;
            int fieldRow = stacked ? 1 : 0;
            Padding margin = stacked ? new Padding(0, 0, 0, gap) : new Padding(0, 0, gap, 0);
            if (ordering.GetRow(fields) == fieldRow && columns.Margin == margin)
                return;

            ordering.SuspendLayout();
            ordering.SetColumnSpan(columns, 1);
            ordering.SetColumnSpan(fields, 1);
            ordering.SetCellPosition(fields, new TableLayoutPanelCellPosition(stacked ? 0 : 1, fieldRow));
            if (stacked)
            {
                ordering.SetColumnSpan(columns, 2);
                ordering.SetColumnSpan(fields, 2);
            }
            columns.Margin = margin;
            ordering.ResumeLayout();
        }

        private TableLayoutPanel BuildOrderingSettings(string caption, ListBox list, NikaSSettingsButton up,
            NikaSSettingsButton down, ToolTip tips, string note = null)
        {
            var group = new TableLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                ColumnCount = 2, Margin = Padding.Empty
            };
            group.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            group.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            AddWideRow(group, AppearanceHeading(caption));
            var buttons = new FlowLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false,
                FlowDirection = FlowDirection.TopDown, Anchor = AnchorStyles.Top,
                Margin = new Padding(6, list.Margin.Top, 0, 0)
            };
            up.Font = down.Font = tabFont;
            tips.SetToolTip(up, up.AccessibleName);
            tips.SetToolTip(down, down.AccessibleName);
            up.Click += delegate { MoveOrderItem(list, -1); };
            down.Click += delegate { MoveOrderItem(list, 1); };
            list.SelectedIndexChanged += delegate
            {
                int selection = list.SelectedIndex;
                up.Enabled = selection > 0;
                down.Enabled = selection >= 0 && selection < list.Items.Count - 1;
            };
            buttons.Controls.Add(up);
            buttons.Controls.Add(down);
            int row = group.RowCount++;
            group.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            group.Controls.Add(list, 0, row);
            group.Controls.Add(buttons, 1, row);
            if (note != null)
                AddWideRow(group, new Label { Text = note, AutoSize = true });
            return group;
        }

        private static void MoveOrderItem(ListBox list, int shift)
        {
            int current = list.SelectedIndex;
            int target = current + shift;
            if (current < 0 || target < 0 || target >= list.Items.Count)
                return;

            object item = list.Items[current];
            list.Items.RemoveAt(current);
            list.Items.Insert(target, item);
            list.SelectedIndex = target;
        }

        private TabPage BuildSounds()
        {
            var table = MakeTable();
            table.Padding = new Padding(18, 12, 18, 12);
            var tips = new ToolTip();
            table.Disposed += delegate { tips.Dispose(); };
            table.ColumnStyles[0].SizeType = SizeType.Absolute;
            table.ColumnStyles[0].Width = 128;
            soundEvent.AccessibleName = "Событие";
            soundEvent.Margin = new Padding(0, 4, 0, 4);
            soundEvent.MaximumSize = mailSoundChoice.MaximumSize = Size.Empty;
            mailSoundChoice.Dock = DockStyle.None;
            mailSoundChoice.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            mailSoundChoice.Margin = mailSoundFile.Margin = Padding.Empty;
            foreach (var button in new[] { previewMailSound, stopSound, browseMailSound })
                button.Margin = new Padding(6, 0, 0, 0);
            browseMailSound.AutoSize = false;
            browseMailSound.Size = browseMailSound.MinimumSize = new Size(94, 36);
            browseMailSound.Padding = Padding.Empty;
            AddWideRow(table, AppearanceHeading("Уведомления"));
            AddWideRow(table, newMailSound);
            soundEvent.Items.AddRange(new object[] { "Новое письмо", "Высокая важность" });
            soundEvent.SelectedIndex = 0;
            soundEvent.SelectedIndexChanged += delegate { CaptureSound(); ShowEvent(soundEvent.SelectedIndex); };
            AddRow(table, "Событие", soundEvent);
            mailSoundChoice.AccessibleName = "Сигнал нового письма";
            var row = SoundInputWithAction(mailSoundChoice, previewMailSound);
            row.ColumnCount++;
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.Controls.Add(stopSound, 2, 0);
            AddRow(table, "Сигнал", row);
            AddRow(table, "Файл WAV", SoundInputWithAction(mailSoundFile, browseMailSound));
            mailSoundFileCaption = (Label)table.GetControlFromPosition(0, table.RowCount - 1);
            AddWideRow(table, mailSoundStatus);
            mailSoundChoice.SelectedIndexChanged += delegate { RefreshMailSoundControls(); };
            mailSoundFile.TextChanged += delegate { RefreshMailSoundControls(); };
            browseMailSound.Click += BrowseMailSound;
            previewMailSound.Click += PreviewMailSound;
            stopSound.Click += delegate { preview.Stop(); };
            preview.Changed += delegate { stopSound.Enabled = preview.Active; };
            FormClosing += delegate { preview.Stop(); };
            tips.SetToolTip(previewMailSound, previewMailSound.AccessibleName);
            tips.SetToolTip(stopSound, stopSound.AccessibleName);
            return MakePage("Оповещения", table);
        }

        private void CaptureSound()
        {
            signals[currentEvent] = SelectedMailSound;
            paths[currentEvent] = mailSoundFile.Text;
        }

        private void ShowEvent(int index)
        {
            preview.Stop();
            currentEvent = index;
            mailSoundChoice.Items.Clear();
            if (index == 1) mailSoundChoice.Items.Add(new MailNotificationSound.Choice("", "Как для нового письма"));
            foreach (var choice in MailNotificationSound.Choices) mailSoundChoice.Items.Add(choice);
            mailSoundFile.Text = paths[index];
            for (int i = 0; i < mailSoundChoice.Items.Count; i++)
                if (((MailNotificationSound.Choice)mailSoundChoice.Items[i]).Value == signals[index])
                    mailSoundChoice.SelectedIndex = i;
            RefreshMailSoundControls();
        }

        private static TableLayoutPanel SoundInputWithAction(Control input, Button button)
        {
            var row = new TableLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill,
                ColumnCount = 2, RowCount = 1, Margin = new Padding(0, 4, 0, 4)
            };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.Controls.Add(input, 0, 0);
            row.Controls.Add(button, 1, 0);
            return row;
        }

        private string SelectedMailSound
        {
            get { return mailSoundChoice.SelectedIndex < 0 ? "" : ((MailNotificationSound.Choice)mailSoundChoice.SelectedItem).Value; }
        }

        private bool UsesCustomMailSound { get { return SelectedMailSound == MailNotificationSound.CustomWave; } }

        private void RefreshMailSoundControls()
        {
            mailSoundFileCaption.Visible = UsesCustomMailSound;
            mailSoundFile.Parent.Visible = UsesCustomMailSound;
            preview.Stop();
            previewMailSound.Enabled = PreviewPath() != null;
            mailSoundStatus.Visible = false;
        }

        private string PreviewPath()
        {
            string signal = SelectedMailSound;
            string file = mailSoundFile.Text;
            if (signal == "") { signal = signals[0]; file = paths[0]; }
            if (string.IsNullOrEmpty(signal) || signal == "Silent") return null;
            if (signal != MailNotificationSound.CustomWave)
                file = OfficeSoundPreview.Preset(signal) ?? OfficeSoundPreview.WindowsWave(signal);
            return MailNotificationSound.IsLocalWavePath(file) && System.IO.File.Exists(file) ? file : null;
        }

        private void BrowseMailSound(object sender, EventArgs args)
        {
            using (var picker = new OpenFileDialog
            {
                Title = "Звук нового письма", Filter = "Звуковые файлы WAV (*.wav)|*.wav",
                CheckFileExists = true, RestoreDirectory = true
            })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;
                if (!MailNotificationSound.IsLocalWavePath(picker.FileName))
                {
                    ShowMailSoundStatus("Выберите WAV-файл на локальном диске.");
                    return;
                }
                mailSoundFile.Text = picker.FileName;
                RefreshMailSoundControls();
            }
        }

        private void PreviewMailSound(object sender, EventArgs args)
        {
            mailSoundStatus.Visible = false;
            if (!preview.Play(PreviewPath()))
                ShowMailSoundStatus(UsesCustomMailSound
                    ? "Не удалось воспроизвести WAV-файл."
                    : "Сигнал отключён или недоступен в Windows.");
        }

        private void ShowMailSoundStatus(string message)
        {
            mailSoundStatus.Text = message;
            mailSoundStatus.Visible = true;
        }

        private static FlowLayoutPanel WithUnit(NumericUpDown number, string unit, CheckBox option = null)
        {
            var input = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                WrapContents = false
            };
            number.Margin = Padding.Empty;
            number.TextAlign = HorizontalAlignment.Right;
            input.Controls.Add(number);
            var unitLabel = new Label
            {
                Text = unit, AutoSize = true, Anchor = AnchorStyles.Left,
                Margin = new Padding(6, 0, 0, 0)
            };
            input.Controls.Add(unitLabel);
            if (option != null)
            {
                var noValue = new Label
                {
                    Text = "—", AutoSize = true, Anchor = AnchorStyles.Left, Margin = Padding.Empty, Visible = false
                };
                input.Controls.Add(noValue);
                option.Anchor = AnchorStyles.Left;
                option.Margin = new Padding(6, 0, 0, 0);
                input.Controls.Add(option);
                option.CheckedChanged += delegate
                {
                    input.SuspendLayout();
                    bool bounded = !option.Checked;
                    number.Enabled = bounded;
                    number.Visible = bounded;
                    unitLabel.Visible = bounded;
                    noValue.Visible = !bounded;
                    input.ResumeLayout();
                };
            }
            return input;
        }

        private TabPage BuildFoldersTab()
        {
            TableLayoutPanel table = MakeTable(fill: true);
            table.Padding = new Padding(18, 12, 18, 12);
            folders.Format += delegate(object sender, ListControlConvertEventArgs item)
            { item.Value = FolderPath(item.ListItem as TickerFolder); };
            folders.SelectedIndexChanged += delegate { RefreshFolderButtons(); };
            folders.FontChanged += delegate { UpdateFolderItemHeight(); };
            folders.DpiChangedAfterParent += delegate { UpdateFolderItemHeight(); };
            folders.DrawItem += DrawFolder;
            var pathTip = new ToolTip { AutoPopDelay = 10000, ShowAlways = true };
            folders.MouseMove += delegate(object sender, MouseEventArgs args)
            {
                int index = folders.IndexFromPoint(args.Location);
                string path = index >= 0 && folders.GetItemRectangle(index).Contains(args.Location)
                    ? FolderPath(folders.Items[index] as TickerFolder) : null;
                if (!string.Equals(pathTip.GetToolTip(folders), path ?? "", StringComparison.Ordinal))
                    pathTip.SetToolTip(folders, path);
            };
            folders.MouseLeave += delegate { pathTip.SetToolTip(folders, null); };
            folders.Disposed += delegate { pathTip.Dispose(); };
            AddWideRow(table, new Label
            {
                Text = "Письма из этих папок и их подпапок скрываются.",
                AutoSize = true,
                Margin = new Padding(3, 3, 3, 8)
            });
            AddWideRow(table, folders, expand: true);

            var folderButtons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = true };
            folderButtons.Controls.Add(addFolder);
            folderButtons.Controls.Add(removeFolder);
            folderButtons.Controls.Add(clearFolders);
            AddWideRow(table, folderButtons);
            addFolder.Enabled = pickFolder != null;
            addFolder.Click += AddOutlookFolder;
            removeFolder.Click += delegate
            {
                if (folders.SelectedIndex >= 0)
                    folders.Items.RemoveAt(folders.SelectedIndex);
                RefreshFolderButtons();
            };
            clearFolders.Click += delegate
            {
                folders.Items.Clear();
                RefreshFolderButtons();
            };
            return MakePage("Исключения папок", table);
        }

        private static string FolderPath(TickerFolder folder)
        {
            return folder == null || string.IsNullOrWhiteSpace(folder.Name) ? "Папка Outlook" : folder.Name;
        }

        private void DrawFolder(object sender, DrawItemEventArgs args)
        {
            bool selected = (args.State & DrawItemState.Selected) != 0;
            Color background = selected ? DarkColors.Selected : DarkColors.Canvas;
            if (settingsDark)
            {
                using (var fill = new SolidBrush(background))
                    args.Graphics.FillRectangle(fill, args.Bounds);
            }
            else
            {
                args.DrawBackground();
            }
            if (args.Index < 0 || args.Index >= folders.Items.Count)
                return;

            string path = FolderPath(folders.Items[args.Index] as TickerFolder).TrimEnd('\\');
            int separator = path.LastIndexOf('\\');
            string name = TickerFolder.DisplayName(path);
            string parent = separator < 0 ? "" : string.Join(" › ", path.Substring(0, separator)
                .Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries));
            if (name.Length == 0)
                name = "Папка Outlook";
            int padding = Math.Max(3, (int)Math.Round(folders.DeviceDpi * 7 / 96f));
            Rectangle nameBounds = Rectangle.Inflate(args.Bounds, -padding, -padding / 2);
            Rectangle pathBounds = nameBounds;
            if (parent.Length > 0)
            {
                nameBounds.Height /= 2;
                pathBounds.Y += nameBounds.Height;
                pathBounds.Height -= nameBounds.Height;
            }
            const TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
                TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis;
            Color ink = settingsDark ? DarkColors.Ink : args.ForeColor;
            TextRenderer.DrawText(args.Graphics, name, tabFont, nameBounds, ink, flags);
            if (parent.Length > 0)
                TextRenderer.DrawText(args.Graphics, parent, folders.Font, pathBounds,
                    selected ? ink : SettingsSecondary, flags);
            if (settingsDark)
            {
                if ((args.State & DrawItemState.Focus) != 0 && (args.State & DrawItemState.NoFocusRect) == 0)
                    ControlPaint.DrawFocusRectangle(args.Graphics, args.Bounds, ink, background);
            }
            else
            {
                args.DrawFocusRectangle();
            }
        }

        private void UpdateFolderItemHeight()
        {
            if (folders.DrawMode == DrawMode.OwnerDrawFixed)
            {
                int textHeight = Math.Max(folders.Font.Height, tabFont.Height);
                int padding = (int)Math.Round(folders.DeviceDpi * 10 / 96f);
                folders.ItemHeight = Math.Min(255, textHeight * 2 + padding);
            }
        }

        private static NikaSSettingsButton MakeExceptionButton(string text)
        {
            return new NikaSSettingsButton
            {
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Padding = new Padding(9, 2, 9, 2),
                MinimumSize = new Size(0, 34)
            };
        }

        private void ApplyExceptionListTheme(bool palette)
        {
            folders.DrawMode = palette ? DrawMode.OwnerDrawFixed : DrawMode.Normal;
            folders.HorizontalScrollbar = !palette;
            emptyAddresses.ForeColor = palette ? SettingsSecondary : SystemColors.ControlText;
            foreach (NikaSSettingsButton button in new[] { addFolder, removeFolder, clearFolders, addAddress, removeAddress })
                ApplyButtonTheme(button);
            UpdateFolderItemHeight();
        }

        private TabPage BuildAddressesTab()
        {
            TableLayoutPanel table = MakeTable(fill: true);
            table.Padding = new Padding(18, 12, 18, 12);
            AddWideRow(table, new Label
            {
                Text = "Письма от этих отправителей скрываются.",
                AutoSize = true
            });

            addressEditor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            addressEditor.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            AddWideRow(addressEditor, new Label { Text = senderAddress.AccessibleName, AutoSize = true });
            int entryRow = addressEditor.RowCount++;
            addressEditor.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            addressEditor.Controls.Add(senderAddress, 0, entryRow);
            addressEditor.Controls.Add(saveAddress, 1, entryRow);
            AddWideRow(addressEditor, senderAddressError);
            saveAddress.Click += delegate { SaveInlineAddress(); };
            senderAddress.TextChanged += delegate { senderAddressError.Visible = false; };
            AddWideRow(table, addressEditor);

            var addressList = new Panel { Dock = DockStyle.Fill };
            addressList.Controls.Add(excludedSenders);
            addressList.Controls.Add(emptyAddresses);
            AddWideRow(table, addressList, expand: true);

            addAddress.Click += AddExcludedAddress;
            AddWideRow(table, addAddress);
            removeAddress.Click += RemoveSelectedAddress;
            AddWideRow(table, removeAddress);

            senderMenu.Font = Font;
            senderMenu.Items.Add("Удалить", null, RemoveSelectedAddress);
            senderMenu.Opening += (sender, args) => args.Cancel = excludedSenders.SelectedIndex < 0;
            excludedSenders.ContextMenuStrip = senderMenu;
            excludedSenders.MouseDown += SelectAddressUnderPointer;
            excludedSenders.SelectedIndexChanged += delegate { RefreshAddressList(); };
            return MakePage("Исключения адресов", table);
        }

        protected override bool ProcessDialogKey(Keys keyData)
        {
            if (keyData == Keys.Enter && senderAddress.Focused)
            {
                SaveInlineAddress();
                return true;
            }
            return base.ProcessDialogKey(keyData);
        }

        private bool SaveInlineAddress()
        {
            string address = TickerOptions.NormalizeSenderAddress(senderAddress.Text, validateStructure: true);
            if (address == null)
            {
                tabs.SelectedTab = addressesTab;
                senderAddressError.Text = "Введите полный адрес, например name@example.com.";
                senderAddressError.Visible = true;
                senderAddress.Focus();
                senderAddress.SelectAll();
                return false;
            }

            SelectOrAddExcludedAddress(address);
            senderAddress.Clear();
            return true;
        }

        private void RemoveSelectedAddress(object sender, EventArgs args)
        {
            if (excludedSenders.SelectedIndex >= 0)
                excludedSenders.Items.RemoveAt(excludedSenders.SelectedIndex);
            RefreshAddressList();
        }

        private void RefreshAddressList()
        {
            bool hasAddresses = excludedSenders.Items.Count > 0;
            excludedSenders.Visible = hasAddresses;
            emptyAddresses.Visible = !hasAddresses;
            removeAddress.Visible = hasAddresses && draft.Theme == TickerTheme.NikaS;
            removeAddress.Enabled = excludedSenders.SelectedIndex >= 0;
        }

        private void SelectAddressUnderPointer(object sender, MouseEventArgs args)
        {
            if (args.Button != MouseButtons.Right)
                return;

            int index = excludedSenders.IndexFromPoint(args.Location);
            excludedSenders.SelectedIndex = index >= 0 && excludedSenders.GetItemRectangle(index).Contains(args.Location)
                ? index : -1;
        }

        private void AddExcludedAddress(object sender, EventArgs args)
        {
            using (var dialog = new Form
            {
                Text = "Добавить адрес",
                Font = Font,
                ClientSize = new Size(420, 116),
                AutoScaleDimensions = new SizeF(96, 96),
                AutoScaleMode = AutoScaleMode.Dpi,
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                ShowInTaskbar = false,
                MinimizeBox = false,
                MaximizeBox = false,
                BackColor = settingsDark ? DarkColors.Surface : SystemColors.Control,
                ForeColor = settingsDark ? DarkColors.Ink : SystemColors.ControlText
            })
            {
                if (settingsDark)
                    dialog.HandleCreated += delegate { ApplyNativeDarkTitle(dialog.Handle, true); };
                var input = new TextBox { AccessibleName = "Адрес отправителя", Dock = DockStyle.Fill };
                ApplyInputColors(input);
                var save = new NikaSSettingsButton { Text = "Сохранить", AutoSize = true,
                    Styled = settingsDark, Dark = settingsDark, Kind = NikaSSettingsButtonKind.Primary };
                var cancel = new NikaSSettingsButton { Text = "Отмена", AutoSize = true,
                    Styled = settingsDark, Dark = settingsDark, DialogResult = DialogResult.Cancel };
                var actions = new FlowLayoutPanel
                {
                    Dock = DockStyle.Top, AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.RightToLeft
                };
                actions.Controls.Add(cancel);
                actions.Controls.Add(save);

                TableLayoutPanel table = MakeTable();
                AddWideRow(table, new Label { Text = input.AccessibleName, AutoSize = true });
                AddWideRow(table, input);
                AddWideRow(table, actions);
                dialog.Controls.Add(table);
                dialog.AcceptButton = save;
                dialog.CancelButton = cancel;
                dialog.ActiveControl = input;

                string address = null;
                save.Click += delegate
                {
                    address = TickerOptions.NormalizeSenderAddress(input.Text, validateStructure: true);
                    if (address == null)
                    {
                        MessageBox.Show(dialog, "Введите полный почтовый адрес. Например, name@example.com.",
                            dialog.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        input.Focus();
                        input.SelectAll();
                        return;
                    }

                    dialog.DialogResult = DialogResult.OK;
                };

                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    SelectOrAddExcludedAddress(address);
                    excludedSenders.Focus();
                }
            }
        }

        private void SelectOrAddExcludedAddress(string address)
        {
            for (int index = 0; index < excludedSenders.Items.Count; index++)
            {
                if (StringComparer.OrdinalIgnoreCase.Equals((string)excludedSenders.Items[index], address))
                {
                    excludedSenders.SelectedIndex = index;
                    return;
                }
            }

            excludedSenders.SelectedIndex = excludedSenders.Items.Add(address);
            RefreshAddressList();
        }

        private TabPage BuildCardAppearanceTab()
        {
            var table = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Top,
                ColumnCount = 3,
                Margin = Padding.Empty
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            AddWideRow(table, AppearanceHeading("Шрифт и цвет текстов"));
            AddCardTextRow(table, MailMarquee.Role.Sender, "Отправитель");
            AddCardTextRow(table, MailMarquee.Role.Subject, "Тема");
            AddCardTextRow(table, MailMarquee.Role.Received, "Время получения");
            AddCardTextRow(table, MailMarquee.Role.Size, "Размер письма");
            AddCardTextRow(table, MailMarquee.Role.Recipient, "Кому");
            AddCardTextRow(table, MailMarquee.Role.Priority, "Отправитель важного письма");

            var colors = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Top,
                ColumnCount = 2,
                RowCount = 2,
                Margin = new Padding(0, 6, 0, 0)
            };
            colors.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            colors.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            colors.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            colors.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            TableLayoutPanel palette = BuildPriorityPalette();
            TableLayoutPanel preview = BuildPriorityPreview();
            colors.Controls.Add(palette, 0, 0);
            colors.Controls.Add(preview, 1, 0);

            TableLayoutPanel content = MakeTable();
            content.Padding = new Padding(16, 10, 16, 4);
            AddWideRow(content, table);
            AddWideRow(content, colors);
            TabPage page = MakePage("Отображение писем", content);
            page.SizeChanged += delegate { ArrangeColorPanels(page, content, colors, palette, preview); };
            return page;
        }

        private static void ArrangeColorPanels(TabPage page, Control content, TableLayoutPanel colors,
            Control palette, Control preview)
        {
            int gap = (int)Math.Round(16 * page.DeviceDpi / 96f);
            int minimumPreviewWidth = (int)Math.Round(290 * page.DeviceDpi / 96f);
            int available = page.ClientSize.Width - content.Padding.Horizontal;
            bool stacked = available < palette.GetPreferredSize(Size.Empty).Width + gap + minimumPreviewWidth;
            int previewRow = stacked ? 1 : 0;
            Padding paletteMargin = stacked ? new Padding(0, 0, 0, gap) : new Padding(0, 0, gap, 0);
            if (colors.GetRow(preview) == previewRow && palette.Margin == paletteMargin)
                return;

            colors.SuspendLayout();
            colors.SetColumnSpan(palette, 1);
            colors.SetColumnSpan(preview, 1);
            colors.SetCellPosition(preview, new TableLayoutPanelCellPosition(stacked ? 0 : 1, previewRow));
            if (stacked)
            {
                colors.SetColumnSpan(palette, 2);
                colors.SetColumnSpan(preview, 2);
            }
            palette.Margin = paletteMargin;
            colors.ResumeLayout();
        }

        private TableLayoutPanel BuildPriorityPalette()
        {
            var palette = new TableLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3, Margin = new Padding(0, 0, 16, 0)
            };
            for (int column = 0; column < palette.ColumnCount; column++)
                palette.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            AddWideRow(palette, AppearanceHeading("Цвета писем"));
            int captions = palette.RowCount++;
            palette.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            string[] headings = { "Важность", "Фон", "Полоса" };
            for (int column = 0; column < headings.Length; column++)
            {
                Label heading = RowLabel(headings[column]);
                heading.Margin = new Padding(8, 3, 12, 3);
                palette.Controls.Add(heading, column, captions);
            }

            var swatchMargin = new Padding(3, 2, 3, 2);
            for (int index = 0; index < TickerOptions.CardImportanceLevels.Length; index++)
            {
                TickerImportance level = TickerOptions.CardImportanceLevels[index];
                string caption = ImportanceCaption(level);
                string description = caption.ToLowerInvariant() + " важность";
                var background = MakeSwatch("Фон — " + description);
                var stripe = MakeSwatch("Полоса — " + description);
                background.Margin = stripe.Margin = swatchMargin;
                int previewIndex = index;
                background.Click += delegate
                {
                    previewLevels[previewIndex].Checked = true;
                    ChooseColor(draft.GetCardBackground(level), color => draft.SetCardBackground(level, color));
                };
                stripe.Click += delegate
                {
                    previewLevels[previewIndex].Checked = true;
                    ChooseColor(draft.GetCardStripe(level), color => draft.SetCardStripe(level, color));
                };
                cardBackgrounds[index] = background;
                cardStripes[index] = stripe;
                AddAppearanceRow(palette, caption, background, stripe);
            }

            Label ribbonHeading = AppearanceHeading("Фон");
            ribbonHeading.Margin = new Padding(0, 3, 4, 0);
            AddWideRow(palette, ribbonHeading);
            panelColor.Margin = swatchMargin;
            panelColor.Click += delegate { ChooseColor(draft.PanelColor, color => draft.PanelColor = color); };
            AddAppearanceRow(palette, "Лента", panelColor);
            return palette;
        }

        private TableLayoutPanel BuildPriorityPreview()
        {
            var preview = new TableLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1,
                Dock = DockStyle.Top,
                Margin = Padding.Empty
            };
            preview.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            Label heading = AppearanceHeading("Предпросмотр");
            heading.Anchor = AnchorStyles.None;
            heading.Margin = new Padding(0, 4, 0, 3);
            AddWideRow(preview, heading);

            for (int index = 0; index < TickerOptions.CardImportanceLevels.Length; index++)
            {
                TickerImportance level = TickerOptions.CardImportanceLevels[index];
                string caption = ImportanceCaption(level);
                var selector = new NikaSSettingsSegment
                {
                    Text = caption,
                    AccessibleName = caption + " важность в предпросмотре",
                    TextAlign = ContentAlignment.MiddleCenter,
                    Padding = new Padding(6, 1, 6, 1)
                };
                selector.CheckedChanged += delegate
                {
                    if (selector.Checked)
                    {
                        previewImportance = level;
                        StylePreviewLevels();
                        sample.Invalidate();
                    }
                };
                previewLevels[index] = selector;
                previewSelectors.Controls.Add(selector);
            }
            previewLevels[0].Checked = true;
            AddWideRow(preview, previewSelectors);
            sample.Margin = Padding.Empty;
            sample.VisibleChanged += delegate { if (sample.Visible) RefreshSample(); };
            sample.Paint += DrawSample;
            AddWideRow(preview, sample);
            preview.ClientSizeChanged += delegate
            {
                int maximumWidth = (int)Math.Round(440 * preview.DeviceDpi / 96f);
                sample.Width = Math.Min(preview.ClientSize.Width, maximumWidth);
            };
            return preview;
        }

        private void StylePreviewLevels()
        {
            bool styled = !SystemInformation.HighContrast;
            previewSelectors.Dark = settingsDark;
            previewSelectors.Styled = styled;
            foreach (NikaSSettingsSegment selector in previewLevels)
            {
                selector.Dark = settingsDark;
                selector.Styled = styled;
            }
        }

        private static string ImportanceCaption(TickerImportance importance)
        {
            if (importance == TickerImportance.High)
                return "Высокая";
            return importance == TickerImportance.Low ? "Низкая" : "Нормальная";
        }

        private Label AppearanceHeading(string text)
        {
            return new Label { Text = text, AutoSize = true, Font = tabFont, Margin = new Padding(0, 4, 4, 3) };
        }

        private void AddCardTextRow(TableLayoutPanel table, MailMarquee.Role role, string caption)
        {
            var font = new NikaSSettingsButton
            {
                Kind = NikaSSettingsButtonKind.Font,
                AccessibleName = "Шрифт — " + caption,
                AutoEllipsis = true,
                Dock = DockStyle.Fill,
                Height = 32,
                Margin = new Padding(3, 2, 3, 2),
                TextAlign = ContentAlignment.MiddleLeft,
                UseMnemonic = false
            };
            NikaSSettingsButton color = MakeSwatch("Цвет — " + caption);
            color.Margin = font.Margin;
            font.Click += delegate { ChooseFont(role); };
            color.Click += delegate { ChooseColor(draft.GetCardTextColor(role), picked => draft.SetCardTextColor(role, picked)); };
            cardFonts[(int)role] = font;
            cardColors[(int)role] = color;
            AddAppearanceRow(table, caption, font, color);
        }

        private static void AddAppearanceRow(TableLayoutPanel table, string caption, Button first, Button second = null)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(new Label
            {
                Text = caption, AutoSize = true, Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(8, 4, 8, 4)
            }, 0, row);
            table.Controls.Add(first, 1, row);
            if (second != null)
                table.Controls.Add(second, 2, row);
        }

        private static NikaSSettingsButton MakeSwatch(string accessibleName)
        {
            return new NikaSSettingsButton
            {
                Kind = NikaSSettingsButtonKind.Color, AccessibleName = accessibleName,
                Width = 88, Height = 32, UseVisualStyleBackColor = false
            };
        }

        private void ChooseFont(MailMarquee.Role role)
        {
            using (Font initial = draft.GetCardFont(role).Create(PointsPerPixel, GraphicsUnit.Point))
            using (var picker = new FontDialog
            {
                Font = initial,
                FontMustExist = true,
                MinSize = (int)Math.Floor(TickerOptions.MinimumCardFontSize * PointsPerPixel),
                MaxSize = (int)Math.Ceiling(TickerOptions.MaximumFontSize * PointsPerPixel)
            })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;

                Font selected = picker.Font;
                try
                {
                    float size = Math.Max(TickerOptions.MinimumCardFontSize, Math.Min(TickerOptions.MaximumFontSize,
                        selected.SizeInPoints / PointsPerPixel));
                    draft.SetCardFont(role, new MailCardFont(selected.Name, size, selected.Style));
                }
                finally
                {
                    if (!ReferenceEquals(selected, initial))
                        selected.Dispose();
                }
                RefreshCardAppearance();
            }
        }

        private void ChooseColor(Color current, Action<Color> setColor)
        {
            using (var picker = new ColorDialog { Color = current, FullOpen = true })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;
                setColor(picker.Color);
                RefreshCardAppearance();
            }
        }

        private TabPage BuildOutlookTab()
        {
            TableLayoutPanel table = MakeTable();
            table.Padding = new Padding(18, 12, 18, 12);
            AddOutlookOption(table, launchOutlook);
            AddOutlookOption(table, keepOutlookRunning, "(если он закрылся в этом сеансе)");
            AddOutlookOption(table, closeOutlookOnExit);
            AddWideRow(table, new Label { Text = "Управление надстройками в Office Launcher → Настройки → Расширения.",
                AutoSize = true, MaximumSize = new Size(420, 0) });
            return MakePage("Outlook", table);
        }

        private void AddOutlookOption(TableLayoutPanel table, CheckBox checkbox, string description = null)
        {
            checkbox.Margin = new Padding(3, 6, 3, 8);
            if (description == null)
            {
                AddWideRow(table, checkbox);
                return;
            }

            var row = new TableLayoutPanel
            {
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2, RowCount = 1, Dock = DockStyle.Fill, Margin = Padding.Empty
            };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            row.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            outlookReopenHint = new Label
            {
                Text = description, AutoEllipsis = true, Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(3, 6, 3, 8),
                ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : NikaSColors.Secondary
            };
            row.Controls.Add(checkbox, 0, 0);
            row.Controls.Add(outlookReopenHint, 1, 0);
            AddWideRow(table, row);
        }

        private void AddOutlookFolder(object sender, EventArgs args)
        {
            addFolder.Enabled = false;
            apply.Enabled = false;
            resetButton.Enabled = false;
            pickFolder(delegate(TickerFolder folder)
            {
                if (IsDisposed || Disposing)
                    return;
                addFolder.Enabled = true;
                apply.Enabled = true;
                resetButton.Enabled = true;
                if (folder == null)
                    return;

                for (int index = 0; index < folders.Items.Count; index++)
                {
                    if (TickerOptions.SameFolder(folder, (TickerFolder)folders.Items[index]))
                    {
                        folders.SelectedIndex = index;
                        return;
                    }
                }

                folders.SelectedIndex = folders.Items.Add(folder);
                RefreshFolderButtons();
            });
        }

        private void LoadDraft(int backgroundTransparency)
        {
            LoadDisplay(draft, backgroundTransparency);
            LoadMail(draft);
            LoadSounds(draft);
            LoadExcludedFolders(draft);
            LoadExcludedAddresses(draft);
            RefreshCardAppearance();
            LoadOutlook(draft);
        }

        private void LoadDisplay(TickerOptions values, int backgroundTransparency)
        {
            theme.SelectedIndex = values.Theme == TickerTheme.Classic ? 1 : 0;
            colorMode.SelectedIndex = Array.IndexOf(DisplayColorModes, values.ColorMode);
            visibility.SelectedIndex = (int)values.Visibility;
            view.SelectedIndex = (int)values.View;
            doubleClick.SelectedIndex = (int)values.DoubleClick;
            messageWindow.SelectedIndex = (int)values.MessageWindow;
            speed.Value = values.Speed;
            transparency.Value = 100 - Math.Max(0, Math.Min(TickerLayout.MaximumTransparency, backgroundTransparency));
            alwaysOnTop.Checked = values.AlwaysOnTop;
            autoDock.Checked = values.AutoDock;
            placement.SelectedIndex = (int)PlacementAction.Current;
        }

        private void LoadSounds(TickerOptions values)
        {
            newMailSound.Checked = values.PlayNewMailSound;
            signals[0] = values.NewMailSoundChoice;
            signals[1] = values.UrgentChoice;
            paths[0] = values.NewMailSoundPath;
            paths[1] = values.UrgentPath;
            ShowEvent(soundEvent.SelectedIndex);
        }

        private void LoadMail(TickerOptions values)
        {
            importance.SelectedIndex = (int)values.Importance;
            meetingInvitations.Checked = values.IncludeMeetingInvitations;
            minimumAge.Value = values.MinAgeMinutes;
            unlimitedAge.Checked = values.MaxAgeMinutes == 0;
            maximumAge.Value = unlimitedAge.Checked ? Math.Max(1, values.MinAgeMinutes) : values.MaxAgeMinutes;
            unreadColumns.Items.Clear();
            foreach (int index in values.UnreadColumnOrder)
                unreadColumns.Items.Add(TickerOptions.UnreadColumnLabels[index]);
            unreadColumns.SelectedIndex = 0;
            conversationFields.Items.Clear();
            foreach (ConversationField field in values.ConversationFieldOrder)
                conversationFields.Items.Add(TickerOptions.ConversationFieldLabels[(int)field]);
            conversationFields.SelectedIndex = 0;
        }

        private void LoadExcludedAddresses(TickerOptions values)
        {
            senderAddress.Clear();
            senderAddressError.Visible = false;
            excludedSenders.Items.Clear();
            if (values.ExcludedSenderAddresses != null)
                excludedSenders.Items.AddRange(values.ExcludedSenderAddresses);
            RefreshAddressList();
        }

        private void LoadExcludedFolders(TickerOptions values)
        {
            folders.Items.Clear();
            if (values.ExcludedFolders != null)
                folders.Items.AddRange(values.ExcludedFolders);
            RefreshFolderButtons();
        }

        private void LoadOutlook(TickerOptions values)
        {
            launchOutlook.Checked = values.LaunchOutlook;
            keepOutlookRunning.Checked = values.KeepOutlookRunning;
            closeOutlookOnExit.Checked = values.CloseOutlookOnExit;
        }

        private void RestoreActiveTab(object sender, EventArgs args)
        {
            var defaults = new TickerOptions();
            TabPage active = tabs.SelectedTab;
            if (active == displayTab)
                LoadDisplay(defaults, new TickerLayout().Transparency);
            else if (active == mailTab)
                LoadMail(defaults);
            else if (active == foldersTab)
            {
                LoadExcludedFolders(defaults);
                LoadExcludedAddresses(defaults);
            }
            else if (active == soundTab) LoadSounds(defaults);
            else if (active == cardAppearanceTab)
            {
                draft.ResetCardAppearance();
                RefreshCardAppearance();
            }
            else if (active == outlookTab)
                LoadOutlook(defaults);
        }

        private void RestoreAll(object sender, EventArgs args)
        {
            DialogResult confirmation = MessageBox.Show(this,
                "Все настройки вернутся к исходным значениям. Списки исключённых папок и адресов очистятся.\n\n" +
                "Восстановленные настройки вступят в силу после сохранения.",
                "Сброс всех настроек", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (confirmation != DialogResult.OK)
                return;

            ResetConfirmed();
        }

        internal void ResetConfirmed()
        {
            var previous = draft;
            draft = new TickerOptions();
            if (outlookTab == null)
            {
                draft.LaunchOutlook = previous.LaunchOutlook;
                draft.KeepOutlookRunning = previous.KeepOutlookRunning;
                draft.CloseOutlookOnExit = previous.CloseOutlookOnExit;
            }
            LoadDraft(new TickerLayout().Transparency);
        }

        private void Apply(object sender, EventArgs args)
        {
            if (!unlimitedAge.Checked && minimumAge.Value > maximumAge.Value)
            {
                tabs.SelectedTab = mailTab;
                MessageBox.Show(this, "Возраст «До» должен быть не меньше возраста «От».",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                maximumAge.Focus();
                return;
            }
            CaptureSound();
            for (int i = 0; i < 2; i++)
            {
                if (!newMailSound.Checked || signals[i] != MailNotificationSound.CustomWave || paths[i].Length != 0) continue;
                tabs.SelectedTab = soundTab;
                soundEvent.SelectedIndex = i;
                ShowMailSoundStatus("Выберите WAV-файл для звука нового письма.");
                browseMailSound.Focus();
                return;
            }
            if (draft.Theme == TickerTheme.NikaS && !string.IsNullOrWhiteSpace(senderAddress.Text) &&
                !SaveInlineAddress())
                return;
            draft.Visibility = (TickerVisibility)visibility.SelectedIndex;
            draft.View = (TickerView)view.SelectedIndex;
            draft.DoubleClick = (TickerDoubleClick)doubleClick.SelectedIndex;
            draft.MessageWindow = (MessageWindowMode)messageWindow.SelectedIndex;
            draft.Importance = (TickerImportance)importance.SelectedIndex;
            draft.IncludeMeetingInvitations = meetingInvitations.Checked;
            draft.Speed = (int)speed.Value;
            draft.MinAgeMinutes = (int)minimumAge.Value;
            draft.MaxAgeMinutes = unlimitedAge.Checked ? 0 : (int)maximumAge.Value;
            draft.PlayNewMailSound = newMailSound.Checked;
            draft.NewMailSoundChoice = signals[0];
            draft.NewMailSoundPath = paths[0];
            draft.UrgentChoice = signals[1];
            draft.UrgentPath = paths[1];
            var columnOrder = new int[unreadColumns.Items.Count];
            for (int index = 0; index < columnOrder.Length; index++)
                columnOrder[index] = Array.IndexOf(TickerOptions.UnreadColumnLabels, (string)unreadColumns.Items[index]);
            draft.UnreadColumnOrder = columnOrder;
            var fieldOrder = new ConversationField[conversationFields.Items.Count];
            for (int index = 0; index < fieldOrder.Length; index++)
                fieldOrder[index] = (ConversationField)Array.IndexOf(TickerOptions.ConversationFieldLabels,
                    (string)conversationFields.Items[index]);
            draft.ConversationFieldOrder = fieldOrder;
            draft.AlwaysOnTop = alwaysOnTop.Checked;
            draft.AutoDock = autoDock.Checked;
            draft.LaunchOutlook = launchOutlook.Checked;
            draft.KeepOutlookRunning = keepOutlookRunning.Checked;
            draft.CloseOutlookOnExit = closeOutlookOnExit.Checked;
            draft.ExcludedSenderAddresses = new string[excludedSenders.Items.Count];
            excludedSenders.Items.CopyTo(draft.ExcludedSenderAddresses, 0);
            draft.ExcludedFolders = new TickerFolder[folders.Items.Count];
            for (int index = 0; index < folders.Items.Count; index++)
                draft.ExcludedFolders[index] = (TickerFolder)folders.Items[index];

            Result = draft;
            ResultTransparency = 100 - (int)transparency.Value;
            ResultPlacement = (PlacementAction)placement.SelectedIndex;
            DialogResult = DialogResult.OK;
        }

        private void RefreshFolderButtons()
        {
            clearFolders.Enabled = folders.Items.Count > 0;
            removeFolder.Enabled = folders.SelectedIndex >= 0;
        }

        private void RefreshCardAppearance()
        {
            foreach (MailMarquee.Role role in MailMarquee.Roles)
            {
                int index = (int)role;
                MailCardFont font = draft.GetCardFont(role);
                string description = font.Family + ", " + (font.Size * PointsPerPixel).ToString("0.##", CultureInfo.CurrentCulture) + " пт";
                if ((font.Style & FontStyle.Bold) != 0)
                    description += ", полужирный";
                if ((font.Style & FontStyle.Italic) != 0)
                    description += ", курсив";
                if ((font.Style & FontStyle.Underline) != 0)
                    description += ", подчёркнутый";
                if ((font.Style & FontStyle.Strikeout) != 0)
                    description += ", зачёркнутый";
                cardFonts[index].Text = description;
                cardFonts[index].AccessibleDescription = description;
                RefreshSwatch(cardColors[index], draft.GetCardTextColor(role));
            }

            RefreshSwatch(panelColor, draft.PanelColor);
            for (int index = 0; index < TickerOptions.CardImportanceLevels.Length; index++)
            {
                TickerImportance level = TickerOptions.CardImportanceLevels[index];
                RefreshSwatch(cardBackgrounds[index], draft.GetCardBackground(level));
                RefreshSwatch(cardStripes[index], draft.GetCardStripe(level));
            }
            if (sample.Visible)
                RefreshSample();
        }

        private void RefreshSample()
        {
            float scale = sample.DeviceDpi / 96f;
            float textHeight = 0;
            foreach (MailMarquee.Role role in MailMarquee.Roles)
                using (Font font = draft.GetCardFont(role).Create(scale))
                    textHeight = Math.Max(textHeight, font.GetHeight(96f));
            sample.Height = (int)Math.Ceiling(Math.Max(95 * scale, 3 * (textHeight + 2 * scale) + 18 * scale));
            sample.Invalidate();
        }

        private static void RefreshSwatch(Button swatch, Color color)
        {
            swatch.BackColor = color;
            int brightness = 299 * color.R + 587 * color.G + 114 * color.B;
            swatch.ForeColor = brightness < 128000 ? Color.White : Color.Black;
            swatch.Text = string.Format(CultureInfo.InvariantCulture, "#{0:X2}{1:X2}{2:X2}", color.R, color.G, color.B);
            swatch.AccessibleDescription = swatch.Text;
        }

        private void DrawSample(object sender, PaintEventArgs paint)
        {
            Graphics graphics = paint.Graphics;
            bool palette = UsesNikaSPalette;
            float scale = graphics.DpiX / 96f;
            int panelAlpha = MailCardAppearance.RibbonAlpha(100 - (int)transparency.Value);
            DrawSampleRibbon(graphics, panelAlpha, scale);
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            int margin = (int)Math.Round(8 * scale);
            Rectangle card = Rectangle.Inflate(sample.ClientRectangle, -margin, -margin);
            bool important = previewImportance == TickerImportance.High;
            Color background = draft.GetCardBackground(previewImportance);
            Color stripe = draft.GetCardStripe(previewImportance);
            int cardAlpha = MailCardAppearance.CardAlpha(panelAlpha);
            MailMarquee.Role senderRole = important ? MailMarquee.Role.Priority : MailMarquee.Role.Sender;
            if (palette && card.Width > 1 && card.Height > 1)
                DrawNikaSPreviewFrame(graphics, card, Color.FromArgb(cardAlpha, background), stripe, scale);
            else
                MailCardAppearance.Draw(graphics, card, background, stripe, scale, cardAlpha, draft.Theme == TickerTheme.NikaS);
            using (Font senderFont = draft.GetCardFont(senderRole).Create(scale))
            using (Font subjectFont = draft.GetCardFont(MailMarquee.Role.Subject).Create(scale))
            using (Font receivedFont = draft.GetCardFont(MailMarquee.Role.Received).Create(scale))
            using (Font sizeFont = draft.GetCardFont(MailMarquee.Role.Size).Create(scale))
            using (Font recipientFont = draft.GetCardFont(MailMarquee.Role.Recipient).Create(scale))
            using (StringFormat format = StringFormat.GenericTypographic)
            {
                format.FormatFlags = StringFormatFlags.NoWrap;
                format.LineAlignment = StringAlignment.Center;
                format.Trimming = StringTrimming.EllipsisCharacter;
                float lineHeight = Math.Max(Math.Max(senderFont.GetHeight(96f), receivedFont.GetHeight(96f)),
                    Math.Max(Math.Max(subjectFont.GetHeight(96f), sizeFont.GetHeight(96f)), recipientFont.GetHeight(96f))) + 2 * scale;
                float x = card.Left + 21 * scale;
                float width = Math.Max(0, card.Width - 33 * scale);
                float y = card.Top + Math.Max(0, (card.Height - 3 * lineHeight) / 2);
                var row = new RectangleF(x, y, width, lineHeight);
                RectangleF main = DrawSampleSuffix(graphics, format, MailMarquee.Role.Received, receivedFont, "14:25", row, scale);
                DrawSampleText(graphics, format, senderRole, senderFont, important ? "!  Ирина Петрова" : "Ирина Петрова", main);

                row.Y += lineHeight;
                main = DrawSampleSuffix(graphics, format, MailMarquee.Role.Size, sizeFont, "24 КБ", row, scale);
                DrawSampleText(graphics, format, MailMarquee.Role.Subject, subjectFont, "Согласование комплекта документов", main);

                row.Y += lineHeight;
                DrawSampleText(graphics, format, MailMarquee.Role.Recipient, recipientFont, "Кому: Алексей Смирнов", row);
            }
        }

        private void DrawSampleRibbon(Graphics graphics, int alpha, float scale)
        {
            if (alpha == 255)
            {
                graphics.Clear(draft.PanelColor);
                return;
            }

            bool highContrast = SystemInformation.HighContrast;
            graphics.Clear(highContrast ? SystemColors.Window : SettingsSurface);
            int tile = Math.Max(1, (int)Math.Round(10 * scale));
            using (var grid = new SolidBrush(highContrast ? SystemColors.Control : SettingsBorder))
            {
                for (int y = 0; y < sample.Height; y += tile)
                    for (int x = y / tile % 2 == 0 ? tile : 0; x < sample.Width; x += 2 * tile)
                        graphics.FillRectangle(grid, x, y, tile, tile);
            }
            using (var ribbon = new SolidBrush(Color.FromArgb(alpha, draft.PanelColor)))
                graphics.FillRectangle(ribbon, sample.ClientRectangle);
        }

        private void DrawNikaSPreviewFrame(Graphics graphics, Rectangle card, Color background, Color accent, float scale)
        {
            var bounds = new RectangleF(card.X + 0.5f, card.Y + 0.5f, card.Width - 1, card.Height - 1);
            using (var shape = NikaSSettingsGeometry.Rounded(bounds, 8 * scale))
            using (var fill = new SolidBrush(background))
            using (var stripe = new SolidBrush(accent))
            using (var border = new Pen(SettingsBorder))
            {
                graphics.FillPath(fill, shape);
                GraphicsState state = graphics.Save();
                graphics.SetClip(shape, CombineMode.Intersect);
                graphics.FillRectangle(stripe, card.X, card.Y, 6 * scale, card.Height);
                graphics.Restore(state);
                graphics.DrawPath(border, shape);
            }
        }

        private RectangleF DrawSampleSuffix(Graphics graphics, StringFormat format, MailMarquee.Role role, Font font,
            string value, RectangleF row, float scale)
        {
            float width = Math.Min(row.Width, (float)Math.Ceiling(graphics.MeasureString(value, font, PointF.Empty, format).Width) + 2 * scale);
            DrawSampleText(graphics, format, role, font, value, new RectangleF(row.Right - width, row.Y, width, row.Height));
            row.Width = Math.Max(0, row.Width - width - 16 * scale);
            return row;
        }

        private void DrawSampleText(Graphics graphics, StringFormat format, MailMarquee.Role role, Font font,
            string value, RectangleF bounds)
        {
            if (bounds.Width > 0)
                using (var ink = new SolidBrush(draft.GetCardTextColor(role)))
                    graphics.DrawString(value, font, ink, bounds, format);
        }

        private static NikaSSettingsChoice Choice(params string[] labels)
        {
            var control = new NikaSSettingsChoice
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Fill,
                MaximumSize = new Size(430, 0)
            };
            control.Items.AddRange(labels);
            return control;
        }

        private static NumericUpDown Number(int minimum, int maximum)
        {
            return new NumericUpDown { Minimum = minimum, Maximum = maximum, Width = 110, ThousandsSeparator = true };
        }

        private static TableLayoutPanel MakeTable(bool fill = false)
        {
            var table = new TableLayoutPanel
            {
                AutoSize = !fill, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = fill ? DockStyle.Fill : DockStyle.Top,
                Padding = new Padding(10), ColumnCount = 2
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            return table;
        }

        private static void AddRow(TableLayoutPanel table, string caption, Control input)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.Controls.Add(RowLabel(caption), 0, row);
            table.Controls.Add(input, 1, row);
        }

        private static Label RowLabel(string caption)
        {
            return new Label { Text = caption, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(8, 6, 12, 6) };
        }

        private static void AddWideRow(TableLayoutPanel table, Control child, bool expand = false)
        {
            int row = table.RowCount++;
            table.RowStyles.Add(expand ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
            table.Controls.Add(child, 0, row);
            table.SetColumnSpan(child, table.ColumnCount);
        }

        private TabPage MakePage(string caption, Control content)
        {
            var tab = new TabPage(caption) { AutoScroll = true, Font = Font };
            tab.Controls.Add(content);
            return tab;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) preview.Dispose();
            base.Dispose(disposing);
            if (disposing)
            {
                senderMenu.Dispose();
                resetMenu.Dispose();
                settingsTabFont.Dispose();
                tabFont.Dispose();
            }
        }
    }
}

