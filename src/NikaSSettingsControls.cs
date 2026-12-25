using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace OutlookMailTicker
{
    internal enum NikaSSettingsButtonKind { Neutral, Primary, Text, Font, Color, Close }

    internal sealed class TickerDarkMenuColors : ProfessionalColorTable
    {
        public override Color ToolStripDropDownBackground { get { return DarkColors.Surface; } }
        public override Color ImageMarginGradientBegin { get { return DarkColors.Surface; } }
        public override Color ImageMarginGradientMiddle { get { return DarkColors.Surface; } }
        public override Color ImageMarginGradientEnd { get { return DarkColors.Surface; } }
        public override Color MenuBorder { get { return DarkColors.Border; } }
        public override Color MenuItemBorder { get { return DarkColors.Border; } }
        public override Color MenuItemSelected { get { return DarkColors.Selected; } }
        public override Color SeparatorDark { get { return DarkColors.Border; } }
        public override Color SeparatorLight { get { return DarkColors.Surface; } }
    }

    internal sealed class TickerDarkMenuRenderer : ToolStripProfessionalRenderer
    {
        internal TickerDarkMenuRenderer() : base(new TickerDarkMenuColors()) { }

        protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs args)
        {
            args.TextColor = args.Item.Enabled ? DarkColors.Ink : DarkColors.Secondary;
            base.OnRenderItemText(args);
        }
    }

    internal static class NikaSSettingsGeometry
    {
        internal static GraphicsPath Rounded(RectangleF bounds, float radius)
        {
            var path = new GraphicsPath();
            if (bounds.Width <= 0 || bounds.Height <= 0)
                return path;

            float diameter = Math.Min(radius * 2, Math.Min(bounds.Width, bounds.Height));
            if (diameter <= 0)
            {
                path.AddRectangle(bounds);
                return path;
            }

            path.AddArc(bounds.Left, bounds.Top, diameter, diameter, 180, 90);
            path.AddArc(bounds.Right - diameter, bounds.Top, diameter, diameter, 270, 90);
            path.AddArc(bounds.Right - diameter, bounds.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(bounds.Left, bounds.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    internal sealed class NikaSSettingsSegments : FlowLayoutPanel
    {
        private bool dark;
        private bool styled;

        internal NikaSSettingsSegments()
        {
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Anchor = AnchorStyles.Left;
            WrapContents = false;
            TabStop = false;
            AccessibleRole = AccessibleRole.Grouping;
            SetStyle(ControlStyles.OptimizedDoubleBuffer, true);
        }

        internal bool Dark
        {
            get { return dark; }
            set
            {
                if (dark == value)
                    return;
                dark = value;
                Invalidate(true);
            }
        }

        internal bool Styled
        {
            get { return styled; }
            set
            {
                if (styled == value)
                    return;
                styled = value;
                UpdateRail();
            }
        }

        internal static Color RailColor(bool dark)
        {
            return dark ? DarkColors.Canvas : NikaSColors.Canvas;
        }

        protected override void OnPaint(PaintEventArgs paint)
        {
            base.OnPaint(paint);
            if (!Styled || SystemInformation.HighContrast)
                return;

            float scale = DeviceDpi / 96f;
            var bounds = new RectangleF(scale / 2, scale / 2, Width - scale, Height - scale);
            if (bounds.Width <= 0 || bounds.Height <= 0)
                return;

            paint.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (var shape = NikaSSettingsGeometry.Rounded(bounds, 7 * scale))
            using (var fill = new SolidBrush(RailColor(Dark)))
            using (var outline = new Pen(Dark ? DarkColors.Border : NikaSColors.Border, scale))
            {
                paint.Graphics.FillPath(fill, shape);
                paint.Graphics.DrawPath(outline, shape);
            }
        }

        protected override void OnDpiChangedAfterParent(EventArgs args)
        {
            base.OnDpiChangedAfterParent(args);
            UpdateRail();
        }

        protected override void OnSystemColorsChanged(EventArgs args)
        {
            base.OnSystemColorsChanged(args);
            UpdateRail();
        }

        private void UpdateRail()
        {
            Padding = Styled && !SystemInformation.HighContrast
                ? new Padding((int)Math.Round(3 * DeviceDpi / 96f)) : Padding.Empty;
            Invalidate(true);
        }
    }

    internal sealed class NikaSSettingsSegment : RadioButton
    {
        private static readonly Color SelectedBorder = Color.FromArgb(0xAD, 0x75, 0x16);
        private static readonly Color DarkSelectedBorder = Color.FromArgb(0xD1, 0xA3, 0x40);
        private static readonly Color FocusBorder = Color.FromArgb(0x25, 0x63, 0xA6);
        private static readonly Color DarkFocusBorder = Color.FromArgb(0xAE, 0xCF, 0xFF);
        private bool dark;
        private bool styled;
        private bool hot;

        internal NikaSSettingsSegment()
        {
            Appearance = Appearance.Button;
            AutoSize = true;
            TextAlign = ContentAlignment.MiddleCenter;
            Margin = Padding.Empty;
        }

        internal bool Dark
        {
            get { return dark; }
            set
            {
                if (dark == value)
                    return;
                dark = value;
                Invalidate();
            }
        }

        internal bool Styled
        {
            get { return styled; }
            set
            {
                if (styled == value)
                    return;
                styled = value;
                if (Parent != null)
                    Parent.PerformLayout(this, "PreferredSize");
                Invalidate();
            }
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size preferred = base.GetPreferredSize(proposedSize);
            if (Styled && !SystemInformation.HighContrast)
                preferred.Height = Math.Max(preferred.Height, (int)Math.Round(28 * DeviceDpi / 96f));
            return preferred;
        }

        protected override void OnPaint(PaintEventArgs paint)
        {
            if (!Styled || SystemInformation.HighContrast)
            {
                base.OnPaint(paint);
                return;
            }

            Graphics graphics = paint.Graphics;
            Color rail = NikaSSettingsSegments.RailColor(Dark);
            graphics.Clear(rail);

            float scale = DeviceDpi / 96f;
            var bounds = new RectangleF(scale / 2, scale / 2, Width - scale, Height - scale);
            bool focus = Enabled && Focused && ShowFocusCues;
            bool hovered = Enabled && hot;
            bool pressed = hovered && Capture && (MouseButtons & MouseButtons.Left) != 0;
            if ((Checked || hovered || focus) && bounds.Width > 0 && bounds.Height > 0)
            {
                Color fill = Checked || pressed ? (Dark ? DarkColors.Selected : NikaSColors.Selected) :
                    hovered ? (Dark ? DarkColors.Surface : NikaSColors.Surface) : rail;
                Color border = focus ? (Dark ? DarkFocusBorder : FocusBorder) :
                    Dark ? DarkSelectedBorder : SelectedBorder;
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using (var shape = NikaSSettingsGeometry.Rounded(bounds, 5 * scale))
                using (var background = new SolidBrush(fill))
                {
                    graphics.FillPath(background, shape);
                    if (Checked || focus)
                        using (var outline = new Pen(border, focus ? 1.5f * scale : scale))
                            graphics.DrawPath(outline, shape);
                }
            }

            Color ink = Enabled ? (Dark ? DarkColors.Ink : NikaSColors.Ink) :
                Dark ? DarkColors.Secondary : SystemColors.GrayText;
            var label = new Rectangle(Padding.Left, Padding.Top,
                Math.Max(0, Width - Padding.Horizontal), Math.Max(0, Height - Padding.Vertical));
            TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding;
            if (!UseMnemonic)
                flags |= TextFormatFlags.NoPrefix;
            else if (!ShowKeyboardCues)
                flags |= TextFormatFlags.HidePrefix;
            TextRenderer.DrawText(graphics, Text, Font, label, ink, flags);
        }

        protected override void OnCheckedChanged(EventArgs args)
        {
            base.OnCheckedChanged(args);
            Invalidate();
        }

        protected override void OnMouseEnter(EventArgs args)
        {
            base.OnMouseEnter(args);
            hot = true;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs args)
        {
            base.OnMouseLeave(args);
            hot = false;
            Invalidate();
        }
    }

    internal sealed class NikaSSettingsButton : Button
    {
        private static readonly Color BorderInk = Color.FromArgb(0xA7, 0xAF, 0xB9);
        private static readonly Color FocusInk = Color.FromArgb(0x25, 0x63, 0xA6);
        private static readonly Color ActionPressed = Color.FromArgb(0xE7, 0xAF, 0x27);
        private static readonly Color ActionHover = Color.FromArgb(0xF9, 0xD5, 0x69);
        private static readonly Color CloseHover = Color.FromArgb(0xFC, 0xE8, 0xE8);
        private static readonly Color DarkCloseHover = Color.FromArgb(0x51, 0x28, 0x2A);
        private static readonly Color DarkFocusInk = Color.FromArgb(0xAE, 0xCF, 0xFF);
        private static readonly Color DarkButtonBorder = Color.FromArgb(0x74, 0x82, 0x94);
        private bool hot;
        private bool styled;

        internal NikaSSettingsButtonKind Kind { get; set; }
        internal bool Dark { get; set; }
        internal bool Styled
        {
            get { return styled; }
            set
            {
                if (styled == value)
                    return;
                styled = value;
                if (Kind == NikaSSettingsButtonKind.Text && Parent != null)
                    Parent.PerformLayout(this, "PreferredSize");
                Invalidate();
            }
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size preferred = base.GetPreferredSize(proposedSize);
            if (!Styled || Kind != NikaSSettingsButtonKind.Text || SystemInformation.HighContrast)
                return preferred;

            TextFormatFlags flags = TextFormatFlags.SingleLine | TextFormatFlags.NoPadding;
            if (!UseMnemonic)
                flags |= TextFormatFlags.NoPrefix;
            Size caption = TextRenderer.MeasureText(Text, Font, Size.Empty, flags);
            int inset = (int)Math.Round(10 * DeviceDpi / 96f);
            return new Size(Math.Max(preferred.Width, caption.Width + 2 * inset), preferred.Height);
        }

        protected override void OnPaint(PaintEventArgs paint)
        {
            if (!Styled || SystemInformation.HighContrast)
            {
                base.OnPaint(paint);
                return;
            }

            Graphics graphics = paint.Graphics;
            Color buttonSurface = Dark ? DarkColors.Surface : NikaSColors.Surface;
            Color surface = Parent == null ? buttonSurface : Parent.BackColor;
            graphics.Clear(surface);

            float scale = DeviceDpi / 96f;
            var bounds = new RectangleF(0.5f * scale, 0.5f * scale, Width - scale, Height - scale);
            if (bounds.Width <= 0 || bounds.Height <= 0)
                return;

            bool primary = Kind == NikaSSettingsButtonKind.Primary;
            bool plain = Kind == NikaSSettingsButtonKind.Text || Kind == NikaSSettingsButtonKind.Close;
            bool active = Enabled && hot;
            bool pressed = active && Capture && (MouseButtons & MouseButtons.Left) != 0;
            bool focus = Enabled && Focused && ShowFocusCues;
            Color ink = Enabled
                ? (Dark && !primary ? DarkColors.Ink : NikaSColors.Ink)
                : (Dark ? DarkColors.Secondary : SystemColors.GrayText);
            Color fill = GetFill(plain ? surface : buttonSurface, primary, active, pressed);
            Color border = Enabled ? (Dark ? DarkButtonBorder : BorderInk) :
                Dark ? DarkColors.Border : NikaSColors.Border;
            if (focus)
                border = Dark && !primary ? DarkFocusInk : FocusInk;
            else if (primary && Enabled)
                border = fill;

            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (var shape = NikaSSettingsGeometry.Rounded(bounds, 7 * scale))
            using (var brush = new SolidBrush(fill))
            using (var outline = new Pen(border, focus ? 1.5f * scale : scale))
            {
                graphics.FillPath(brush, shape);
                if (!plain || focus)
                    graphics.DrawPath(outline, shape);
            }

            switch (Kind)
            {
                case NikaSSettingsButtonKind.Close:
                    DrawClose(graphics, ink, scale);
                    return;
                case NikaSSettingsButtonKind.Color:
                    DrawColorSample(graphics, scale);
                    DrawChevron(graphics, ink, scale);
                    return;
                case NikaSSettingsButtonKind.Font:
                    DrawCaption(graphics, ink, scale, true);
                    DrawChevron(graphics, ink, scale);
                    return;
                default:
                    DrawCaption(graphics, ink, scale, false);
                    return;
            }
        }

        private Color GetFill(Color surface, bool primary, bool active, bool pressed)
        {
            if (primary && Enabled)
                return pressed ? ActionPressed : active ? ActionHover : NikaSColors.Action;
            if (Kind == NikaSSettingsButtonKind.Close && active)
                return Dark ? DarkCloseHover : CloseHover;
            if (active)
            {
                if (Dark)
                    return pressed ? DarkColors.Canvas : DarkColors.Selected;
                return pressed ? Color.FromArgb(0xE8, 0xEC, 0xF0) : NikaSColors.Canvas;
            }
            return surface;
        }

        private void DrawCaption(Graphics graphics, Color ink, float scale, bool chooser)
        {
            int inset = (int)Math.Round(10 * scale);
            int reserved = chooser ? (int)Math.Round(27 * scale) : inset;
            int available = Width - inset - reserved;
            if (available <= 0)
                return;

            TextFormatFlags flags = TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding;
            if (!UseMnemonic)
                flags |= TextFormatFlags.NoPrefix;
            else if (!ShowKeyboardCues)
                flags |= TextFormatFlags.HidePrefix;
            flags |= chooser || Kind == NikaSSettingsButtonKind.Text
                ? TextFormatFlags.Left : TextFormatFlags.HorizontalCenter;
            TextRenderer.DrawText(graphics, Text, Font, new Rectangle(inset, 0, available, Height), ink, flags);
        }

        private void DrawColorSample(Graphics graphics, float scale)
        {
            float width = Math.Min(44 * scale, Width - 32 * scale);
            float height = Math.Min(15 * scale, Height - 8 * scale);
            if (width <= 0 || height <= 0)
                return;
            using (var sample = NikaSSettingsGeometry.Rounded(
                new RectangleF(8 * scale, (Height - height) / 2f, width, height), 3 * scale))
            using (var color = new SolidBrush(BackColor))
            using (var boundary = new Pen(Dark ? DarkColors.Border : NikaSColors.Border, scale))
            {
                graphics.FillPath(color, sample);
                graphics.DrawPath(boundary, sample);
            }
        }

        private void DrawChevron(Graphics graphics, Color color, float scale)
        {
            float x = Width - 14 * scale;
            float y = Height / 2f;
            using (var pen = new Pen(color, 1.3f * scale))
            {
                pen.StartCap = pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                graphics.DrawLines(pen, new[]
                {
                    new PointF(x - 4 * scale, y - 2 * scale), new PointF(x, y + 2 * scale),
                    new PointF(x + 4 * scale, y - 2 * scale)
                });
            }
        }

        private void DrawClose(Graphics graphics, Color color, float scale)
        {
            float x = Width / 2f;
            float y = Height / 2f;
            float extent = 5 * scale;
            using (var pen = new Pen(color, 1.3f * scale))
            {
                pen.StartCap = pen.EndCap = LineCap.Round;
                graphics.DrawLine(pen, x - extent, y - extent, x + extent, y + extent);
                graphics.DrawLine(pen, x - extent, y + extent, x + extent, y - extent);
            }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            hot = true;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            hot = false;
            Invalidate();
        }
    }

    internal sealed class NikaSSettingsChoice : ComboBox
    {
        private bool styled;
        internal NikaSSettingsChoice() { DrawMode = DrawMode.OwnerDrawFixed; }
        internal bool Dark { get; set; }

        internal bool Styled
        {
            get { return styled; }
            set
            {
                styled = value;
                bool usePalette = styled && !SystemInformation.HighContrast;
                FlatStyle = FlatStyle.Standard;
                BackColor = usePalette ? (Dark ? DarkColors.Surface : NikaSColors.Surface) : Color.Empty;
                ForeColor = usePalette ? (Dark ? DarkColors.Ink : NikaSColors.Ink) : Color.Empty;
                Invalidate();
            }
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            bool closed = (e.State & DrawItemState.ComboBoxEdit) != 0;
            bool usePalette = styled && !SystemInformation.HighContrast;
            if (usePalette && (closed || Dark))
            {
                Color background = Dark
                    ? (Enabled && !closed && (e.State & DrawItemState.Selected) != 0 ? DarkColors.Selected : DarkColors.Surface)
                    : Enabled ? NikaSColors.Surface : SystemColors.Control;
                using (var fill = new SolidBrush(background))
                    e.Graphics.FillRectangle(fill, e.Bounds);
            }
            else
            {
                e.DrawBackground();
            }

            if (e.Index >= 0 && e.Index < Items.Count)
            {
                Color ink = usePalette && Dark ? (Enabled ? DarkColors.Ink : DarkColors.Secondary) :
                    Enabled ? (closed && usePalette ? NikaSColors.Ink : e.ForeColor) : SystemColors.GrayText;
                int inset = (int)Math.Round(4 * DeviceDpi / 96f);
                Rectangle label = Rectangle.Inflate(e.Bounds, -inset, 0);
                TextRenderer.DrawText(e.Graphics, GetItemText(Items[e.Index]), Font, label, ink,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix |
                    TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
            }

            if (!closed || ShowFocusCues)
                e.DrawFocusRectangle();
        }
    }

    internal sealed class NikaSSettingsCheckBox : CheckBox
    {
        private bool styled;
        internal bool Dark { get; set; }

        internal bool Styled
        {
            get { return styled; }
            set
            {
                styled = value;
                Invalidate();
            }
        }

        protected override void OnPaint(PaintEventArgs paint)
        {
            if (!Styled || SystemInformation.HighContrast)
            {
                base.OnPaint(paint);
                return;
            }

            Graphics graphics = paint.Graphics;
            Color checkboxSurface = Dark ? DarkColors.Surface : NikaSColors.Surface;
            Color surface = Parent == null ? checkboxSurface : Parent.BackColor;
            graphics.Clear(surface);
            graphics.SmoothingMode = SmoothingMode.AntiAlias;

            float scale = DeviceDpi / 96f;
            float size = 14 * scale;
            float left = scale;
            float top = (Height - size) / 2f;
            Color ink = Dark ? (Enabled ? DarkColors.Ink : DarkColors.Secondary) :
                Enabled ? NikaSColors.Ink : SystemColors.GrayText;
            Color fill = Checked && Enabled ? NikaSColors.Action : checkboxSurface;
            Color border = Checked && Enabled ? NikaSColors.Action :
                Dark ? DarkColors.Secondary : SystemColors.GrayText;
            using (var box = NikaSSettingsGeometry.Rounded(new RectangleF(left, top, size, size), 3 * scale))
            using (var fillBrush = new SolidBrush(fill))
            using (var outline = new Pen(border, scale))
            {
                graphics.FillPath(fillBrush, box);
                graphics.DrawPath(outline, box);
            }

            if (Checked)
                using (var mark = new Pen(Enabled ? NikaSColors.Ink : ink, 1.5f * scale))
                {
                    mark.StartCap = mark.EndCap = LineCap.Round;
                    mark.LineJoin = LineJoin.Round;
                    graphics.DrawLines(mark, new[]
                    {
                        new PointF(left + 3 * scale, top + 7 * scale),
                        new PointF(left + 6 * scale, top + 10 * scale),
                        new PointF(left + 11 * scale, top + 4 * scale)
                    });
                }

            int labelLeft = (int)Math.Round(20 * scale);
            var label = new Rectangle(labelLeft, 0, Math.Max(0, Width - labelLeft), Height);
            TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
                TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding;
            if (!UseMnemonic)
                flags |= TextFormatFlags.NoPrefix;
            else if (!ShowKeyboardCues)
                flags |= TextFormatFlags.HidePrefix;
            TextRenderer.DrawText(graphics, Text, Font, label, ink, flags);

            if (Enabled && Focused && ShowFocusCues)
                ControlPaint.DrawFocusRectangle(graphics, Rectangle.Inflate(ClientRectangle, -1, -1), ink, surface);
        }
    }
}
