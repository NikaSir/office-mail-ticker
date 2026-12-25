using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Text;
using Microsoft.Win32;

namespace OutlookMailTicker
{
    internal enum TickerVisibility { OnUnread, Always, Never }
    internal enum TickerView { Compact, Expanded, SingleLine }
    internal enum TickerDoubleClick { UnreadList, FocusMessage }
    internal enum MessageWindowMode { AsIs, Maximized }
    internal enum TickerImportance { Any, Low, Normal, High }
    internal enum TickerTheme { NikaS, Classic }
    internal enum TickerColorMode { Light, Dark, System }

    internal static class NikaSColors
    {
        internal static readonly Color Canvas = Color.FromArgb(0xF3, 0xF4, 0xF6);
        internal static readonly Color Surface = Color.White;
        internal static readonly Color Border = Color.FromArgb(0xD1, 0xD5, 0xDB);
        internal static readonly Color Ink = Color.FromArgb(0x20, 0x26, 0x2E);
        internal static readonly Color Secondary = Color.FromArgb(0x50, 0x5B, 0x69);
        internal static readonly Color Action = Color.FromArgb(0xF5, 0xC4, 0x43);
        internal static readonly Color Selected = Color.FromArgb(0xFF, 0xF4, 0xD9);
    }

    internal static class DarkColors
    {
        internal static readonly Color Canvas = Color.FromArgb(0x17, 0x1B, 0x20);
        internal static readonly Color Surface = Color.FromArgb(0x20, 0x26, 0x2E);
        internal static readonly Color Border = Color.FromArgb(0x46, 0x51, 0x5F);
        internal static readonly Color Ink = Color.FromArgb(0xF3, 0xF4, 0xF6);
        internal static readonly Color Secondary = Color.FromArgb(0xB8, 0xC3, 0xD0);
        internal static readonly Color Selected = Color.FromArgb(0x4A, 0x3C, 0x14);
    }

    internal static class SystemColorPreference
    {
        private static volatile bool dark = ReadDark("AppsUseLightTheme");

        internal static bool IsDark { get { return dark; } }

        internal static bool Refresh()
        {
            bool updated = ReadDark("AppsUseLightTheme");
            bool changed = updated != dark;
            dark = updated;
            return changed;
        }

        internal static bool ReadDark(string valueName, bool defaultDark = false)
        {
            try
            {
                RegistryKey hive = Registry.CurrentUser;
                if (hive == null)
                    return defaultDark;
                using (RegistryKey key = hive.OpenSubKey(
                    @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                {
                    object value = key != null ? key.GetValue(valueName) : null;
                    return value is int ? (int)value == 0 : defaultDark;
                }
            }
            catch (Exception error)
            {
                if (!SettingsFile.IsAccessError(error) && !(error is PlatformNotSupportedException))
                    throw;
                return defaultDark;
            }
        }
    }

    internal struct MailCardFont
    {
        internal const string DefaultFamily = "Segoe UI";
        internal readonly string Family;
        internal readonly float Size;
        internal readonly FontStyle Style;

        internal MailCardFont(string family, float size, FontStyle style)
        {
            Family = family;
            Size = size;
            Style = style;
        }

        internal Font Create(float scale, GraphicsUnit unit = GraphicsUnit.Pixel)
        {
            float size = Math.Max(1f, Size * scale);
            try
            {
                using (var family = new FontFamily(Family))
                {
                    FontStyle face = Style & (FontStyle.Bold | FontStyle.Italic);
                    if (family.IsStyleAvailable(face))
                        return new Font(family, size, Style, unit);
                    if (family.IsStyleAvailable(FontStyle.Regular))
                        return new Font(family, size, Style & ~face, unit);
                }
            }
            catch (ArgumentException)
            {
                // A saved font may be unavailable on this computer.
            }
            return new Font(DefaultFamily, size, Style, unit);
        }

        internal bool Matches(MailCardFont other)
        {
            return Size == other.Size && Style == other.Style &&
                string.Equals(Family, other.Family, StringComparison.OrdinalIgnoreCase);
        }
    }

    internal sealed class TickerOptions
    {
        private static readonly Encoding StrictUtf8 = new UTF8Encoding(false, true);
        private const float LegacyDetailFontRatio = 0.86f;
        private const int DefaultFontSize = 13;
        private const int PaletteVersion = 3;
        private const FontStyle CardFontStyles = FontStyle.Bold | FontStyle.Italic | FontStyle.Underline | FontStyle.Strikeout;
        private static readonly string[] UnreadColumnIds = { "Sender", "Subject", "Folder", "Path", "Received", "Importance" };
        internal static readonly string[] UnreadColumnLabels =
            { "Отправитель", "Тема", "Папка", "Путь", "Получено", "Важность" };
        internal static readonly string[] ConversationFieldLabels = { "Отправитель", "Дата и время", "Тема" };

        internal static readonly TickerImportance[] CardImportanceLevels =
            { TickerImportance.High, TickerImportance.Normal, TickerImportance.Low };

        internal const int MinimumSpeed = 15;
        internal const int MaximumSpeed = 250;
        internal const int MinimumFontSize = 10;
        internal const float MinimumCardFontSize = MinimumFontSize * LegacyDetailFontRatio;
        internal const int MaximumFontSize = 26;
        internal const int MaximumAge = 5256000;

        internal TickerVisibility Visibility = TickerVisibility.OnUnread;
        internal TickerView View = TickerView.Compact;
        internal TickerDoubleClick DoubleClick = TickerDoubleClick.UnreadList;
        internal MessageWindowMode MessageWindow = MessageWindowMode.AsIs;
        internal TickerImportance Importance = TickerImportance.Any;
        internal bool IncludeMeetingInvitations = true;
        internal TickerTheme Theme = TickerTheme.NikaS;
        internal TickerColorMode ColorMode = TickerColorMode.Light;
        internal bool AlwaysOnTop = true;
        internal bool AutoDock = true;
        internal bool PlayNewMailSound = true;
        internal string NewMailSoundChoice = MailNotificationSound.DefaultAlias;
        internal string UrgentChoice = "", UrgentPath = "";
        internal string NewMailSoundPath = "";
        internal bool LaunchOutlook = true;
        internal bool KeepOutlookRunning = true;
        internal bool CloseOutlookOnExit;
        internal int Speed = 58;
        internal int MinAgeMinutes;
        internal int MaxAgeMinutes;
        internal TickerFolder[] ExcludedFolders = new TickerFolder[0];
        internal string[] ExcludedSenderAddresses = new string[0];
        private int[] unreadColumnOrder = NormalizeUnreadColumnOrder(null);
        private ConversationField[] conversationFieldOrder = ConversationFields.Normalize(null);
        private Palette classic = new Palette(TickerTheme.Classic);
        private Palette nikas = new Palette(TickerTheme.NikaS);

        private Palette ActivePalette { get { return Theme == TickerTheme.Classic ? classic : nikas; } }
        private PaletteColors ActiveColors { get { return UseDarkColors ? ActivePalette.Dark : ActivePalette.Light; } }
        internal bool UseDarkColors
        {
            get { return ColorMode == TickerColorMode.Dark ||
                ColorMode == TickerColorMode.System && SystemColorPreference.IsDark; }
        }
        internal Color PanelColor { get { return ActiveColors.Panel; } set { ActiveColors.Panel = value; } }
        internal int[] UnreadColumnOrder
        {
            get { return (int[])unreadColumnOrder.Clone(); }
            set { unreadColumnOrder = NormalizeUnreadColumnOrder(value); }
        }

        internal static int[] NormalizeUnreadColumnOrder(IEnumerable<int> order)
        {
            var columns = new List<int>(UnreadColumnIds.Length);
            if (order != null)
                foreach (int index in order)
                    if (index >= 0 && index < UnreadColumnIds.Length && !columns.Contains(index))
                        columns.Add(index);

            for (int index = 0; index < UnreadColumnIds.Length; index++)
                if (!columns.Contains(index))
                    columns.Add(index);
            return columns.ToArray();
        }

        internal ConversationField[] ConversationFieldOrder
        {
            get { return (ConversationField[])conversationFieldOrder.Clone(); }
            set { conversationFieldOrder = ConversationFields.Normalize(value); }
        }

        internal MailCardFont GetCardFont(MailMarquee.Role role) { return ActivePalette.Fonts[(int)role]; }
        internal void SetCardFont(MailMarquee.Role role, MailCardFont font) { ActivePalette.Fonts[(int)role] = font; }
        internal Color GetCardTextColor(MailMarquee.Role role) { return ActiveColors.TextColors[(int)role]; }
        internal void SetCardTextColor(MailMarquee.Role role, Color color) { ActiveColors.TextColors[(int)role] = color; }
        internal Color GetCardBackground(TickerImportance importance) { return ActiveColors.Backgrounds[CardColorIndex(importance)]; }
        internal void SetCardBackground(TickerImportance importance, Color color) { ActiveColors.Backgrounds[CardColorIndex(importance)] = color; }
        internal Color GetCardStripe(TickerImportance importance) { return ActiveColors.Stripes[CardColorIndex(importance)]; }
        internal void SetCardStripe(TickerImportance importance, Color color) { ActiveColors.Stripes[CardColorIndex(importance)] = color; }

        private static int CardColorIndex(TickerImportance importance)
        {
            switch (importance)
            {
                case TickerImportance.High: return 0;
                case TickerImportance.Low: return 2;
                default: return 1;
            }
        }

        internal void ResetCardAppearance()
        {
            Palette palette = ActivePalette;
            palette.Fonts = DefaultCardFonts(MailCardFont.DefaultFamily, DefaultFontSize);
            if (UseDarkColors)
                palette.Dark = PaletteColors.Create(Theme, true);
            else
                palette.Light = PaletteColors.Create(Theme, false);
        }

        internal TickerOptions Copy()
        {
            var copy = (TickerOptions)MemberwiseClone();
            copy.classic = classic.Copy();
            copy.nikas = nikas.Copy();
            copy.ExcludedFolders = ExcludedFolders == null
                ? new TickerFolder[0] : (TickerFolder[])ExcludedFolders.Clone();
            copy.ExcludedSenderAddresses = ExcludedSenderAddresses == null
                ? new string[0] : (string[])ExcludedSenderAddresses.Clone();
            return copy;
        }

        internal static bool TryLoad(bool demo, out TickerOptions options, out Exception error)
        {
            return TryLoad(() => SettingsFile.GetPath(GetFileName(demo)), out options, out error);
        }

        internal static bool TryLoadFromPath(string path, out TickerOptions options, out Exception error)
        {
            return TryLoad(() => path, out options, out error);
        }

        private static bool TryLoad(Func<string> getPath, out TickerOptions options, out Exception error)
        {
            try
            {
                options = ReadSettings(getPath());
                error = null;
                return true;
            }
            catch (Exception failure)
            {
                if (!SettingsFile.IsAccessError(failure) && !(failure is InvalidDataException) &&
                    !(failure is DecoderFallbackException))
                    throw;

                options = null;
                error = failure;
                return false;
            }
        }

        private static TickerOptions ReadSettings(string path)
        {
            if (string.IsNullOrEmpty(path))
                throw new IOException("Папка локальных данных пользователя недоступна.");

            try
            {
                return ParseSettings(File.ReadLines(path, StrictUtf8));
            }
            catch (FileNotFoundException)
            {
                return new TickerOptions();
            }
            catch (DirectoryNotFoundException)
            {
                if (IsMissingSettingsDirectory(Path.GetDirectoryName(path)))
                    return new TickerOptions();

                throw;
            }
        }

        private static bool IsMissingSettingsDirectory(string settingsDirectory)
        {
            // A missing application directory is normal only when LocalAppData is available.
            string localData = Path.GetDirectoryName(settingsDirectory);
            if ((File.GetAttributes(localData) & FileAttributes.Directory) == 0)
                return false;

            try
            {
                File.GetAttributes(settingsDirectory);
                return false;
            }
            catch (FileNotFoundException)
            {
                return true;
            }
            catch (DirectoryNotFoundException)
            {
                return true;
            }
        }

        private static TickerOptions ParseSettings(IEnumerable<string> lines)
        {
            var options = new TickerOptions();
            var settings = new Dictionary<string, string>(StringComparer.Ordinal);
            var excludedFolders = new List<TickerFolder>();
            var excludedSenders = new List<string>();
            var senderAddresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool hasSettings = false;
            foreach (string line in lines)
            {
                int separator = line.IndexOf('=');
                string key = (separator < 0 ? line : line.Substring(0, separator)).Trim();
                string value = separator < 0 ? "" : line.Substring(separator + 1);
                if (key == "ExcludedFolder")
                {
                    TickerFolder folder = ReadFolder(value);
                    if (folder == null)
                        throw new InvalidDataException("Повреждена запись исключения папки Outlook.");
                    if (!excludedFolders.Exists(item => SameFolder(item, folder)))
                        excludedFolders.Add(folder);
                }
                else if (key == "ExcludedSender")
                {
                    string address = NormalizeSenderAddress(Decode(value));
                    if (address == null)
                        throw new InvalidDataException("Повреждена запись исключения адреса отправителя.");
                    if (senderAddresses.Add(address))
                        excludedSenders.Add(address);
                }
                else if (separator <= 0 || key.Length == 0)
                {
                    continue;
                }
                // Legacy Folder entries were an allow-list. Keep them out of exclusions.
                else if (key != "Folder")
                {
                    settings[key] = value;
                }
                hasSettings = true;
            }

            if (!hasSettings)
                throw new InvalidDataException("Файл настроек пуст или повреждён.");

            options.Visibility = ReadEnum(settings, "Visibility", options.Visibility);
            options.View = ReadEnum(settings, "View", options.View);
            options.DoubleClick = ReadEnum(settings, "DoubleClick", options.DoubleClick);
            options.MessageWindow = ReadEnum(settings, "MessageWindow", options.MessageWindow);
            options.Importance = ReadEnum(settings, "Importance", options.Importance);
            options.IncludeMeetingInvitations = ReadBool(settings, "IncludeMeetingInvitations", options.IncludeMeetingInvitations);
            options.Theme = ReadEnum(settings, "Theme", options.Theme);
            options.ColorMode = ReadEnum(settings, "ColorMode", options.ColorMode);
            options.AlwaysOnTop = ReadBool(settings, "AlwaysOnTop", options.AlwaysOnTop);
            options.AutoDock = ReadBool(settings, "AutoDock", options.AutoDock);
            string urgent;
            if (settings.TryGetValue("UrgentChoice", out urgent) && !string.IsNullOrEmpty(urgent))
                options.UrgentChoice = MailNotificationSound.NormalizeChoice(urgent);
            if (settings.TryGetValue("UrgentPath", out urgent))
            {
                string decoded = Decode(urgent);
                if (MailNotificationSound.IsLocalWavePath(decoded)) options.UrgentPath = decoded;
            }
            options.PlayNewMailSound = ReadBool(settings, "PlayNewMailSound", options.PlayNewMailSound);
            string soundChoice, encodedSoundPath;
            if (settings.TryGetValue("NewMailSoundChoice", out soundChoice))
                options.NewMailSoundChoice = MailNotificationSound.NormalizeChoice(soundChoice);
            if (settings.TryGetValue("NewMailSoundPath", out encodedSoundPath))
            {
                string soundPath = Decode(encodedSoundPath);
                if (MailNotificationSound.IsLocalWavePath(soundPath))
                    options.NewMailSoundPath = soundPath;
            }
            options.LaunchOutlook = ReadBool(settings, "LaunchOutlook", options.LaunchOutlook);
            options.KeepOutlookRunning = ReadBool(settings, "KeepOutlookRunning", options.KeepOutlookRunning);
            options.CloseOutlookOnExit = ReadBool(settings, "CloseOutlookOnExit", options.CloseOutlookOnExit);
            options.Speed = ReadInt(settings, "Speed", options.Speed, MinimumSpeed, MaximumSpeed);
            options.MinAgeMinutes = ReadInt(settings, "MinAge", options.MinAgeMinutes, 0, MaximumAge);
            options.MaxAgeMinutes = ReadInt(settings, "MaxAge", options.MaxAgeMinutes, 0, MaximumAge);
            string columnOrder;
            if (settings.TryGetValue("UnreadColumnOrder", out columnOrder))
                options.UnreadColumnOrder = Array.ConvertAll(columnOrder.Split(','),
                    column => Array.IndexOf(UnreadColumnIds, column.Trim()));
            string fieldOrder;
            if (settings.TryGetValue(ConversationFields.SettingsKey, out fieldOrder))
                options.conversationFieldOrder = ConversationFields.Parse(fieldOrder);
            if (options.MaxAgeMinutes != 0 && options.MinAgeMinutes > options.MaxAgeMinutes)
                options.MinAgeMinutes = options.MaxAgeMinutes;
            int legacyFontSize = ReadInt(settings, "FontSize", DefaultFontSize, MinimumFontSize, MaximumFontSize);
            string legacyFontFamily = ReadFontFamily(settings, "FontFamily", MailCardFont.DefaultFamily);
            if (!settings.ContainsKey("PaletteVersion"))
            {
                RemoveOldDefault(settings, "PanelColor", "19222F");
                RemoveOldDefault(settings, "SenderColor", "99D5F4");
                RemoveOldDefault(settings, "SubjectColor", "F6F9FD");
                RemoveOldDefault(settings, "MetadataColor", "B9C9DA");
                RemoveOldDefault(settings, "PriorityColor", "FFC36E");
            }
            bool migrateCardColors = ReadInt(settings, "PaletteVersion", 2, 0, int.MaxValue) < PaletteVersion;
            options.classic.Read(settings, "", legacyFontFamily, legacyFontSize, migrateCardColors);
            options.nikas.Read(settings, "NikaS", legacyFontFamily, legacyFontSize, migrateCardColors);
            options.ExcludedFolders = excludedFolders.ToArray();
            options.ExcludedSenderAddresses = excludedSenders.ToArray();
            return options;
        }

        internal bool TrySave(bool demo, out Exception error)
        {
            return SettingsFile.TrySave(GetFileName(demo), path => File.WriteAllLines(path, Serialize()), out error);
        }

        internal List<string> Serialize()
        {
            var lines = new List<string>
            {
                "Visibility=" + Visibility,
                "View=" + View,
                "DoubleClick=" + DoubleClick,
                "MessageWindow=" + MessageWindow,
                "Importance=" + Importance,
                "IncludeMeetingInvitations=" + IncludeMeetingInvitations,
                "Theme=" + Theme,
                "ColorMode=" + ColorMode,
                "AlwaysOnTop=" + AlwaysOnTop,
                "AutoDock=" + AutoDock,
                "UrgentChoice=" + UrgentChoice,
                "UrgentPath=" + Encode(UrgentPath),
                "PlayNewMailSound=" + PlayNewMailSound,
                "NewMailSoundChoice=" + NewMailSoundChoice,
                "NewMailSoundPath=" + Encode(NewMailSoundPath),
                "LaunchOutlook=" + LaunchOutlook,
                "KeepOutlookRunning=" + KeepOutlookRunning,
                "CloseOutlookOnExit=" + CloseOutlookOnExit,
                "Speed=" + Speed.ToString(CultureInfo.InvariantCulture),
                "MinAge=" + MinAgeMinutes.ToString(CultureInfo.InvariantCulture),
                "MaxAge=" + MaxAgeMinutes.ToString(CultureInfo.InvariantCulture),
                "UnreadColumnOrder=" + string.Join(",", Array.ConvertAll(unreadColumnOrder, index => UnreadColumnIds[index])),
                ConversationFields.SettingsKey + "=" + string.Join(",", Array.ConvertAll(conversationFieldOrder, field => field.ToString())),
                "PaletteVersion=" + PaletteVersion.ToString(CultureInfo.InvariantCulture)
            };
            classic.Write(lines, "");
            nikas.Write(lines, "NikaS");

            foreach (TickerFolder folder in ExcludedFolders ?? new TickerFolder[0])
            {
                if (folder == null || string.IsNullOrEmpty(folder.EntryId) || string.IsNullOrEmpty(folder.StoreId))
                    continue;
                lines.Add("ExcludedFolder=" + Encode(folder.EntryId) + "|" + Encode(folder.StoreId) + "|" + Encode(folder.Name));
            }
            foreach (string address in NormalizeSenderAddresses(ExcludedSenderAddresses))
                lines.Add("ExcludedSender=" + Encode(address));

            return lines;
        }

        internal static bool SameFolder(TickerFolder first, TickerFolder second)
        {
            return string.Equals(first.EntryId, second.EntryId, StringComparison.OrdinalIgnoreCase) &&
                   string.Equals(first.StoreId, second.StoreId, StringComparison.OrdinalIgnoreCase);
        }

        internal static string NormalizeSenderAddress(string value, bool validateStructure = false)
        {
            if (string.IsNullOrWhiteSpace(value))
                return null;

            string input = value.Trim();
            if (input.IndexOf('@') <= 0 || input.IndexOf('\r') >= 0 || input.IndexOf('\n') >= 0)
                return null;

            try
            {
                var mailbox = new MailAddress(input);
                if (mailbox.DisplayName.Length != 0 ||
                    !string.Equals(mailbox.Address, input, StringComparison.OrdinalIgnoreCase))
                    return null;

                string local = mailbox.User;
                string host = mailbox.Host;
                bool literal = host[0] == '[';
                string normalizedHost = literal ? host : NormalizeDomain(host);
                if (validateStructure && !HasValidAddressStructure(local, normalizedHost, literal))
                    return null;

                // Older versions accepted domains that the stricter editor now rejects.
                return (local + "@" + (normalizedHost ?? host)).ToLowerInvariant();
            }
            catch (FormatException)
            {
                return null;
            }
        }

        private static bool HasValidAddressStructure(string local, string host, bool literal)
        {
            if (host == null)
                return false;

            int localBytes = Encoding.UTF8.GetByteCount(local);
            if (localBytes > 64 || localBytes + 1 + host.Length > 254)
                return false;

            if (local[0] != '"' && (local[0] == '.' || local[local.Length - 1] == '.' || local.Contains("..")))
                return false;

            return !literal || IsValidAddressLiteral(host.Substring(1, host.Length - 2));
        }

        private static string NormalizeDomain(string host)
        {
            try
            {
                var domain = new IdnMapping { UseStd3AsciiRules = true };
                string ascii = domain.GetAscii(host);
                return ascii.EndsWith(".", StringComparison.Ordinal) ? null : ascii;
            }
            catch (ArgumentException)
            {
                return null;
            }
        }

        private static bool IsValidAddressLiteral(string literal)
        {
            if (literal.StartsWith("IPv6:", StringComparison.OrdinalIgnoreCase))
                return literal.IndexOf('%') < 0 && Uri.CheckHostName(literal.Substring(5)) == UriHostNameType.IPv6;

            string[] parts = literal.Split('.');
            if (parts.Length != 4)
                return false;

            foreach (string part in parts)
            {
                byte octet;
                if (part.Length > 3 || part.IndexOf('\0') >= 0 ||
                    !byte.TryParse(part, NumberStyles.None, CultureInfo.InvariantCulture, out octet))
                    return false;
            }
            return true;
        }

        internal static string[] NormalizeSenderAddresses(IEnumerable<string> addresses)
        {
            var unique = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string address in addresses ?? new string[0])
            {
                string normalized = NormalizeSenderAddress(address);
                if (normalized != null && seen.Add(normalized))
                    unique.Add(normalized);
            }
            return unique.ToArray();
        }

        private static string GetFileName(bool demo)
        {
            return demo ? "demo-options.txt" : SettingsFile.OptionsFileName;
        }

        private static TickerFolder ReadFolder(string raw)
        {
            string[] parts = raw.Split('|');
            if (parts.Length != 3)
                return null;
            string entryId = Decode(parts[0]);
            string storeId = Decode(parts[1]);
            string name = Decode(parts[2]);
            if (string.IsNullOrEmpty(entryId) || string.IsNullOrEmpty(storeId) || name == null)
                return null;
            return new TickerFolder { EntryId = entryId, StoreId = storeId, Name = name };
        }

        private static string Encode(string value)
        {
            return Convert.ToBase64String(Encoding.UTF8.GetBytes(value ?? ""));
        }

        private static string Decode(string value)
        {
            try { return StrictUtf8.GetString(Convert.FromBase64String(value)); }
            catch (FormatException) { return null; }
            catch (DecoderFallbackException) { return null; }
        }

        private static T ReadEnum<T>(Dictionary<string, string> settings, string key, T fallback) where T : struct
        {
            string value;
            T parsed;
            return settings.TryGetValue(key, out value) && Enum.TryParse(value, out parsed) &&
                Enum.IsDefined(typeof(T), parsed) ? parsed : fallback;
        }

        private static bool ReadBool(Dictionary<string, string> settings, string key, bool fallback)
        {
            string value;
            bool parsed;
            return settings.TryGetValue(key, out value) && bool.TryParse(value, out parsed) ? parsed : fallback;
        }

        private static int ReadInt(Dictionary<string, string> settings, string key, int fallback, int minimum, int maximum)
        {
            string value;
            int parsed;
            return settings.TryGetValue(key, out value) &&
                int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed) ?
                Math.Max(minimum, Math.Min(maximum, parsed)) : fallback;
        }

        private static string FormatColor(Color value)
        {
            return (value.ToArgb() & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);
        }

        private static Color ReadColor(Dictionary<string, string> settings, string key, Color fallback)
        {
            string value;
            int parsed;
            return settings.TryGetValue(key, out value) && value.Length == 6 &&
                int.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out parsed) ?
                Color.FromArgb(unchecked((int)0xFF000000) | parsed) : fallback;
        }

        private static string ReadFontFamily(Dictionary<string, string> settings, string key, string fallback)
        {
            string encoded;
            string family = settings.TryGetValue(key, out encoded) ? Decode(encoded) : null;
            return string.IsNullOrWhiteSpace(family) || family.IndexOf('\0') >= 0 ? fallback : family;
        }

        private static MailCardFont DefaultCardFont(MailMarquee.Role role, string family, int size)
        {
            return role == MailMarquee.Role.Subject
                ? new MailCardFont(family, size, FontStyle.Bold)
                : new MailCardFont(family, size * LegacyDetailFontRatio, FontStyle.Regular);
        }

        private static MailCardFont[] DefaultCardFonts(string family, int size)
        {
            return Array.ConvertAll(MailMarquee.Roles, role => DefaultCardFont(role, family, size));
        }

        private static MailCardFont ReadCardFont(Dictionary<string, string> settings, string key, MailCardFont fallback)
        {
            string value;
            float size;
            if (settings.TryGetValue(key + "FontSize", out value) &&
                float.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out size) &&
                !float.IsNaN(size) && !float.IsInfinity(size))
                size = Math.Max(MinimumCardFontSize, Math.Min(MaximumFontSize, size));
            else
                size = fallback.Size;

            FontStyle style;
            if (!settings.TryGetValue(key + "FontStyle", out value) || !Enum.TryParse(value, out style) ||
                (style & ~CardFontStyles) != 0)
                style = fallback.Style;
            return new MailCardFont(ReadFontFamily(settings, key + "FontFamily", fallback.Family), size, style);
        }

        private sealed class Palette
        {
            internal PaletteColors Light;
            internal PaletteColors Dark;
            internal MailCardFont[] Fonts = DefaultCardFonts(MailCardFont.DefaultFamily, DefaultFontSize);

            internal Palette(TickerTheme theme)
            {
                Light = PaletteColors.Create(theme, false);
                Dark = PaletteColors.Create(theme, true);
            }

            internal Palette Copy()
            {
                var copy = (Palette)MemberwiseClone();
                copy.Light = Light.Copy();
                copy.Dark = Dark.Copy();
                copy.Fonts = (MailCardFont[])Fonts.Clone();
                return copy;
            }

            internal void Read(Dictionary<string, string> settings, string prefix, string legacyFontFamily,
                int legacyFontSize, bool migrateCardColors)
            {
                Light.Read(settings, prefix, migrateCardColors);
                Dark.Read(settings, prefix + "Dark", false);
                foreach (MailMarquee.Role role in MailMarquee.Roles)
                {
                    Fonts[(int)role] = ReadCardFont(settings, prefix + role,
                        DefaultCardFont(role, legacyFontFamily, legacyFontSize));
                }
            }

            internal void Write(List<string> lines, string prefix)
            {
                Light.Write(lines, prefix);
                Dark.Write(lines, prefix + "Dark");
                foreach (MailMarquee.Role role in MailMarquee.Roles)
                {
                    string key = prefix + role;
                    MailCardFont font = Fonts[(int)role];
                    lines.Add(key + "FontFamily=" + Encode(font.Family));
                    lines.Add(key + "FontSize=" + font.Size.ToString("R", CultureInfo.InvariantCulture));
                    lines.Add(key + "FontStyle=" + font.Style);
                }
            }
        }

        private sealed class PaletteColors
        {
            internal Color Panel;
            internal Color[] Backgrounds = new Color[CardImportanceLevels.Length];
            internal Color[] Stripes;
            internal Color[] TextColors = new Color[MailMarquee.Roles.Length];
            private readonly TickerTheme theme;
            private readonly bool dark;

            internal static PaletteColors Create(TickerTheme theme, bool dark)
            {
                bool classic = theme == TickerTheme.Classic;
                if (dark)
                {
                    return new PaletteColors(theme, true, classic ? Color.FromArgb(25, 34, 47) : DarkColors.Canvas,
                        Color.FromArgb(255, 195, 110), DarkColors.Secondary, DarkColors.Ink, DarkColors.Secondary);
                }
                return classic
                    ? new PaletteColors(theme, false, Color.FromArgb(240, 237, 230), Color.FromArgb(187, 95, 31),
                        Color.FromArgb(53, 70, 79), Color.FromArgb(24, 34, 41), Color.FromArgb(75, 88, 98))
                    : new PaletteColors(theme, false, NikaSColors.Surface, Color.FromArgb(161, 84, 26),
                        NikaSColors.Secondary, NikaSColors.Ink, NikaSColors.Secondary);
            }

            private PaletteColors(TickerTheme theme, bool dark, Color panel, Color priority, Color sender, Color subject,
                Color metadata)
            {
                this.theme = theme;
                this.dark = dark;
                Panel = panel;
                Stripes = dark
                    ? new[] { priority, Color.FromArgb(104, 207, 220), Color.FromArgb(158, 174, 193) }
                    : new[] { priority, Color.FromArgb(33, 125, 141), Color.FromArgb(105, 117, 124) };
                for (int index = 0; index < Backgrounds.Length; index++)
                    Backgrounds[index] = DefaultBackground(Stripes[index]);
                TextColors[(int)MailMarquee.Role.Sender] = dark ? sender : MailCardAppearance.LegacyTextColor(sender);
                TextColors[(int)MailMarquee.Role.Subject] = dark ? subject : MailCardAppearance.LegacyTextColor(subject);
                TextColors[(int)MailMarquee.Role.Priority] = dark ? priority : MailCardAppearance.LegacyTextColor(priority);
                TextColors[(int)MailMarquee.Role.Received] = TextColors[(int)MailMarquee.Role.Size] =
                    TextColors[(int)MailMarquee.Role.Recipient] = dark ? metadata : MailCardAppearance.LegacyTextColor(metadata);
            }

            internal PaletteColors Copy()
            {
                var copy = (PaletteColors)MemberwiseClone();
                copy.Backgrounds = (Color[])Backgrounds.Clone();
                copy.Stripes = (Color[])Stripes.Clone();
                copy.TextColors = (Color[])TextColors.Clone();
                return copy;
            }

            internal void Read(Dictionary<string, string> settings, string prefix, bool migrateCardColors)
            {
                Color defaultPanel = Panel;
                Panel = ReadColor(settings, prefix + "PanelColor", Panel);
                bool hasLegacySharedBackground = migrateCardColors && Panel.ToArgb() != defaultPanel.ToArgb();
                int high = CardColorIndex(TickerImportance.High);
                Color legacyHighStripe = dark ? Stripes[high] : ReadColor(settings, prefix + "PriorityColor", Stripes[high]);
                foreach (TickerImportance importance in CardImportanceLevels)
                {
                    int index = CardColorIndex(importance);
                    string key = prefix + importance;
                    Color legacyStripe = index == high ? legacyHighStripe : Stripes[index];
                    Color fallbackBackground = Backgrounds[index];
                    if (migrateCardColors)
                        fallbackBackground = hasLegacySharedBackground ? Panel : DefaultBackground(legacyStripe);
                    Backgrounds[index] = ReadColor(settings, key + "CardBackground", fallbackBackground);
                    Stripes[index] = ReadColor(settings, key + "CardStripe", legacyStripe);
                }
                foreach (MailMarquee.Role role in MailMarquee.Roles)
                {
                    int index = (int)role;
                    string key = prefix + role;
                    Color previous = TextColors[index];
                    if (!dark)
                    {
                        string legacyKey = role == MailMarquee.Role.Received || role == MailMarquee.Role.Size ||
                            role == MailMarquee.Role.Recipient ? prefix + "MetadataColor" : key + "Color";
                        previous = MailCardAppearance.LegacyTextColor(ReadColor(settings, legacyKey, previous));
                    }
                    TextColors[index] = ReadColor(settings, key + "TextColor", previous);
                }
            }

            internal void Write(List<string> lines, string prefix)
            {
                lines.Add(prefix + "PanelColor=" + FormatColor(Panel));
                if (!dark)
                    lines.Add(prefix + "PriorityColor=" + FormatColor(Stripes[CardColorIndex(TickerImportance.High)]));
                foreach (TickerImportance importance in CardImportanceLevels)
                {
                    int index = CardColorIndex(importance);
                    string key = prefix + importance;
                    lines.Add(key + "CardBackground=" + FormatColor(Backgrounds[index]));
                    lines.Add(key + "CardStripe=" + FormatColor(Stripes[index]));
                }
                foreach (MailMarquee.Role role in MailMarquee.Roles)
                    lines.Add(prefix + role + "TextColor=" + FormatColor(TextColors[(int)role]));
            }

            private Color DefaultBackground(Color stripe)
            {
                if (dark)
                {
                    return theme == TickerTheme.Classic
                        ? Color.FromArgb(32 + stripe.R / 18, 32 + stripe.G / 18, 32 + stripe.B / 18)
                        : DarkColors.Surface;
                }
                return theme == TickerTheme.Classic
                    ? Color.FromArgb(227 + stripe.R / 9, 227 + stripe.G / 9, 227 + stripe.B / 9)
                    : NikaSColors.Surface;
            }
        }

        private static void RemoveOldDefault(Dictionary<string, string> settings, string key, string formerDefault)
        {
            string value;
            if (settings.TryGetValue(key, out value) && string.Equals(value, formerDefault, StringComparison.OrdinalIgnoreCase))
                settings.Remove(key);
        }
    }
}

