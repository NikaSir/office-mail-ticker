using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace OutlookMailTicker
{
    internal enum ConversationField { Sender, Received, Subject, Folder, HiddenSender, HiddenFolder }

    internal static class ConversationFields
    {
        internal const string SettingsKey = "ConversationFieldOrder";
        private static readonly ConversationField[] DefaultOrder =
            { ConversationField.Sender, ConversationField.Received, ConversationField.Subject };
        private static readonly string[] FieldNames = Array.ConvertAll(DefaultOrder, field => field.ToString());
        private static readonly Encoding StrictUtf8 = new UTF8Encoding(false, true);

        internal static ConversationField[] Normalize(IEnumerable<ConversationField> order)
        {
            var fields = new List<ConversationField>(DefaultOrder.Length);
            if (order != null)
                foreach (ConversationField field in order)
                    if (Array.IndexOf(DefaultOrder, field) >= 0 && !fields.Contains(field))
                        fields.Add(field);

            foreach (ConversationField field in DefaultOrder)
                if (!fields.Contains(field))
                    fields.Add(field);
            return fields.ToArray();
        }

        internal static ConversationField[] Parse(string text)
        {
            if (text == null)
                return Normalize(null);

            return Normalize(Array.ConvertAll(text.Split(','), field =>
            {
                int index = Array.IndexOf(FieldNames, field.Trim());
                return index >= 0 ? DefaultOrder[index] : (ConversationField)(-1);
            }));
        }

        internal static ConversationField VisibleField(ConversationField field)
        {
            if (field == ConversationField.HiddenSender) return ConversationField.Sender;
            if (field == ConversationField.HiddenFolder) return ConversationField.Folder;
            return field;
        }

        internal static ConversationField[] NormalizeLayout(IEnumerable<ConversationField> order)
        {
            var fields = new List<ConversationField>(4);
            var seen = new HashSet<ConversationField>();
            if (order != null)
                foreach (var field in order)
                {
                    var visible = VisibleField(field);
                    if (visible >= ConversationField.Sender && visible <= ConversationField.Folder && seen.Add(visible))
                        fields.Add(field);
                }

            foreach (var field in DefaultOrder)
                if (seen.Add(field)) fields.Add(field);
            if (seen.Add(ConversationField.Folder)) fields.Add(ConversationField.Folder);
            return fields.ToArray();
        }

        internal static ConversationField[] ParseLayout(string text)
        {
            if (string.IsNullOrEmpty(text)) return NormalizeLayout(null);
            var fields = new List<ConversationField>();
            foreach (string token in text.Split(','))
            {
                ConversationField field;
                string name = token.Trim();
                if (Enum.TryParse(name, out field) && field.ToString() == name) fields.Add(field);
            }
            return NormalizeLayout(fields);
        }

        internal const string AddinFileName = "conversation-fields.v1.txt";

        internal static string AddinPath
        {
            get
            {
                string documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                return string.IsNullOrEmpty(documents) ? null :
                    Path.Combine(documents, "Office Tools", "Config", "Add-in", AddinFileName);
            }
        }

        internal static ConversationField[] ReadEffectiveOrder(string addinPath, ConversationField[] legacy)
        {
            if (string.IsNullOrEmpty(addinPath)) return legacy;
            try
            {
                using (var stream = new FileStream(addinPath, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                using (var reader = new StreamReader(stream, StrictUtf8))
                    return ParseLayout(reader.ReadLine());
            }
            catch (IOException) { return legacy; }
            catch (UnauthorizedAccessException) { return legacy; }
            catch (DecoderFallbackException) { return legacy; }
        }

        internal static ConversationField[] ReadSavedOrder(string path)
        {
            string value = null;
            try
            {
                using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                using (var reader = new StreamReader(file, StrictUtf8))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        int separator = line.IndexOf('=');
                        if (separator > 0 && line.Substring(0, separator).Trim() == SettingsKey)
                            value = line.Substring(separator + 1);
                    }
                }
            }
            catch (FileNotFoundException) { }
            catch (DirectoryNotFoundException) { }
            return Parse(value);
        }

        internal static string Format(ConversationField[] order, string sender, DateTime date, string subject, string folder)
        {
            var parts = new List<string>(4);
            foreach (ConversationField field in NormalizeLayout(order))
            {
                switch (field)
                {
                    case ConversationField.Sender:
                        parts.Add(OneLine(sender, "Отправитель не указан"));
                        break;
                    case ConversationField.Received:
                        if (date != DateTime.MinValue)
                            parts.Add(date.ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture));
                        break;
                    case ConversationField.Subject:
                        parts.Add(OneLine(subject, "(Без темы)"));
                        break;
                    case ConversationField.Folder:
                        string folderName = OneLine(folder, "");
                        if (folderName.Length > 0) parts.Add(folderName);
                        break;
                }
            }
            return string.Join(" · ", parts);
        }

        private static string OneLine(string text, string fallback)
        {
            return string.IsNullOrWhiteSpace(text) ? fallback :
                text.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ').Trim();
        }
    }
}
