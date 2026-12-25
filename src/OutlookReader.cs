using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace OutlookMailTicker
{
    internal sealed class MailPreview
    {
        internal string EntryId;
        internal string StoreId;
        internal string InternetMessageId;
        internal string SearchKey;
        internal string MessageClass;
        internal ConversationMeetingStatus MeetingStatus;
        internal string FolderEntryId;
        internal string[] FolderAncestors;
        internal string FolderName;
        internal string Sender;
        internal string SenderAddress;
        internal string Recipient;
        internal string Subject;
        internal DateTime Received;
        internal int SizeBytes;
        internal TickerImportance Importance;

        internal MailPreview WithIdentity(string entryId, string storeId)
        {
            var copy = (MailPreview)MemberwiseClone();
            copy.EntryId = entryId;
            copy.StoreId = storeId;
            return copy;
        }
    }

    internal enum ConversationSubjectKind { Original, Reply, Forward }

    internal static class ConversationSubject
    {
        private static readonly char[] PrefixSeparators = { ':', '\uFF1A' };

        internal static ConversationSubjectKind Kind(string subject)
        {
            int topicStart;
            return ReadPrefix(subject ?? "", 0, out topicStart);
        }

        internal static string Topic(string subject)
        {
            if (string.IsNullOrEmpty(subject))
                return "";
            int start = SkipPrefixSpace(subject, 0);
            int next;
            while (ReadPrefix(subject, start, out next) != ConversationSubjectKind.Original)
                start = next;
            return subject.Substring(start).Trim();
        }

        private static ConversationSubjectKind ReadPrefix(string subject, int start, out int topicStart)
        {
            topicStart = start;
            int colon = subject.IndexOfAny(PrefixSeparators, start);
            if (colon < 0)
                return ConversationSubjectKind.Original;
            var prefix = new StringBuilder(colon - start);
            for (int index = start; index < colon; index++)
                if (char.GetUnicodeCategory(subject[index]) != UnicodeCategory.Format)
                    prefix.Append(subject[index]);

            switch (prefix.ToString().Trim().ToUpperInvariant())
            {
                case "FW":
                case "FWD":
                case "ПЕРЕАДР":
                case "ПЕРЕСЛ":
                    topicStart = SkipPrefixSpace(subject, colon + 1);
                    return ConversationSubjectKind.Forward;
                case "RE":
                case "ОТВ":
                case "ОТВЕТ":
                    topicStart = SkipPrefixSpace(subject, colon + 1);
                    return ConversationSubjectKind.Reply;
                default:
                    return ConversationSubjectKind.Original;
            }
        }

        private static int SkipPrefixSpace(string subject, int start)
        {
            while (start < subject.Length &&
                (char.IsWhiteSpace(subject[start]) || char.GetUnicodeCategory(subject[start]) == UnicodeCategory.Format))
                start++;
            return start;
        }
    }

    internal sealed class TickerFolder
    {
        public string StoreId;
        public string EntryId;
        public string Name;

        internal static string DisplayName(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return "";
            string trimmed = path.TrimEnd('\\');
            return trimmed.Substring(trimmed.LastIndexOf('\\') + 1);
        }
    }

    internal sealed class OutlookReadResult
    {
        private readonly MailPreview[] messages;
        private readonly Dictionary<string, string> storeRoots;
        private readonly Dictionary<Tuple<string, string>, FolderScanCoverage> folders;
        private readonly bool storesListed;
        internal readonly COMException Failure;

        internal OutlookReadResult(List<MailPreview> messages, Dictionary<string, string> storeRoots,
            Dictionary<Tuple<string, string>, FolderScanCoverage> folders, bool storesListed, COMException failure)
        {
            this.messages = messages.ToArray();
            this.storeRoots = storeRoots;
            this.folders = folders;
            this.storesListed = storesListed;
            Failure = failure;
        }

        internal bool HasMailData
        {
            get { return Failure == null || folders.Values.Any(folder => folder.MailRead); }
        }

        internal MailPreview[] MergeWith(MailPreview[] previous)
        {
            if (Failure == null || previous == null || previous.Length == 0)
                return messages;

            var freshEntries = new HashSet<Tuple<string, string>>(
                messages.Select(message => Key(message.StoreId, message.EntryId)));
            return messages.Concat(previous.Where(message =>
                !freshEntries.Contains(Key(message.StoreId, message.EntryId)) &&
                KeepPrevious(message))).ToArray();
        }

        private bool KeepPrevious(MailPreview message)
        {
            string rootId;
            if (!storeRoots.TryGetValue(message.StoreId ?? "", out rootId))
                return !storesListed;
            if (rootId == null)
                return true;

            FolderScanCoverage folder;
            if (folders.TryGetValue(Key(message.StoreId, message.FolderEntryId), out folder))
                return !folder.MailRead && !folder.Excluded;

            // A missing child is confirmed only if its closest observed ancestor listed all children.
            string[] ancestors = message.FolderAncestors;
            if (ancestors == null || ancestors.Length == 0)
                return !folders[Key(message.StoreId, rootId)].Excluded;
            for (int index = ancestors.Length - 1; index >= 0; index--)
            {
                if (folders.TryGetValue(Key(message.StoreId, ancestors[index]), out folder))
                    return !folder.ChildrenListed && !folder.Excluded;
            }
            // The previously observed root is no longer the root of this store.
            return false;
        }

        internal static Tuple<string, string> Key(string storeId, string entryId)
        {
            return Tuple.Create((storeId ?? "").ToUpperInvariant(), (entryId ?? "").ToUpperInvariant());
        }
    }

    internal sealed class FolderScanCoverage
    {
        internal bool MailRead;
        internal bool ChildrenListed;
        internal bool Excluded;
    }

    internal sealed partial class OutlookReader
    {
        private const int UserItems = 0;
        private const int SearchFolder = 2;
        private const int SentMailFolder = 5;
        private const int UnsentMessageFlag = 0x00000008;
        private const int SentByCurrentUserFlag = 0x00000020;
        private const int BatchSize = 128;
        private const int MinimumBatchRows = 8;
        private const int TableValueLimit = 255;
        private const string MessageIdAtomPunctuation = "!#$%&'*+-/=?^_`{|}~";
        private const string UnreadFilter = "@SQL=\"urn:schemas:httpmail:read\" = 0";
        private const string ImportanceFilter = " AND \"urn:schemas:httpmail:importance\" = ";
        private const string SenderNameColumn = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F";
        private const string SenderNameAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001E";
        private const string SenderSmtpColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
        private const string SenderSmtpAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D01001E";
        private const string SenderEmailColumn = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001F";
        private const string SenderEmailAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001E";
        private const string FromNameColumn = "http://schemas.microsoft.com/mapi/proptag/0x0042001F";
        private const string FromNameAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x0042001E";
        private const string FromSmtpColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F";
        private const string FromSmtpAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D02001E";
        private const string FromEmailColumn = "http://schemas.microsoft.com/mapi/proptag/0x0065001F";
        private const string FromEmailAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x0065001E";
        private const string MessageFlagsColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E070003";
        private const string InternetMessageIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x1035001F";
        private const string InternetMessageIdAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x1035001E";
        private const string SearchKeyColumn = "http://schemas.microsoft.com/mapi/proptag/0x300B0102";
        private const string RecipientColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E04001F";
        private const string SizeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E080003";
        private const string ImportanceColumn = "http://schemas.microsoft.com/mapi/proptag/0x00170003";
        private const string FolderTypeProperty = "http://schemas.microsoft.com/mapi/proptag/0x36010003";

        internal OutlookReadResult ReadLatest(TickerOptions options, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            object application = GetRunningApplication();
            if (application == null)
                return null;

            object session = null;
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                session = ((dynamic)application).GetNamespace("MAPI");
                return ReadSessionSnapshot(session, options ?? new TickerOptions(), DateTime.Now, cancellationToken);
            }
            finally
            {
                Release(session);
                Release(application);
            }
        }

        internal static OutlookReadResult ReadSessionSnapshot(object session, TickerOptions options, DateTime now,
            CancellationToken cancellationToken)
        {
            var scan = new Scan(session, options, now, cancellationToken);
            ReadAllStores(session, scan);
            cancellationToken.ThrowIfCancellationRequested();
            return new OutlookReadResult(scan.Messages, scan.StoreRoots, scan.Folders, scan.StoresListed, scan.FirstFailure);
        }

        internal static MailPreview[] ApplyFilters(MailPreview[] snapshot, TickerOptions options, DateTime now)
        {
            var senders = GetExcludedSenders(options);
            var folders = GetExcludedFolders(options);
            var ordered = (snapshot ?? new MailPreview[0])
                .Where(message => MatchesFilter(message, options, now, senders) && !IsExcluded(message, folders))
                .OrderByDescending(message => message.Received)
                .ThenBy(message => message.StoreId, StringComparer.Ordinal)
                .ThenBy(message => message.EntryId, StringComparer.Ordinal);
            return DistinctCopies(ordered).ToArray();
        }

        internal static bool HasNewUnread(MailPreview[] previous, MailPreview[] visible, DateTime scanStartedAt)
        {
            bool urgent;
            return HasNewUnread(previous, visible, scanStartedAt, out urgent);
        }

        internal static bool HasNewUnread(MailPreview[] previous, MailPreview[] visible, DateTime scanStartedAt, out bool urgent)
        {
            urgent = false;
            if (previous == null || visible == null)
                return false;

            // Outlook table times can have one-second precision. Use the start of the previous scan
            // so mail received while that scan was reading other folders remains eligible.
            DateTime cutoff = scanStartedAt.AddTicks(-(scanStartedAt.Ticks % TimeSpan.TicksPerSecond));
            MailPreview[] recent = visible.Where(message => message.Received >= cutoff).ToArray();
            if (recent.Length == 0)
                return false;

            var known = new HashSet<MailPreview>(previous);
            var arrivals = DistinctCopies(previous.Concat(recent)).Where(message => !known.Contains(message)).ToArray();
            urgent = arrivals.Any(message => message.Importance == TickerImportance.High);
            return arrivals.Length != 0;
        }

        private static IEnumerable<MailPreview> DistinctCopies(IEnumerable<MailPreview> messages)
        {
            var uniqueEntries = new List<MailPreview>();
            var entries = new HashSet<Tuple<string, string>>();
            var knownIdsByKey = new Dictionary<Tuple<string, string>, string>();
            foreach (MailPreview message in messages)
            {
                if (!entries.Add(OutlookReadResult.Key(message.StoreId, message.EntryId)))
                    continue;
                uniqueEntries.Add(message);
                if (message.SearchKey == null || message.InternetMessageId == null)
                    continue;

                var key = SearchIdentity(message);
                string knownId;
                if (!knownIdsByKey.TryGetValue(key, out knownId))
                    knownIdsByKey.Add(key, message.InternetMessageId);
                else if (knownId != message.InternetMessageId)
                    knownIdsByKey[key] = null;
            }

            var transportIdentities = new HashSet<Tuple<string, string, string>>();
            var searchKeys = new HashSet<Tuple<string, string>>();
            foreach (MailPreview message in uniqueEntries)
            {
                string transportId = message.InternetMessageId;
                if (transportId == null && message.SearchKey != null)
                {
                    var key = SearchIdentity(message);
                    if ((!knownIdsByKey.TryGetValue(key, out transportId) || transportId == null) &&
                        !searchKeys.Add(key))
                        continue;
                }
                if (transportId != null)
                {
                    var identity = TransportIdentity(message, transportId);
                    if (identity != null && !transportIdentities.Add(identity))
                        continue;
                }
                yield return message;
            }
        }

        private static Tuple<string, string, string> TransportIdentity(MailPreview message, string messageId)
        {
            // Message-ID comes from the transport header. Corroborate it with metadata that
            // a copy keeps across stores, where delivery time and reported size can differ.
            string sender = !string.IsNullOrEmpty(message.SenderAddress) ? message.SenderAddress : message.Sender;
            if (string.IsNullOrEmpty(message.Subject) && string.IsNullOrEmpty(sender))
                return null;
            return Tuple.Create(messageId, message.Subject ?? "", (sender ?? "").ToUpperInvariant());
        }

        private static Tuple<string, string> SearchIdentity(MailPreview message)
        {
            return Tuple.Create((message.StoreId ?? "").ToUpperInvariant(), message.SearchKey);
        }

        internal TickerFolder PickFolder()
        {
            object application = RequireRunningApplication();
            object session = null;
            object folder = null;
            try
            {
                session = ((dynamic)application).GetNamespace("MAPI");
                folder = ((dynamic)session).PickFolder();
                if (folder == null)
                    return null;

                string entryId = ((dynamic)folder).EntryID;
                string storeId = ((dynamic)folder).StoreID;
                if (string.IsNullOrEmpty(entryId) || string.IsNullOrEmpty(storeId))
                    throw new InvalidOperationException("Выберите отдельную папку Outlook.");

                return new TickerFolder { EntryId = entryId, StoreId = storeId, Name = ReadFolderName(folder) };
            }
            finally
            {
                Release(folder);
                Release(session);
                Release(application);
            }
        }

        internal bool Open(MailPreview message, bool maximize)
        {
            bool activated = false;
            WithItem(message, (application, item) => {
                OutlookLifecycle.AllowForeground(application);
                activated = DisplayAndActivateItem(item, maximize, application);
            });
            return activated;
        }

        internal bool Focus(MailPreview message, bool maximizeInspector)
        {
            bool activated = false;
            WithItem(message, (application, item) => activated = FocusItem(application, item, maximizeInspector));
            return activated;
        }

        internal string ReadPreview(MailPreview message, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            string text = null;
            WithItem(message, (application, item) =>
            {
                token.ThrowIfCancellationRequested();
                text = ((dynamic)item).Body;
            });
            token.ThrowIfCancellationRequested();
            return LimitPreviewText(text);
        }

        internal static string LimitPreviewText(string text)
        {
            const int maximumLength = 32000;
            if (string.IsNullOrEmpty(text) || text.Length <= maximumLength)
                return text;

            int length = char.IsHighSurrogate(text[maximumLength - 1]) ? maximumLength - 1 : maximumLength;
            return text.Substring(0, length) + "\r\n\r\nПоказана часть текста. Полное письмо можно открыть в Outlook.";
        }

        internal static bool MatchesFilter(MailPreview message, TickerOptions options, DateTime now)
        {
            return MatchesPreviewClass(message, options) && MatchesAge(message.Received, options, now) && MatchesImportance(message.Importance, options) &&
                !GetExcludedSenders(options).Contains(TickerOptions.NormalizeSenderAddress(message.SenderAddress));
        }

        private static bool MatchesFilter(MailPreview message, TickerOptions options, DateTime now,
            HashSet<string> excludedSenders)
        {
            return MatchesPreviewClass(message, options) && MatchesAge(message.Received, options, now) && MatchesImportance(message.Importance, options) &&
                !excludedSenders.Contains(message.SenderAddress);
        }

        private static bool IsExcluded(MailPreview message, Dictionary<string, HashSet<string>> folders)
        {
            HashSet<string> excluded;
            return message.StoreId != null && folders.TryGetValue(message.StoreId, out excluded) &&
                (excluded.Contains(message.FolderEntryId) ||
                 (message.FolderAncestors != null && message.FolderAncestors.Any(excluded.Contains)));
        }

        private static Dictionary<string, HashSet<string>> GetExcludedFolders(TickerOptions options)
        {
            var result = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (TickerFolder folder in options.ExcludedFolders ?? new TickerFolder[0])
            {
                if (folder == null || string.IsNullOrEmpty(folder.StoreId) || string.IsNullOrEmpty(folder.EntryId))
                    continue;

                HashSet<string> folderIds;
                if (!result.TryGetValue(folder.StoreId, out folderIds))
                {
                    folderIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    result.Add(folder.StoreId, folderIds);
                }
                folderIds.Add(folder.EntryId);
            }
            return result;
        }

        private static HashSet<string> GetExcludedSenders(TickerOptions options)
        {
            var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string value in options.ExcludedSenderAddresses ?? new string[0])
            {
                string address = TickerOptions.NormalizeSenderAddress(value);
                if (!string.IsNullOrEmpty(address))
                    addresses.Add(address);
            }
            return addresses;
        }

        private static bool MatchesImportance(TickerImportance importance, TickerOptions options)
        {
            return options.Importance == TickerImportance.Any || options.Importance == importance;
        }

        internal static bool MatchesAge(DateTime received, TickerOptions options, DateTime now)
        {
            if (options.MinAgeMinutes <= 0 && options.MaxAgeMinutes <= 0)
                return true;
            if (received == DateTime.MinValue)
                return false;

            double minutes = (now - received).TotalMinutes;
            return (options.MinAgeMinutes <= 0 || minutes >= options.MinAgeMinutes) &&
                (options.MaxAgeMinutes <= 0 || minutes <= options.MaxAgeMinutes);
        }

        private static void ReadAllStores(object session, Scan scan)
        {
            object stores = null;
            try
            {
                stores = ((dynamic)session).Stores;
                if (stores == null)
                    throw new COMException("Outlook не вернул список хранилищ.");
                int count = ((dynamic)stores).Count;
                for (int index = 1; index <= count; index++)
                {
                    scan.CancellationToken.ThrowIfCancellationRequested();
                    object store = null;
                    object root = null;
                    bool storeIdentified = false;
                    try
                    {
                        store = ((dynamic)stores)[index];
                        string storeId = store == null ? null : ((dynamic)store).StoreID;
                        if (string.IsNullOrEmpty(storeId))
                            throw new COMException("Outlook не вернул идентификатор хранилища.");
                        scan.StoreRoots[storeId] = null;
                        storeIdentified = true;

                        root = ((dynamic)store).GetRootFolder();
                        string rootId = ReadFolderId(root);
                        scan.StoreRoots[storeId] = rootId;
                        HashSet<string> excluded;
                        scan.ExcludedFolders.TryGetValue(storeId, out excluded);
                        var storeScan = new StoreScan(store, storeId, excluded);
                        ReadFolderTree(root, scan, storeScan, rootId);
                    }
                    catch (COMException error)
                    {
                        if (!storeIdentified)
                            scan.StoresListed = false;
                        scan.RecordFailure(error);
                    }
                    finally
                    {
                        Release(root);
                        Release(store);
                    }
                }
            }
            catch (COMException error)
            {
                scan.StoresListed = false;
                scan.RecordFailure(error);
            }
            finally
            {
                Release(stores);
            }
        }

        private static string ReadFolderId(object folder)
        {
            string folderId = folder == null ? null : ((dynamic)folder).EntryID;
            if (string.IsNullOrEmpty(folderId))
                throw new COMException("Outlook не вернул идентификатор папки.");
            return folderId;
        }

        private static void ReadFolderTree(object folder, Scan scan, StoreScan store, string folderId)
        {
            scan.CancellationToken.ThrowIfCancellationRequested();
            var coverage = new FolderScanCoverage
            {
                Excluded = store.Excluded != null && store.Excluded.Contains(folderId)
            };
            scan.Folders[OutlookReadResult.Key(store.Id, folderId)] = coverage;
            if (coverage.Excluded)
                return;

            store.FolderAncestors.Add(folderId);
            object folders = null;
            try
            {
                coverage.MailRead = ReadFolderSafely(folder, scan, store, folderId);
                folders = ((dynamic)folder).Folders;
                if (folders == null)
                    throw new COMException("Outlook не вернул список вложенных папок.");
                int count = ((dynamic)folders).Count;
                bool childrenListed = true;
                for (int index = 1; index <= count; index++)
                {
                    scan.CancellationToken.ThrowIfCancellationRequested();
                    object child = null;
                    try
                    {
                        child = ((dynamic)folders)[index];
                        ReadFolderTree(child, scan, store, ReadFolderId(child));
                    }
                    catch (COMException error)
                    {
                        childrenListed = false;
                        scan.RecordFailure(error);
                    }
                    finally
                    {
                        Release(child);
                    }
                }
                coverage.ChildrenListed = childrenListed;
            }
            catch (COMException error)
            {
                scan.RecordFailure(error);
            }
            finally
            {
                Release(folders);
                store.FolderAncestors.RemoveAt(store.FolderAncestors.Count - 1);
            }
        }

        private static bool ReadFolderSafely(object folder, Scan scan, StoreScan store, string folderId)
        {
            int start = scan.Messages.Count;
            try
            {
                int? unreadCount = ReadUnreadCount(folder);
                if (unreadCount != 0 && !IsSearchFolder(folder, store, folderId))
                    ReadFolder(folder, scan, store, folderId, unreadCount);
                return true;
            }
            catch (COMException error)
            {
                scan.Messages.RemoveRange(start, scan.Messages.Count - start);
                scan.RecordFailure(error);
                return false;
            }
        }

        private static bool IsSearchFolder(object folder, StoreScan store, string folderId)
        {
            object accessor = null;
            try
            {
                accessor = ((dynamic)folder).PropertyAccessor;
                object kind = ((dynamic)accessor).GetProperty(FolderTypeProperty);
                if (kind is int)
                    return (int)kind == SearchFolder;
            }
            catch (COMException)
            {
                // Some stores omit PR_FOLDER_TYPE on otherwise accessible folders.
            }
            finally
            {
                Release(accessor);
            }
            return store.IsKnownSearchFolder(folderId);
        }

        private static void ReadFolder(object folder, Scan scan, StoreScan store, string folderId, int? unreadCount)
        {
            object table = null;
            object columns = null;
            try
            {
                TickerImportance fallbackImportance;
                try
                {
                    table = ReadTable(folder, scan.Options.Importance, out fallbackImportance);
                }
                catch (COMException error)
                {
                    if (!CanSkipUnsupportedFolder(folder, error, store.FolderAncestors.Count == 1))
                        throw;
                    return;
                }
                if (((dynamic)table).EndOfTable)
                    return;

                columns = ((dynamic)table).Columns;
                string[] names = ConfigureColumns(columns);
                bool sortedByReceiveTime = scan.Options.MaxAgeMinutes > 0 &&
                    names[(int)MailColumn.Received] != null && TrySortByReceiveTime(table);
                var folderRead = new FolderRead(scan, store, folderId, ReadFolderName(folder),
                    fallbackImportance, sortedByReceiveTime);

                if (store.TryBatchReads && (unreadCount == null || unreadCount >= MinimumBatchRows))
                {
                    if (TryReadBatches(table, columns, names, folderRead))
                        return;
                    store.TryBatchReads = false;
                }

                while (!((dynamic)table).EndOfTable)
                {
                    scan.CancellationToken.ThrowIfCancellationRequested();
                    object row = ((dynamic)table).GetNextRow();
                    try
                    {
                        if (row == null || !folderRead.Read(new MailRow(names, row)))
                            break;
                    }
                    finally
                    {
                        Release(row);
                    }
                }
            }
            finally
            {
                Release(columns);
                Release(table);
            }
        }

        private static string[] ConfigureColumns(object columns)
        {
            // Keep the names in MailColumn order. The first three are default Outlook columns.
            return new[]
            {
                "EntryID", "Subject", "MessageClass",
                AddOptionalColumn(columns, "ReceivedTime"),
                AddTextColumn(columns, SenderNameColumn, SenderNameAnsiColumn),
                AddOptionalColumn(columns, RecipientColumn),
                AddOptionalColumn(columns, SizeColumn),
                AddOptionalColumn(columns, ImportanceColumn),
                AddTextColumn(columns, FromNameColumn, FromNameAnsiColumn),
                AddTextColumn(columns, FromSmtpColumn, FromSmtpAnsiColumn),
                AddTextColumn(columns, FromEmailColumn, FromEmailAnsiColumn),
                AddTextColumn(columns, SenderSmtpColumn, SenderSmtpAnsiColumn),
                AddTextColumn(columns, SenderEmailColumn, SenderEmailAnsiColumn),
                AddTextColumn(columns, InternetMessageIdColumn, InternetMessageIdAnsiColumn),
                AddOptionalColumn(columns, SearchKeyColumn),
                AddOptionalColumn(columns, MessageFlagsColumn)
            };
        }

        private static string AddOptionalColumn(object columns, string name)
        {
            return TryAddColumn(columns, name) ? name : null;
        }

        private static bool TryReadBatches(object table, object columns, string[] names, FolderRead folder)
        {
            int count;
            int[] indexes = GetColumnIndexes(columns, names, out count);
            if (indexes == null)
                return false;

            int start = folder.Scan.Messages.Count;
            while (!((dynamic)table).EndOfTable)
            {
                folder.Scan.CancellationToken.ThrowIfCancellationRequested();
                Array cells = TryGetArray(table);
                // Outlook returns columns in the first dimension and rows in the second.
                if (cells == null || cells.Rank != 2 || cells.GetLength(0) != count || cells.GetLength(1) == 0)
                {
                    folder.Scan.Messages.RemoveRange(start, folder.Scan.Messages.Count - start);
                    ((dynamic)table).MoveToStart();
                    return false;
                }

                for (int row = cells.GetLowerBound(1); row <= cells.GetUpperBound(1); row++)
                {
                    folder.Scan.CancellationToken.ThrowIfCancellationRequested();
                    if (!folder.Read(new MailRow(indexes, cells, row)))
                        return true;
                }
            }
            return true;
        }

        private static int[] GetColumnIndexes(object columns, string[] names, out int count)
        {
            count = 0;
            var positions = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            try
            {
                count = ((dynamic)columns).Count;
                for (int index = 0; index < count; index++)
                {
                    object column = null;
                    try
                    {
                        column = ((dynamic)columns)[index + 1];
                        string name = ((dynamic)column).Name;
                        if (!string.IsNullOrEmpty(name))
                            positions[name] = index;
                    }
                    finally
                    {
                        Release(column);
                    }
                }
            }
            catch (Exception error)
            {
                if (!(error is COMException) && !(error is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException))
                    throw;
                return null;
            }

            var indexes = new int[names.Length];
            for (int index = 0; index < names.Length; index++)
            {
                string name = names[index];
                if (name == null)
                    indexes[index] = -1;
                else if (!positions.TryGetValue(name, out indexes[index]))
                    return null;
            }
            return indexes;
        }

        private static Array TryGetArray(object table)
        {
            try
            {
                return ((dynamic)table).GetArray(BatchSize) as Array;
            }
            catch (Exception error)
            {
                if (!(error is COMException) && !(error is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException))
                    throw;
                return null;
            }
        }

        private static string NormalizeInternetMessageId(string value)
        {
            // Outlook Table values may be truncated by the provider at 255 bytes.
            if (string.IsNullOrEmpty(value) || value.Length >= TableValueLimit)
                return null;

            string id = value.Trim(' ', '\t');
            if (id.Length > 2 && id[0] == '<' && id[id.Length - 1] == '>')
                id = id.Substring(1, id.Length - 2);

            int separator = id.IndexOf('@');
            int domainStart = separator + 1;
            if (separator <= 0 || !IsMessageIdDotAtom(id, 0, separator) ||
                (!IsMessageIdDotAtom(id, domainStart, id.Length) && !IsMessageIdDomainLiteral(id, domainStart)))
                return null;
            return id;
        }

        private static bool IsMessageIdDotAtom(string id, int start, int end)
        {
            bool needsCharacter = true;
            for (int i = start; i < end; i++)
            {
                char character = id[i];
                if (character == '.')
                {
                    if (needsCharacter)
                        return false;
                    needsCharacter = true;
                    continue;
                }

                if (!(character >= 'A' && character <= 'Z') &&
                    !(character >= 'a' && character <= 'z') &&
                    !(character >= '0' && character <= '9') &&
                    MessageIdAtomPunctuation.IndexOf(character) < 0)
                    return false;
                needsCharacter = false;
            }
            return !needsCharacter;
        }

        private static bool IsMessageIdDomainLiteral(string id, int start)
        {
            if (id.Length - start < 3 || id[start] != '[' || id[id.Length - 1] != ']')
                return false;
            for (int i = start + 1; i < id.Length - 1; i++)
            {
                char character = id[i];
                if (!(character >= '!' && character <= 'Z') && !(character >= '^' && character <= '~'))
                    return false;
            }
            return true;
        }

        private static string ReadSearchKey(byte[] bytes)
        {
            return bytes != null && bytes.Length < TableValueLimit && bytes.Any(value => value != 0)
                ? Convert.ToBase64String(bytes) : null;
        }

        private static bool TrySortByReceiveTime(object table)
        {
            try
            {
                ((dynamic)table).Sort("ReceivedTime", true);
                return true;
            }
            catch (COMException)
            {
                return false;
            }
        }

        private static int? ReadUnreadCount(object folder)
        {
            try
            {
                return ((dynamic)folder).UnReadItemCount;
            }
            catch (COMException)
            {
                return null;
            }
        }

        private static object ReadTable(object folder, TickerImportance importance, out TickerImportance fallbackImportance)
        {
            string filterValue = importance == TickerImportance.High ? "2" :
                importance == TickerImportance.Low ? "0" : null;
            if (filterValue != null)
            {
                try
                {
                    object filtered = ((dynamic)folder).GetTable(UnreadFilter + ImportanceFilter + filterValue, UserItems);
                    fallbackImportance = importance;
                    return filtered;
                }
                catch (COMException)
                {
                    // Providers that reject the combined restriction are filtered row by row.
                }
            }
            fallbackImportance = TickerImportance.Normal;
            return ((dynamic)folder).GetTable(UnreadFilter, UserItems);
        }

        private static bool IsClass(string messageClass, string prefix)
        {
            return messageClass != null &&
                (messageClass.Equals(prefix, StringComparison.OrdinalIgnoreCase) ||
                 messageClass.StartsWith(prefix + ".", StringComparison.OrdinalIgnoreCase));
        }

        private static bool IsMailClass(string messageClass)
        {
            return IsClass(messageClass, "IPM.Note");
        }

        private static bool IsTickerClass(string messageClass, TickerOptions options)
        {
            // Update invitations use Meeting.Request as well. Never include calendar appointments,
            // attendee replies or arbitrary non-mail items.
            return IsMailClass(messageClass) ||
                (options.IncludeMeetingInvitations &&
                    (IsClass(messageClass, "IPM.Schedule.Meeting.Request") ||
                     IsClass(messageClass, "IPM.Schedule.Meeting.Canceled")));
        }

        private static bool MatchesPreviewClass(MailPreview message, TickerOptions options)
        {
            // Synthetic/demo previews and legacy in-memory previews have no class.
            // Live rows always pass IsTickerClass before entering the snapshot.
            return message.MessageClass == null || IsTickerClass(message.MessageClass, options);
        }

        private static TickerImportance ReadImportance(object value, TickerImportance fallback)
        {
            if (value is int)
            {
                if ((int)value == 2)
                    return TickerImportance.High;
                if ((int)value == 0)
                    return TickerImportance.Low;
                if ((int)value == 1)
                    return TickerImportance.Normal;
            }
            return fallback;
        }

        private static string ReadFolderName(object folder)
        {
            try
            {
                string path = ((dynamic)folder).FolderPath;
                if (!string.IsNullOrEmpty(path))
                    return path;
            }
            catch (COMException)
            {
                // Outlook may expose just the folder's display name for some providers.
            }

            try
            {
                return ((dynamic)folder).Name;
            }
            catch (COMException)
            {
                return string.Empty;
            }
        }

        private static void WithItem(MailPreview message, Action<object, object> action)
        {
            object application = RequireRunningApplication();
            object session = null;
            object item = null;
            try
            {
                session = ((dynamic)application).GetNamespace("MAPI");
                item = ResolveOutlookItem(session, message.EntryId, message.StoreId);
                if (item == null)
                    throw new InvalidOperationException("Outlook не нашёл письмо. Возможно, его переместили или удалили.");

                action(application, item);
            }
            finally
            {
                Release(item);
                Release(session);
                Release(application);
            }
        }

        private static bool FocusItem(object application, object item, bool maximizeInspector)
        {
            object folder = null;
            object explorer = null;
            try
            {
                OutlookLifecycle.AllowForeground(application);
                folder = ((dynamic)item).Parent;
                explorer = ((dynamic)application).ActiveExplorer();
                if (explorer == null)
                {
                    explorer = ((dynamic)folder).GetExplorer();
                    ((dynamic)explorer).Display();
                }
                else
                {
                    ((dynamic)explorer).CurrentFolder = (dynamic)folder;
                }

                ((dynamic)explorer).ClearSelection();
                ((dynamic)explorer).AddToSelection((dynamic)item);
                return RestoreAndActivate(explorer);
            }
            catch (COMException)
            {
                // Filtered views, collapsed groups and edits may prevent selection.
            }
            finally
            {
                Release(explorer);
                Release(folder);
            }

            return DisplayAndActivateItem(item, maximizeInspector, application);
        }

        // Display(false) alone does not activate the newly opened Inspector.
        // Use only the exact Inspector; never search for an arbitrary Outlook frame.
        internal static bool DisplayAndActivateItem(object item, bool maximize = false, object application = null)
        {
            object inspector=null;
            try{
                ((dynamic)item).Display(false);
                inspector=((dynamic)item).GetInspector;
                if(inspector==null)throw new InvalidOperationException("Outlook не вернул окно письма.");
                // Display can create the window after the first permission request.
                OutlookLifecycle.AllowForeground(application);
                return RestoreAndActivate(inspector, maximize);
            }
            finally{Release(inspector);}
        }

        internal static bool RestoreAndActivate(object window, bool maximize = false)
        {
            IntPtr root = ExactWindow(window);
            int state = ((dynamic)window).WindowState;
            if (maximize && state != 0)
                ((dynamic)window).WindowState = 0;
            else if (state == 1)
                ((dynamic)window).WindowState = RestoreToMaximized(root) ? 0 : 2;
            ((dynamic)window).Activate();
            // The COM activation is the fallback on Outlook versions without IOleWindow.
            // If available, verify foreground and request it only for this exact window.
            if (root == IntPtr.Zero) root = ExactWindow(window);
            if (root == IntPtr.Zero) return true;
            if (GetForegroundWindow() == root) return true;
            if (IsWindow(root) && IsWindowEnabled(root)) SetForegroundWindow(root);
            return GetForegroundWindow() == root;
        }

        [ComImport, Guid("00000114-0000-0000-C000-000000000046"),
            InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IOleWindow
        {
            [PreserveSig] int GetWindow(out IntPtr handle);
            [PreserveSig] int ContextSensitiveHelp([MarshalAs(UnmanagedType.Bool)] bool enterMode);
        }

        private static IntPtr ExactWindow(object window)
        {
            if (!Marshal.IsComObject(window)) return IntPtr.Zero;
            try
            {
                var ole = window as IOleWindow;
                IntPtr handle;
                if (ole != null && ole.GetWindow(out handle) == 0 && handle != IntPtr.Zero)
                {
                    IntPtr root = GetAncestor(handle, 2);
                    if (IsWindow(root)) return root;
                }
            }
            catch (COMException) { }
            catch (InvalidCastException) { }
            return IntPtr.Zero;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WindowPlacement
        {
            internal int Length, Flags, ShowCommand;
            internal System.Drawing.Point MinPosition, MaxPosition;
            internal System.Drawing.Rectangle NormalPosition;
        }

        private static bool RestoreToMaximized(IntPtr handle)
        {
            if (handle == IntPtr.Zero) return false;
            var placement = new WindowPlacement { Length = Marshal.SizeOf(typeof(WindowPlacement)) };
            return GetWindowPlacement(handle, ref placement) && (placement.Flags & 2) != 0;
        }

        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr handle, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr handle);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr handle);
        [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr handle);
        [DllImport("user32.dll")] private static extern bool GetWindowPlacement(IntPtr handle, ref WindowPlacement placement);

        private static object ReadOptionalValue(object row, string propertyName)
        {
            try
            {
                return ((dynamic)row)[propertyName];
            }
            catch (COMException)
            {
                return null;
            }
            catch (ArgumentException error)
            {
                if (!IsRejectedOutlookArgument(error))
                    throw;
                return null;
            }
        }

        private static string AddTextColumn(object columns, string unicodeName, string ansiName)
        {
            if (TryAddColumn(columns, unicodeName))
                return unicodeName;
            return TryAddColumn(columns, ansiName) ? ansiName : null;
        }

        private static string NormalizeDisplayName(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return null;
            value = value.Trim();
            return string.Equals(value, "Unknown", StringComparison.OrdinalIgnoreCase) ? null : value;
        }

        private static bool TryAddColumn(object columns, string name)
        {
            try
            {
                AddColumn(columns, name);
                return true;
            }
            catch (COMException)
            {
                return false;
            }
            catch (ArgumentException error)
            {
                if (!IsRejectedOutlookArgument(error))
                    throw;
                return false;
            }
        }

        private static void AddColumn(object columns, string name)
        {
            object column = ((dynamic)columns).Add(name);
            Release(column);
        }

        private static object RequireRunningApplication()
        {
            object application = GetRunningApplication();
            if (application == null)
                throw new InvalidOperationException("Откройте классический Outlook.");
            return application;
        }

        internal static object GetRunningApplication()
        {
            try
            {
                return Marshal.GetActiveObject("Outlook.Application");
            }
            catch (COMException error)
            {
                const int unavailable = unchecked((int)0x800401E3);
                const int classNotRegistered = unchecked((int)0x80040154);
                const int invalidClassString = unchecked((int)0x800401F3);
                if (error.ErrorCode == unavailable || error.ErrorCode == classNotRegistered ||
                    error.ErrorCode == invalidClassString)
                    return null;

                throw;
            }
        }

        private static bool CanSkipUnsupportedFolder(object folder, COMException error, bool storeRoot)
        {
            const int notFound = unchecked((int)0x8004010F);
            const int notSupported = unchecked((int)0x80040102);
            if (storeRoot && (error.ErrorCode == notFound || error.ErrorCode == notSupported))
                return true;
            if (error.ErrorCode != notSupported)
                return false;

            // Some non-mail folders reject the unread-mail filter. A refusal from a mail
            // folder, or an unknown provider, cannot confirm that its prior mail is gone.
            try
            {
                var type = (OutlookItemType)(int)((dynamic)folder).DefaultItemType;
                switch (type)
                {
                    case OutlookItemType.Appointment:
                    case OutlookItemType.Contact:
                    case OutlookItemType.Task:
                    case OutlookItemType.Journal:
                    case OutlookItemType.Note:
                    case OutlookItemType.DistributionList:
                        return true;
                    default:
                        return false;
                }
            }
            catch (Exception lookupError)
            {
                if (!(lookupError is COMException) && !(lookupError is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException))
                    throw;
                return false;
            }
        }

        internal static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }

        private static Dictionary<string, string> ReadAccountNames(object session)
        {
            var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            object accounts = null;
            try
            {
                accounts = ((dynamic)session).Accounts;
                int count = ((dynamic)accounts).Count;
                for (int index = 1; index <= count; index++)
                {
                    object account = null;
                    object store = null;
                    try
                    {
                        account = ((dynamic)accounts)[index];
                        store = ((dynamic)account).DeliveryStore;
                        if (store == null)
                            continue;

                        string storeId = ((dynamic)store).StoreID;
                        if (string.IsNullOrEmpty(storeId))
                            continue;
                        if (names.ContainsKey(storeId))
                        {
                            names[storeId] = null;
                            continue;
                        }
                        string name = ((dynamic)account).DisplayName;
                        names.Add(storeId, string.IsNullOrWhiteSpace(name) ? null : name.Trim());
                    }
                    finally
                    {
                        Release(store);
                        Release(account);
                    }
                }
            }
            catch (COMException)
            {
                // An incomplete list cannot establish that an account is unique for its store.
                names.Clear();
            }
            finally
            {
                Release(accounts);
            }
            return names;
        }

        private enum OutlookItemType
        {
            Appointment = 1,
            Contact = 2,
            Task = 3,
            Journal = 4,
            Note = 5,
            DistributionList = 7
        }

        private enum MailColumn
        {
            EntryId, Subject, MessageClass, Received, Sender, Recipient, Size, Importance,
            FromName, FromSmtp, FromEmail, SenderSmtp, SenderEmail, MessageId, SearchKey, Flags
        }

        private struct MailRow
        {
            private readonly string[] names;
            private readonly object item;
            private readonly int[] indexes;
            private readonly Array cells;
            private readonly int row;

            internal MailRow(string[] names, object item) : this()
            {
                this.names = names;
                this.item = item;
            }

            internal MailRow(int[] indexes, Array cells, int row) : this()
            {
                this.indexes = indexes;
                this.cells = cells;
                this.row = row;
            }

            internal object Read(MailColumn column, bool required = false)
            {
                int index = (int)column;
                if (cells != null)
                {
                    int offset = indexes[index];
                    return offset < 0 ? null : cells.GetValue(cells.GetLowerBound(0) + offset, row);
                }

                string name = names[index];
                if (name == null)
                    return null;
                return required ? ((dynamic)item)[name] : ReadOptionalValue(item, name);
            }
        }

        private sealed class FolderRead
        {
            internal readonly Scan Scan;
            private readonly StoreScan store;
            private readonly string folderId;
            private readonly string folderName;
            private readonly string[] folderAncestors;
            private readonly TickerImportance fallbackImportance;
            private readonly bool sortedByReceiveTime;

            internal FolderRead(Scan scan, StoreScan store, string folderId, string folderName,
                TickerImportance fallbackImportance, bool sortedByReceiveTime)
            {
                Scan = scan;
                this.store = store;
                this.folderId = folderId;
                this.folderName = folderName;
                folderAncestors = store.FolderAncestors.ToArray();
                this.fallbackImportance = fallbackImportance;
                this.sortedByReceiveTime = sortedByReceiveTime;
            }

            internal bool Read(MailRow row)
            {
                DateTime received = row.Read(MailColumn.Received) as DateTime? ?? DateTime.MinValue;
                int maxAge = Scan.Options.MaxAgeMinutes;
                if (maxAge > 0)
                {
                    if (received == DateTime.MinValue)
                        return true;
                    if ((Scan.Now - received).TotalMinutes > maxAge)
                        return !sortedByReceiveTime;
                }

                // Younger messages can enter the display range while a folder is unavailable.
                string messageClass = row.Read(MailColumn.MessageClass, true) as string;
                if (!IsTickerClass(messageClass, Scan.Options))
                    return true;

                string entryId = row.Read(MailColumn.EntryId, true) as string;
                TickerImportance importance = ReadImportance(row.Read(MailColumn.Importance), fallbackImportance);
                if (string.IsNullOrEmpty(entryId) || !MatchesImportance(importance, Scan.Options))
                    return true;

                // Keep SMTP metadata even when there are no active sender exclusions.
                string address = Scan.NormalizeAddress(row.Read(MailColumn.SenderSmtp) as string) ??
                    Scan.NormalizeAddress(row.Read(MailColumn.SenderEmail) as string) ??
                    Scan.NormalizeAddress(row.Read(MailColumn.FromSmtp) as string) ??
                    Scan.NormalizeAddress(row.Read(MailColumn.FromEmail) as string);
                if (Scan.ExcludedSenders.Contains(address))
                    return true;

                int flags = row.Read(MailColumn.Flags) as int? ?? 0;
                bool unsent = (flags & UnsentMessageFlag) != 0;
                string sender = NormalizeDisplayName(row.Read(MailColumn.Sender) as string) ??
                    NormalizeDisplayName(row.Read(MailColumn.FromName) as string) ?? address;
                if (sender == null && unsent)
                    sender = Scan.AccountName(store.Id) ?? "Черновик";
                else if (sender == null && (flags & SentByCurrentUserFlag) != 0 &&
                    store.IsDefaultSentFolder(folderId))
                    sender = Scan.AccountName(store.Id);

                Scan.Messages.Add(new MailPreview
                {
                    EntryId = entryId,
                    StoreId = store.Id,
                    MessageClass = messageClass,
                    MeetingStatus = ConversationMeeting.Classify(messageClass),
                    InternetMessageId = unsent ? null : NormalizeInternetMessageId(row.Read(MailColumn.MessageId) as string),
                    SearchKey = unsent || string.IsNullOrEmpty(store.Id) ? null : ReadSearchKey(row.Read(MailColumn.SearchKey) as byte[]),
                    FolderEntryId = folderId,
                    FolderAncestors = folderAncestors,
                    FolderName = folderName,
                    Received = received,
                    Subject = row.Read(MailColumn.Subject) as string ?? string.Empty,
                    Sender = sender ?? string.Empty,
                    SenderAddress = address ?? string.Empty,
                    Recipient = row.Read(MailColumn.Recipient) as string ?? string.Empty,
                    SizeBytes = Math.Max(0, row.Read(MailColumn.Size) as int? ?? 0),
                    Importance = importance
                });
                return true;
            }
        }

        private sealed class StoreScan
        {
            private readonly object store;
            private bool checkedSentFolder;
            private string sentFolderId;
            private HashSet<string> searchFolderIds;
            internal readonly string Id;
            internal readonly HashSet<string> Excluded;
            internal readonly List<string> FolderAncestors = new List<string>();
            internal bool TryBatchReads = true;

            internal StoreScan(object store, string id, HashSet<string> excluded)
            {
                this.store = store;
                Id = id;
                Excluded = excluded;
            }

            internal bool IsDefaultSentFolder(string folderId)
            {
                if (!checkedSentFolder)
                {
                    checkedSentFolder = true;
                    object folder = null;
                    try
                    {
                        folder = ((dynamic)store).GetDefaultFolder(SentMailFolder);
                        if (folder != null)
                            sentFolderId = ((dynamic)folder).EntryID;
                    }
                    catch (COMException)
                    {
                        // This store may not expose a default Sent Items folder.
                    }
                    finally
                    {
                        Release(folder);
                    }
                }
                return sentFolderId != null && string.Equals(sentFolderId, folderId, StringComparison.OrdinalIgnoreCase);
            }

            internal bool IsKnownSearchFolder(string folderId)
            {
                if (searchFolderIds == null)
                {
                    searchFolderIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    object folders = null;
                    try
                    {
                        folders = ((dynamic)store).GetSearchFolders();
                        if (folders != null)
                        {
                            int count = ((dynamic)folders).Count;
                            for (int index = 1; index <= count; index++)
                            {
                                object folder = null;
                                try
                                {
                                    folder = ((dynamic)folders)[index];
                                    if (folder != null)
                                        searchFolderIds.Add((string)((dynamic)folder).EntryID);
                                }
                                finally
                                {
                                    Release(folder);
                                }
                            }
                        }
                    }
                    catch (COMException)
                    {
                        // Keep any search folder identities made available by the store.
                    }
                    finally
                    {
                        Release(folders);
                    }
                }
                return searchFolderIds.Contains(folderId);
            }
        }

        private sealed class Scan
        {
            private readonly object session;
            private Dictionary<string, string> accountNames;
            private readonly Dictionary<string, string> addresses =
                new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            internal readonly TickerOptions Options;
            internal readonly DateTime Now;
            internal readonly CancellationToken CancellationToken;
            internal readonly List<MailPreview> Messages = new List<MailPreview>();
            internal readonly HashSet<string> ExcludedSenders;
            internal readonly Dictionary<string, HashSet<string>> ExcludedFolders;
            internal readonly Dictionary<string, string> StoreRoots = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<Tuple<string, string>, FolderScanCoverage> Folders =
                new Dictionary<Tuple<string, string>, FolderScanCoverage>();
            internal bool StoresListed = true;
            internal COMException FirstFailure;

            internal Scan(object session, TickerOptions options, DateTime now, CancellationToken cancellationToken)
            {
                this.session = session;
                Options = options;
                Now = now;
                CancellationToken = cancellationToken;
                ExcludedSenders = GetExcludedSenders(options);
                ExcludedFolders = GetExcludedFolders(options);
            }

            internal string NormalizeAddress(string rawAddress)
            {
                if (string.IsNullOrWhiteSpace(rawAddress))
                    return null;

                string normalized;
                if (!addresses.TryGetValue(rawAddress, out normalized))
                {
                    normalized = TickerOptions.NormalizeSenderAddress(rawAddress);
                    addresses.Add(rawAddress, normalized);
                }
                return normalized;
            }

            internal string AccountName(string storeId)
            {
                if (string.IsNullOrEmpty(storeId))
                    return null;
                if (accountNames == null)
                    accountNames = ReadAccountNames(session);
                string name;
                return accountNames.TryGetValue(storeId, out name) ? name : null;
            }

            internal void RecordFailure(COMException error)
            {
                if (FirstFailure == null)
                    FirstFailure = error;
            }
        }
    }
}

