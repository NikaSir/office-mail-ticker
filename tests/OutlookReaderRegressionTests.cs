using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using OutlookMailTicker;

internal static class OutlookReaderRegressionTests
{
    private const int UnspecifiedFailure = unchecked((int)0x80004005);
    private const int MapiNoSupport = unchecked((int)0x80040102);
    private static readonly DateTime Now = new DateTime(2026, 12, 8, 12, 0, 0);

    internal static void RunAll()
    {
        YoungerMailEntersRangeDuringReadFailure();
        Console.WriteLine("PASS Outlook table and age filtering after a partial read");
        BatchAndRowReadsAgree();
        Console.WriteLine("PASS Outlook batches and row fallback yield the same mail");
        MeetingInvitationsRespectFilters();
        Console.WriteLine("PASS unread meeting invitations, updates, cancellations and opt-out");
        MessageIdNeedsCorroboration();
        Console.WriteLine("PASS Outlook copies and conflicting transport identifiers");
        UnavailableMailTablesPreserveLastSnapshot();
        Console.WriteLine("PASS Outlook retains cached mail after a provider rejects the table");
    }

    private static void YoungerMailEntersRangeDuringReadFailure()
    {
        var options = new TickerOptions { MinAgeMinutes = 5, MaxAgeMinutes = 10 };
        var table = new Table(false, Mail("old", 15), Mail("young", 2), Mail("current", 7));
        OutlookReadResult first = Scan(new Folder("inbox", table), options);
        Require(first.Failure == null, "The initial folder read must succeed");
        MailPreview[] snapshot = first.MergeWith(null);
        RequireIds(snapshot, "young", "current");
        RequireIds(OutlookReader.ApplyFilters(snapshot, options, Now), "current");
        RequireIds(OutlookReader.ApplyFilters(snapshot, options, Now.AddMinutes(3)), "young", "current");

        OutlookReadResult partial = Scan(new Folder("inbox", null, UnspecifiedFailure), options);
        Require(partial.Failure != null, "The unavailable folder must be reported");
        MailPreview[] cached = partial.MergeWith(snapshot);
        RequireIds(OutlookReader.ApplyFilters(cached, options, Now.AddMinutes(4)), "young");
        RequireIds(OutlookReader.ApplyFilters(cached, options, Now.AddMinutes(9)));
    }

    private static void BatchAndRowReadsAgree()
    {
        Row[] payload = Enumerable.Range(1, 8).Select(index => Mail("mail-" + index, index)).ToArray();
        var batch = new Table(false, payload);
        var fallback = new Table(true, payload);
        var options = new TickerOptions { ExcludedSenderAddresses = new[] { "hidden@example.test" } };
        payload[2].Values["http://schemas.microsoft.com/mapi/proptag/0x5D01001F"] = "hidden@example.test";
        payload[3].Values["MessageClass"] = "IPM.Appointment";
        OutlookReadResult batchResult = Scan(new Folder("inbox", batch), options);
        OutlookReadResult fallbackResult = Scan(new Folder("inbox", fallback), options);
        Require(batchResult.Failure == null && fallbackResult.Failure == null, "Both read paths must succeed");
        Require(batch.BatchCalls == 1 && batch.RowCalls == 0, "The first table must be read as a batch");
        Require(fallback.BatchCalls == 1 && fallback.RowCalls == 8 && fallback.Rewinds == 1,
            "The second table must rewind before reading every row");
        MailPreview[] batchMail = OutlookReader.ApplyFilters(batchResult.MergeWith(null), options, Now);
        MailPreview[] fallbackMail = OutlookReader.ApplyFilters(fallbackResult.MergeWith(null), options, Now);
        RequireIds(batchMail, "mail-1", "mail-2", "mail-5", "mail-6", "mail-7", "mail-8");
        MailPreview first = batchMail[0];
        Require(first.Subject == "Subject mail-1" && first.Sender == "Sender name" &&
            first.SenderAddress == "sender@example.test" && first.Recipient == "First; Second" &&
            first.Importance == TickerImportance.High && first.SizeBytes == 1024 &&
            first.Received == Now.AddMinutes(-1) && first.InternetMessageId == "mail-1@example.test" &&
            first.SearchKey == Convert.ToBase64String(new byte[] { 1, 1 }),
            "The batch must decode the expected Outlook metadata");
        Require(batchMail.Select(Metadata).SequenceEqual(fallbackMail.Select(Metadata)),
            "Batch and row snapshots must have the same decoded fields, in the same order");
    }

    private static void MeetingInvitationsRespectFilters()
    {
        Row[] rows = Enumerable.Range(1, 8).Select(i => Mail("meeting-" + i, i)).ToArray();
        string[] classes = { "IPM.Note", "IPM.Schedule.Meeting.Request",
            "ipm.schedule.meeting.request.Custom", "IPM.Schedule.Meeting.Canceled",
            "IPM.Appointment", "IPM.Schedule.Meeting.Resp.Pos",
            "IPM.Schedule.Meeting.RequestFake", "IPM.Schedule.Meeting.Request" };
        for (int i = 0; i < rows.Length; i++) rows[i].Values["MessageClass"] = classes[i];
        rows[7].Values["http://schemas.microsoft.com/mapi/proptag/0x5D01001F"] = "hidden@example.test";
        var options = new TickerOptions { ExcludedSenderAddresses = new[] { "hidden@example.test" } };
        foreach (bool fallback in new[] { false, true })
        {
            MailPreview[] snapshot = Scan(new Folder("inbox", new Table(fallback, rows)), options).MergeWith(null);
            RequireIds(snapshot, "meeting-1", "meeting-2", "meeting-3", "meeting-4");
            RequireIds(OutlookReader.ApplyFilters(snapshot, options, Now), "meeting-1", "meeting-2", "meeting-3", "meeting-4");
            Require(snapshot.Single(m => m.EntryId == "meeting-4").MeetingStatus == ConversationMeetingStatus.Canceled,
                "Cancellation must retain its meeting status");
            var disabled = options.Copy(); disabled.IncludeMeetingInvitations = false;
            RequireIds(OutlookReader.ApplyFilters(snapshot, disabled, Now), "meeting-1");
            RequireIds(Scan(new Folder("inbox", new Table(fallback, rows)), disabled).MergeWith(null), "meeting-1");
        }
    }

    private static void MessageIdNeedsCorroboration()
    {
        var original = Preview("inbox", "original", "Daily digest", "sender@example.test");
        var copy = Preview("archive", "copy", "Daily digest", "sender@example.test");
        copy.Received = Now.AddMinutes(-1);
        copy.SizeBytes = 512;
        var newSubject = Preview("other", "subject", "Different subject", "sender@example.test");
        var newSender = Preview("other", "sender", "Daily digest", "other@example.test");
        var unknown = Preview("other", "unknown", "", "");
        var unknownCopy = Preview("archive", "unknown-copy", "", "");
        var searchCopy = Preview("inbox", "search", "Daily digest", "sender@example.test");
        original.SearchKey = searchCopy.SearchKey = "search-key";
        searchCopy.InternetMessageId = null;
        searchCopy.Received = Now.AddMinutes(-1);
        var snapshot = new[] { copy, original, newSubject, newSender, unknown, unknownCopy, searchCopy };
        RequireIds(OutlookReader.ApplyFilters(snapshot, new TickerOptions(), Now),
            "original", "subject", "sender", "unknown", "unknown-copy");
    }

    private static void UnavailableMailTablesPreserveLastSnapshot()
    {
        var options = new TickerOptions();
        var calendar = new Folder("calendar", null, MapiNoSupport) { DefaultItemType = 1 };
        var contacts = new Folder("contacts", null, MapiNoSupport) { DefaultItemType = 2 };
        var formerlyReadable = new Folder("inbox", new Table(false, Mail("cached", 1)));
        OutlookReadResult first = Scan(new Folder("group", null, null, calendar, contacts, formerlyReadable), options);
        Require(first.Failure == null, "Non-mail table limitations must not signal a read failure");
        MailPreview[] snapshot = first.MergeWith(null);
        RequireIds(snapshot, "cached");

        var unavailable = new Folder("inbox", null, MapiNoSupport);
        var stillReadable = new Folder("other", new Table(false, Mail("new", 0)));
        OutlookReadResult partial = Scan(new Folder("group", null, null, calendar, unavailable, stillReadable), options);
        Require(partial.Failure != null && partial.Failure.ErrorCode == MapiNoSupport && partial.HasMailData,
            "Unread mail table limitations must report a partial scan");
        MailPreview[] cached = partial.MergeWith(snapshot);
        RequireIds(cached, "cached", "new");

        unavailable.DefaultItemType = -1;
        partial = Scan(new Folder("group", null, null, unavailable), options);
        Require(partial.Failure != null, "An unknown folder type must not confirm an empty table");
        RequireIds(partial.MergeWith(cached), "cached");

        OutlookReadResult recovered = Scan(new Folder("group", null, null, calendar, contacts,
            new Folder("inbox", new Table(false))), options);
        Require(recovered.Failure == null, "Successful recovery must clear the read failure");
        RequireIds(recovered.MergeWith(cached));
    }

    private static MailPreview Preview(string store, string id, string subject, string address)
    {
        return new MailPreview
        {
            EntryId = id,
            StoreId = store,
            Subject = subject,
            SenderAddress = address,
            InternetMessageId = "shared@example.test",
            Received = Now
        };
    }

    private static Row Mail(string id, int age)
    {
        return new Row
        {
            Values =
            {
                { "EntryID", id },
                { "Subject", "Subject " + id },
                { "MessageClass", "IPM.Note" },
                { "ReceivedTime", Now.AddMinutes(-age) },
                { "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F", "Sender name" },
                { "http://schemas.microsoft.com/mapi/proptag/0x5D01001F", "sender@example.test" },
                { "http://schemas.microsoft.com/mapi/proptag/0x0E04001F", "First; Second" },
                { "http://schemas.microsoft.com/mapi/proptag/0x0E080003", 1024 },
                { "http://schemas.microsoft.com/mapi/proptag/0x00170003", 2 },
                { "http://schemas.microsoft.com/mapi/proptag/0x1035001F", "<" + id + "@example.test>" },
                { "http://schemas.microsoft.com/mapi/proptag/0x300B0102", new byte[] { 1, (byte)age } }
            }
        };
    }

    private static string Metadata(MailPreview mail)
    {
        return string.Join("|", mail.EntryId, mail.StoreId, mail.FolderName, mail.Subject, mail.Sender,
            mail.SenderAddress, mail.Recipient, mail.InternetMessageId, mail.SearchKey, mail.SizeBytes.ToString(),
            mail.Importance.ToString(), mail.Received.ToString("o"));
    }

    private static OutlookReadResult Scan(Folder folder, TickerOptions options)
    {
        return OutlookReader.ReadSessionSnapshot(new Session(folder), options, Now, CancellationToken.None);
    }

    private static void RequireIds(MailPreview[] mail, params string[] expected)
    {
        string[] actual = mail.Select(item => item.EntryId).OrderBy(id => id, StringComparer.Ordinal).ToArray();
        Require(actual.SequenceEqual(expected.OrderBy(id => id, StringComparer.Ordinal)),
            "Expected [" + string.Join(", ", expected) + "], got [" + string.Join(", ", actual) + "]");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    public sealed class Session
    {
        public readonly Collection<Store> Stores;

        public Session(Folder folder) { Stores = new Collection<Store>(new Store(folder)); }
    }

    public sealed class Store
    {
        private readonly Folder root;
        public string StoreID { get { return "store"; } }

        public Store(Folder folder) { root = new Folder("root", null, null, folder); }
        public Folder GetRootFolder() { return root; }
    }

    public sealed class Folder
    {
        private readonly Table table;
        private readonly int? tableError;
        public readonly string EntryID;
        public readonly Collection<Folder> Folders;
        public int DefaultItemType;
        public string FolderPath { get { return "\\" + EntryID; } }
        public int UnReadItemCount { get { return tableError.HasValue ? 1 : table == null ? 0 : table.RowCount; } }
        public Folder PropertyAccessor { get { return this; } }

        public Folder(string entryId, Table table, int? tableError = null, params Folder[] children)
        {
            EntryID = entryId;
            this.table = table;
            this.tableError = tableError;
            Folders = new Collection<Folder>(children);
        }

        public int GetProperty(string name) { return 1; }

        public Table GetTable(string restriction, int contents)
        {
            if (tableError.HasValue)
                throw new COMException("Folder unavailable", tableError.Value);
            return table;
        }
    }

    public sealed class Row
    {
        public readonly Dictionary<string, object> Values = new Dictionary<string, object>(StringComparer.Ordinal);

        public object this[string name]
        {
            get
            {
                object value;
                return Values.TryGetValue(name, out value) ? value : null;
            }
        }
    }

    public sealed class Table
    {
        private readonly bool rejectBatch;
        private Row[] rows;
        private int index;
        public readonly ColumnCollection Columns = new ColumnCollection();
        public int BatchCalls;
        public int RowCalls;
        public int Rewinds;
        public bool EndOfTable { get { return index >= rows.Length; } }
        public int RowCount { get { return rows.Length; } }

        public Table(bool rejectBatch, params Row[] rows)
        {
            this.rejectBatch = rejectBatch;
            this.rows = rows;
        }

        public void Sort(string column, bool descending)
        {
            Require(descending, "The reader searches newest to oldest");
            rows = rows.OrderByDescending(row => (DateTime)row[column]).ToArray();
        }

        public Row GetNextRow()
        {
            RowCalls++;
            return rows[index++];
        }

        public void MoveToStart()
        {
            Rewinds++;
            index = 0;
        }

        public Array GetArray(int maxRows)
        {
            BatchCalls++;
            if (rejectBatch)
            {
                index++;
                throw new COMException("Batch unavailable");
            }
            var result = new object[Columns.Count, Math.Min(maxRows, rows.Length - index)];
            for (int row = 0; row < result.GetLength(1); row++, index++)
                for (int column = 0; column < Columns.Count; column++)
                    result[column, row] = rows[index][Columns[column + 1].Name];
            return result;
        }
    }

    public sealed class ColumnCollection
    {
        private readonly List<Column> columns = new List<Column>();
        public int Count { get { return columns.Count; } }
        public Column this[int index] { get { return columns[index - 1]; } }

        public ColumnCollection()
        {
            Add("EntryID");
            Add("Subject");
            Add("MessageClass");
        }

        public Column Add(string name)
        {
            var column = new Column { Name = name };
            columns.Add(column);
            return column;
        }
    }

    public sealed class Column
    {
        public string Name;
    }

    public sealed class Collection<T>
    {
        private readonly T[] items;
        public int Count { get { return items.Length; } }
        public T this[int index] { get { return items[index - 1]; } }

        public Collection(params T[] items) { this.items = items; }
    }
}

