using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.CSharp.RuntimeBinder;

namespace OutlookMailTicker
{
    internal enum OutlookReplyToStatus { None, Confirmed, Outlook, Unavailable, Inferred }
    internal enum OutlookMessageDirection { Unknown, Incoming, Outgoing }

    internal sealed class OutlookConversationNode
    {
        internal readonly int Id;
        internal readonly int? ParentId;
        internal readonly MailPreview Message;
        internal readonly bool IsUnread;
        internal readonly bool ParentFromHeader;
        internal readonly OutlookMessageDirection Direction;
        internal readonly bool IsReadConfirmed;
        internal readonly bool IsDeliveryConfirmed;
        internal readonly bool ParentInferred;

        internal OutlookConversationNode(int id, int? parentId, MailPreview message, bool isUnread,
            bool parentFromHeader = false, OutlookMessageDirection direction = OutlookMessageDirection.Unknown,
            bool isReadConfirmed = false, bool parentInferred = false, bool isDeliveryConfirmed = false)
        {
            Id = id;
            ParentId = parentId;
            Message = message;
            IsUnread = isUnread;
            ParentFromHeader = parentFromHeader;
            Direction = direction;
            IsReadConfirmed = isReadConfirmed;
            IsDeliveryConfirmed = isDeliveryConfirmed;
            ParentInferred = parentInferred;
        }
    }

    internal sealed class OutlookConversationSnapshot
    {
        internal const string UnverifiedStatus = "Outlook не подтвердил полноту переписки.";
        internal readonly OutlookConversationNode[] Nodes;
        internal readonly int? SelectedId;
        internal readonly int? ReplyToId;
        internal readonly OutlookReplyToStatus ReplyToStatus;
        internal readonly bool IsPartial;
        internal readonly string PartialStatus;
        internal PaneAttachment[] Attachments = new PaneAttachment[0];
        internal bool AttachmentsPartial;

        internal OutlookConversationSnapshot(OutlookConversationNode[] nodes, int? selectedId, int? replyToId,
            OutlookReplyToStatus replyToStatus, bool isPartial, string partialStatus = null)
        {
            Nodes = nodes;
            SelectedId = selectedId;
            ReplyToId = replyToId;
            ReplyToStatus = replyToStatus;
            IsPartial = isPartial;
            PartialStatus = "";
            if (isPartial)
                PartialStatus = string.IsNullOrWhiteSpace(partialStatus) ? UnverifiedStatus : partialStatus;
        }
    }

    internal sealed class OutlookConversationLoadException : Exception
    {
        internal OutlookConversationLoadException(string message, Exception innerException)
            : base(message, innerException)
        {
        }
    }

    internal sealed partial class OutlookReader
    {
        private const int NoConversationSupport = unchecked((int)0x80040102);
        private const int MethodNotImplemented = unchecked((int)0x80004001);
        private const int OutlookInvalidArgument = unchecked((int)0x80070057);
        private const int OutlookItemNotFound = unchecked((int)0x8004010F);
        private const string ConversationStoreColumn = "https://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
        private const string ReplyToColumn = "http://schemas.microsoft.com/mapi/proptag/0x1042001F";
        private const string ReplyToAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x1042001E";
        private const string ConversationIndexColumn = "http://schemas.microsoft.com/mapi/proptag/0x00710102";
        private const int ConversationIndexHeaderLength = 44;
        private const int ConversationIndexLevelLength = 10;
        private const string OriginalMessageIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x1046001F";
        private const string OriginalMessageIdAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x1046001E";
        private const string RecipientAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E04001E";
        private const string ParentSearchKeyColumn = "http://schemas.microsoft.com/mapi/proptag/0x00250102";
        private const string ReportTagColumn = "http://schemas.microsoft.com/mapi/proptag/0x00310102";
        private const string ReceivedByEntryIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x003F0102";
        private const string ReceivedByNameColumn = "http://schemas.microsoft.com/mapi/proptag/0x0040001F";
        private const string ReceivedByNameAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x0040001E";
        private const string ReceivedRepresentingEntryIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x00430102";
        private const string ReceivedBySmtpColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D07001F";
        private const string ReceivedBySmtpAnsiColumn = "http://schemas.microsoft.com/mapi/proptag/0x5D07001E";
        private const string SentMailEntryIdColumn = "http://schemas.microsoft.com/mapi/proptag/0x0E0A0102";
        private const string AppointmentCounterProposalColumn =
            "https://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/8257000B";
        private const int AppointmentItemClass = 26;
        private const int MailItemClass = 43;
        private const int MeetingRequestItemClass = 53;
        private const int MeetingCancellationItemClass = 54;
        private const int MeetingDeclineItemClass = 55;
        private const int MeetingAcceptItemClass = 56;
        private const int MeetingTentativeItemClass = 57;
        private const int MeetingForwardNotificationItemClass = 181;
        private const int ResponseTentative = 2;
        private const int ResponseAccepted = 3;
        private const int ResponseDeclined = 4;
        private const int InboxFolder = 6;

        internal OutlookConversationSnapshot ReadConversation(MailPreview selected, CancellationToken token,
            Func<object> connect = null, bool includeAttachments = false)
        {
            token.ThrowIfCancellationRequested();
            object application = connect == null ? RequireRunningApplication() : connect();
            object session = null;
            try
            {
                session = ((dynamic)application).GetNamespace("MAPI");
                return ReadConversationFromSession(session, selected, token, includeAttachments);
            }
            finally
            {
                Release(session);
                Release(application);
            }
        }

        internal static OutlookConversationSnapshot ReadConversationFromSession(object session, MailPreview selected,
            CancellationToken token, bool includeAttachments = false)
        {
            token.ThrowIfCancellationRequested();
            object item = null;
            try
            {
                try
                {
                    item = ResolveOutlookItem(session, selected.EntryId, selected.StoreId);
                }
                catch (Exception error)
                {
                    if (!(error is COMException) && !(error is UnauthorizedAccessException) &&
                        !IsRejectedOutlookArgument(error))
                        throw;
                    throw new OutlookConversationLoadException("Outlook не открыл выбранное письмо", error);
                }
                if (item == null)
                    throw new OutlookConversationLoadException("Outlook не нашёл выбранное письмо",
                        new COMException("Outlook item not found.", OutlookItemNotFound));

                var canonical = selected.WithIdentity(ReadItemEntryId(item) ?? selected.EntryId,
                    ReadItemStoreId(item) ?? selected.StoreId);
                if (string.IsNullOrWhiteSpace(canonical.Subject))
                    canonical.Subject = ConversationRead.ReadConversationValue<string>(() => ((dynamic)item).Subject);
                var result = ReadItemConversation(item, canonical, token,
                    (entryId, storeId) => ResolveOutlookItem(session, entryId, storeId), session);
                if (includeAttachments && result != null) ReadAttachmentRegistry(session,result,token);
                return result;
            }
            finally
            {
                Release(item);
            }
        }

        // On-demand, worker process only. No SaveAsFile, no temporary attachment files,
        // no access to messages outside the verified conversation. Unavailable hashes
        // are never used as evidence of duplicates.
        private static void ReadAttachmentRegistry(object session, OutlookConversationSnapshot snapshot, CancellationToken token)
        {
            const long perFile=16L*1024*1024, totalLimit=64L*1024*1024;
            long remaining=totalLimit;
            var rows=new List<PaneAttachment>();
            bool partial=snapshot.IsPartial;
            foreach(var node in snapshot.Nodes)
            {
                token.ThrowIfCancellationRequested();
                object mail=null, attachments=null;
                try
                {
                    if(!OutlookPaneProtocol.IsValidId(node.Message.EntryId)||!OutlookPaneProtocol.IsValidId(node.Message.StoreId))
                    {partial=true;continue;}
                    mail=ResolveOutlookItem(session,node.Message.EntryId,node.Message.StoreId);
                    if(mail==null){partial=true;continue;}
                    attachments=((dynamic)mail).Attachments;
                    string html=null;
                    int count=(int)((dynamic)attachments).Count;
                    if(count<0){partial=true;continue;}
                    for(int i=1;i<=count;i++)
                    {
                        token.ThrowIfCancellationRequested();
                        if(rows.Count>=OutlookPaneProtocol.MaximumAttachments || i>OutlookPaneProtocol.MaximumAttachments)
                        {partial=true;break;}
                        object attachment=null, accessor=null;
                        try
                        {
                            attachment=((dynamic)attachments)[i];
                            string name=(string)((dynamic)attachment).FileName;
                            long size=Convert.ToInt64(((dynamic)attachment).Size);
                            if(String.IsNullOrEmpty(name)||size<0){partial=true;continue;}
                            accessor=((dynamic)attachment).PropertyAccessor;
                            object hidden=ReadAttachmentProperty(accessor,"0x7FFE000B");
                            string cid=ReadAttachmentProperty(accessor,"0x3712001F") as string;
                            if(hidden is bool && (bool)hidden)continue;
                            if(!String.IsNullOrWhiteSpace(cid)&&html==null)html=ReadAttachmentHtml(mail);
                            if(IsInlineImage(name,cid,html))continue;
                            string hash="";
                            if(size<=perFile && size<=remaining && (int)((dynamic)attachment).Type==1)
                            {
                                byte[] bytes=ReadAttachmentProperty(accessor,"0x37010102") as byte[];
                                if(bytes!=null && bytes.LongLength<=perFile && bytes.LongLength<=remaining)
                                {
                                    remaining-=bytes.LongLength;
                                    using(var sha=System.Security.Cryptography.SHA256.Create())
                                        hash=BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-","").ToLowerInvariant();
                                }
                            }
                            if(hash.Length==0)partial=true;
                            rows.Add(new PaneAttachment(node.Id,name,size,hash,i));
                        }
                        catch(Exception error)
                        {
                            if(!IsAttachmentFailure(error))throw;
                            partial=true;
                        }
                        finally{Release(accessor);Release(attachment);}
                    }
                }
                catch(Exception error)
                {
                    if(!IsAttachmentFailure(error))throw;
                    partial=true;
                }
                finally{Release(attachments);Release(mail);}
                if(rows.Count>=OutlookPaneProtocol.MaximumAttachments){partial=true;break;}
            }
            snapshot.Attachments=rows.ToArray(); snapshot.AttachmentsPartial=partial;
        }

        private static bool IsAttachmentFailure(Exception error)
        {
            return error is COMException || error is RuntimeBinderException || error is ArgumentException ||
                error is UnauthorizedAccessException || error is InvalidCastException || error is OverflowException;
        }

        private static object ReadAttachmentProperty(object accessor,string tag)
        {
            if(accessor==null)return null;
            try{return ((dynamic)accessor).GetProperty("http://schemas.microsoft.com/mapi/proptag/"+tag);}
            catch(Exception error){if(!IsAttachmentFailure(error))throw;return null;}
        }

        private static string ReadAttachmentHtml(object item)
        {
            try{return ((dynamic)item).HTMLBody as string??"";}
            catch(Exception error){if(!IsAttachmentFailure(error))throw;return "";}
        }

        // PR_ATTACH_CONTENT_ID alone does not establish that a normal file is inline.
        // Exclude image files only when their CID is actually used as an HTML image source.
        internal static bool IsInlineImage(string name,string cid,string html)
        {
            if(String.IsNullOrWhiteSpace(cid)||String.IsNullOrWhiteSpace(name)||String.IsNullOrWhiteSpace(html))return false;
            string extension=System.IO.Path.GetExtension(name).ToLowerInvariant();
            if(extension!=".png"&&extension!=".jpg"&&extension!=".jpeg"&&extension!=".gif"&&
                extension!=".bmp"&&extension!=".webp"&&extension!=".svg"&&extension!=".ico")return false;
            string expected=NormalizeCid(cid);
            if(expected.Length==0)return false;
            try{
                var matches=System.Text.RegularExpressions.Regex.Matches(html,@"(?:^|[\s<])(?:src|background)\s*=\s*(?:""cid:([^""]+)""|'cid:([^']+)'|cid:([^\s>]+))",
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase,TimeSpan.FromMilliseconds(300));
                foreach(System.Text.RegularExpressions.Match match in matches)
                    for(int i=1;i<=3;i++)
                        if(match.Groups[i].Success&&String.Equals(NormalizeCid(match.Groups[i].Value),expected,StringComparison.OrdinalIgnoreCase))return true;
            }catch(System.Text.RegularExpressions.RegexMatchTimeoutException){}
            return false;
        }
        private static string NormalizeCid(string value)
        {
            string decoded=System.Net.WebUtility.HtmlDecode(value??"").Trim();
            try{decoded=Uri.UnescapeDataString(decoded);}catch(UriFormatException){}
            return decoded.Trim().Trim('<','>');
        }

        internal static OutlookConversationSnapshot ReadItemConversation(object item, MailPreview selected,
            CancellationToken token, Func<string, string, object> openItem = null, object session = null)
        {
            token.ThrowIfCancellationRequested();
            object conversation = null;
            try
            {
                try
                {
                    conversation = ((dynamic)item).GetConversation();
                }
                catch (Exception error)
                {
                    if ((error is COMException && error.HResult == NoConversationSupport) ||
                        ((error is COMException || error is NotImplementedException) && error.HResult == MethodNotImplemented))
                        return null;
                    if (!(error is COMException) && !(error is UnauthorizedAccessException) &&
                        !IsRejectedOutlookArgument(error))
                        throw;
                    throw new OutlookConversationLoadException("Outlook не предоставил переписку для выбранного письма", error);
                }
                if (conversation == null)
                    return null;
                return new ConversationRead(conversation, selected, token, openItem, session).Read();
            }
            finally
            {
                Release(conversation);
            }
        }

        private static bool IsRejectedOutlookArgument(Exception error)
        {
            // CLR COM interop maps E_INVALIDARG to ArgumentException on some calls.
            return (error is COMException || error is ArgumentException) && error.HResult == OutlookInvalidArgument;
        }

        private static bool CanRetryOutlookLookup(Exception error)
        {
            return IsRejectedOutlookArgument(error) || (error is COMException && error.HResult == OutlookItemNotFound);
        }

        private static object ResolveOutlookItem(object session, string entryId, string storeId)
        {
            if (string.IsNullOrEmpty(storeId))
                return ((dynamic)session).GetItemFromID(entryId, Type.Missing);

            Exception firstFailure = null;
            try
            {
                object direct = ((dynamic)session).GetItemFromID(entryId, storeId);
                if (direct != null)
                    return direct;
            }
            catch (Exception error)
            {
                if (!CanRetryOutlookLookup(error))
                    throw;
                firstFailure = error;
            }

            // Some Exchange stores reject the StoreID argument. The alternate lookup can
            // use the default store, so accept only the same item in the requested store.
            object alternate = null;
            try
            {
                alternate = ((dynamic)session).GetItemFromID(entryId, Type.Missing);
                if (alternate != null && CompareOutlookIds(session, storeId, ReadItemStoreId(alternate)) &&
                    CompareOutlookIds(session, entryId, ReadItemEntryId(alternate)))
                {
                    object item = alternate;
                    alternate = null;
                    return item;
                }
            }
            catch (Exception error)
            {
                if (!CanRetryOutlookLookup(error) || firstFailure == null)
                    throw;
            }
            finally
            {
                Release(alternate);
            }

            if (firstFailure != null)
                throw firstFailure;
            return null;
        }

        private static string ReadItemEntryId(object item)
        {
            return ConversationRead.ReadConversationValue<string>(() => ((dynamic)item).EntryID);
        }

        private static string ReadItemStoreId(object item)
        {
            object folder = null;
            try
            {
                folder = ConversationRead.ReadConversationValue<object>(() => ((dynamic)item).Parent);
                return folder == null ? null : ConversationRead.ReadConversationValue<string>(() => ((dynamic)folder).StoreID);
            }
            finally
            {
                Release(folder);
            }
        }

        private static bool CompareOutlookIds(object session, string first, string second)
        {
            return !string.IsNullOrEmpty(first) && !string.IsNullOrEmpty(second) &&
                (string.Equals(first, second, StringComparison.OrdinalIgnoreCase) ||
                    (session != null && ConversationRead.ReadConversationValue<bool>(
                        () => ((dynamic)session).CompareEntryIDs(first, second))));
        }

        private sealed class ConversationRead
        {
            private const int MaximumAliasComparisons = 256;
            private readonly object conversation;
            private readonly MailPreview selected;
            private readonly Tuple<string, string> selectedKey;
            private readonly CancellationToken token;
            private readonly Func<string, string, object> openItem;
            private readonly object session;
            private readonly List<OutlookConversationNode> nodes = new List<OutlookConversationNode>();
            private readonly Dictionary<Tuple<string, string>, int> nodeIds =
                new Dictionary<Tuple<string, string>, int>();
            private readonly Dictionary<Tuple<string, string>, ConversationMetadata> metadata =
                new Dictionary<Tuple<string, string>, ConversationMetadata>();
            private readonly List<ConversationMetadata> tableEntries = new List<ConversationMetadata>();
            private readonly Dictionary<Tuple<string, string>, int> resolvedTableAliases =
                new Dictionary<Tuple<string, string>, int>();
            private int remainingAliasComparisons = MaximumAliasComparisons;
            private readonly Dictionary<Tuple<string, string>, ConversationRelationship> relationships =
                new Dictionary<Tuple<string, string>, ConversationRelationship>();
            private readonly Dictionary<int, Tuple<string, string>> outlookParents =
                new Dictionary<int, Tuple<string, string>>();
            private readonly Dictionary<string, ConversationFolders> foldersByStore =
                new Dictionary<string, ConversationFolders>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<Tuple<string, string>, OutlookMessageDirection> folderDirections =
                new Dictionary<Tuple<string, string>, OutlookMessageDirection>();
            private readonly Dictionary<string, HashSet<string>> accountAddressesByStore =
                new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            private OutlookConversationNode selectedNode;
            private bool partial;
            private bool tableReadComplete;

            internal ConversationRead(object conversation, MailPreview selected, CancellationToken token,
                Func<string, string, object> openItem, object session)
            {
                this.conversation = conversation;
                this.selected = selected;
                selectedKey = OutlookReadResult.Key(selected.StoreId, selected.EntryId);
                this.token = token;
                this.openItem = openItem;
                this.session = session;
            }

            internal OutlookConversationSnapshot Read()
            {
                ReadMetadata();
                ReadForest();
                token.ThrowIfCancellationRequested();
                if (nodes.Count == 0 && tableEntries.Count == 0 && !partial)
                    return null;
                // Outlook can omit a known item when a collection is refreshed during the read.
                partial |= selectedNode == null;
                if (partial || HasUnresolvedTableEntries(includeReceipts: true))
                    ReadMissingTableEntries();
                string partialStatus = ReadPartialStatus();
                if (selectedNode == null)
                {
                    selectedNode = new OutlookConversationNode(nodes.Count, null, selected, true);
                    nodes.Add(selectedNode);
                }
                LinkRootNodes();

                int? replyToId;
                OutlookReplyToStatus replyStatus = FindReplyTo(out replyToId);
                var snapshot = new OutlookConversationSnapshot(nodes.ToArray(), selectedNode.Id, replyToId, replyStatus,
                    partialStatus.Length > 0, partialStatus);
                return OutlookReadReceipts.Fold(snapshot, ReadReceiptEvidence);
            }

            private string ReadPartialStatus()
            {
                if (selectedNode == null)
                    return "Outlook не вернул выбранное письмо в составе переписки.";
                if (HasUnresolvedTableEntries(includeReceipts: false))
                    return "Не удалось открыть некоторые элементы переписки в Outlook.";
                if (partial && !HasVerifiedTableMembership())
                    return OutlookConversationSnapshot.UnverifiedStatus;
                return "";
            }

            private bool HasUnresolvedTableEntries(bool includeReceipts)
            {
                foreach (ConversationMetadata details in tableEntries)
                {
                    int nodeId;
                    if ((includeReceipts || !OutlookReadReceipts.IsReceiptClass(details.MessageClass)) &&
                        !TryResolveTableEntry(details, out nodeId))
                        return true;
                }
                return false;
            }

            private bool HasVerifiedTableMembership()
            {
                // A failed native traversal can be repaired from the complete Outlook table.
                // The table must account for the selected item and every visible node.
                if (!tableReadComplete || selectedNode == null)
                    return false;

                var memberIds = new HashSet<int>();
                foreach (ConversationMetadata details in tableEntries)
                {
                    if (OutlookReadReceipts.IsReceiptClass(details.MessageClass))
                        continue;
                    int nodeId;
                    if (!TryResolveTableEntry(details, out nodeId))
                        return false;
                    memberIds.Add(nodeId);
                }
                if (!memberIds.Contains(selectedNode.Id))
                    return false;
                foreach (OutlookConversationNode node in nodes)
                    if (!OutlookReadReceipts.IsReceiptClass(node.Message.MessageClass) && !memberIds.Contains(node.Id))
                        return false;
                return true;
            }

            private bool TryResolveTableEntry(ConversationMetadata details, out int nodeId)
            {
                var key = OutlookReadResult.Key(details.StoreId, details.EntryId);
                return nodeIds.TryGetValue(key, out nodeId) || resolvedTableAliases.TryGetValue(key, out nodeId);
            }

            private OutlookReceiptEvidence ReadReceiptEvidence(OutlookConversationNode node)
            {
                ConversationMetadata details;
                if (!metadata.TryGetValue(OutlookReadResult.Key(node.Message.StoreId, node.Message.EntryId), out details))
                    return default(OutlookReceiptEvidence);
                return details.ReceiptEvidence;
            }

            private void ReadMetadata()
            {
                // Read protected item properties through the conversation table because direct item access can prompt.
                token.ThrowIfCancellationRequested();
                object table = null;
                object columns = null;
                try
                {
                    table = ((dynamic)conversation).GetTable();
                    if (table == null)
                        return;
                    columns = ((dynamic)table).Columns;
                    string storeColumn = ConversationStoreColumn;
                    if (!TryAddColumn(columns, storeColumn))
                    {
                        storeColumn = "http://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
                        if (!TryAddColumn(columns, storeColumn))
                            return;
                    }
                    string messageId = AddTextColumn(columns, InternetMessageIdColumn, InternetMessageIdAnsiColumn);
                    string replyTo = AddTextColumn(columns, ReplyToColumn, ReplyToAnsiColumn);
                    string conversationIndex = AddOptionalColumn(columns, ConversationIndexColumn);
                    string originalId = AddTextColumn(columns, OriginalMessageIdColumn, OriginalMessageIdAnsiColumn);
                    string searchKey = AddOptionalColumn(columns, SearchKeyColumn);
                    string parentKey = AddOptionalColumn(columns, ParentSearchKeyColumn);
                    string reportTag = AddOptionalColumn(columns, ReportTagColumn);
                    string counterProposal = ReadConversationValue<string>(() =>
                        AddOptionalColumn(columns, AppointmentCounterProposalColumn));
                    var mailColumns = new ConversationMailColumns(columns);
                    bool allRowsIdentified = true;
                    while (!((dynamic)table).EndOfTable)
                    {
                        token.ThrowIfCancellationRequested();
                        object row = ((dynamic)table).GetNextRow();
                        if (row == null)
                            return;
                        try
                        {
                            string storeId = ReadConversationValue<string>(() => ((dynamic)row).BinaryToString(storeColumn));
                            string entryId = ReadConversationText(row, "EntryID");
                            string messageClass = ReadConversationText(row, "MessageClass");
                            if (string.IsNullOrWhiteSpace(storeId) || string.IsNullOrWhiteSpace(entryId))
                            {
                                allRowsIdentified &= OutlookReadReceipts.IsReceiptClass(messageClass);
                                continue;
                            }
                            var key = OutlookReadResult.Key(storeId, entryId);
                            string replyToValue = NormalizeInternetMessageId(ReadConversationText(row, replyTo));
                            string originalIdValue = NormalizeInternetMessageId(ReadConversationText(row, originalId));
                            var details = new ConversationMetadata(entryId, storeId,
                                NormalizeInternetMessageId(ReadConversationText(row, messageId)),
                                new ConversationRelationship(replyToValue, ReadConversationIndex(row, conversationIndex),
                                    originalIdValue),
                                messageClass, ReadConversationBinaryKey(row, searchKey),
                                new OutlookReceiptEvidence(
                                    originalIdValue,
                                    replyToValue, ReadConversationBinaryKey(row, parentKey),
                                    ReadConversationBinaryKey(row, reportTag)),
                                mailColumns.Read(row), counterProposal != null &&
                                    ReadConversationValue<bool>(() => ReadOptionalValue(row, counterProposal)));
                            if (!metadata.ContainsKey(key))
                                tableEntries.Add(details);
                            metadata[key] = details;
                        }
                        finally
                        {
                            Release(row);
                        }
                    }
                    tableReadComplete = allRowsIdentified;
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error))
                        throw;
                    // The native hierarchy and direct item properties remain usable.
                }
                finally
                {
                    Release(columns);
                    Release(table);
                }
            }

            private void ReadForest()
            {
                // An explicit stack keeps the walk bounded by the Outlook tree rather
                // than the process call stack, even for long reply chains.
                var pending = new Stack<ConversationFrame>();
                try
                {
                    AddFrame(pending, null, () => ((dynamic)conversation).GetRootItems());
                    while (pending.Count != 0)
                    {
                        token.ThrowIfCancellationRequested();
                        ConversationFrame frame = pending.Peek();
                        if (frame.NextIndex >= frame.Count)
                        {
                            Release(pending.Pop().Items);
                            continue;
                        }
                        ReadNext(pending, frame);
                    }
                }
                finally
                {
                    while (pending.Count != 0)
                        Release(pending.Pop().Items);
                }
            }

            private void ReadNext(Stack<ConversationFrame> pending, ConversationFrame frame)
            {
                object item = null;
                try
                {
                    // Outlook.SimpleItems uses zero-based indexes.
                    item = ((dynamic)frame.Items)[frame.NextIndex++];
                    OutlookMessageDirection direction;
                    bool isUnsent;
                    MailPreview message = ReadNodeMessage(item, out direction, out isUnsent);
                    if (message == null)
                    {
                        partial = true;
                        return;
                    }
                    OutlookConversationNode node = AddNode(item, message, frame.ParentId, direction);
                    if (node != null)
                        AddFrame(pending, node.Id, () => ((dynamic)conversation).GetChildren(item));
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
                    partial = true;
                }
                finally
                {
                    Release(item);
                }
            }

            private void AddFrame(Stack<ConversationFrame> pending, int? parentId, Func<object> read)
            {
                token.ThrowIfCancellationRequested();
                object items = null;
                try
                {
                    items = read();
                    if (items == null)
                    {
                        partial = true;
                        return;
                    }
                    int count = ((dynamic)items).Count;
                    if (count > 0)
                    {
                        pending.Push(new ConversationFrame(items, count, parentId));
                        items = null;
                    }
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
                    partial = true;
                }
                finally
                {
                    Release(items);
                }
            }

            private OutlookConversationNode AddNode(object item, MailPreview message, int? parentId,
                OutlookMessageDirection direction)
            {
                var key = OutlookReadResult.Key(message.StoreId, message.EntryId);
                if (nodeIds.ContainsKey(key))
                    return null;
                bool isSelected = key.Equals(selectedKey);
                bool unread = (item == null ? null : ReadConversationValue<bool?>(() => ((dynamic)item).UnRead)) ??
                    isSelected;
                var node = new OutlookConversationNode(nodes.Count, parentId, message, unread, direction: direction);
                nodeIds.Add(key, node.Id);
                nodes.Add(node);
                if (item != null && !parentId.HasValue &&
                    !OutlookReadReceipts.IsReceiptClass(message.MessageClass))
                {
                    var parent = ReadOutlookParent(item);
                    if (parent != null)
                        outlookParents.Add(node.Id, parent);
                }
                if (isSelected)
                    selectedNode = node;
                return node;
            }

            private void ReadMissingTableEntries()
            {
                foreach (ConversationMetadata details in tableEntries)
                {
                    token.ThrowIfCancellationRequested();
                    int nodeId;
                    if (TryResolveTableEntry(details, out nodeId))
                        continue;
                    if (OutlookReadReceipts.IsReceiptClass(details.MessageClass))
                    {
                        // Fold only needs the message class and correlation fields for hidden receipts.
                        AddNode(null, new MailPreview
                        {
                            EntryId = details.EntryId,
                            StoreId = details.StoreId,
                            MessageClass = details.MessageClass,
                            InternetMessageId = details.MessageId,
                            SearchKey = details.SearchKey
                        }, null, OutlookMessageDirection.Unknown);
                        continue;
                    }
                    if (openItem == null)
                    {
                        partial = true;
                        continue;
                    }

                    object item = null;
                    try
                    {
                        item = openItem(details.EntryId, details.StoreId);
                        OutlookMessageDirection direction;
                        bool isUnsent;
                        MailPreview message = ReadNodeMessage(item, out direction, out isUnsent, details);
                        if (message == null)
                        {
                            if (item != null || !TryResolveAliasAfterFailedOpen(details))
                                partial = true;
                            continue;
                        }

                        // The resolver can return a long-term ID for the same row identity.
                        var tableKey = OutlookReadResult.Key(details.StoreId, details.EntryId);
                        var key = OutlookReadResult.Key(message.StoreId, message.EntryId);
                        if (!metadata.ContainsKey(key))
                            metadata.Add(key, details);
                        if (!nodeIds.TryGetValue(key, out nodeId))
                        {
                            nodeId = AddNode(item, message, null, direction).Id;
                            partial = true;
                        }
                        else
                        {
                            OutlookConversationNode node = nodes[nodeId];
                            if (string.IsNullOrWhiteSpace(node.Message.Sender))
                                node.Message.Sender = message.Sender;
                            if (string.IsNullOrEmpty(node.Message.SenderAddress))
                                node.Message.SenderAddress = message.SenderAddress;
                            if (string.IsNullOrEmpty(node.Message.Recipient))
                                node.Message.Recipient = message.Recipient;
                            if (node.Message.InternetMessageId == null)
                                node.Message.InternetMessageId = message.InternetMessageId;
                            if (!HasSpecificMessageClass(node.Message.MessageClass) &&
                                HasSpecificMessageClass(message.MessageClass))
                                node.Message.MessageClass = message.MessageClass;
                            if (!IsMailClass(node.Message.MessageClass) &&
                                (node.Message.MeetingStatus == ConversationMeetingStatus.None ||
                                 message.MeetingStatus == ConversationMeetingStatus.CounterProposal))
                                node.Message.MeetingStatus = message.MeetingStatus;
                            // A weaker row can lose direction evidence. A reported draft can invalidate it.
                            if (node.Direction != direction && (direction != OutlookMessageDirection.Unknown || isUnsent))
                            {
                                nodes[nodeId] = new OutlookConversationNode(node.Id, node.ParentId, node.Message,
                                    node.IsUnread, node.ParentFromHeader, direction, node.IsReadConfirmed, node.ParentInferred);
                                if (node == selectedNode)
                                    selectedNode = nodes[nodeId];
                            }
                        }
                        if (!tableKey.Equals(key))
                            resolvedTableAliases.Add(tableKey, nodeId);
                        if (selectedNode == null && tableKey.Equals(selectedKey))
                            selectedNode = nodes[nodeId];
                    }
                    catch (Exception error)
                    {
                        if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                            throw;
                        // An individual unavailable row does not discard other conversation members.
                        if (item != null || !TryResolveAliasAfterFailedOpen(details))
                            partial = true;
                    }
                    finally
                    {
                        Release(item);
                    }
                }
            }

            private bool TryResolveAliasAfterFailedOpen(ConversationMetadata details)
            {
                if (session == null || remainingAliasComparisons == 0)
                    return false;

                OutlookConversationNode canonical = null;
                foreach (OutlookConversationNode candidate in nodes)
                {
                    token.ThrowIfCancellationRequested();
                    if (!string.Equals(details.StoreId, candidate.Message.StoreId, StringComparison.OrdinalIgnoreCase) ||
                        OutlookReadReceipts.IsReceiptClass(candidate.Message.MessageClass))
                        continue;
                    if (remainingAliasComparisons == 0)
                        return false;
                    remainingAliasComparisons--;
                    bool? sameItem = ReadConversationValue<bool?>(() =>
                        ((dynamic)session).CompareEntryIDs(details.EntryId, candidate.Message.EntryId));
                    if (!sameItem.HasValue || (sameItem.Value && canonical != null))
                        return false;
                    if (sameItem.Value)
                        canonical = candidate;
                }
                if (canonical == null)
                    return false;

                var canonicalKey = OutlookReadResult.Key(canonical.Message.StoreId, canonical.Message.EntryId);
                ConversationRelationship known = ReadRelationship(canonical);
                relationships[canonicalKey] = new ConversationRelationship(
                    known.ReplyTo ?? details.Relationship.ReplyTo,
                    known.Index ?? details.Relationship.Index,
                    known.OriginalMessageId ?? details.Relationship.OriginalMessageId);
                if (!metadata.ContainsKey(canonicalKey))
                    metadata.Add(canonicalKey, details);

                MailPreview message = canonical.Message;
                if (string.IsNullOrWhiteSpace(message.Sender) && details.Mail.Sender != null)
                    message.Sender = details.Mail.Sender;
                message.SenderAddress = message.SenderAddress ?? details.Mail.SenderAddress ?? details.Mail.FromAddress;
                message.Recipient = message.Recipient ?? details.Mail.Recipient;
                message.InternetMessageId = message.InternetMessageId ?? details.MessageId;
                message.SearchKey = message.SearchKey ?? details.SearchKey;

                var tableKey = OutlookReadResult.Key(details.StoreId, details.EntryId);
                resolvedTableAliases.Add(tableKey, canonical.Id);
                if (selectedNode == null && tableKey.Equals(selectedKey))
                    selectedNode = canonical;
                return true;
            }

            private Tuple<string, string> ReadOutlookParent(object item)
            {
                object parent = ReadConversationValue<object>(() => ((dynamic)conversation).GetParent(item));
                try
                {
                    if (parent == null)
                        return null;
                    string storeId = ReadItemStoreId(parent);
                    string entryId = ReadItemEntryId(parent);
                    return string.IsNullOrEmpty(storeId) || string.IsNullOrEmpty(entryId)
                        ? null : OutlookReadResult.Key(storeId, entryId);
                }
                finally
                {
                    Release(parent);
                }
            }

            private void LinkRootNodes()
            {
                var parentsByMessageId = new Dictionary<string, int?>(StringComparer.Ordinal);
                var parentsByIndex = new Dictionary<string, int?>(StringComparer.Ordinal);
                foreach (OutlookConversationNode node in nodes)
                {
                    token.ThrowIfCancellationRequested();
                    if (OutlookReadReceipts.IsReceiptClass(node.Message.MessageClass))
                        continue;
                    AddParentCandidate(parentsByMessageId, node.Message.InternetMessageId, node.Id);
                    AddParentCandidate(parentsByIndex, ReadRelationship(node).Index, node.Id);
                }

                // Outlook can return a parent before or after its child in a partial traversal.
                // Preserve all native links before considering explicit transport properties.
                foreach (var link in outlookParents)
                {
                    token.ThrowIfCancellationRequested();
                    int parent;
                    if (nodeIds.TryGetValue(link.Value, out parent) ||
                        resolvedTableAliases.TryGetValue(link.Value, out parent))
                        TryLinkParent(link.Key, parent, false);
                }

                var indexLinks = new List<KeyValuePair<int, string>>();
                for (int index = 0; index < nodes.Count; index++)
                {
                    token.ThrowIfCancellationRequested();
                    OutlookConversationNode node = nodes[index];
                    if (node.ParentId.HasValue || OutlookReadReceipts.IsReceiptClass(node.Message.MessageClass))
                        continue;

                    ConversationRelationship relationship = ReadRelationship(node);
                    string replyTo = ReadExplicitReplyTo(node, relationship);
                    if (replyTo != null)
                    {
                        LinkUniqueParent(parentsByMessageId, node.Id, replyTo, true);
                        continue;
                    }

                    // A direct response appends one five-byte level. A common header
                    // or a shorter ancestor only places the items in the same conversation.
                    string parentIndex = ParentConversationIndex(relationship.Index);
                    if (parentIndex != null)
                        indexLinks.Add(new KeyValuePair<int, string>(node.Id, parentIndex));
                }

                // Finish exact message-ID links before applying the index evidence.
                foreach (var link in indexLinks)
                {
                    token.ThrowIfCancellationRequested();
                    LinkUniqueParent(parentsByIndex, link.Key, link.Value, false);
                }

                for (int index = 0; index < nodes.Count; index++)
                {
                    token.ThrowIfCancellationRequested();
                    OutlookConversationNode node = nodes[index];
                    if (node.ParentId.HasValue || !IsMailClass(node.Message.MessageClass) ||
                        outlookParents.ContainsKey(node.Id))
                        continue;

                    ConversationRelationship relationship = ReadRelationship(node);
                    if (ReadExplicitReplyTo(node, relationship) != null)
                        continue;

                    string originalId = ReadExplicitOriginal(node, relationship);
                    string parentIndex = ParentConversationIndex(relationship.Index);
                    if (originalId != null)
                    {
                        int? parent;
                        if (parentsByMessageId.TryGetValue(originalId, out parent) && parent.HasValue)
                        {
                            string candidateIndex = ReadRelationship(nodes[parent.Value]).Index;
                            if (parentIndex == null || candidateIndex == null || parentIndex == candidateIndex)
                                TryLinkParent(node.Id, parent.Value, true);
                        }
                        continue;
                    }

                    if (parentIndex == null)
                        InferInlineForwardParent(node);
                }
            }

            private void InferInlineForwardParent(OutlookConversationNode node)
            {
                MailPreview forward = node.Message;
                if (node.Direction != OutlookMessageDirection.Incoming || forward.Received == DateTime.MinValue ||
                    ConversationSubject.Kind(forward.Subject) != ConversationSubjectKind.Forward)
                    return;

                string topic = ConversationSubject.Topic(forward.Subject);
                if (string.IsNullOrEmpty(topic))
                    return;

                string forwardRecipient = SingleRecipient(forward.Recipient);
                OutlookConversationNode parent = null;
                foreach (OutlookConversationNode candidate in nodes)
                {
                    token.ThrowIfCancellationRequested();
                    MailPreview original = candidate.Message;
                    if (candidate.Direction != OutlookMessageDirection.Outgoing || !IsMailClass(original.MessageClass) ||
                        original.Received == DateTime.MinValue || original.Received >= forward.Received ||
                        string.IsNullOrWhiteSpace(original.Sender) ||
                        !string.Equals(topic, ConversationSubject.Topic(original.Subject), StringComparison.OrdinalIgnoreCase) ||
                        !MatchesSender(SingleRecipient(original.Recipient), forward) ||
                        (forwardRecipient != null && !MatchesSender(forwardRecipient, original)))
                        continue;

                    if (parent != null)
                        return;
                    parent = candidate;
                }
                if (parent != null)
                    TryLinkParent(node.Id, parent.Id, false, true);
            }

            private static string SingleRecipient(string value)
            {
                if (string.IsNullOrWhiteSpace(value) || value.Length >= TableValueLimit ||
                    value.IndexOf(';') >= 0 || value.IndexOf('\r') >= 0 || value.IndexOf('\n') >= 0)
                    return null;
                return NormalizeDisplayName(value);
            }

            private static bool MatchesSender(string recipient, MailPreview message)
            {
                if (recipient == null)
                    return false;
                string address = TickerOptions.NormalizeSenderAddress(recipient, true);
                return address == null
                    ? string.Equals(recipient, message.Sender, StringComparison.OrdinalIgnoreCase)
                    : string.Equals(address, message.SenderAddress, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(address, message.Sender, StringComparison.OrdinalIgnoreCase);
            }

            private static void AddParentCandidate(Dictionary<string, int?> parents, string key, int nodeId)
            {
                if (key != null)
                    parents[key] = parents.ContainsKey(key) ? (int?)null : nodeId;
            }

            private void LinkUniqueParent(Dictionary<string, int?> parents, int nodeId, string key, bool fromHeader)
            {
                int? parent;
                if (parents.TryGetValue(key, out parent) && parent.HasValue)
                    TryLinkParent(nodeId, parent.Value, fromHeader);
            }

            private void TryLinkParent(int nodeId, int parentId, bool fromHeader, bool inferred = false)
            {
                OutlookConversationNode parent = nodes[parentId];
                if (OutlookReadReceipts.IsReceiptClass(parent.Message.MessageClass) ||
                    WouldCreateCycle(nodeId, parentId))
                    return;
                OutlookConversationNode node = nodes[nodeId];
                var replacement = new OutlookConversationNode(node.Id, parent.Id, node.Message, node.IsUnread,
                    fromHeader, node.Direction, node.IsReadConfirmed, inferred);
                nodes[nodeId] = replacement;
                if (node == selectedNode)
                    selectedNode = replacement;
            }

            private bool WouldCreateCycle(int nodeId, int parentId)
            {
                for (int? ancestor = parentId; ancestor.HasValue; ancestor = nodes[ancestor.Value].ParentId)
                {
                    token.ThrowIfCancellationRequested();
                    if (ancestor == nodeId)
                        return true;
                }
                return false;
            }

            private ConversationRelationship ReadRelationship(OutlookConversationNode node)
            {
                var key = OutlookReadResult.Key(node.Message.StoreId, node.Message.EntryId);
                ConversationRelationship relationship;
                if (relationships.TryGetValue(key, out relationship))
                    return relationship;
                ConversationMetadata details;
                return metadata.TryGetValue(key, out details) ? details.Relationship : default(ConversationRelationship);
            }

            private static string ReadExplicitReplyTo(OutlookConversationNode node, ConversationRelationship relationship)
            {
                return relationship.ReplyTo != node.Message.InternetMessageId ? relationship.ReplyTo : null;
            }

            private static string ReadExplicitOriginal(OutlookConversationNode node, ConversationRelationship relationship)
            {
                return IsMailClass(node.Message.MessageClass) &&
                    relationship.OriginalMessageId != node.Message.InternetMessageId ? relationship.OriginalMessageId : null;
            }

            private MailPreview ReadNodeMessage(object item, out OutlookMessageDirection direction, out bool isUnsent,
                ConversationMetadata knownDetails = null)
            {
                direction = OutlookMessageDirection.Unknown;
                isUnsent = false;
                if (item == null)
                    return null;
                object folder = null;
                try
                {
                    string entryId = ((dynamic)item).EntryID;
                    folder = ((dynamic)item).Parent;
                    string storeId = folder == null ? null : ((dynamic)folder).StoreID;
                    if (string.IsNullOrEmpty(entryId) || string.IsNullOrEmpty(storeId))
                        return null;

                    Tuple<string, string> key = OutlookReadResult.Key(storeId, entryId);
                    ConversationMetadata details;
                    if (!metadata.TryGetValue(key, out details))
                        details = knownDetails;
                    RecordRelationship(item, key, details, knownDetails);
                    ConversationMailFields fields = details == null ? default(ConversationMailFields) : details.Mail;
                    if (knownDetails != null && knownDetails != details)
                        fields = fields.WithFallback(knownDetails.Mail);
                    MailPreview fallback = key.Equals(selectedKey) ? selected : null;
                    string messageClass = ReadMessageClass(item, details == null ? null : details.MessageClass,
                        fallback == null ? null : fallback.MessageClass);
                    bool counterProposal = (details != null && details.IsCounterProposal) ||
                        (knownDetails != null && knownDetails.IsCounterProposal);
                    string folderId = ReadConversationValue<string>(() => ((dynamic)folder).EntryID);
                    DateTime? receivedTime = ReadConversationDate(() => ((dynamic)item).ReceivedTime);
                    DateTime? sentTime = ReadConversationDate(() => ((dynamic)item).SentOn);
                    DateTime? date = sentTime ?? receivedTime ?? ReadConversationDate(() => ((dynamic)item).CreationTime);
                    string folderName = ReadConversationValue<string>(() => ((dynamic)folder).FolderPath);
                    if (string.IsNullOrEmpty(folderName))
                        folderName = ReadConversationValue<string>(() => ((dynamic)folder).Name);
                    string subject = ReadConversationValue<string>(() => ((dynamic)item).Subject) ??
                        (fallback == null ? null : fallback.Subject);
                    string fallbackSender = NormalizeDisplayName(fallback == null ? null : fallback.Sender);
                    if (IsMailClass(messageClass))
                    {
                        OutlookMessageDirection folderDirection = ReadFolderDirection(folder, storeId, folderId);
                        direction = ReadStampedDirection(folderDirection, fields);
                        if (!string.IsNullOrWhiteSpace(subject) &&
                            ((fields.Sender == null && fallbackSender == null) ||
                                (direction == OutlookMessageDirection.Unknown && !fields.IsUnsent) ||
                                (fields.Recipient == null && direction == OutlookMessageDirection.Outgoing)))
                        {
                            fields = fields.WithFallback(ReadFolderMailFields(folder, entryId, subject));
                            direction = ReadStampedDirection(folderDirection, fields);
                        }
                        if (direction == OutlookMessageDirection.Unknown && !fields.IsUnsent &&
                            sentTime.HasValue && IsOwnSender(storeId, fields))
                            direction = OutlookMessageDirection.Outgoing;
                    }
                    isUnsent = fields.IsUnsent;
                    return new MailPreview
                    {
                        EntryId = entryId,
                        StoreId = storeId,
                        MessageClass = messageClass,
                        MeetingStatus = ReadMeetingStatus(item, messageClass, counterProposal),
                        FolderEntryId = folderId,
                        SearchKey = (details == null ? null : details.SearchKey) ??
                            (fallback == null ? null : fallback.SearchKey),
                        Subject = subject ?? "",
                        Sender = fields.Sender ?? fallbackSender ?? "",
                        SenderAddress = fields.SenderAddress ?? fields.FromAddress ??
                            (fallback == null ? null : fallback.SenderAddress),
                        Recipient = fields.Recipient ?? (fallback == null ? null : fallback.Recipient),
                        InternetMessageId = (details == null ? null : details.MessageId) ??
                            (knownDetails == null ? null : knownDetails.MessageId) ??
                            (fallback == null ? null : fallback.InternetMessageId),
                        FolderName = folderName ?? (fallback == null ? "" : fallback.FolderName),
                        Received = date ?? (fallback == null ? DateTime.MinValue : fallback.Received),
                        Importance = ReadImportance(ReadConversationValue<object>(() => ((dynamic)item).Importance),
                            fallback == null ? TickerImportance.Normal : fallback.Importance)
                    };
                }
                finally
                {
                    Release(folder);
                }
            }

            private static string ReadMessageClass(object item, string tableClass, string fallbackClass)
            {
                if (HasSpecificMessageClass(tableClass))
                    return tableClass;
                string itemClass = ReadConversationValue<string>(() => ((dynamic)item).MessageClass);
                if (HasSpecificMessageClass(itemClass))
                    return itemClass;
                if (HasSpecificMessageClass(fallbackClass))
                    return fallbackClass;

                switch (ReadConversationValue<int>(() => (int)((dynamic)item).Class))
                {
                    case AppointmentItemClass: return "IPM.Appointment";
                    case MailItemClass: return "IPM.Note";
                    case MeetingRequestItemClass: return "IPM.Schedule.Meeting.Request";
                    case MeetingCancellationItemClass: return "IPM.Schedule.Meeting.Canceled";
                    case MeetingDeclineItemClass: return "IPM.Schedule.Meeting.Resp.Neg";
                    case MeetingAcceptItemClass: return "IPM.Schedule.Meeting.Resp.Pos";
                    case MeetingTentativeItemClass: return "IPM.Schedule.Meeting.Resp.Tent";
                    case MeetingForwardNotificationItemClass: return "IPM.Schedule.Meeting.Notification.Forward";
                    default: return itemClass ?? tableClass ?? fallbackClass;
                }
            }

            private static bool HasSpecificMessageClass(string messageClass)
            {
                return messageClass != null && (IsMailClass(messageClass) ||
                    messageClass.StartsWith("REPORT.", StringComparison.OrdinalIgnoreCase) ||
                    (ConversationMeeting.Classify(messageClass) != ConversationMeetingStatus.None &&
                     !string.Equals(messageClass, "IPM.Schedule.Meeting", StringComparison.OrdinalIgnoreCase) &&
                     !string.Equals(messageClass, "IPM.Schedule.Meeting.Resp", StringComparison.OrdinalIgnoreCase)));
            }

            private static ConversationMeetingStatus ReadMeetingStatus(object item, string messageClass, bool counterProposal)
            {
                ConversationMeetingStatus status = ConversationMeeting.Classify(messageClass);
                if (counterProposal && (status == ConversationMeetingStatus.Accepted ||
                    status == ConversationMeetingStatus.Declined || status == ConversationMeetingStatus.Tentative))
                    return ConversationMeetingStatus.CounterProposal;

                if (status == ConversationMeetingStatus.Meeting &&
                    messageClass.StartsWith("IPM.Appointment", StringComparison.OrdinalIgnoreCase))
                {
                    switch (ReadConversationValue<int>(() => (int)((dynamic)item).ResponseStatus))
                    {
                        case ResponseTentative: return ConversationMeetingStatus.Tentative;
                        case ResponseAccepted: return ConversationMeetingStatus.Accepted;
                        case ResponseDeclined: return ConversationMeetingStatus.Declined;
                    }
                }
                return status;
            }

            private void RecordRelationship(object item, Tuple<string, string> key, ConversationMetadata details,
                ConversationMetadata knownDetails)
            {
                ConversationRelationship previous;
                relationships.TryGetValue(key, out previous);
                var canonical = details == null ? default(ConversationRelationship) : details.Relationship;
                var alias = knownDetails == null ? default(ConversationRelationship) : knownDetails.Relationship;
                string replyTo = canonical.ReplyTo ?? alias.ReplyTo ?? previous.ReplyTo;
                string originalId = canonical.OriginalMessageId ?? alias.OriginalMessageId ?? previous.OriginalMessageId;
                string index = canonical.Index ?? alias.Index ?? previous.Index ??
                    NormalizeConversationIndex(ReadConversationValue<string>(() => ((dynamic)item).ConversationIndex));
                if (replyTo != null || index != null || originalId != null)
                    relationships[key] = new ConversationRelationship(replyTo, index, originalId);
            }

            private ConversationMailFields ReadFolderMailFields(object folder, string entryId, string subject)
            {
                // A subject filter limits the rows to inspect. Only an Outlook item ID match
                // in the item's own folder can supply its sender or delivery properties.
                token.ThrowIfCancellationRequested();
                object table = null;
                object columns = null;
                try
                {
                    string filter = "[Subject] = '" + subject.Replace("'", "''") + "'";
                    table = ((dynamic)folder).GetTable(filter, UserItems);
                    if (table == null)
                        return default(ConversationMailFields);
                    columns = ((dynamic)table).Columns;
                    var mailColumns = new ConversationMailColumns(columns);
                    while (!((dynamic)table).EndOfTable)
                    {
                        token.ThrowIfCancellationRequested();
                        object row = ((dynamic)table).GetNextRow();
                        if (row == null)
                            return default(ConversationMailFields);
                        try
                        {
                            if (CompareOutlookIds(session, entryId, ReadConversationText(row, "EntryID")))
                                return mailColumns.Read(row);
                        }
                        finally
                        {
                            Release(row);
                        }
                    }
                    return default(ConversationMailFields);
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
                    return default(ConversationMailFields);
                }
                finally
                {
                    Release(columns);
                    Release(table);
                }
            }

            private OutlookMessageDirection ReadFolderDirection(object folder, string storeId, string folderId)
            {
                if (string.IsNullOrEmpty(folderId))
                    return OutlookMessageDirection.Unknown;
                var key = OutlookReadResult.Key(storeId, folderId);
                OutlookMessageDirection direction;
                if (folderDirections.TryGetValue(key, out direction))
                    return direction;

                ConversationFolders defaults;
                if (!foldersByStore.TryGetValue(storeId, out defaults))
                {
                    object store = ReadConversationValue<object>(() => ((dynamic)folder).Store);
                    try
                    {
                        defaults = new ConversationFolders(ReadDefaultFolderId(store, SentMailFolder),
                            ReadDefaultFolderId(store, InboxFolder));
                        foldersByStore.Add(storeId, defaults);
                    }
                    finally
                    {
                        Release(store);
                    }
                }

                if (CompareOutlookIds(session, folderId, defaults.Sent))
                    direction = OutlookMessageDirection.Outgoing;
                else if (CompareOutlookIds(session, folderId, defaults.Inbox))
                    direction = OutlookMessageDirection.Incoming;
                else
                    direction = OutlookMessageDirection.Unknown;
                folderDirections.Add(key, direction);
                return direction;
            }

            private static OutlookMessageDirection ReadStampedDirection(OutlookMessageDirection folderDirection,
                ConversationMailFields fields)
            {
                if (fields.IsUnsent)
                    return OutlookMessageDirection.Unknown;
                if (folderDirection != OutlookMessageDirection.Unknown)
                    return folderDirection;
                if (fields.HasIncomingStamp)
                    return OutlookMessageDirection.Incoming;
                if (fields.HasSentFolderStamp)
                    return OutlookMessageDirection.Outgoing;
                return OutlookMessageDirection.Unknown;
            }

            private bool IsOwnSender(string storeId, ConversationMailFields fields)
            {
                if (session == null || (fields.SenderAddress == null && fields.FromAddress == null))
                    return false;
                HashSet<string> addresses;
                if (!accountAddressesByStore.TryGetValue(storeId, out addresses))
                {
                    addresses = ReadAccountAddresses(storeId);
                    accountAddressesByStore.Add(storeId, addresses);
                }
                return addresses.Contains(fields.SenderAddress) || addresses.Contains(fields.FromAddress);
            }

            private HashSet<string> ReadAccountAddresses(string storeId)
            {
                var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                object accounts = ReadConversationValue<object>(() => ((dynamic)session).Accounts);
                try
                {
                    int count = accounts == null ? 0 : ReadConversationValue<int>(() => ((dynamic)accounts).Count);
                    for (int index = 1; index <= count; index++)
                    {
                        token.ThrowIfCancellationRequested();
                        object account = ReadConversationValue<object>(() => ((dynamic)accounts)[index]);
                        object deliveryStore = null;
                        try
                        {
                            if (account == null)
                                continue;
                            deliveryStore = ReadConversationValue<object>(() => ((dynamic)account).DeliveryStore);
                            if (deliveryStore == null || !CompareOutlookIds(session, storeId,
                                ReadConversationValue<string>(() => ((dynamic)deliveryStore).StoreID)))
                                continue;

                            // Use only address-shaped account identifiers from this configured delivery store.
                            // Account.SmtpAddress is protected by the Outlook Object Model Guard.
                            string username = TickerOptions.NormalizeSenderAddress(
                                ReadConversationValue<string>(() => ((dynamic)account).UserName), true);
                            string mailbox = TickerOptions.NormalizeSenderAddress(
                                ReadConversationValue<string>(() => ((dynamic)deliveryStore).DisplayName), true);
                            if (username != null)
                                addresses.Add(username);
                            if (mailbox != null)
                                addresses.Add(mailbox);
                        }
                        finally
                        {
                            Release(deliveryStore);
                            Release(account);
                        }
                    }
                }
                finally
                {
                    Release(accounts);
                }
                return addresses;
            }

            private static string ReadDefaultFolderId(object store, int type)
            {
                if (store == null)
                    return null;
                object folder = ReadConversationValue<object>(() => ((dynamic)store).GetDefaultFolder(type));
                try
                {
                    return folder == null ? null : ReadConversationValue<string>(() => ((dynamic)folder).EntryID);
                }
                finally
                {
                    Release(folder);
                }
            }

            private OutlookReplyToStatus FindReplyTo(out int? replyToId)
            {
                replyToId = null;
                ConversationRelationship relationship = ReadRelationship(selectedNode);
                string replyTo = ReadExplicitReplyTo(selectedNode, relationship);
                if (replyTo != null)
                {
                    OutlookConversationNode match = null;
                    bool ambiguous = false;
                    foreach (OutlookConversationNode node in nodes)
                    {
                        if (node.Id == selectedNode.Id || node.Message.InternetMessageId != replyTo ||
                            OutlookReadReceipts.IsReceiptClass(node.Message.MessageClass))
                            continue;
                        if (node.Id == selectedNode.ParentId)
                        {
                            replyToId = node.Id;
                            return OutlookReplyToStatus.Confirmed;
                        }
                        if (match != null)
                            ambiguous = true;
                        match = node;
                    }
                    if (match != null && !ambiguous && !WouldCreateCycle(selectedNode.Id, match.Id))
                    {
                        replyToId = match.Id;
                        return OutlookReplyToStatus.Confirmed;
                    }
                    return OutlookReplyToStatus.Unavailable;
                }
                replyToId = selectedNode.ParentId;
                if (replyToId.HasValue)
                {
                    if (selectedNode.ParentInferred)
                        return OutlookReplyToStatus.Inferred;
                    return selectedNode.ParentFromHeader ? OutlookReplyToStatus.Confirmed : OutlookReplyToStatus.Outlook;
                }
                if (ParentConversationIndex(relationship.Index) != null || outlookParents.ContainsKey(selectedNode.Id) ||
                    ReadExplicitOriginal(selectedNode, relationship) != null)
                    return OutlookReplyToStatus.Unavailable;
                return OutlookReplyToStatus.None;
            }

            private static string ReadConversationText(object row, string column)
            {
                return column == null ? null : ReadOptionalValue(row, column) as string;
            }

            private static string ReadConversationBinaryKey(object row, string column)
            {
                return column == null ? null : ReadSearchKey(ReadConversationValue<byte[]>(() => ReadOptionalValue(row, column)));
            }

            private static string ReadConversationIndex(object row, string column)
            {
                if (column == null)
                    return null;
                byte[] bytes = ReadConversationValue<byte[]>(() => ReadOptionalValue(row, column));
                return bytes != null && bytes.Length < TableValueLimit
                    ? NormalizeConversationIndex(BitConverter.ToString(bytes).Replace("-", "")) : null;
            }

            private static string NormalizeConversationIndex(string hex)
            {
                if (hex == null || hex.Length < ConversationIndexHeaderLength ||
                    (hex.Length - ConversationIndexHeaderLength) % ConversationIndexLevelLength != 0 ||
                    !hex.StartsWith("01", StringComparison.Ordinal))
                    return null;
                foreach (char character in hex)
                {
                    if (!Uri.IsHexDigit(character))
                        return null;
                }
                return hex.ToUpperInvariant();
            }

            private static string ParentConversationIndex(string index)
            {
                return index != null && index.Length > ConversationIndexHeaderLength
                    ? index.Substring(0, index.Length - ConversationIndexLevelLength) : null;
            }

            private sealed class ConversationMailColumns
            {
                private readonly string senderName;
                private readonly string fromName;
                private readonly string senderSmtp;
                private readonly string senderEmail;
                private readonly string fromSmtp;
                private readonly string fromEmail;
                private readonly string recipient;
                private readonly string receivedBy;
                private readonly string receivedByName;
                private readonly string receivedRepresenting;
                private readonly string receivedBySmtp;
                private readonly string sentMailFolder;
                private readonly string flags;

                internal ConversationMailColumns(object columns)
                {
                    senderName = AddTextColumn(columns, SenderNameColumn, SenderNameAnsiColumn);
                    fromName = AddTextColumn(columns, FromNameColumn, FromNameAnsiColumn);
                    senderSmtp = AddTextColumn(columns, SenderSmtpColumn, SenderSmtpAnsiColumn);
                    senderEmail = AddTextColumn(columns, SenderEmailColumn, SenderEmailAnsiColumn);
                    fromSmtp = AddTextColumn(columns, FromSmtpColumn, FromSmtpAnsiColumn);
                    fromEmail = AddTextColumn(columns, FromEmailColumn, FromEmailAnsiColumn);
                    recipient = AddTextColumn(columns, RecipientColumn, RecipientAnsiColumn);
                    receivedBy = AddOptionalColumn(columns, ReceivedByEntryIdColumn);
                    receivedByName = AddTextColumn(columns, ReceivedByNameColumn, ReceivedByNameAnsiColumn);
                    receivedRepresenting = AddOptionalColumn(columns, ReceivedRepresentingEntryIdColumn);
                    receivedBySmtp = AddTextColumn(columns, ReceivedBySmtpColumn, ReceivedBySmtpAnsiColumn);
                    sentMailFolder = AddOptionalColumn(columns, SentMailEntryIdColumn);
                    flags = AddOptionalColumn(columns, MessageFlagsColumn);
                }

                internal ConversationMailFields Read(object row)
                {
                    return new ConversationMailFields(
                        NormalizeDisplayName(ReadConversationText(row, senderName)) ??
                            NormalizeDisplayName(ReadConversationText(row, fromName)),
                        ReadAddress(row, senderSmtp) ?? ReadAddress(row, senderEmail),
                        ReadAddress(row, fromSmtp) ?? ReadAddress(row, fromEmail),
                        ReadConversationText(row, recipient),
                        ReadConversationBinaryKey(row, receivedBy) != null ||
                            ReadConversationBinaryKey(row, receivedRepresenting) != null ||
                            NormalizeDisplayName(ReadConversationText(row, receivedByName)) != null ||
                            ReadAddress(row, receivedBySmtp) != null,
                        ReadConversationBinaryKey(row, sentMailFolder) != null,
                        flags != null && (ReadConversationValue<int>(() => ReadOptionalValue(row, flags)) &
                            UnsentMessageFlag) != 0);
                }

                private static string ReadAddress(object row, string column)
                {
                    return TickerOptions.NormalizeSenderAddress(ReadConversationText(row, column), true);
                }
            }

            private static DateTime? ReadConversationDate(Func<object> read)
            {
                DateTime? value = ReadConversationValue<DateTime?>(read);
                // Outlook returns a date in 4501 for missing mail timestamps.
                return value.HasValue && value.Value.Year < 4501 && value.Value != DateTime.MinValue ? value : null;
            }

            internal static T ReadConversationValue<T>(Func<object> read)
            {
                try
                {
                    object value = read();
                    return value is T ? (T)value : default(T);
                }
                catch (Exception error)
                {
                    if (!IsConversationProviderFailure(error) && !(error is RuntimeBinderException))
                        throw;
                    // Conversation nodes can also be meeting requests and posts.
                    return default(T);
                }
            }

            private static bool IsConversationProviderFailure(Exception error)
            {
                return error is COMException || IsRejectedOutlookArgument(error) ||
                    error is UnauthorizedAccessException || error is NotImplementedException;
            }
        }

        private sealed class ConversationFrame
        {
            internal readonly object Items;
            internal readonly int Count;
            internal readonly int? ParentId;
            internal int NextIndex;

            internal ConversationFrame(object items, int count, int? parentId)
            {
                Items = items;
                Count = count;
                ParentId = parentId;
            }
        }

        private sealed class ConversationMetadata
        {
            internal readonly string EntryId;
            internal readonly string StoreId;
            internal readonly string MessageId;
            internal readonly ConversationRelationship Relationship;
            internal readonly string MessageClass;
            internal readonly string SearchKey;
            internal readonly OutlookReceiptEvidence ReceiptEvidence;
            internal readonly ConversationMailFields Mail;
            internal readonly bool IsCounterProposal;

            internal ConversationMetadata(string entryId, string storeId, string messageId, ConversationRelationship relationship,
                string messageClass, string searchKey, OutlookReceiptEvidence receiptEvidence,
                ConversationMailFields mail, bool isCounterProposal)
            {
                EntryId = entryId;
                StoreId = storeId;
                MessageId = messageId;
                Relationship = relationship;
                MessageClass = messageClass;
                SearchKey = searchKey;
                ReceiptEvidence = receiptEvidence;
                Mail = mail;
                IsCounterProposal = isCounterProposal;
            }
        }

        private struct ConversationRelationship
        {
            internal readonly string ReplyTo;
            internal readonly string Index;
            internal readonly string OriginalMessageId;

            internal ConversationRelationship(string replyTo, string index, string originalMessageId)
            {
                ReplyTo = replyTo;
                Index = index;
                OriginalMessageId = originalMessageId;
            }
        }

        private struct ConversationMailFields
        {
            internal readonly string Sender;
            internal readonly string SenderAddress;
            internal readonly string FromAddress;
            internal readonly string Recipient;
            internal readonly bool HasIncomingStamp;
            internal readonly bool HasSentFolderStamp;
            internal readonly bool IsUnsent;

            internal ConversationMailFields(string sender, string senderAddress, string fromAddress, string recipient,
                bool hasIncomingStamp, bool hasSentFolderStamp, bool isUnsent)
            {
                Sender = sender;
                SenderAddress = senderAddress;
                FromAddress = fromAddress;
                Recipient = recipient;
                HasIncomingStamp = hasIncomingStamp;
                HasSentFolderStamp = hasSentFolderStamp;
                IsUnsent = isUnsent;
            }

            internal ConversationMailFields WithFallback(ConversationMailFields fallback)
            {
                return new ConversationMailFields(Sender ?? fallback.Sender,
                    SenderAddress ?? fallback.SenderAddress, FromAddress ?? fallback.FromAddress,
                    Recipient ?? fallback.Recipient,
                    HasIncomingStamp || fallback.HasIncomingStamp, HasSentFolderStamp || fallback.HasSentFolderStamp,
                    IsUnsent || fallback.IsUnsent);
            }
        }

        private sealed class ConversationFolders
        {
            internal readonly string Sent;
            internal readonly string Inbox;

            internal ConversationFolders(string sent, string inbox)
            {
                Sent = sent;
                Inbox = inbox;
            }
        }
    }
}
