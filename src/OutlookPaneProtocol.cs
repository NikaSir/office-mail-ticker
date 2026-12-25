using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OutlookMailTicker
{
    internal enum PaneDirection { Unknown, Incoming, Outgoing }
    internal enum PaneReplyStatus { None, Confirmed, Outlook, Unavailable, Inferred }

    internal sealed class PaneAttachment
    {
        internal readonly int NodeId, Index;
        internal readonly string Name, Hash;
        internal readonly long Size;
        internal PaneAttachment(int nodeId, string name, long size, string hash) : this(nodeId,name,size,hash,0) {}
        internal PaneAttachment(int nodeId,string name,long size,string hash,int index)
        { NodeId=nodeId; Name=name; Size=size; Hash=hash??""; Index=index; }
    }

    internal sealed class PaneConversation
    {
        internal readonly string Status;
        internal readonly PaneMessage[] Nodes;
        internal readonly int? SelectedId;
        internal readonly int? ReplyToId;
        internal readonly PaneReplyStatus ReplyToStatus;
        internal readonly bool IsPartial;
        internal PaneAttachment[] Attachments = new PaneAttachment[0];
        internal bool AttachmentsPartial;

        internal PaneConversation(string status, PaneMessage[] nodes, int? selectedId, int? replyToId,
            PaneReplyStatus replyToStatus, bool isPartial)
        {
            Status = status;
            Nodes = nodes;
            SelectedId = selectedId;
            ReplyToId = replyToId;
            ReplyToStatus = replyToStatus;
            IsPartial = isPartial;
        }

        internal static PaneConversation Message(string status)
        {
            return new PaneConversation(status, new PaneMessage[0], null, null, PaneReplyStatus.None, false);
        }
    }

    internal sealed class PaneMessage
    {
        internal readonly int Id;
        internal readonly int? ParentId;
        internal readonly string EntryId;
        internal readonly string StoreId;
        internal readonly string Sender;
        internal readonly string Subject;
        internal readonly string Folder;
        internal readonly DateTime Date;
        internal readonly PaneDirection Direction;
        internal readonly bool IsUnread;
        internal readonly bool IsReadConfirmed;
        internal readonly bool IsDeliveryConfirmed;
        internal readonly bool ParentFromHeader;
        internal readonly bool ParentInferred;
        internal readonly ConversationMeetingStatus MeetingStatus;

        internal PaneMessage(int id, int? parentId, string entryId, string storeId, string sender,
            string subject, string folder, DateTime date, PaneDirection direction, bool isUnread,
            bool isReadConfirmed, bool parentFromHeader, bool parentInferred,
            ConversationMeetingStatus meetingStatus = ConversationMeetingStatus.None, bool isDeliveryConfirmed = false)
        {
            Id = id;
            ParentId = parentId;
            EntryId = entryId;
            StoreId = storeId;
            Sender = sender;
            Subject = subject;
            Folder = folder;
            Date = date;
            Direction = direction;
            IsUnread = isUnread;
            IsReadConfirmed = isReadConfirmed;
            IsDeliveryConfirmed = isDeliveryConfirmed;
            ParentFromHeader = parentFromHeader;
            ParentInferred = parentInferred;
            MeetingStatus = meetingStatus;
        }
    }

    internal static class OutlookPaneProtocol
    {
        internal const string WorkerSwitch = "--outlook-tree-pane";
        internal const int MaximumNodes = 4096;
        internal const byte LegacyVersion = 1;
        internal const byte CurrentVersion = 2;
        internal const byte AttachmentVersion = 3;
        internal const byte IndexedAttachmentVersion = 4;
        internal const byte ReceiptVersion = 5;
        internal const byte ReceiptAttachmentVersion = 6;

        internal static bool HasIndexedAttachments(byte version)
        {
            return version == IndexedAttachmentVersion || version == ReceiptAttachmentVersion;
        }
        internal const int MaximumAttachments = 1024;
        private const byte Request = (byte)'Q';
        private const byte Response = (byte)'R';
        private const int MaximumIdLength = 4096;
        private const int MaximumRequestLength = 2 * (sizeof(int) + MaximumIdLength);
        private const int MaximumResponseLength = 16 * 1024 * 1024;
        private const int MaximumTextLength = 64 * 1024;
        private static readonly Encoding ReadEncoding = new UTF8Encoding(false, true);
        private static readonly Encoding WriteEncoding = new UTF8Encoding(false);

        internal static void WriteRequest(Stream output, string entryId, string storeId, byte version = CurrentVersion)
        {
            if (!IsValidId(entryId) || !IsValidId(storeId))
                throw new ArgumentException("The selected Outlook item must have valid identifiers.");
            using (var payload = new MemoryStream())
            using (var writer = NewWriter(payload))
            {
                WriteString(writer, entryId);
                WriteString(writer, storeId);
                WriteFrame(output, Request, version, payload);
            }
        }

        internal static Tuple<string, string> ReadRequest(Stream input, out byte version, bool firstRequest = false)
        {
            using (MemoryStream payload = ReadFrame(input, Request, MaximumRequestLength, out version, firstRequest))
            {
                if (payload == null)
                    return null;
                using (var reader = NewReader(payload))
                {
                    string entryId = ReadString(reader, MaximumIdLength);
                    string storeId = ReadString(reader, MaximumIdLength);
                    if (!IsValidId(entryId) || !IsValidId(storeId) || payload.Position != payload.Length)
                        throw InvalidFrame();
                    return Tuple.Create(entryId, storeId);
                }
            }
        }

        internal static void WriteConversation(Stream output, PaneConversation conversation, byte version = CurrentVersion)
        {
            if (conversation.Nodes.Length > MaximumNodes)
                throw InvalidFrame();
            using (var payload = new MemoryStream())
            using (var writer = NewWriter(payload))
            {
                WriteString(writer, conversation.Status);
                writer.Write(conversation.Nodes.Length);
                WriteId(writer, conversation.SelectedId);
                WriteId(writer, conversation.ReplyToId);
                writer.Write((byte)conversation.ReplyToStatus);
                writer.Write(conversation.IsPartial);
                foreach (PaneMessage node in conversation.Nodes)
                {
                    WriteNode(writer, node, version);
                    if (payload.Length > MaximumResponseLength)
                        throw InvalidFrame();
                }
                if ((version == AttachmentVersion || HasIndexedAttachments(version)))
                {
                    if(conversation.Attachments.Length>MaximumAttachments)throw InvalidFrame();
                    writer.Write(conversation.AttachmentsPartial);
                    writer.Write(conversation.Attachments.Length);
                    foreach(var attachment in conversation.Attachments)
                    {
                        if(attachment.NodeId<0 || attachment.Size<0 || String.IsNullOrEmpty(attachment.Name) ||
                            (attachment.Hash.Length!=0 && (attachment.Hash.Length!=64 || !IsValidId(attachment.Hash)))) throw InvalidFrame();
                        writer.Write(attachment.NodeId); WriteString(writer,attachment.Name);
                        writer.Write(attachment.Size); WriteString(writer,attachment.Hash);
                        if(HasIndexedAttachments(version)){if(attachment.Index<1||attachment.Index>MaximumAttachments)throw InvalidFrame();writer.Write(attachment.Index);}
                    }
                }
                if(payload.Length>MaximumResponseLength)throw InvalidFrame();
                WriteFrame(output, Response, version, payload);
            }
        }

        internal static PaneConversation ReadConversation(Stream input, byte expectedVersion = CurrentVersion)
        {
            byte version;
            using (MemoryStream payload = ReadFrame(input, Response, MaximumResponseLength, out version))
            {
                if (payload == null)
                    return null;
                if (version != expectedVersion)
                    throw InvalidFrame();
                using (var reader = NewReader(payload))
                {
                    string status = ReadString(reader, MaximumTextLength);
                    int count = reader.ReadInt32();
                    int? selectedId = ReadId(reader);
                    int? replyToId = ReadId(reader);
                    byte replyStatus = reader.ReadByte();
                    bool isPartial = ReadBoolean(reader);
                    if (count < 0 || count > MaximumNodes || replyStatus > (byte)PaneReplyStatus.Inferred)
                        throw InvalidFrame();

                    var nodes = new PaneMessage[count];
                    for (int index = 0; index < count; index++)
                        nodes[index] = ReadNode(reader, version);
                    ValidateTree(nodes, selectedId, replyToId);
                    var result = new PaneConversation(status,nodes,selectedId,replyToId,(PaneReplyStatus)replyStatus,isPartial);
                    if((version==AttachmentVersion || HasIndexedAttachments(version)))
                    {
                        result.AttachmentsPartial=ReadBoolean(reader);
                        int length=reader.ReadInt32();
                        if(length<0||length>MaximumAttachments)throw InvalidFrame();
                        var ids=new HashSet<int>();foreach(var node in nodes)ids.Add(node.Id);
                        result.Attachments=new PaneAttachment[length];
                        for(int i=0;i<length;i++)
                        {
                            int nodeId=reader.ReadInt32(); string name=ReadString(reader,MaximumTextLength);
                            long size=reader.ReadInt64(); string hash=ReadString(reader,64);
                            if(!ids.Contains(nodeId)||size<0||String.IsNullOrEmpty(name)||
                                (hash.Length!=0&&(hash.Length!=64||!IsValidId(hash))))throw InvalidFrame();
                            int ordinal=HasIndexedAttachments(version)?reader.ReadInt32():0;
                            if(HasIndexedAttachments(version)&&(ordinal<1||ordinal>MaximumAttachments))throw InvalidFrame();
                            result.Attachments[i]=new PaneAttachment(nodeId,name,size,hash,ordinal);
                        }
                    }
                    if(payload.Position!=payload.Length)throw InvalidFrame();
                    return result;
                }
            }
        }

        internal static bool IsValidId(string id)
        {
            if (string.IsNullOrEmpty(id) || id.Length > MaximumIdLength || id.Length % 2 != 0)
                return false;
            foreach (char character in id)
                if (!Uri.IsHexDigit(character))
                    return false;
            return true;
        }

        private static void WriteNode(BinaryWriter writer, PaneMessage node, byte version)
        {
            writer.Write(node.Id);
            WriteId(writer, node.ParentId);
            bool canOpen = IsValidId(node.EntryId) && IsValidId(node.StoreId);
            WriteString(writer, canOpen ? node.EntryId : "");
            WriteString(writer, canOpen ? node.StoreId : "");
            WriteString(writer, node.Sender);
            WriteString(writer, node.Subject);
            WriteString(writer, node.Folder);
            writer.Write(node.Date.ToBinary());
            writer.Write((byte)node.Direction);
            writer.Write(node.IsUnread);
            writer.Write(node.IsReadConfirmed);
            if (version >= ReceiptVersion) writer.Write(node.IsDeliveryConfirmed);
            writer.Write(node.ParentFromHeader);
            writer.Write(node.ParentInferred);
            if (version >= CurrentVersion)
            {
                int meetingStatus = (int)node.MeetingStatus;
                if (!ValidMeetingStatus(meetingStatus))
                    throw InvalidFrame();
                writer.Write((byte)meetingStatus);
            }
        }

        private static PaneMessage ReadNode(BinaryReader reader, byte version)
        {
            int id = reader.ReadInt32();
            int? parentId = ReadId(reader);
            string entryId = ReadString(reader, MaximumIdLength);
            string storeId = ReadString(reader, MaximumIdLength);
            string sender = ReadString(reader, MaximumTextLength);
            string subject = ReadString(reader, MaximumTextLength);
            string folder = ReadString(reader, MaximumTextLength);
            DateTime date = DateTime.FromBinary(reader.ReadInt64());
            byte direction = reader.ReadByte();
            if (id < 0 || direction > (byte)PaneDirection.Outgoing ||
                ((entryId.Length != 0 || storeId.Length != 0) && (!IsValidId(entryId) || !IsValidId(storeId))))
                throw InvalidFrame();
            bool isUnread = ReadBoolean(reader);
            bool isReadConfirmed = ReadBoolean(reader);
            bool isDeliveryConfirmed = version >= ReceiptVersion && ReadBoolean(reader);
            bool parentFromHeader = ReadBoolean(reader);
            bool parentInferred = ReadBoolean(reader);
            int meetingStatus = version >= CurrentVersion ? reader.ReadByte() : (int)ConversationMeetingStatus.None;
            if (!ValidMeetingStatus(meetingStatus))
                throw InvalidFrame();
            return new PaneMessage(id, parentId, entryId, storeId, sender, subject, folder, date,
                (PaneDirection)direction, isUnread, isReadConfirmed, parentFromHeader, parentInferred,
                (ConversationMeetingStatus)meetingStatus, isDeliveryConfirmed);
        }

        private static bool ValidMeetingStatus(int value)
        {
            return value >= (int)ConversationMeetingStatus.None && value <= (int)ConversationMeetingStatus.CounterProposal;
        }

        private static void ValidateTree(PaneMessage[] nodes, int? selectedId, int? replyToId)
        {
            var parents = new Dictionary<int, int?>();
            foreach (PaneMessage node in nodes)
            {
                if (parents.ContainsKey(node.Id))
                    throw InvalidFrame();
                parents.Add(node.Id, node.ParentId);
            }
            if ((selectedId.HasValue && !parents.ContainsKey(selectedId.Value)) ||
                (replyToId.HasValue && !parents.ContainsKey(replyToId.Value)))
                throw InvalidFrame();

            var visited = new HashSet<int>();
            foreach (PaneMessage node in nodes)
            {
                int? current = node.Id;
                var path = new HashSet<int>();
                while (current.HasValue && !visited.Contains(current.Value))
                {
                    if (!path.Add(current.Value) || !parents.TryGetValue(current.Value, out current))
                        throw InvalidFrame();
                }
                visited.UnionWith(path);
            }
        }

        private static void WriteFrame(Stream output, byte type, byte version, MemoryStream payload)
        {
            if (version != LegacyVersion && version != CurrentVersion && version != AttachmentVersion && version != IndexedAttachmentVersion &&
                    version != ReceiptVersion && version != ReceiptAttachmentVersion)
                throw InvalidFrame();
            using (var writer = NewWriter(output))
            {
                writer.Write(type);
                writer.Write(version);
                writer.Write((int)payload.Length);
                payload.WriteTo(output);
                writer.Flush();
            }
        }

        private static MemoryStream ReadFrame(Stream input, byte type, int limit, out byte version, bool firstRequest = false)
        {
            version = 0;
            int first = input.ReadByte();
            // .NET Framework's redirected StandardInput writer can emit a UTF-8 preamble at launch.
            if (firstRequest && first == 0xEF)
            {
                if (input.ReadByte() != 0xBB || input.ReadByte() != 0xBF)
                    throw InvalidFrame();
                first = input.ReadByte();
            }
            if (first < 0)
                return null;
            using (var reader = NewReader(input))
            {
                if (first != type)
                    throw InvalidFrame();
                version = reader.ReadByte();
                if (version != LegacyVersion && version != CurrentVersion && version != AttachmentVersion && version != IndexedAttachmentVersion &&
                    version != ReceiptVersion && version != ReceiptAttachmentVersion)
                    throw InvalidFrame();
                int count = reader.ReadInt32();
                if (count <= 0 || count > limit)
                    throw InvalidFrame();
                return new MemoryStream(ReadBytes(reader, count), false);
            }
        }

        private static void WriteString(BinaryWriter writer, string value)
        {
            byte[] data = WriteEncoding.GetBytes(value ?? "");
            if (data.Length > MaximumTextLength)
                throw InvalidFrame();
            writer.Write(data.Length);
            writer.Write(data);
        }

        private static string ReadString(BinaryReader reader, int limit)
        {
            int count = reader.ReadInt32();
            if (count < 0 || count > limit || count > reader.BaseStream.Length - reader.BaseStream.Position)
                throw InvalidFrame();
            return ReadEncoding.GetString(ReadBytes(reader, count));
        }

        private static byte[] ReadBytes(BinaryReader reader, int count)
        {
            byte[] data = reader.ReadBytes(count);
            if (data.Length != count)
                throw new EndOfStreamException();
            return data;
        }

        private static void WriteId(BinaryWriter writer, int? id)
        {
            writer.Write(id ?? -1);
        }

        private static int? ReadId(BinaryReader reader)
        {
            int value = reader.ReadInt32();
            if (value < -1)
                throw InvalidFrame();
            return value == -1 ? null : (int?)value;
        }

        private static bool ReadBoolean(BinaryReader reader)
        {
            byte value = reader.ReadByte();
            if (value > 1)
                throw InvalidFrame();
            return value != 0;
        }

        private static BinaryWriter NewWriter(Stream stream)
        {
            return new BinaryWriter(stream, WriteEncoding, true);
        }

        private static BinaryReader NewReader(Stream stream)
        {
            return new BinaryReader(stream, ReadEncoding, true);
        }

        private static InvalidDataException InvalidFrame()
        {
            return new InvalidDataException("Invalid Outlook pane message.");
        }
    }
}
