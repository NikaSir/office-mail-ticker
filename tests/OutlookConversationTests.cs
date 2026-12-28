using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using OutlookMailTicker;

internal static class OutlookConversationTests
{
    private const int MapiNoSupport = unchecked((int)0x80040102);
    private const int MapiNotFound = unchecked((int)0x8004010F);
    private const int InvalidArgument = unchecked((int)0x80070057);
    private const string StoreColumn = "https://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
    private const string StoreColumnHttp = "http://schemas.microsoft.com/mapi/proptag/0x0FFB0102";
    private const string InternetId = "http://schemas.microsoft.com/mapi/proptag/0x1035001F";
    private const string ReplyTo = "http://schemas.microsoft.com/mapi/proptag/0x1042001F";
    private const string ReplyToAnsi = "http://schemas.microsoft.com/mapi/proptag/0x1042001E";
    private const string OriginalMessageId = "http://schemas.microsoft.com/mapi/proptag/0x1046001F";
    private const string ConversationIndex = "http://schemas.microsoft.com/mapi/proptag/0x00710102";
    private const string Sender = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F";
    private const string SenderSmtp = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
    private const string FromName = "http://schemas.microsoft.com/mapi/proptag/0x0042001F";
    private const string DisplayTo = "http://schemas.microsoft.com/mapi/proptag/0x0E04001F";
    private const string ReceivedBy = "http://schemas.microsoft.com/mapi/proptag/0x003F0102";
    private const string ReceivedByName = "http://schemas.microsoft.com/mapi/proptag/0x0040001F";
    private const string SentMailFolder = "http://schemas.microsoft.com/mapi/proptag/0x0E0A0102";
    private const string MessageFlags = "http://schemas.microsoft.com/mapi/proptag/0x0E070003";
    private const string SearchKey = "http://schemas.microsoft.com/mapi/proptag/0x300B0102";
    private const string ParentSearchKey = "http://schemas.microsoft.com/mapi/proptag/0x00250102";
    private static readonly DateTime Date = new DateTime(2026, 12, 8, 12, 0, 0);

    internal static void Run()
    {
        ReadAcrossStoresAndPreserveBranches();
        DoNotSubstituteAncestorForMissingReply();
        DoNotClaimMissingOriginalWithoutReplyEvidence();
        DistinguishOutlookParentAndRoot();
        LinkSeparateForwardRootsFromOutlookIndex();
        LinkSeparateRootsFromExactReplyHeader();
        LinkOrdinaryMailFromOriginalMessageId();
        InferInlineForwardFromUniqueParticipantsAndTopic();
        KeepAmbiguousOrContradictoryInlineForwardsSeparate();
        KeepUnconfirmedConversationRootsSeparate();
        AvoidCyclicReplyLinks();
        HandleAmbiguousTransportIdentifier();
        RetainReadableNodesAfterFailure();
        ReadConversationWhenAnOptionalColumnRejectsAProperty();
        ContinueAfterRejectedNativeNodes();
        RecoverRejectedRootsFromConversationRows();
        ClearPartialNoticeAfterVerifiedTableRecovery();
        IgnoreHiddenReceiptsWhenVerifyingVisibleMembership();
        FillSenderFromVerifiedConversationAlias();
        ReadSenderFromMatchingFolderRow();
        KeepPartialNoticeWhenTableMembershipCannotBeVerified();
        RetrySelectedItemLookupWithoutStore();
        RejectAnUnrelatedSelectedItemAfterRetry();
        HandleUnavailableConversationAndCancellation();
        FoldReadReceiptsIntoTheMatchingOutgoingMessage();
        MatchReadReceiptsByOutlookCorrelationKeys();
        KeepAmbiguousAndConflictingReadReceiptsUnconfirmed();
        ReadReportEvidenceAndFolderDirectionFromOutlook();
        ReadMeetingStatusesFromOutlook();
        RecoverMessageClassFromOutlookItem();
        DistinguishMovedOutgoingFromDeliveredCopy();
        LeaveDirectionUnknownWhenOnlyTimestampsAreKnown();
        RecognizeDefaultSentFolderThroughOutlookAlias();
        RefreshSelectedDirectionFromVerifiedConversationAlias();
        KeepDirectionWhenAliasHasNoDeliveryEvidence();
        RecoverFailedTableAliasOnlyWithUniqueOutlookIdentity();
        RecoverHiddenReadReceiptFromConversationRow();
        Console.WriteLine("PASS Outlook conversation tree, direct reply references and partial reads");
    }

    private static void ReadAcrossStoresAndPreserveBranches()
    {
        var sent = new Message("same-id", "sent", "My original request") { SentOn = Date };
        var meeting = new Message("meeting", "archive", "Meeting request");
        var selected = new Message("same-id", "inbox", "Fresh reply with changed subject") { UnRead = true };
        var earlierReply = new Message("earlier", "archive", "Earlier reply");
        sent.Children.Add(meeting);
        sent.Children.Add(earlierReply);
        meeting.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { sent },
            new Row(sent, "<first@example.test>", null, "Original sender"),
            new Row(selected, "<fresh@example.test>", "<first@example.test>", "Reply sender"));

        OutlookConversationSnapshot result = Read(selected);
        Require(result.Nodes.Select(node => node.Message.Subject).SequenceEqual(
            new[] { "My original request", "Meeting request", "Fresh reply with changed subject", "Earlier reply" }),
            "The native branches should include messages from Sent and Archive and retain an intermediate meeting item.");
        Require(result.Nodes[0].ParentId == null && result.Nodes[1].ParentId == result.Nodes[0].Id &&
            result.Nodes[2].ParentId == result.Nodes[1].Id && result.Nodes[3].ParentId == result.Nodes[0].Id,
            "The native branch structure should remain intact when a mail header identifies an item in another branch.");
        Require(result.SelectedId == result.Nodes[2].Id && result.Nodes[2].IsUnread &&
            !result.Nodes[0].IsUnread && !result.IsPartial, "EntryID and StoreID together should identify the selected unread message.");
        Require(result.ReplyToId == result.Nodes[0].Id && result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "An exact header match must take priority over a different Outlook parent.");
        Require(result.Nodes[0].Message.Sender == "Original sender" && result.Nodes[0].Message.Received == Date &&
            result.Nodes[0].Message.FolderName == @"\sent\folder",
            "The sent item should keep metadata and the navigable store from the corresponding Outlook item.");
    }

    private static void DoNotSubstituteAncestorForMissingReply()
    {
        var outlookParent = new Message("older", "old", "Same subject");
        var selected = new Message("new", "inbox", "Same subject");
        outlookParent.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { outlookParent },
            new Row(outlookParent, "<older@example.test>", null, null),
            new Row(selected, "<new@example.test>", "<moved-or-deleted@example.test>", null));

        OutlookConversationSnapshot result = Read(selected);
        Require(result.Nodes.Length == 2 && result.ReplyToId == null &&
            result.ReplyToStatus == OutlookReplyToStatus.Unavailable,
            "An unavailable explicit parent must not be replaced by an Outlook ancestor with the same subject.");
    }

    private static void DoNotClaimMissingOriginalWithoutReplyEvidence()
    {
        var unavailableBranch = new Message("unavailable", "archive", "Another branch")
        {
            ChildrenFailure = RejectedArgument()
        };
        var selected = new Message("selected", "inbox", "RE: Project update");
        foreach (string header in new[] { null, "broken message ID", "<selected@example.test>" })
        {
            selected.Conversation = new Conversation(new[] { unavailableBranch, selected },
                new Row(selected, "<selected@example.test>", header, "Author"));
            OutlookConversationSnapshot result = Read(selected);
            Require(result.IsPartial && result.ReplyToStatus == OutlookReplyToStatus.None && result.ReplyToId == null,
                "A partial tree or RE subject cannot establish a missing original without a valid explicit reply link.");
        }

        var parent = new Message("parent", "sent", "Project update");
        parent.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { parent },
            new Row(parent, "<parent@example.test>", null, "Author"),
            new Row(selected, "<selected@example.test>", "broken message ID", "Responder"));
        OutlookConversationSnapshot known = Read(selected);
        Require(known.ReplyToStatus == OutlookReplyToStatus.Outlook && known.ReplyToId == known.Nodes[0].Id,
            "An invalid explicit header cannot hide the parent provided by the Outlook tree.");

        selected.Conversation = new Conversation(new[] { selected },
            new Row(selected, "<selected@example.test>", "<missing@example.test>", "Responder"));
        OutlookConversationSnapshot missing = Read(selected);
        Require(!missing.IsPartial && missing.ReplyToStatus == OutlookReplyToStatus.Unavailable && missing.ReplyToId == null,
            "A valid reply header still reports an unavailable original when the referenced message is absent.");
    }

    private static void DistinguishOutlookParentAndRoot()
    {
        var first = new Message("first", "sent", "Start");
        var selected = new Message("second", "inbox", "Response");
        first.Children.Add(selected);
        var conversation = new Conversation(new[] { first }) { TableFailure = true };
        first.Conversation = selected.Conversation = conversation;

        OutlookConversationSnapshot reply = Read(selected);
        Require(reply.ReplyToStatus == OutlookReplyToStatus.Outlook && reply.ReplyToId == reply.Nodes[0].Id &&
            !reply.IsPartial && reply.Nodes[1].Message.Sender == "Selected sender",
            "The native parent and cached selected sender should survive an unavailable metadata table.");
        OutlookConversationSnapshot root = Read(first);
        Require(root.ReplyToStatus == OutlookReplyToStatus.None && root.ReplyToId == null,
            "A root in a complete tree has no Outlook parent.");
    }

    private static void LinkSeparateForwardRootsFromOutlookIndex()
    {
        var original = new Message("original", "sent", "Project update");
        var forward = new Message("forward", "inbox", "FW: Project update");
        byte[] index = RootIndex();
        byte[] forwardedIndex = index.Concat(new byte[] { 0, 0, 0, 1, 0x11 }).ToArray();
        foreach (bool indexInTable in new[] { true, false })
        {
            var originalRow = new Row(original, "<original@example.test>", null, "Original sender");
            var forwardRow = new Row(forward, "<forward@example.test>", null, "Forwarder");
            if (indexInTable)
            {
                originalRow.WithProperty(ConversationIndex, index);
                forwardRow.WithProperty(ConversationIndex, forwardedIndex);
            }
            else
            {
                original.ConversationIndex = BitConverter.ToString(index).Replace("-", "").ToLowerInvariant();
                forward.ConversationIndex = BitConverter.ToString(forwardedIndex).Replace("-", "");
            }
            foreach (Message[] roots in new[] { new[] { original, forward }, new[] { forward, original } })
            {
                forward.Conversation = new Conversation(roots, originalRow, forwardRow);
                OutlookConversationSnapshot result = Read(forward);
                OutlookConversationNode parent = result.Nodes.Single(node => node.Message.EntryId == original.EntryID);
                OutlookConversationNode child = result.Nodes.Single(node => node.Message.EntryId == forward.EntryID);
                Require(!result.IsPartial && parent.ParentId == null && child.ParentId == parent.Id &&
                    result.SelectedId == child.Id && result.ReplyToId == parent.Id &&
                    result.ReplyToStatus == OutlookReplyToStatus.Outlook,
                    "The exact preceding Outlook index level links a forward and its original in either root order.");
            }
        }
    }

    private static void LinkSeparateRootsFromExactReplyHeader()
    {
        var original = new Message("original", "sent", "Project update");
        var reply = new Message("reply", "inbox", "Changed subject");
        reply.Conversation = new Conversation(new[] { reply, original },
            new Row(original, "<original@example.test>", null, "Original sender"),
            new Row(reply, "<reply@example.test>", "<original@example.test>", "Responder"));
        OutlookConversationSnapshot result = Read(reply);
        OutlookConversationNode parent = result.Nodes.Single(node => node.Message.EntryId == original.EntryID);
        OutlookConversationNode child = result.Nodes.Single(node => node.Message.EntryId == reply.EntryID);
        Require(!result.IsPartial && child.ParentId == parent.Id && child.ParentFromHeader &&
            result.SelectedId == child.Id && result.ReplyToId == parent.Id &&
            result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "An exact reply header links native roots even when no messages needed recovery.");
    }

    private static void LinkOrdinaryMailFromOriginalMessageId()
    {
        var original = new Message("original", "work", "Original topic") { MessageClass = "IPM.Note" };
        var selected = new Message("selected", "work", "Changed topic") { MessageClass = "IPM.Note" };
        var originalRow = new Row(original, "<original@example.test>", null, "Originator");
        var selectedRow = new Row(selected, "<selected@example.test>", null, "Responder")
            .WithProperty(OriginalMessageId, "<original@example.test>");
        selected.Conversation = new Conversation(new[] { selected, original }, originalRow, selectedRow);

        OutlookConversationSnapshot result = Read(selected);
        OutlookConversationNode parent = result.Nodes.Single(node => node.Message.EntryId == original.EntryID);
        OutlookConversationNode child = result.Nodes.Single(node => node.Message.EntryId == selected.EntryID);
        Require(child.ParentId == parent.Id && !child.ParentInferred && result.ReplyToId == parent.Id &&
            result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "An exact original message ID can identify the parent of ordinary mail with no direct reply metadata.");

        selectedRow.WithProperty(ReplyTo, "<other-original@example.test>");
        RequireUnlinkedForward(selected, OutlookReplyToStatus.Unavailable,
            "An unresolved direct reply header takes precedence over a different original message ID.");
    }

    private static void InferInlineForwardFromUniqueParticipantsAndTopic()
    {
        var original = new Message("original", "work", "Project update", "sent-folder")
            { MessageClass = "IPM.Note", SentOn = Date };
        foreach (string subject in new[] { "FW: Re: PROJECT UPDATE", "\u200EFW\uFF1A Re: Project update" })
        {
            var forward = new Message("forward", "work", subject, "inbox-folder")
                { MessageClass = "IPM.Note", SentOn = Date.AddDays(6) };
            forward.Conversation = new Conversation(new[] { forward, original },
                new Row(original, null, null, "Originator").WithProperty(DisplayTo, " Forwarder "),
                new Row(forward, null, null, "Forwarder").WithProperty(DisplayTo, "Originator"));

            OutlookConversationSnapshot result = Read(forward);
            OutlookConversationNode parent = result.Nodes.Single(node => node.Message.EntryId == original.EntryID);
            OutlookConversationNode child = result.Nodes.Single(node => node.Message.EntryId == forward.EntryID);
            Require(!result.IsPartial && parent.ParentId == null && child.ParentId == parent.Id &&
                child.ParentInferred && result.SelectedId == child.Id && result.ReplyToId == parent.Id &&
                result.ReplyToStatus == OutlookReplyToStatus.Inferred,
                "Only an older outgoing message with the same topic and matching participants can be an inferred source.");
        }
    }

    private static void KeepAmbiguousOrContradictoryInlineForwardsSeparate()
    {
        var original = new Message("original", "work", "Project update", "sent-folder")
            { MessageClass = "IPM.Note", SentOn = Date };
        var duplicate = new Message("other", "work", "Project update", "sent-folder")
            { MessageClass = "IPM.Note", SentOn = Date.AddDays(1) };
        var forward = new Message("forward", "work", "FW: Project update", "inbox-folder")
            { MessageClass = "IPM.Note", SentOn = Date.AddDays(6) };
        var originalRow = new Row(original, "<original@example.test>", null, "Originator")
            .WithProperty(DisplayTo, "Forwarder");
        var forwardRow = new Row(forward, null, null, "Forwarder").WithProperty(DisplayTo, "Originator");
        forward.Conversation = new Conversation(new[] { original, duplicate, forward }, originalRow, forwardRow,
            new Row(duplicate, null, null, "Originator").WithProperty(DisplayTo, "Forwarder"));
        RequireUnlinkedForward(forward, OutlookReplyToStatus.None,
            "More than one plausible sent message cannot identify the original of a forward.");

        forward.Conversation = new Conversation(new[] { original, forward }, originalRow, forwardRow);
        original.SentOn = forward.SentOn;
        RequireUnlinkedForward(forward, OutlookReplyToStatus.None,
            "The original of an inline forward must predate the forward.");

        original.SentOn = Date;
        originalRow.WithProperty(DisplayTo, "Unrelated person");
        RequireUnlinkedForward(forward, OutlookReplyToStatus.None,
            "A matching subject cannot replace a matching participant.");

        originalRow.WithProperty(DisplayTo, "Forwarder");
        forwardRow.WithProperty(DisplayTo, "Unrelated person");
        RequireUnlinkedForward(forward, OutlookReplyToStatus.None,
            "A conflicting recipient of the forward cannot establish an inferred source.");

        forwardRow.WithProperty(DisplayTo, "Originator").WithProperty(ReplyTo, "<missing@example.test>");
        RequireUnlinkedForward(forward, OutlookReplyToStatus.Unavailable,
            "An unresolved explicit parent cannot be replaced by an inferred source.");
    }

    private static void RequireUnlinkedForward(Message message, OutlookReplyToStatus replyStatus, string description)
    {
        OutlookConversationSnapshot result = Read(message);
        Require(result.Nodes.All(node => node.ParentId == null) && result.ReplyToId == null &&
            result.ReplyToStatus == replyStatus, description);
    }

    private static void KeepUnconfirmedConversationRootsSeparate()
    {
        var original = new Message("original", "work", "Project update");
        var copy = new Message("copy", "work", "Project update");
        var forward = new Message("forward", "work", "FW: Project update");
        var originalRow = new Row(original, "<original@example.test>", null, "Original sender");
        var forwardRow = new Row(forward, "<forward@example.test>", null, "Forwarder");
        forward.Conversation = new Conversation(new[] { original, forward }, originalRow, forwardRow);
        OutlookConversationSnapshot sameSubject = Read(forward);
        Require(sameSubject.Nodes.All(node => node.ParentId == null) && sameSubject.ReplyToId == null &&
            sameSubject.ReplyToStatus == OutlookReplyToStatus.None,
            "A forward prefix and a matching subject do not establish an original message.");

        byte[] index = RootIndex();
        byte[] forwardedIndex = index.Concat(new byte[] { 0, 0, 0, 1, 0x11 }).ToArray();
        originalRow.WithProperty(ConversationIndex, index);
        forwardRow.WithProperty(ConversationIndex, forwardedIndex);
        forward.Conversation = new Conversation(new[] { original, copy, forward }, originalRow, forwardRow,
            new Row(copy, "<copy@example.test>", null, "Original sender").WithProperty(ConversationIndex, index));
        OutlookConversationSnapshot duplicates = Read(forward);
        Require(duplicates.Nodes.All(node => node.ParentId == null) && duplicates.ReplyToId == null &&
            duplicates.ReplyToStatus == OutlookReplyToStatus.Unavailable,
            "Two possible original messages with identical indexes leave the relationship unresolved.");

        forwardRow.WithProperty(ReplyTo, "<missing@example.test>").WithProperty(ReplyToAnsi, "<missing@example.test>");
        forward.Conversation = new Conversation(new[] { original, forward }, originalRow, forwardRow);
        OutlookConversationSnapshot explicitMissing = Read(forward);
        Require(explicitMissing.Nodes.All(node => node.ParentId == null) && explicitMissing.ReplyToId == null &&
            explicitMissing.ReplyToStatus == OutlookReplyToStatus.Unavailable,
            "An unresolved explicit reply header takes precedence over a different candidate from the index.");
    }

    private static byte[] RootIndex()
    {
        var index = new byte[22];
        index[0] = 0x01;
        index[6] = 0x12;
        index[21] = 0x42;
        return index;
    }

    private static void AvoidCyclicReplyLinks()
    {
        var first = new Message("first", "sent", "A");
        var second = new Message("second", "inbox", "B");
        second.Conversation = new Conversation(new[] { first, second },
            new Row(first, "<first@example.test>", "<second@example.test>", "First sender"),
            new Row(second, "<second@example.test>", "<first@example.test>", "Second sender"));
        OutlookConversationSnapshot result = Read(second);
        Require(result.Nodes.Length == 2 && result.Nodes.Any(node => node.ParentId == null),
            "Mutually referencing headers must leave at least one root and cannot create a cycle.");
        Require(!result.ReplyToId.HasValue ||
            result.Nodes.Single(node => node.Id == result.ReplyToId.Value).ParentId != result.SelectedId,
            "The original-message link must not point to a descendant of the selected message.");
    }

    private static void HandleAmbiguousTransportIdentifier()
    {
        var original = new Message("first", "sent", "Original");
        var copy = new Message("copy", "archive", "Copy");
        var selected = new Message("second", "inbox", "Reply");
        var rows = new[] { new Row(original, "<shared@example.test>", null, null),
            new Row(copy, "<shared@example.test>", null, null),
            new Row(selected, "<reply@example.test>", "<shared@example.test>", null) };
        selected.Conversation = new Conversation(new[] { original, copy, selected }, rows);
        OutlookConversationSnapshot uncertain = Read(selected);
        Require(uncertain.ReplyToStatus == OutlookReplyToStatus.Unavailable && uncertain.ReplyToId == null,
            "Conflicting copies must not produce an arbitrary parent.");

        copy.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { original, copy }, rows);
        OutlookConversationSnapshot known = Read(selected);
        Require(known.ReplyToStatus == OutlookReplyToStatus.Confirmed &&
            known.ReplyToId == known.Nodes.Single(node => node.Message.EntryId == "copy").Id,
            "The Outlook parent corroborates which copy should be selected when it matches the exact header.");
    }

    private static void RetainReadableNodesAfterFailure()
    {
        var broken = new Message("broken", "sent", "Unavailable children");
        var root = new Message("root", "inbox", "Another branch");
        var selected = new Message("new", "inbox", "Fresh");
        broken.ChildrenFailure = new COMException("The item moved while Outlook traversed its children.", MapiNotFound);
        root.Children.Add(selected);
        selected.Children.Add(root);
        selected.Conversation = new Conversation(new[] { broken, root, selected });

        OutlookConversationSnapshot result = Read(selected);
        Require(result.IsPartial && result.PartialStatus == "Outlook не подтвердил полноту переписки." &&
            result.Nodes.Length == 3 && result.SelectedId == result.Nodes[2].Id,
            "A failed branch must keep other nodes, with duplicate and cyclic item identities visited once.");
        Require(result.ReplyToStatus == OutlookReplyToStatus.Outlook && result.ReplyToId == result.Nodes[1].Id,
            "A valid native parent can still be shown for the selected item in a partial tree.");

        selected.Conversation = new Conversation(new[] { broken });
        OutlookConversationSnapshot missing = Read(selected);
        Require(missing.IsPartial && missing.PartialStatus == "Outlook не вернул выбранное письмо в составе переписки." &&
            missing.Nodes[1].Message.EntryId == "new" &&
            missing.SelectedId == missing.Nodes[1].Id && missing.ReplyToStatus == OutlookReplyToStatus.None,
            "The selected snapshot should remain available if Outlook omits the selected part of the tree.");
    }

    private static void ReadConversationWhenAnOptionalColumnRejectsAProperty()
    {
        var original = new Message("original", "sent", "Original request");
        var selected = new Message("reply", "inbox", "Reply with another subject");
        original.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { original },
            new Row(original, "<original@example.test>", null, "Original sender"),
            new Row(selected, "<reply@example.test>", "<original@example.test>", "Reply sender"));
        selected.Conversation.ColumnSet.OnAdd = name =>
        {
            if (name == ReplyTo)
                throw RejectedArgument();
        };

        OutlookConversationSnapshot result = Read(selected);
        Require(selected.Conversation.ColumnSet.Added.Contains(ReplyToAnsi) && result.Nodes.Length == 2 &&
            result.ReplyToId == result.Nodes[0].Id && result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "An Outlook rejection mapped to ArgumentException should allow the ANSI field and keep the native tree.");

        selected.Conversation.ColumnSet.OnAdd = name =>
        {
            if (name == ReplyTo || name == ReplyToAnsi)
                throw RejectedArgument();
        };
        result = Read(selected);
        Require(result.Nodes.Length == 2 && result.ReplyToId == result.Nodes[0].Id &&
            result.ReplyToStatus == OutlookReplyToStatus.Outlook,
            "When neither optional header field is accepted, keep the Outlook parent without claiming a confirmed reply.");
    }

    private static void ContinueAfterRejectedNativeNodes()
    {
        var unreadable = new Message("unreadable", "archive", "Unavailable item");
        var broken = new Message("broken", "sent", "Unavailable children");
        var original = new Message("original", "sent", "Original request");
        var selected = new Message("reply", "inbox", "Fresh reply");
        original.Children.Add(selected);
        broken.ChildrenFailure = RejectedArgument();
        selected.Conversation = new Conversation(new[] { unreadable, broken, original }) { RejectedRootIndex = 0 };

        OutlookConversationSnapshot result = Read(selected);
        Require(result.IsPartial && result.Nodes.Select(node => node.Message.EntryId)
            .SequenceEqual(new[] { "broken", "original", "reply" }) && result.SelectedId == result.Nodes[2].Id &&
            result.ReplyToId == result.Nodes[1].Id && result.ReplyToStatus == OutlookReplyToStatus.Outlook,
            "Mapped argument errors for an Outlook item index or child list should not discard a healthy branch.");
    }

    private static void RecoverRejectedRootsFromConversationRows()
    {
        var original = new Message("original", "sent", "Original request");
        var selected = new Message("reply", "inbox", "Fresh reply");
        var forwarded = new Message("forwarded", "archive", "FW: Original request") { ConversationParent = original };
        var inaccessible = new Message("inaccessible", "archive", "Same subject");
        selected.Conversation = new Conversation(new Message[0],
            new Row(original, "<original@example.test>", null, "Original sender"),
            new Row(inaccessible, "<inaccessible@example.test>", null, null),
            new Row(forwarded, "<forwarded@example.test>", null, "Sender"),
            new Row(selected, "<reply@example.test>", "<original@example.test>", "Author")) { RootFailure = RejectedArgument() };

        OutlookConversationSnapshot result = OutlookReader.ReadItemConversation(selected, Preview(selected),
            CancellationToken.None, (entryId, storeId) =>
            {
                if (entryId == original.EntryID && storeId == original.Parent.StoreID)
                    return original;
                if (entryId == forwarded.EntryID && storeId == forwarded.Parent.StoreID)
                    return forwarded;
                if (entryId == selected.EntryID && storeId == selected.Parent.StoreID)
                    return selected;
                throw RejectedArgument();
            });
        OutlookConversationNode parent = result.Nodes.Single(node => node.Message.EntryId == original.EntryID);
        OutlookConversationNode reply = result.Nodes.Single(node => node.Id == result.SelectedId);
        OutlookConversationNode forward = result.Nodes.Single(node => node.Message.EntryId == forwarded.EntryID);
        Require(result.IsPartial && result.PartialStatus == "Не удалось открыть некоторые элементы переписки в Outlook." &&
            result.Nodes.Length == 3 && reply.Message.EntryId == selected.EntryID &&
            reply.ParentId == parent.Id && reply.ParentFromHeader && result.ReplyToId == parent.Id &&
            result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "Rejected native roots should recover only exact table items and connect the confirmed header parent.");
        Require(forward.ParentId == parent.Id && !forward.ParentFromHeader,
            "A recovered forward without In-Reply-To should use the parent identity returned by Outlook.");
    }

    private static void RetrySelectedItemLookupWithoutStore()
    {
        var selected = new Message("canonical", "inbox", "Fresh reply");
        selected.Conversation = new Conversation(new[] { selected });
        MailPreview preview = Preview(selected);
        preview.EntryId = "original-id";
        foreach (var failure in new[] { RejectedArgument(), new COMException("Missing item.", MapiNotFound) })
        {
            var session = new Session(
                (entryId, storeId) => ReferenceEquals(storeId, Type.Missing) ? selected : ThrowLookup(failure),
                (first, second) => (first == preview.EntryId && second == selected.EntryID) ||
                    (second == preview.EntryId && first == selected.EntryID));

            OutlookConversationSnapshot result = OutlookReader.ReadConversationFromSession(session, preview, CancellationToken.None);
            Require(session.Requests.Count == 2 && session.Requests.All(request => request.Item1 == preview.EntryId) &&
                Equals(session.Requests[0].Item2, preview.StoreId) && ReferenceEquals(session.Requests[1].Item2, Type.Missing),
                "Retry the very same entry via Outlook's default lookup only after the explicit StoreID lookup fails.");
            Require(result.Nodes.Length == 1 && result.Nodes[0].Id == result.SelectedId &&
                result.Nodes[0].Message.EntryId == selected.EntryID && result.Nodes[0].Message.Sender == preview.Sender,
                "An Outlook-confirmed alternate EntryID should select the canonical item and retain its cached metadata.");
        }
    }

    private static void ClearPartialNoticeAfterVerifiedTableRecovery()
    {
        var original = new Message("original", "sent", "Original request") { ChildrenFailure = RejectedArgument() };
        var selected = new Message("reply-long-entry", "inbox", "Reply") { ConversationParent = original };
        selected.Conversation = new Conversation(new[] { original },
            new Row(original, "<original@example.test>", null, "Author"),
            new Row(selected, "<reply@example.test>", "<original@example.test>", "Responder")
                .WithProperty("EntryID", "reply-short-entry"));

        OutlookConversationSnapshot result = OutlookReader.ReadItemConversation(selected, Preview(selected),
            CancellationToken.None, (entryId, storeId) =>
                entryId == "reply-short-entry" && storeId == "inbox" ? selected : ThrowLookup(RejectedArgument()));
        Require(!result.IsPartial && result.Nodes.Select(node => node.Message.EntryId)
            .SequenceEqual(new[] { original.EntryID, selected.EntryID }) &&
            result.SelectedId == result.Nodes[1].Id && result.ReplyToId == result.Nodes[0].Id &&
            result.ReplyToStatus == OutlookReplyToStatus.Confirmed,
            "A fully recovered native branch with a verified table alias no longer reports missing messages.");
    }

    private static void IgnoreHiddenReceiptsWhenVerifyingVisibleMembership()
    {
        var original = new Message("original", "sent", "Original request") { MessageClass = "IPM.Note" };
        var selected = new Message("reply", "inbox", "Reply") { MessageClass = "IPM.Note" };
        var nativeReceipt = new Message("read", "inbox", "Read")
        {
            MessageClass = "REPORT.IPM.Note.IPNRN", ChildrenFailure = RejectedArgument()
        };
        var tableReceipt = new Message("unread", "inbox", "Not read") { MessageClass = "REPORT.IPM.Note.IPNNRN" };
        original.Children.Add(selected);
        original.Children.Add(nativeReceipt);
        var originalRow = new Row(original, "<original@example.test>", null, "Author");
        var replyRow = new Row(selected, "<reply@example.test>", "<original@example.test>", "Responder");
        var receiptRow = new Row(tableReceipt, null, null, null).WithProperty("EntryID", " ")
            .WithProperty("MessageClass", tableReceipt.MessageClass);
        foreach (Row[] table in new[] { new[] { originalRow, replyRow }, new[] { originalRow, receiptRow, replyRow } })
        {
            selected.Conversation = new Conversation(new[] { original }, table);
            OutlookConversationSnapshot result = Read(selected);
            Require(!result.IsPartial && result.PartialStatus.Length == 0 && result.Nodes.Length == 2 &&
                result.Nodes[1].ParentId == result.Nodes[0].Id,
                "A hidden receipt missing from either read path must not invalidate verified visible conversation membership.");
        }
    }

    private static void FillSenderFromVerifiedConversationAlias()
    {
        var original = new Message("original-long-entry", "archive", "Original request");
        var selected = new Message("reply", "inbox", "Reply");
        original.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { original },
            new Row(original, "<original@example.test>", null, "Author")
                .WithProperty("EntryID", "original-short-entry"),
            new Row(selected, "<reply@example.test>", null, "Responder"));

        OutlookConversationSnapshot result = OutlookReader.ReadItemConversation(selected, Preview(selected),
            CancellationToken.None, (entryId, storeId) =>
                entryId == "original-short-entry" && storeId == "archive" ? original : ThrowLookup(RejectedArgument()));
        Require(!result.IsPartial && result.Nodes.Length == 2 &&
            result.Nodes[0].Message.EntryId == original.EntryID && result.Nodes[0].Message.Sender == "Author",
            "An Outlook table alias must fill the sender of its existing native node without duplicating it.");
    }

    private static void ReadSenderFromMatchingFolderRow()
    {
        var original = new Message("original-long-entry", "archive", "Receiver's reply") { MessageClass = "IPM.Note" };
        var unrelated = new Message("unrelated", "archive", original.Subject);
        var selected = new Message("reply", "inbox", "Reply");
        original.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { original },
            new Row(original, "<original@example.test>", null, null),
            new Row(selected, "<reply@example.test>", null, "Responder"));
        var distractor = new Row(unrelated, null, null, "Wrong sender");
        var folderRow = new Row(original, null, null, "Unknown")
            .WithProperty("EntryID", "original-short-entry").WithProperty(FromName, "Actual sender");
        var session = new Session((entryId, storeId) => selected,
            (first, second) => first == original.EntryID && second == "original-short-entry");

        original.Parent.SenderTable = new Table(new[] { distractor, folderRow }, new Columns());
        OutlookConversationSnapshot result = OutlookReader.ReadConversationFromSession(session, Preview(selected),
            CancellationToken.None);
        Require(result.Nodes[0].Message.Sender == "Actual sender" &&
            original.Parent.SenderFilter == "[Subject] = 'Receiver''s reply'",
            "Read the sender from the matching item in its own folder, escaping the subject restriction.");

        original.Parent.SenderTable = new Table(new[] { distractor }, new Columns());
        result = OutlookReader.ReadConversationFromSession(session, Preview(selected), CancellationToken.None);
        Require(string.IsNullOrEmpty(result.Nodes[0].Message.Sender) && !result.IsPartial,
            "A same-subject row for a different item must not supply a sender or mark the conversation incomplete.");
    }

    private static void KeepPartialNoticeWhenTableMembershipCannotBeVerified()
    {
        var original = new Message("original", "sent", "Original request");
        var selected = new Message("reply", "inbox", "Reply") { ChildrenFailure = RejectedArgument() };
        original.Children.Add(selected);
        var originalRow = new Row(original, "<original@example.test>", null, "Author");
        var selectedRow = new Row(selected, "<reply@example.test>", "<original@example.test>", "Responder");
        var unidentifiedRow = new Row(selected, null, null, null).WithProperty("EntryID", " ");
        foreach (Row[] table in new[]
        {
            new[] { originalRow, selectedRow, unidentifiedRow },
            new[] { originalRow, selectedRow, null },
            new[] { selectedRow }
        })
        {
            selected.Conversation = new Conversation(new[] { original }, table);
            OutlookConversationSnapshot result = Read(selected);
            Require(result.IsPartial && result.Nodes.Length == 2 && result.SelectedId == result.Nodes[1].Id,
                "A failed native branch still reports missing messages when the table ends prematurely or cannot account for every node.");
        }
    }

    private static void RejectAnUnrelatedSelectedItemAfterRetry()
    {
        var selected = new Message("reported-id", "inbox", "Same subject");
        var foreignStore = new Message(selected.EntryID, "other-store", "Same subject");
        var otherItem = new Message("different-entry", selected.Parent.StoreID, "Same subject");
        foreach (var unrelated in new[] { foreignStore, otherItem })
        {
            var failure = RejectedArgument();
            var session = new Session(
                (entryId, storeId) => ReferenceEquals(storeId, Type.Missing) ? unrelated : ThrowLookup(failure),
                (first, second) => false);

            Exception lookupError = null;
            try
            {
                OutlookReader.ReadConversationFromSession(session, Preview(selected), CancellationToken.None);
            }
            catch (Exception error)
            {
                lookupError = error;
            }
            Require(session.Requests.Count == 2 && lookupError is OutlookConversationLoadException &&
                lookupError.InnerException != null && lookupError.InnerException.HResult == InvalidArgument &&
                unrelated.ConversationReads == 0,
                "Reject an unrelated fallback item and retain the original Outlook stage failure and HRESULT.");
        }
    }

    private static void HandleUnavailableConversationAndCancellation()
    {
        var selected = new Message("selected", "inbox", "Selected");
        Require(Read(selected) == null, "Outlook may not expose a conversation for an item.");
        selected.Unsupported = true;
        Require(Read(selected) == null, "An unsupported store should behave like no conversation.");
        selected.Unsupported = false;
        selected.Conversation = new Conversation(new Message[0]);
        Require(Read(selected) == null, "An empty Outlook collection should behave like no conversation.");

        selected.Conversation = new Conversation(new[] { selected });
        using (var cancellation = new CancellationTokenSource())
        {
            selected.Conversation.OnGetChildren = cancellation.Cancel;
            try
            {
                Read(selected, cancellation.Token);
                throw new InvalidOperationException("Closing a request must cancel an in-progress tree walk.");
            }
            catch (OperationCanceledException)
            {
                Require(cancellation.IsCancellationRequested, "Cancellation should be observed inside the Outlook walk.");
            }
        }
    }

    private static void FoldReadReceiptsIntoTheMatchingOutgoingMessage()
    {
        var sent = ReceiptNode(1, OutlookMessageDirection.Outgoing, "IPM.Note", "first@example.test");
        var unrelated = ReceiptNode(2, OutlookMessageDirection.Outgoing, "IPM.Note", "later@example.test");
        var inbound = ReceiptNode(3, OutlookMessageDirection.Incoming, "IPM.Note", "inbound@example.test", 4);
        var read = ReceiptNode(4, OutlookMessageDirection.Incoming, "report.ipm.note.ipnrn", null, 2);
        var unread = ReceiptNode(5, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.IPNNRN", null, 2);
        var delivery = ReceiptNode(6, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.DR", null, 2);
        var bounce = ReceiptNode(7, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.NDR", null, 2);

        const string partialStatus = "Не удалось открыть некоторые элементы переписки в Outlook.";
        var snapshot = new OutlookConversationSnapshot(new[] { sent, unrelated, read, inbound, unread, delivery, bounce },
            inbound.Id, read.Id, OutlookReplyToStatus.Outlook, true, partialStatus);
        var evidence = new Dictionary<int, OutlookReceiptEvidence>
        {
            { read.Id, new OutlookReceiptEvidence(null, "first@example.test", null, null) },
            { unread.Id, new OutlookReceiptEvidence("later@example.test", null, null, null) },
            { delivery.Id, new OutlookReceiptEvidence("later@example.test", null, null, null) },
            { bounce.Id, new OutlookReceiptEvidence("first@example.test", null, null, null) }
        };
        var result = FoldReceipts(snapshot, evidence);
        Require(result.Nodes.Select(node => node.Id).SequenceEqual(new[] { sent.Id, unrelated.Id, inbound.Id, bounce.Id }),
            "Hide matched delivery and read receipts. Keep failure reports visible.");
        Require(result.Nodes.Where(node => node.IsReadConfirmed).Select(node => node.Id).SequenceEqual(new[] { sent.Id }),
            "Only the exact outgoing original is checked, even if Outlook groups the read report below a different message.");
        Require(result.Nodes.Where(node => node.IsDeliveryConfirmed).Select(node => node.Id).SequenceEqual(new[] { unrelated.Id }),
            "Only a positive delivery report marks its exact outgoing original.");
        Require(result.SelectedId == inbound.Id && result.ReplyToId == null && result.IsPartial &&
            result.PartialStatus == partialStatus &&
            result.Nodes.Single(node => node.Id == inbound.Id).ParentId == null,
            "Keep a visible selection and partial status with no hidden parent or reply target.");
    }

    private static void MatchReadReceiptsByOutlookCorrelationKeys()
    {
        var exchange = ReceiptNode(1, OutlookMessageDirection.Outgoing, "IPM.Note", null, searchKey: "VGVzdEtleQ==");
        var tagged = ReceiptNode(2, OutlookMessageDirection.Outgoing, "IPM.Note", null);
        var readExchange = ReceiptNode(3, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.IPNRN", null);
        var readTagged = ReceiptNode(4, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.IPNRN", null);
        var snapshot = new OutlookConversationSnapshot(new[] { exchange, tagged, readExchange, readTagged },
            readTagged.Id, tagged.Id, OutlookReplyToStatus.Confirmed, false);
        var evidence = new Dictionary<int, OutlookReceiptEvidence>
        {
            { tagged.Id, new OutlookReceiptEvidence(null, null, null, "VGFn") },
            { readExchange.Id, new OutlookReceiptEvidence(null, null, "VGVzdEtleQ==", null) },
            { readTagged.Id, new OutlookReceiptEvidence(null, null, null, "VGFn") }
        };
        var result = FoldReceipts(snapshot, evidence);
        Require(result.Nodes.Length == 2 && result.Nodes.All(node => node.IsReadConfirmed) &&
            result.SelectedId == null && result.ReplyToId == null && result.ReplyToStatus == OutlookReplyToStatus.None,
            "Parent search keys and report tags independently identify outgoing originals without Internet Message-IDs.");
    }

    private static void KeepAmbiguousAndConflictingReadReceiptsUnconfirmed()
    {
        var first = ReceiptNode(1, OutlookMessageDirection.Outgoing, "IPM.Note", "duplicate@example.test");
        var duplicate = ReceiptNode(2, OutlookMessageDirection.Outgoing, "IPM.Note", "duplicate@example.test");
        var other = ReceiptNode(3, OutlookMessageDirection.Outgoing, "IPM.Note", "other@example.test",
            searchKey: "T3RoZXI=");
        var inbound = ReceiptNode(4, OutlookMessageDirection.Incoming, "IPM.Note", "inbound@example.test");
        var ambiguous = ReceiptNode(5, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.IPNRN", null);
        var conflict = ReceiptNode(6, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.IPNRN", null);
        var inboundReceipt = ReceiptNode(7, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.IPNRN", null);
        var reportWithoutKeys = ReceiptNode(8, OutlookMessageDirection.Incoming, "REPORT.IPM.Note.IPNRN", null, first.Id);
        var third = ReceiptNode(9, OutlookMessageDirection.Outgoing, "IPM.Note", "unique@example.test");
        var snapshot = new OutlookConversationSnapshot(
            new[] { first, duplicate, other, inbound, ambiguous, conflict, inboundReceipt, reportWithoutKeys, third },
            first.Id, null, OutlookReplyToStatus.None, false);
        var evidence = new Dictionary<int, OutlookReceiptEvidence>
        {
            { ambiguous.Id, new OutlookReceiptEvidence("duplicate@example.test", null, null, null) },
            { conflict.Id, new OutlookReceiptEvidence("unique@example.test", null, "T3RoZXI=", null) },
            { inboundReceipt.Id, new OutlookReceiptEvidence("inbound@example.test", null, null, null) }
        };
        var result = FoldReceipts(snapshot, evidence);
        Require(result.Nodes.Length == 5 && result.Nodes.All(node => !node.IsReadConfirmed),
            "Copies, conflicting keys, incoming originals and same-subject reports without keys cannot create a checkmark.");
    }

    private static void ReadReportEvidenceAndFolderDirectionFromOutlook()
    {
        var sent = new Message("sent", "work", "Forwarded request", "sent-folder") { MessageClass = "IPM.Note" };
        var selected = new Message("reply", "work", "Fresh reply", "inbox-folder") { MessageClass = "IPM.Note", UnRead = true };
        var report = new Message("read", "work", "Read", "inbox-folder") { MessageClass = "REPORT.IPM.Note.IPNRN" };
        byte[] key = { 0x11, 0x22, 0x33 };
        sent.Children.Add(report);
        sent.Children.Add(selected);
        selected.Conversation = new Conversation(new[] { sent },
            new Row(sent, "<sent@example.test>", null, "Sender").WithProperty(SearchKey, key),
            new Row(report, null, null, "Recipient").WithProperty(ParentSearchKey, key),
            new Row(selected, "<reply@example.test>", "<sent@example.test>", "Recipient"));

        OutlookConversationSnapshot result = Read(selected);
        Require(result.Nodes.Select(node => node.Message.EntryId).SequenceEqual(new[] { "sent", "reply" }) &&
            result.Nodes[0].Direction == OutlookMessageDirection.Outgoing && result.Nodes[0].IsReadConfirmed &&
            result.Nodes[1].Direction == OutlookMessageDirection.Incoming && !result.Nodes[1].IsReadConfirmed &&
            result.SelectedId == result.Nodes[1].Id && result.ReplyToId == result.Nodes[0].Id,
            "Use the Outlook item class, folder IDs and binary table properties to fold a read report into its sent copy.");
    }

    private static void ReadMeetingStatusesFromOutlook()
    {
        const string counterProposal =
            "https://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/8257000B";
        var request = new Message("request", "work", "Invitation")
            { MessageClass = "IPM.Schedule.Meeting.Request", ResponseStatus = 4 };
        var proposal = new Message("proposal", "work", "New time") { MessageClass = "IPM.Schedule.Meeting.Resp.Pos" };
        var mail = new Message("mail", "work", "Ordinary mail") { MessageClass = "IPM.Note", ResponseStatus = 3 };
        var messages = new[]
        {
            request, proposal, mail,
            new Message("positive", "work", "Accepted") { MessageClass = "IPM.Schedule.Meeting.Resp.Pos" },
            new Message("negative", "work", "Declined") { MessageClass = "IPM.Schedule.Meeting.Resp.Neg" },
            new Message("tentative", "work", "Tentative") { MessageClass = "IPM.Schedule.Meeting.Resp.Tent" },
            new Message("canceled", "work", "Canceled") { MessageClass = "IPM.Schedule.Meeting.Canceled" },
            new Message("appointment-a", "work", "Accepted appointment") { MessageClass = "IPM.Appointment", ResponseStatus = 3 },
            new Message("appointment-d", "work", "Declined appointment") { MessageClass = "IPM.Appointment", ResponseStatus = 4 },
            new Message("appointment-t", "work", "Tentative appointment") { MessageClass = "IPM.Appointment", ResponseStatus = 2 }
        };
        request.Conversation = new Conversation(messages,
            new Row(proposal, null, null, null).WithProperty(counterProposal, true),
            new Row(mail, null, null, null).WithProperty(counterProposal, true));
        var expected = new[]
        {
            ConversationMeetingStatus.Meeting, ConversationMeetingStatus.CounterProposal, ConversationMeetingStatus.None,
            ConversationMeetingStatus.Accepted, ConversationMeetingStatus.Declined, ConversationMeetingStatus.Tentative,
            ConversationMeetingStatus.Canceled, ConversationMeetingStatus.Accepted, ConversationMeetingStatus.Declined,
            ConversationMeetingStatus.Tentative
        };
        Require(Read(request).Nodes.Select(node => node.Message.MeetingStatus).SequenceEqual(expected),
            "Read meeting message classes and appointment responses, and apply counter-proposal evidence only to meeting replies.");

        request.Conversation.ColumnSet.OnAdd = column =>
        {
            if (column == counterProposal)
                throw RejectedArgument();
        };
        var result = Read(request);
        Require(result.Nodes.Single(node => node.Message.EntryId == proposal.EntryID).Message.MeetingStatus ==
            ConversationMeetingStatus.Accepted && !result.IsPartial,
            "An unavailable counter-proposal property should leave the response class and the rest of the tree readable.");
    }

    private static void RecoverMessageClassFromOutlookItem()
    {
        var sent = new Message("sent", "work", "Sent mail", "sent-folder") { Class = 43 };
        var accepted = new Message("accepted", "work", "Response") { Class = 56, MessageClass = "IPM" };
        var appointment = new Message("appointment", "work", "Appointment") { Class = 26, ResponseStatus = 2 };
        var plain = new Message("plain", "work", "Meeting discussion", "inbox-folder")
            { Class = 56, MessageClass = "IPM.Note" };
        var request = new Message("request", "work", "Invitation") { MessageClass = "IPM.Schedule.Meeting.Request" };
        sent.Conversation = new Conversation(new[] { sent, accepted, appointment, plain, request },
            new Row(request, null, null, null).WithProperty("MessageClass", "IPM"));

        var result = Read(sent);
        Require(result.Nodes.Select(node => node.Message.MeetingStatus).SequenceEqual(new[]
            {
                ConversationMeetingStatus.None, ConversationMeetingStatus.Accepted, ConversationMeetingStatus.Tentative,
                ConversationMeetingStatus.None, ConversationMeetingStatus.Meeting
            }), "Use Outlook's class when metadata is generic, and preserve an explicit ordinary message class.");
        Require(result.Nodes[0].Message.MessageClass == "IPM.Note" &&
            result.Nodes[0].Direction == OutlookMessageDirection.Outgoing &&
            result.Nodes[3].Direction == OutlookMessageDirection.Incoming,
            "Normal mail identified by Outlook's class should still use verified folder direction.");
    }

    private static void DistinguishMovedOutgoingFromDeliveredCopy()
    {
        const string address = "owner@example.test";
        var sent = new Message("moved-sent", "work", "Original request", "project-folder")
        {
            MessageClass = "IPM.Note", SentOn = Date
        };
        var received = new Message("received-copy", "work", sent.Subject, "project-folder")
        {
            MessageClass = "IPM.Note", SentOn = Date
        };
        var reply = new Message("reply", "work", "Reply", "replies-folder")
        {
            MessageClass = "IPM.Note", SentOn = Date
        };
        sent.Children.Add(reply);
        sent.Conversation = new Conversation(new[] { sent, received },
            new Row(sent, "<sent@example.test>", null, "Mailbox owner"),
            new Row(received, "<received@example.test>", null, "Mailbox owner"),
            new Row(reply, "<reply@example.test>", "<sent@example.test>", "Correspondent")
                .WithProperty(ReceivedByName, "Mailbox owner"));
        var sentRow = new Row(sent, null, null, "Mailbox owner").WithProperty(SenderSmtp, "OWNER@EXAMPLE.TEST");
        var receivedRow = new Row(received, null, null, "Mailbox owner")
            .WithProperty(SenderSmtp, address).WithProperty(ReceivedBy, new byte[] { 1, 2, 3 })
            .WithProperty(MessageFlags, 0x20);

        foreach (Account account in new[]
        {
            new Account(address, new Store("work", "Company mailbox")),
            new Account("owner", new Store("work", address))
        })
        {
            // Both items are in the same folder and have the same subject and sender.
            sent.Parent.SenderTable = new Table(new[] { receivedRow, sentRow }, new Columns());
            received.Parent.SenderTable = new Table(new[] { sentRow, receivedRow }, new Columns());
            var session = new Session((entryId, storeId) => sent, (first, second) => false, account);
            OutlookConversationSnapshot result = OutlookReader.ReadConversationFromSession(session, Preview(sent),
                CancellationToken.None);
            Require(result.Nodes.Select(node => node.Direction).SequenceEqual(new[]
                {
                    OutlookMessageDirection.Outgoing,
                    OutlookMessageDirection.Incoming,
                    OutlookMessageDirection.Incoming
                }),
                "The matching folder row must identify a moved outgoing message and preserve actual delivery to the same sender.");
        }
    }

    private static void LeaveDirectionUnknownWhenOnlyTimestampsAreKnown()
    {
        var message = new Message("archived", "work", "Archived message", "archive-folder")
        {
            MessageClass = "IPM.Note", SentOn = Date
        };
        message.Conversation = new Conversation(new[] { message }, new Row(message, "<archived@example.test>", null, "Owner"));
        var other = new Message("other", "work", message.Subject);
        message.Parent.SenderTable = new Table(new[]
            {
                new Row(other, null, null, "Owner").WithProperty(SenderSmtp, "owner@example.test"),
                new Row(message, null, null, "Owner").WithProperty(SenderSmtp, "other-account@example.test")
            }, new Columns());
        var session = new Session((entryId, storeId) => message, (first, second) => false,
            new Account("owner@example.test", new Store("work")),
            new Account("other-account@example.test", new Store("personal")));

        OutlookConversationSnapshot result = OutlookReader.ReadConversationFromSession(session, Preview(message),
            CancellationToken.None);
        Require(result.Nodes[0].Direction == OutlookMessageDirection.Unknown,
            "Dates do not prove direction, and a different item or store cannot supply the sender identity.");
    }

    private static void RecognizeDefaultSentFolderThroughOutlookAlias()
    {
        var sent = new Message("sent", "work", "Sent message", "sent-folder-alias") { MessageClass = "IPM.Note" };
        sent.Conversation = new Conversation(new[] { sent }, new Row(sent, "<sent@example.test>", null, "Owner"));
        var session = new Session((entryId, storeId) => sent,
            (first, second) => first == "sent-folder-alias" && second == "sent-folder" ||
                first == "sent-folder" && second == "sent-folder-alias");

        OutlookConversationSnapshot result = OutlookReader.ReadConversationFromSession(session, Preview(sent),
            CancellationToken.None);
        Require(result.Nodes[0].Direction == OutlookMessageDirection.Outgoing,
            "Folder identity must use Outlook's comparison when the IDs use different encodings.");
    }

    private static void RefreshSelectedDirectionFromVerifiedConversationAlias()
    {
        var sent = new Message("long-entry-id", "work", "Moved sent message", "archive-folder")
        {
            MessageClass = "IPM.Note", SentOn = Date
        };
        sent.Conversation = new Conversation(new[] { sent },
            new Row(sent, "<sent@example.test>", null, "Owner")
                .WithProperty("EntryID", "short-entry-id").WithProperty(SentMailFolder, new byte[] { 1, 2, 3 }));

        OutlookConversationSnapshot result = OutlookReader.ReadItemConversation(sent, Preview(sent),
            CancellationToken.None, (entryId, storeId) =>
                entryId == "short-entry-id" && storeId == "work" ? sent : ThrowLookup(RejectedArgument()));
        Require(!result.IsPartial && result.Nodes.Length == 1 && result.Nodes[0].Id == result.SelectedId &&
            result.Nodes[0].Direction == OutlookMessageDirection.Outgoing,
            "Resolving a table alias must refresh the existing selected node with the recovered sent-folder stamp.");
    }

    private static void KeepDirectionWhenAliasHasNoDeliveryEvidence()
    {
        var sent = new Message("long-entry-id", "work", "Moved sent message", "archive-folder")
            { MessageClass = "IPM.Note" };
        foreach (bool isUnsent in new[] { false, true })
        {
            var alias = new Row(sent, null, null, "Owner").WithProperty("EntryID", "short-entry-id");
            if (isUnsent)
                alias.WithProperty(MessageFlags, 0x08);
            sent.Conversation = new Conversation(new[] { sent }, alias);
            sent.Parent.SenderTable = new Table(new[]
            {
                new Row(sent, null, null, "Owner").WithProperty(SentMailFolder, new byte[] { 1, 2, 3 })
            }, new Columns());

            OutlookConversationSnapshot result = OutlookReader.ReadItemConversation(sent, Preview(sent),
                CancellationToken.None, (entryId, storeId) =>
                {
                    Require(entryId == "short-entry-id" && storeId == "work", "Resolve the exact table alias.");
                    sent.Parent.SenderTable = null;
                    return sent;
                });
            Require(!result.IsPartial && result.Nodes.Single().Direction == (isUnsent
                ? OutlookMessageDirection.Unknown : OutlookMessageDirection.Outgoing),
                "An alias should preserve the known direction unless Outlook explicitly marks the message unsent.");
        }
    }

    private static void RecoverFailedTableAliasOnlyWithUniqueOutlookIdentity()
    {
        const string alias = "reply-short-entry";
        foreach (string outcome in new[] { "unique", "ambiguous", "unmatched", "unavailable" })
        {
            var selected = new Message("reply-long-entry", "work", "Reply");
            var original = new Message("original", "work", "Original request");
            var otherStore = new Message("another-copy", "archive", "Reply");
            selected.Conversation = new Conversation(new[] { selected, original, otherStore },
                new Row(selected, "<reply@example.test>", "<original@example.test>", "Reply sender")
                    .WithProperty("EntryID", alias),
                new Row(original, "<original@example.test>", null, "Author"),
                new Row(otherStore, "<reply@example.test>", null, "Separate copy"));
            int failedLookups = 0;
            var comparedEntries = new List<string>();
            var session = new Session((entryId, storeId) => null, (first, second) =>
            {
                if (first != alias)
                    return false;
                comparedEntries.Add(second);
                if (outcome == "unavailable" && second == original.EntryID)
                    throw new COMException("Outlook cannot compare this entry.", MapiNotFound);
                return outcome == "ambiguous" || (outcome != "unmatched" && second == selected.EntryID);
            });

            MailPreview preview = Preview(selected);
            preview.Sender = null;
            OutlookConversationSnapshot result = OutlookReader.ReadItemConversation(selected, preview,
                CancellationToken.None, (entryId, storeId) =>
                {
                    Require(entryId == alias && storeId == selected.Parent.StoreID,
                        "Only the unresolved Outlook table row should require an open attempt.");
                    failedLookups++;
                    if (outcome == "unique")
                        return null;
                    return ThrowLookup(RejectedArgument());
                }, session);

            OutlookConversationNode reply = result.Nodes.Single(node => node.Id == result.SelectedId);
            Require(failedLookups == 1 && comparedEntries.Count == 2 &&
                !comparedEntries.Contains(otherStore.EntryID) && result.Nodes.Length == 3 &&
                reply.Message.EntryId == selected.EntryID,
                "A failed alias lookup should compare only readable nodes from the same Outlook store.");
            if (outcome == "unique")
            {
                Require(!result.IsPartial && reply.Message.Sender == "Reply sender" &&
                    reply.ParentId == result.Nodes.Single(node => node.Message.EntryId == original.EntryID).Id &&
                    reply.ParentFromHeader,
                    "One confirmed Outlook identity should recover the row metadata without duplicating its message.");
            }
            else
            {
                Require(result.IsPartial && !reply.ParentId.HasValue,
                    "Ambiguous, unmatched or unavailable Outlook comparisons must leave the row unresolved.");
            }
        }
    }

    private static void RecoverHiddenReadReceiptFromConversationRow()
    {
        var sent = new Message("sent", "work", "Request", "sent-folder")
        {
            MessageClass = "IPM.Note", ChildrenFailure = RejectedArgument()
        };
        var report = new Message("read", "work", "Read", "inbox-folder") { MessageClass = "REPORT.IPM.Note.IPNRN" };
        byte[] key = { 0x11, 0x22, 0x33 };
        sent.Conversation = new Conversation(new[] { sent },
            new Row(sent, "<sent@example.test>", null, "Sender").WithProperty(SearchKey, key),
            new Row(report, null, null, "Recipient").WithProperty("MessageClass", report.MessageClass)
                .WithProperty(ParentSearchKey, key));

        OutlookConversationSnapshot result = Read(sent);
        Require(!result.IsPartial && result.Nodes.Length == 1 && result.Nodes[0].IsReadConfirmed,
            "A hidden read receipt with table correlation fields does not need to be opened or reported as a missing letter.");
    }

    private static OutlookConversationNode ReceiptNode(int id, OutlookMessageDirection direction,
        string messageClass, string internetId, int? parentId = null, string searchKey = null)
    {
        return new OutlookConversationNode(id, parentId, new MailPreview
        {
            MessageClass = messageClass,
            Subject = "Same subject",
            InternetMessageId = internetId,
            SearchKey = searchKey
        }, false, direction: direction);
    }

    private static OutlookConversationSnapshot FoldReceipts(OutlookConversationSnapshot snapshot,
        Dictionary<int, OutlookReceiptEvidence> evidence)
    {
        return OutlookReadReceipts.Fold(snapshot, node =>
        {
            OutlookReceiptEvidence value;
            return evidence.TryGetValue(node.Id, out value) ? value : default(OutlookReceiptEvidence);
        });
    }

    private static OutlookConversationSnapshot Read(Message message, CancellationToken token = default(CancellationToken))
    {
        return OutlookReader.ReadItemConversation(message, Preview(message), token);
    }

    private static MailPreview Preview(Message message)
    {
        return new MailPreview
        {
            EntryId = message.EntryID,
            StoreId = message.Parent.StoreID,
            Sender = "Selected sender"
        };
    }

    private static Exception RejectedArgument()
    {
        Exception error = Marshal.GetExceptionForHR(InvalidArgument, new IntPtr(-1));
        Require(error is ArgumentException && error.HResult == InvalidArgument,
            "The runtime must map the Outlook HRESULT to ArgumentException, as real COM interop does.");
        return error;
    }

    private static Message ThrowLookup(Exception error) { throw error; }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    public sealed class Message
    {
        public readonly List<Message> Children = new List<Message>();
        public readonly string EntryID;
        public readonly Folder Parent;
        public readonly string Subject;
        public int Class;
        public string MessageClass;
        public int ResponseStatus;
        public string ConversationIndex;
        public DateTime SentOn = new DateTime(4501, 1, 1);
        public readonly DateTime ReceivedTime = Date;
        public bool UnRead;
        public bool Unsupported;
        public Exception ChildrenFailure;
        public Conversation Conversation;
        public Message ConversationParent;
        public int ConversationReads;

        public Message(string entryId, string storeId, string subject, string folderId = null)
        {
            EntryID = entryId;
            Parent = new Folder(storeId, folderId);
            Subject = subject;
        }

        public Conversation GetConversation()
        {
            ConversationReads++;
            if (Unsupported)
                throw new COMException("The store has no conversations.", MapiNoSupport);
            return Conversation;
        }
    }

    public sealed class Folder
    {
        public readonly string StoreID;
        public readonly string EntryID;
        public Table SenderTable;
        public string SenderFilter;
        public Store Store { get { return new Store(StoreID); } }
        public string FolderPath { get { return @"\" + StoreID + @"\folder"; } }

        public Folder(string storeId, string entryId)
        {
            StoreID = storeId;
            EntryID = entryId;
        }

        public Table GetTable(string filter, int contents)
        {
            Require(contents == 0, "Read sender data from user items.");
            SenderFilter = filter;
            return SenderTable;
        }
    }

    public sealed class Store
    {
        public readonly string StoreID;
        public readonly string DisplayName;

        public Store(string storeId, string displayName = null)
        {
            StoreID = storeId;
            DisplayName = displayName;
        }

        public Folder GetDefaultFolder(int type)
        {
            return new Folder(StoreID, type == 5 ? "sent-folder" : "inbox-folder");
        }
    }

    public sealed class Conversation
    {
        private readonly Message[] roots;
        private readonly Row[] rows;
        public bool TableFailure;
        public Action OnGetChildren;
        public readonly Columns ColumnSet = new Columns();
        public Exception RootFailure;
        public int RejectedRootIndex = -1;

        public Conversation(Message[] roots, params Row[] rows)
        {
            this.roots = roots;
            this.rows = rows;
        }

        public Collection GetRootItems()
        {
            if (RootFailure != null)
                throw RootFailure;
            return new Collection(roots, RejectedRootIndex);
        }

        public Collection GetChildren(object item)
        {
            if (OnGetChildren != null)
                OnGetChildren();
            var message = (Message)item;
            if (message.ChildrenFailure != null)
                throw message.ChildrenFailure;
            return new Collection(message.Children);
        }

        public object GetParent(object item) { return ((Message)item).ConversationParent; }

        public Table GetTable()
        {
            if (TableFailure)
                throw new COMException("The conversation table is unavailable.", MapiNoSupport);
            return new Table(rows, ColumnSet);
        }
    }

    public sealed class Session
    {
        private readonly Func<string, object, Message> openItem;
        private readonly Func<string, string, bool> compareItems;
        public readonly List<Tuple<string, object>> Requests = new List<Tuple<string, object>>();
        public readonly AccountCollection Accounts;

        public Session(Func<string, object, Message> openItem, Func<string, string, bool> compareItems,
            params Account[] accounts)
        {
            this.openItem = openItem;
            this.compareItems = compareItems;
            Accounts = new AccountCollection(accounts);
        }

        public object GetItemFromID(string entryId, object storeId)
        {
            Requests.Add(Tuple.Create(entryId, storeId));
            return openItem(entryId, storeId);
        }

        public bool CompareEntryIDs(string first, string second) { return compareItems(first, second); }
    }

    public sealed class AccountCollection
    {
        private readonly Account[] accounts;
        public int Count { get { return accounts.Length; } }
        public Account this[int index] { get { return accounts[index - 1]; } }

        public AccountCollection(Account[] accounts) { this.accounts = accounts; }
    }

    public sealed class Account
    {
        public readonly string UserName;
        public readonly Store DeliveryStore;

        public Account(string userName, Store deliveryStore)
        {
            UserName = userName;
            DeliveryStore = deliveryStore;
        }
    }

    public sealed class Collection
    {
        private readonly IList<Message> messages;
        private readonly int rejectedIndex;
        public int Count { get { return messages.Count; } }
        public Message this[int index]
        {
            get
            {
                if (index == rejectedIndex)
                    throw RejectedArgument();
                return messages[index];
            }
        }

        public Collection(IList<Message> messages, int rejectedIndex = -1)
        {
            this.messages = messages;
            this.rejectedIndex = rejectedIndex;
        }
    }

    public sealed class Table
    {
        private readonly Row[] rows;
        private int index;
        public readonly Columns Columns;
        public bool EndOfTable { get { return index == rows.Length; } }

        public Table(Row[] rows, Columns columns)
        {
            this.rows = rows;
            Columns = columns;
        }

        public Row GetNextRow() { return rows[index++]; }
    }

    public sealed class Columns
    {
        public readonly List<string> Added = new List<string>();
        public Action<string> OnAdd;

        public object Add(string name)
        {
            if (OnAdd != null)
                OnAdd(name);
            Added.Add(name);
            return null;
        }
    }

    public sealed class Row
    {
        private readonly string storeId;
        private readonly Dictionary<string, object> values;

        public Row(Message message, string messageId, string replyId, string sender)
        {
            storeId = message.Parent.StoreID;
            values = new Dictionary<string, object>
            {
                { "EntryID", message.EntryID },
                { InternetId, messageId },
                { ReplyTo, replyId },
                { ReplyToAnsi, replyId },
                { Sender, sender }
            };
        }

        public string BinaryToString(string name)
        {
            if (name == ConversationIndex)
            {
                byte[] index = this[name] as byte[];
                return index == null ? null : BitConverter.ToString(index).Replace("-", "");
            }
            Require(name == StoreColumn || name == StoreColumnHttp,
                "Only Outlook's store ID and conversation index should be converted from binary table data.");
            return storeId;
        }

        internal Row WithProperty(string name, object value)
        {
            values[name] = value;
            return this;
        }

        public object this[string name]
        {
            get
            {
                object value;
                return values.TryGetValue(name, out value) ? value : null;
            }
        }
    }
}
