using System;
using System.Collections.Generic;

namespace OutlookMailTicker
{
    internal struct OutlookReceiptEvidence
    {
        internal readonly string OriginalMessageId;
        internal readonly string InReplyTo;
        internal readonly string ParentSearchKey;
        internal readonly string ReportTag;

        internal OutlookReceiptEvidence(string originalMessageId, string inReplyTo, string parentSearchKey,
            string reportTag)
        {
            OriginalMessageId = originalMessageId;
            InReplyTo = inReplyTo;
            ParentSearchKey = parentSearchKey;
            ReportTag = reportTag;
        }
    }

    internal static class OutlookReadReceipts
    {
        internal static bool IsReceiptClass(string messageClass)
        {
            return IsReportClass(messageClass, ".IPNRN") || IsReportClass(messageClass, ".IPNNRN") ||
                IsReportClass(messageClass, ".DR");
        }

        internal static OutlookConversationSnapshot Fold(OutlookConversationSnapshot snapshot,
            Func<OutlookConversationNode, OutlookReceiptEvidence> evidence)
        {
            if (snapshot == null)
                return null;

            var hidden = new HashSet<int>();
            var positive = new List<OutlookConversationNode>();
            foreach (OutlookConversationNode node in snapshot.Nodes)
            {
                string messageClass = node.Message.MessageClass;
                if (IsReportClass(messageClass, ".IPNRN") || IsReportClass(messageClass, ".DR"))
                {
                    hidden.Add(node.Id);
                    positive.Add(node);
                }
                else if (IsReceiptClass(messageClass))
                    hidden.Add(node.Id);
            }
            if (hidden.Count == 0)
                return snapshot;

            var confirmed = new HashSet<int>();
            var delivered = new HashSet<int>();
            if (positive.Count > 0)
            {
                var ids = new HashSet<string>(StringComparer.Ordinal);
                var searchKeys = new HashSet<string>(StringComparer.Ordinal);
                var reportTags = new HashSet<string>(StringComparer.Ordinal);
                var outgoing = new Dictionary<OutlookConversationNode, OutlookReceiptEvidence>();
                foreach (OutlookConversationNode node in snapshot.Nodes)
                {
                    if (hidden.Contains(node.Id))
                        continue;
                    OutlookReceiptEvidence itemEvidence = evidence(node);
                    ids.Add(node.Message.InternetMessageId);
                    searchKeys.Add(node.Message.SearchKey);
                    reportTags.Add(itemEvidence.ReportTag);
                    if (node.Direction == OutlookMessageDirection.Outgoing)
                        outgoing.Add(node, itemEvidence);
                }

                foreach (OutlookConversationNode report in positive)
                {
                    OutlookReceiptEvidence reportEvidence = evidence(report);
                    OutlookConversationNode original = null;
                    foreach (var candidate in outgoing)
                    {
                        if (!MatchesOriginal(reportEvidence, candidate.Key.Message, candidate.Value, ids,
                            searchKeys, reportTags))
                            continue;
                        if (original != null)
                        {
                            original = null;
                            break;
                        }
                        original = candidate.Key;
                    }
                    if (original != null)
                        {
                        if (IsReportClass(report.Message.MessageClass, ".DR")) delivered.Add(original.Id);
                        else confirmed.Add(original.Id);
                    }
                }
            }

            var visible = new List<OutlookConversationNode>(snapshot.Nodes.Length - hidden.Count);
            foreach (OutlookConversationNode node in snapshot.Nodes)
            {
                if (hidden.Contains(node.Id))
                    continue;
                bool hiddenParent = IsHidden(node.ParentId, hidden);
                bool readConfirmed = node.IsReadConfirmed || confirmed.Contains(node.Id);
                bool deliveryConfirmed = node.IsDeliveryConfirmed || delivered.Contains(node.Id);
                visible.Add(hiddenParent || readConfirmed != node.IsReadConfirmed || deliveryConfirmed != node.IsDeliveryConfirmed
                    ? new OutlookConversationNode(node.Id, hiddenParent ? null : node.ParentId, node.Message,
                        node.IsUnread, !hiddenParent && node.ParentFromHeader, node.Direction, readConfirmed,
                        !hiddenParent && node.ParentInferred, deliveryConfirmed)
                    : node);
            }

            int? selectedId = IsHidden(snapshot.SelectedId, hidden) ? null : snapshot.SelectedId;
            bool hideReply = !selectedId.HasValue || IsHidden(snapshot.ReplyToId, hidden);
            return new OutlookConversationSnapshot(visible.ToArray(), selectedId,
                hideReply ? null : snapshot.ReplyToId,
                hideReply ? OutlookReplyToStatus.None : snapshot.ReplyToStatus, snapshot.IsPartial, snapshot.PartialStatus);
        }

        private static bool IsReportClass(string messageClass, string suffix)
        {
            return messageClass != null && messageClass.StartsWith("REPORT.", StringComparison.OrdinalIgnoreCase) &&
                messageClass.EndsWith(suffix, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsHidden(int? nodeId, HashSet<int> hidden)
        {
            return nodeId.HasValue && hidden.Contains(nodeId.Value);
        }

        private static bool MatchesOriginal(OutlookReceiptEvidence report, MailPreview mail,
            OutlookReceiptEvidence original, HashSet<string> ids, HashSet<string> searchKeys,
            HashSet<string> reportTags)
        {
            if (!string.IsNullOrEmpty(report.OriginalMessageId) && !string.IsNullOrEmpty(report.InReplyTo) &&
                !Matches(report.OriginalMessageId, report.InReplyTo))
                return false;

            string originalId = string.IsNullOrEmpty(report.OriginalMessageId) ? report.InReplyTo : report.OriginalMessageId;
            if (Conflicts(originalId, mail.InternetMessageId, ids) ||
                Conflicts(report.ParentSearchKey, mail.SearchKey, searchKeys) ||
                Conflicts(report.ReportTag, original.ReportTag, reportTags))
                return false;

            // A missing property is inconclusive. Require at least one exact Outlook
            // correlation property and reject any conflicting property on the same pair.
            return Matches(originalId, mail.InternetMessageId) ||
                Matches(report.ParentSearchKey, mail.SearchKey) ||
                Matches(report.ReportTag, original.ReportTag);
        }

        private static bool Matches(string first, string second)
        {
            return !string.IsNullOrEmpty(first) && string.Equals(first, second, StringComparison.Ordinal);
        }

        private static bool Conflicts(string reportValue, string candidateValue, HashSet<string> knownValues)
        {
            return !string.IsNullOrEmpty(reportValue) && !Matches(reportValue, candidateValue) &&
                (!string.IsNullOrEmpty(candidateValue) || knownValues.Contains(reportValue));
        }
    }
}
