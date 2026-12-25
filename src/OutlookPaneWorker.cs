using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace OutlookMailTicker
{
    internal static class OutlookPaneWorker
    {
        internal const string Switch = OutlookPaneProtocol.WorkerSwitch;
        internal const int PreferenceDenied = 42, InvalidArguments = 43;
        private const int OutlookObjectUnavailable = unchecked((int)0x800401E3);

        internal static void Run(int hostProcessId)
        {
            if (!Console.IsInputRedirected || !Console.IsOutputRedirected)
                return;

            try
            {
                using (Stream input = Console.OpenStandardInput())
                using (Stream output = Console.OpenStandardOutput())
                    Serve(input, output, (mail,includeAttachments) => new OutlookReader().ReadConversation(mail, CancellationToken.None,
                        () => GetOutlookApplication(hostProcessId),includeAttachments));
            }
            catch (IOException) { }
            catch (InvalidDataException) { }
            catch (ArgumentException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal static object GetOutlookApplication(int hostProcessId)
        {
            const string status = "Не удалось подключиться к открытому Outlook";
            try
            {
                object application = ResolveApplication(OutlookReader.GetRunningApplication,
                    () => IsOutlookHostRunning(hostProcessId), ActivateOutlook);
                if (application != null)
                    return application;
            }
            catch (COMException error)
            {
                throw new OutlookConversationLoadException(status, error);
            }
            catch (UnauthorizedAccessException error)
            {
                throw new OutlookConversationLoadException(status, error);
            }
            throw new OutlookConversationLoadException(status,
                new COMException("Outlook has no accessible application object.", OutlookObjectUnavailable));
        }

        internal static object ResolveApplication(Func<object> findActive, Func<bool> isOutlookHostRunning,
            Func<object> activate)
        {
            // Outlook can be open before Office exposes it through GetActiveObject.
            return findActive() ?? (isOutlookHostRunning() ? activate() : null);
        }

        private static bool IsOutlookHostRunning(int hostProcessId)
        {
            if (hostProcessId <= 0)
                return false;
            try
            {
                using (Process host = Process.GetProcessById(hostProcessId))
                using (Process worker = Process.GetCurrentProcess())
                    return host.SessionId == worker.SessionId &&
                        string.Equals(host.ProcessName, "OUTLOOK", StringComparison.OrdinalIgnoreCase) && !host.HasExited;
            }
            catch (ArgumentException) { return false; }
            catch (InvalidOperationException) { return false; }
            catch (Win32Exception) { return false; }
        }

        private static object ActivateOutlook()
        {
            Type outlook = Type.GetTypeFromProgID("Outlook.Application");
            return outlook == null ? null : Activator.CreateInstance(outlook);
        }

        internal static void Serve(Stream input, Stream output, Func<MailPreview, OutlookConversationSnapshot> read)
        { Serve(input,output,(mail,includeAttachments)=>read(mail)); }

        internal static void Serve(Stream input, Stream output, Func<MailPreview,bool,OutlookConversationSnapshot> read)
        {
            Tuple<string, string> request;
            byte version;
            bool firstRequest = true;
            while ((request = OutlookPaneProtocol.ReadRequest(input, out version, firstRequest)) != null)
            {
                firstRequest = false;
                PaneConversation response;
                try
                {
                    response = ConvertConversation(read(new MailPreview { EntryId = request.Item1, StoreId = request.Item2 },(version==OutlookPaneProtocol.AttachmentVersion||OutlookPaneProtocol.HasIndexedAttachments(version))));
                }
                catch (Exception error)
                {
                    var loadError = error as OutlookConversationLoadException;
                    string status = loadError == null ? "Не удалось загрузить переписку Outlook" : loadError.Message;
                    uint code = unchecked((uint)error.GetBaseException().HResult);
                    response = PaneConversation.Message(status + " (0x" + code.ToString("X8") + ").");
                }

                try
                {
                    OutlookPaneProtocol.WriteConversation(output, response, version);
                }
                catch (InvalidDataException)
                {
                    OutlookPaneProtocol.WriteConversation(output,
                        PaneConversation.Message("Переписка слишком большая для панели."), version);
                }
            }
        }

        private static PaneConversation ConvertConversation(OutlookConversationSnapshot snapshot)
        {
            if (snapshot == null || snapshot.Nodes.Length == 0)
                return PaneConversation.Message("Переписка для этого письма недоступна.");
            if (snapshot.Nodes.Length > OutlookPaneProtocol.MaximumNodes)
                return PaneConversation.Message("Переписка слишком большая для панели.");

            var nodes = new PaneMessage[snapshot.Nodes.Length];
            for (int index = 0; index < nodes.Length; index++)
            {
                OutlookConversationNode node = snapshot.Nodes[index];
                MailPreview mail = node.Message;
                nodes[index] = new PaneMessage(node.Id, node.ParentId, mail.EntryId, mail.StoreId, mail.Sender,
                    mail.Subject, TickerFolder.DisplayName(mail.FolderName), mail.Received, (PaneDirection)node.Direction,
                    node.IsUnread, node.IsReadConfirmed, node.ParentFromHeader, node.ParentInferred, mail.MeetingStatus, node.IsDeliveryConfirmed);
            }
            return new PaneConversation(snapshot.PartialStatus, nodes, snapshot.SelectedId, snapshot.ReplyToId,
                (PaneReplyStatus)snapshot.ReplyToStatus, snapshot.IsPartial) {Attachments=snapshot.Attachments,AttachmentsPartial=snapshot.AttachmentsPartial};
        }
    }
}
