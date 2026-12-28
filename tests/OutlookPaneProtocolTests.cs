using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using OutlookMailTicker;

public static class OutlookPaneProtocolTests
{
    internal static void Run()
    {
        RequestResponseRoundTrip();
        AttachmentVersionRoundTrip();
        DeliveryReceiptRoundTrip();
        ConversationExportTests.Run();
        IndexedAttachmentRoundTrip();
        RejectInvalidFramesAndCycles();
        ConnectWhenOutlookIsOpenButNotRegistered();
        ReadSelectionsInOneWorker();
        ReadFromPackagedWorker();
        WorkerRefusalHasExitCode();
        UserRequestedMessageActivation();
        Console.WriteLine("PASS Outlook pane framing, model and executable worker");
    }

    private static void DeliveryReceiptRoundTrip()
    {
        var node = new PaneMessage(1, null, "", "", "", "", "", DateTime.MinValue,
            PaneDirection.Outgoing, false, false, false, false, ConversationMeetingStatus.None, true);
        foreach (byte version in new[] { OutlookPaneProtocol.CurrentVersion,
            OutlookPaneProtocol.ReceiptVersion, OutlookPaneProtocol.ReceiptAttachmentVersion })
        using (var stream = new MemoryStream())
        {
            var snapshot = new PaneConversation("", new[] { node }, 1, null, PaneReplyStatus.None, false);
            OutlookPaneProtocol.WriteConversation(stream, snapshot, version);
            stream.Position = 0;
            var result = OutlookPaneProtocol.ReadConversation(stream, version);
            Require(result.Nodes[0].IsDeliveryConfirmed == (version >= OutlookPaneProtocol.ReceiptVersion) &&
                !result.Nodes[0].IsReadConfirmed, "Only the receipt protocol carries delivery independently of reading.");
        }
    }

    private static void AttachmentVersionRoundTrip()
    {
        using(var stream=new MemoryStream())
        {
            OutlookPaneProtocol.WriteRequest(stream,"AA","BB",3);
            stream.Position=0;byte version;
            var request=OutlookPaneProtocol.ReadRequest(stream,out version);
            Require(version==3 && request.Item1=="AA" && request.Item2=="BB","Attachment request must be explicit and preserve item identity.");
        }
        using(var input=new MemoryStream())
        using(var output=new MemoryStream())
        {
            OutlookPaneProtocol.WriteRequest(input,"AA","BB");
            OutlookPaneProtocol.WriteRequest(input,"AA","BB",3);
            input.Position=0;int call=0;
            OutlookPaneWorker.Serve(input,output,(mail,includeAttachments)=>{
                Require(includeAttachments==(++call==2),"Attachment scan must run only when explicitly requested.");
                var result=new OutlookConversationSnapshot(new[]{new OutlookConversationNode(1,null,mail,false)},1,null,OutlookReplyToStatus.None,false);
                if(includeAttachments)result.Attachments=new[]{new PaneAttachment(1,"Документ.pdf",100,new string('a',64)),new PaneAttachment(1,"Документ.pdf",100,new string('b',64))};
                return result;
            });
            output.Position=0;
            Require(OutlookPaneProtocol.ReadConversation(output).Attachments.Length==0,"Normal tree must not carry attachment data.");
            var registry=OutlookPaneProtocol.ReadConversation(output,3);
            Require(registry.Attachments.Length==2&&registry.Attachments[0].Name=="Документ.pdf"&&registry.Attachments[1].Hash==new string('b',64),"Registry must preserve distinct revisions and Unicode names.");
        }
        Require(OutlookReader.IsInlineImage("image001.png","signature@outlook","<img src=\"cid:signature@outlook\">")&&!OutlookReader.IsInlineImage("drawing.png",null,"<img src=\"cid:signature@outlook\">")&&!OutlookReader.IsInlineImage("drawing.pdf","document","<img src=\"cid:document\">")&&!OutlookReader.IsInlineImage("photo.jpg","file@outlook","<img src=\"cid:signature@outlook\">")&&!OutlookReader.IsInlineImage("photo.jpg","file@outlook","<p>cid:file@outlook</p>")&&OutlookReader.IsInlineImage("photo.jpg","<file@outlook>","<img SRC=\"cid:file%40outlook\">"),"Only embedded images are filtered, not attached documents or ordinary images.");
    }

    private static void IndexedAttachmentRoundTrip(){
        using(var input=new MemoryStream())using(var output=new MemoryStream()){
            OutlookPaneProtocol.WriteRequest(input,"AA","BB",4);input.Position=0;
            OutlookPaneWorker.Serve(input,output,(mail,include)=>{
                Require(include,"Indexed registry request");
                var result=new OutlookConversationSnapshot(new[]{new OutlookConversationNode(1,null,mail,false)},1,null,OutlookReplyToStatus.None,false);
                result.Attachments=new[]{new PaneAttachment(1,"a.pdf",10,"",3)};
                return result;
            });
            output.Position=0;Require(OutlookPaneProtocol.ReadConversation(output,4).Attachments[0].Index==3,"Preserve actual COM ordinal");
        }
    }

    private static void RequestResponseRoundTrip()
    {
        using (var stream = new MemoryStream())
        {
            OutlookPaneProtocol.WriteRequest(stream, "AB12", "fF00");
            stream.Position = 0;
            byte version;
            Tuple<string, string> request = OutlookPaneProtocol.ReadRequest(stream, out version);
            Require(request.Item1 == "AB12" && request.Item2 == "fF00" &&
                version == OutlookPaneProtocol.CurrentVersion &&
                OutlookPaneProtocol.ReadRequest(stream, out version) == null,
                "The request retains both Outlook identities and uses the meeting-aware format.");
        }

        using (var stream = new MemoryStream())
        {
            DateTime date = new DateTime(2026, 12, 11, 12, 15, 0, DateTimeKind.Local);
            var forward = new PaneMessage(11, 3, "AB12", "FF00", "Алексей", "FW: Проект", "Входящие",
                date, PaneDirection.Incoming, true, false, false, true, ConversationMeetingStatus.Accepted);
            var original = new PaneMessage(3, null, "A011", "AA00", "Ирина", "Проект", "Отправленные",
                date.AddDays(-1), PaneDirection.Outgoing, false, true, false, false);
            var snapshot = new PaneConversation("", new[] { forward, original }, 11, 3, PaneReplyStatus.Inferred, true);
            OutlookPaneProtocol.WriteConversation(stream, snapshot);
            stream.Position = 0;
            PaneConversation result = OutlookPaneProtocol.ReadConversation(stream);
            Require(result.Nodes.Length == 2 && result.SelectedId == 11 && result.ReplyToId == 3 &&
                result.ReplyToStatus == PaneReplyStatus.Inferred && result.IsPartial, "The linked selection survives framing.");
            PaneMessage selected = result.Nodes[0];
            Require(selected.Id == 11 && selected.ParentId == 3 && selected.EntryId == "AB12" &&
                selected.StoreId == "FF00" && selected.Sender == "Алексей" && selected.Folder == "Входящие" &&
                selected.Subject == "FW: Проект" && selected.Date == date && selected.Date.Kind == DateTimeKind.Local &&
                selected.Direction == PaneDirection.Incoming && selected.IsUnread && selected.ParentInferred &&
                selected.MeetingStatus == ConversationMeetingStatus.Accepted && result.Nodes[1].IsReadConfirmed &&
                result.Nodes[1].MeetingStatus == ConversationMeetingStatus.None,
                "Thread evidence, readable fields and meeting state survive framing.");

            stream.Position = stream.Length - 1;
            stream.WriteByte(255);
            stream.Position = 0;
            Reject(() => OutlookPaneProtocol.ReadConversation(stream));
        }
    }

    private static void RejectInvalidFramesAndCycles()
    {
        byte version;
        using (var oversized = new MemoryStream(new byte[] { (byte)'Q', 1, 0xFF, 0xFF, 0xFF, 0x7F }))
            Reject(() => OutlookPaneProtocol.ReadRequest(oversized, out version));

        using (var wrongVersion = new MemoryStream(new byte[] { (byte)'Q', 7, 1, 0, 0, 0, 0 }))
            Reject(() => OutlookPaneProtocol.ReadRequest(wrongVersion, out version));

        using (var stream = new MemoryStream())
        {
            var first = new PaneMessage(1, 2, "", "", "", "", "", DateTime.MinValue,
                PaneDirection.Unknown, false, false, false, false);
            var second = new PaneMessage(2, 1, "", "", "", "", "", DateTime.MinValue,
                PaneDirection.Unknown, false, false, false, false);
            OutlookPaneProtocol.WriteConversation(stream,
                new PaneConversation("", new[] { first, second }, 1, null, PaneReplyStatus.None, false));
            stream.Position = 0;
            Reject(() => OutlookPaneProtocol.ReadConversation(stream));
        }
    }

    private static void ConnectWhenOutlookIsOpenButNotRegistered()
    {
        var application = new object();
        Require(ReferenceEquals(OutlookPaneWorker.ResolveApplication(() => application,
            () => { throw new Exception("A registered Outlook does not need a process check."); },
            () => { throw new Exception("A registered Outlook does not need activation."); }), application),
            "The worker uses a registered Outlook instance first.");
        Require(ReferenceEquals(OutlookPaneWorker.ResolveApplication(() => null, () => true, () => application),
            application), "The pane can connect to its open Outlook host before it registers.");
        Require(OutlookPaneWorker.ResolveApplication(() => null, () => false,
            () => { throw new Exception("The worker must not start a closed Outlook."); }) == null,
            "The worker may only activate Outlook when its host is still running.");
    }

    private static void ReadSelectionsInOneWorker()
    {
        const string partialStatus = "Outlook не открыл часть писем.";
        using (var input = new MemoryStream())
        using (var output = new MemoryStream())
        {
            byte[] preamble = { 0xEF, 0xBB, 0xBF };
            input.Write(preamble, 0, preamble.Length);
            OutlookPaneProtocol.WriteRequest(input, "AB12", "1234", OutlookPaneProtocol.LegacyVersion);
            OutlookPaneProtocol.WriteRequest(input, "AB12", "1234", OutlookPaneProtocol.LegacyVersion);
            OutlookPaneProtocol.WriteRequest(input, "AB12", "1234");
            OutlookPaneProtocol.WriteRequest(input, "AB12", "1234");
            input.Position = 0;
            int calls = 0;
            OutlookPaneWorker.Serve(input, output, mail =>
            {
                calls++;
                if (calls == 1)
                    throw new OutlookConversationLoadException("Outlook не открыл выбранное письмо",
                        new COMException("Private provider details", unchecked((int)0x8004010F)));
                Require(mail.EntryId == "AB12" && mail.StoreId == "1234",
                    "Retrying the same selection must reach the same worker.");
                mail.Subject = "Ветка";
                mail.FolderName = @"\\Outlook\Папка";
                mail.MeetingStatus = ConversationMeetingStatus.Tentative;
                bool partial = calls < 4;
                return new OutlookConversationSnapshot(new[] { new OutlookConversationNode(2, null, mail, false) },
                    2, null, OutlookReplyToStatus.None, partial, partial ? partialStatus : "");
            });
            output.Position = 0;
            PaneConversation failed = OutlookPaneProtocol.ReadConversation(output, OutlookPaneProtocol.LegacyVersion);
            PaneConversation legacy = OutlookPaneProtocol.ReadConversation(output, OutlookPaneProtocol.LegacyVersion);
            PaneConversation success = OutlookPaneProtocol.ReadConversation(output);
            PaneConversation complete = OutlookPaneProtocol.ReadConversation(output);
            Require(calls == 4 && failed.Status == "Outlook не открыл выбранное письмо (0x8004010F)." &&
                failed.Nodes.Length == 0 &&
                legacy.SelectedId == 2 && legacy.IsPartial && legacy.Status == partialStatus &&
                legacy.Nodes[0].MeetingStatus == ConversationMeetingStatus.None &&
                success.SelectedId == 2 && success.Nodes[0].Folder == "Папка" && success.Nodes[0].Subject == "Ветка" &&
                success.IsPartial && success.Status == partialStatus &&
                success.Nodes[0].MeetingStatus == ConversationMeetingStatus.Tentative &&
                complete.SelectedId == 2 && !complete.IsPartial && complete.Status == "" &&
                OutlookPaneProtocol.ReadConversation(output) == null,
                "Both formats should retain the partial reason with readable nodes and clear it for a complete result.");
        }
    }

    private static void ReadFromPackagedWorker()
    {
        string path = Path.GetFullPath("OfficeMailTicker.exe");
        Require(File.Exists(path), "Build OfficeMailTicker.exe before running the native worker test.");
        string arguments;
        using (Process tests = Process.GetCurrentProcess())
            arguments = OutlookPaneWorker.Switch + " " + tests.Id.ToString(CultureInfo.InvariantCulture);
        var start = new ProcessStartInfo(path, arguments)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true
        };
        using (Process child = Process.Start(start))
        {
            try
            {
                Task<PaneConversation> pending = Task.Run(() =>
                {
                    // These synthetic, syntactically valid IDs cannot name a real Outlook message.
                    OutlookPaneProtocol.WriteRequest(child.StandardInput.BaseStream, "00AA", "BB00");
                    return OutlookPaneProtocol.ReadConversation(child.StandardOutput.BaseStream);
                });
                Require(pending.Wait(12000), "The Windows GUI executable did not respond over redirected streams.");
                PaneConversation response = pending.Result;
                Require(response != null && response.Status.Length > 0 && response.Nodes.Length == 0,
                    "The worker reports missing Outlook or item without opening its normal UI.");
                child.StandardInput.Close();
                Require(child.WaitForExit(5000) && child.ExitCode == 0, "The worker must exit cleanly when its input closes.");
            }
            finally
            {
                if (!child.HasExited)
                    child.Kill();
            }
        }
    }

    private static void WorkerRefusalHasExitCode()
    {
        string path=Path.GetFullPath("OfficeMailTicker.exe");
        var start=new ProcessStartInfo(path,OutlookPaneWorker.Switch+" 1"){
            UseShellExecute=false,CreateNoWindow=true,RedirectStandardInput=true,RedirectStandardOutput=true
        };
        start.EnvironmentVariables[ExperimentalConversation.Variable]="0";
        using(var child=Process.Start(start)){
            try{
                Require(child.WaitForExit(5000)&&child.ExitCode==OutlookPaneWorker.PreferenceDenied,
                    "Worker preference refusal must have a distinct exit code.");
            }finally{if(!child.HasExited)child.Kill();}
        }
    }

    private static void UserRequestedMessageActivation()
    {
        var item=new FocusItemProbe();
        OutlookReader.DisplayAndActivateItem(item);
        Require(item.DisplayCount==1&&!item.Modal&&item.GetInspector.Activations==1&&item.GetInspector.WindowState==2,
            "Explicit open must display non-modal, restore minimized inspector and activate the exact item.");
        var normal=new FocusWindowProbe{WindowState=0};
        OutlookReader.RestoreAndActivate(normal);
        Require(normal.WindowState==0&&normal.Activations==1,"Maximized window must remain maximized.");
        var asIs=new FocusWindowProbe{WindowState=2};
        OutlookReader.RestoreAndActivate(asIs);
        Require(asIs.WindowState==2&&asIs.Activations==1,"As-is must preserve a normal window.");
        var maximize=new FocusItemProbe();
        Require(OutlookReader.DisplayAndActivateItem(maximize,true)&&maximize.GetInspector.WindowState==0&&
            maximize.GetInspector.Activations==1,"Explicit maximize applies only to the selected inspector.");
    }

    public sealed class FocusItemProbe
    {
        public readonly FocusWindowProbe GetInspector=new FocusWindowProbe{WindowState=1};
        public int DisplayCount; public bool Modal;
        public void Display(bool modal){DisplayCount++;Modal=modal;}
    }
    public sealed class FocusWindowProbe
    {
        public int WindowState {get;set;}
        public int Activations;
        public void Activate(){if(WindowState==1)throw new InvalidOperationException("Minimized window");Activations++;}
    }

    private static void Reject(Action action)
    {
        try { action(); }
        catch (InvalidDataException) { return; }
        throw new InvalidOperationException("Invalid worker input was accepted.");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
