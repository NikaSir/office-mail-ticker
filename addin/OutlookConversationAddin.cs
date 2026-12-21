using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
using OutlookMailTicker;

[assembly: AssemblyTitle("Office Mail Ticker Conversation Add-in")]
[assembly: AssemblyProduct("Office Mail Ticker")]
[assembly: AssemblyCompany("Office Tools")]
[assembly: AssemblyVersion("1.0.10.0")]
[assembly: ComVisible(false)]

namespace NikaS.OutlookMailTicker.Addin
{
    [ComVisible(true), ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int mode,
            [MarshalAs(UnmanagedType.IDispatch)] object addIn,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int mode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown(
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), ComImport, Guid("000C0396-0000-0000-C000-000000000046"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true), ComImport, Guid("000C033E-0000-0000-C000-000000000046"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)] void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.Interface)] ICTPFactory factory);
    }

    [ComVisible(true), ComImport, Guid("000C033D-0000-0000-C000-000000000046"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICTPFactory
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.Interface)]
        IOfficeTaskPane CreateCTP([In, MarshalAs(UnmanagedType.BStr)] string controlId,
            [In, MarshalAs(UnmanagedType.BStr)] string title,
            [In, MarshalAs(UnmanagedType.Struct)] object parentWindow);
    }

    [ComVisible(true), ComImport, Guid("000C033B-0000-0000-C000-000000000046"),
        InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IOfficeTaskPane { }

    [ComVisible(true), Guid("3C348529-5691-478A-B46D-F2FFDC911C5F"),
        InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IConversationRibbonCallbacks
    {
        [DispId(1)] void ShowConversation([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("18BB805B-78F9-46FB-81B9-B52BF73BDA16"),
        ProgId("NikaS.OutlookMailTicker.Addin"), ClassInterface(ClassInterfaceType.None),
        ComDefaultInterface(typeof(IConversationRibbonCallbacks))]
    public sealed class Connect : IConversationRibbonCallbacks, IDTExtensibility2, IRibbonExtensibility,
        ICustomTaskPaneConsumer
    {
        private const string SettingsKey = @"Software\NikaS\OutlookMailTicker\OutlookAddin";
        private const int AppointmentClass = 26;
        private const int ExplorerClass = 34;
        private const int MailClass = 43;
        private const int MeetingRequestClass = 53;
        private const int LastMeetingReplyClass = 57;
        private const int MeetingForwardNotificationClass = 181;
        private readonly Dictionary<IntPtr, OutlookPaneController> panes = new Dictionary<IntPtr, OutlookPaneController>();
        private ICTPFactory paneFactory;
        private bool opening;
        private bool shuttingDown;

        public void OnConnection(object application, int mode, object addIn, ref Array custom)
        {
            shuttingDown = false;
        }

        public void OnDisconnection(int mode, ref Array custom)
        {
            ClosePanes(!shuttingDown && mode != 0);
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }

        public void OnBeginShutdown(ref Array custom)
        {
            ClosePanes(false);
        }

        public void CTPFactoryAvailable(ICTPFactory factory)
        {
            if (!shuttingDown)
                paneFactory = factory;
        }

        private void ClosePanes(bool delete)
        {
            shuttingDown = true;
            paneFactory = null;
            var closing = new List<OutlookPaneController>(panes.Values);
            panes.Clear();
            foreach (OutlookPaneController pane in closing)
                pane.Close(delete);
        }

        private void ExplorerClosed(IntPtr key)
        {
            OutlookPaneController pane;
            if (!panes.TryGetValue(key, out pane))
                return;
            panes.Remove(key);
            pane.Close(true);
        }

        public string GetCustomUI(string ribbonId)
        {
            if (!ExperimentalConversation.IsEnabled || ribbonId != "Microsoft.Outlook.Explorer")
                return null;

            // The NikaS.OfficeLinks add-in uses the same qualified group on Outlook's Mail tab.
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" " +
                "xmlns:nikas=\"urn:nikas:outlook:service\"><ribbon><tabs>" +
                "<tab idMso=\"TabMail\"><group idQ=\"nikas:OutlookService\" label=\"Сервис\">" +
                "<button id=\"NikaSTickerConversation\" label=\"Дерево переписки\" " +
                "size=\"large\" showImage=\"true\" imageMso=\"ArrangeByConversation\" " +
                "screentip=\"Дерево переписки\" supertip=\"Покажите или скройте переписку по выбранному письму или встрече.\" " +
                "onAction=\"ShowConversation\"/></group></tab></tabs></ribbon></customUI>";
        }

        public void ShowConversation(object control)
        {
            if (!ExperimentalConversation.IsEnabled || opening || shuttingDown)
                return;

            opening = true;
            object explorer = null;
            try
            {
                explorer = ReadExplorer(control);
                if (explorer == null)
                {
                    Notify("Откройте список писем Outlook.");
                    return;
                }

                if (paneFactory == null)
                {
                    string entryId;
                    string storeId;
                    if (TryReadExplorerMail(explorer, out entryId, out storeId))
                        StartTicker(ReadTickerPath(), entryId, storeId);
                    else
                        Notify("Выделите письмо или встречу в Outlook.");
                    return;
                }

                IntPtr key = Marshal.GetIUnknownForObject(explorer);
                Marshal.Release(key);
                OutlookPaneController pane;
                if (!panes.TryGetValue(key, out pane))
                {
                    pane = OutlookPaneController.Create(paneFactory, explorer, ReadTickerPath(), () => ExplorerClosed(key));
                    panes.Add(key, pane);
                    explorer = null; // The pane holds this Explorer until its window closes.
                }

                try
                {
                    pane.Toggle();
                }
                catch
                {
                    ExplorerClosed(key);
                    throw;
                }
            }
            catch (OutlookPackageTrustException error)
            {
                Notify(error.Message);
            }
            catch (FileNotFoundException)
            {
                Notify("Установите кнопку «Дерево переписки» из настроек распакованной Ленты Outlook.");
            }
            catch (Exception error)
            {
                Notify("Не удалось открыть панель переписки в Outlook (0x" +
                    unchecked((uint)error.GetBaseException().HResult).ToString("X8", CultureInfo.InvariantCulture) + ").");
            }
            finally
            {
                Release(explorer);
                opening = false;
            }
        }

        internal static bool TryReadSelectedMail(object control, out string entryId, out string storeId)
        {
            object explorer = null;
            try
            {
                explorer = ReadExplorer(control);
                return TryReadExplorerMail(explorer, out entryId, out storeId);
            }
            finally
            {
                Release(explorer);
            }
        }

        private static object ReadExplorer(object control)
        {
            if (control == null)
                return null;
            object context = ((dynamic)control).Context;
            try
            {
                if (context == null || (int)((dynamic)context).Class != ExplorerClass)
                    return null;
                object explorer = context;
                context = null;
                return explorer;
            }
            finally
            {
                Release(context);
            }
        }

        internal static bool TryReadExplorerMail(object explorer, out string entryId, out string storeId)
        {
            entryId = null;
            storeId = null;
            if (explorer == null)
                return false;

            object selection = null;
            object item = null;
            object folder = null;
            try
            {
                selection = ((dynamic)explorer).Selection;
                if (selection == null || (int)((dynamic)selection).Count != 1)
                    return false;

                item = ((dynamic)selection)[1];
                if (item == null || !IsConversationItem((int)((dynamic)item).Class,
                    () => (string)((dynamic)item).MessageClass))
                    return false;

                string selectedEntryId = ((dynamic)item).EntryID;
                if (!IsMapiId(selectedEntryId))
                    return false;

                folder = ((dynamic)item).Parent;
                string selectedStoreId = folder == null ? null : ((dynamic)folder).StoreID;
                if (!IsMapiId(selectedStoreId))
                    return false;

                entryId = selectedEntryId;
                storeId = selectedStoreId;
                return true;
            }
            finally
            {
                Release(folder);
                Release(item);
                Release(selection);
            }
        }

        internal static bool IsConversationItem(int objectClass, Func<string> readMessageClass)
        {
            if (objectClass == MailClass)
                return IsMailMessageClass(readMessageClass());

            return (objectClass == AppointmentClass || objectClass == MeetingForwardNotificationClass ||
                objectClass >= MeetingRequestClass && objectClass <= LastMeetingReplyClass) &&
                ConversationMeeting.Classify(readMessageClass()) != ConversationMeetingStatus.None;
        }

        private static bool IsMailMessageClass(string value)
        {
            return value != null && (string.Equals(value, "IPM.Note", StringComparison.OrdinalIgnoreCase) ||
                value.StartsWith("IPM.Note.", StringComparison.OrdinalIgnoreCase));
        }

        internal static bool IsMapiId(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length > 4096 || value.Length % 2 != 0)
                return false;

            foreach (char character in value)
            {
                if ((character < '0' || character > '9') && (character < 'a' || character > 'f') &&
                    (character < 'A' || character > 'F'))
                    return false;
            }
            return true;
        }

        private static string ReadTickerPath()
        {
            string executable;
            using (var settings = Registry.CurrentUser.OpenSubKey(SettingsKey))
            {
                executable = settings == null ? null : settings.GetValue("TickerPath", null,
                    RegistryValueOptions.DoNotExpandEnvironmentNames) as string;
            }

            if (string.IsNullOrWhiteSpace(executable))
                throw new FileNotFoundException("The installed Outlook Mail Ticker executable is unavailable.");
            return executable;
        }

        private static void StartTicker(string executable, string entryId, string storeId)
        {
            var package = OutlookPackageTrust.OpenVerifiedTicker(executable);
            Process child = null;
            try
            {
                child = Process.Start(new ProcessStartInfo(package.ExePath,
                    "--outlook-conversation " + entryId + " " + storeId)
                {
                    UseShellExecute = false,
                    WorkingDirectory = Path.GetDirectoryName(package.ExePath)
                });
                if (child == null)
                    throw new InvalidOperationException("The Outlook conversation window could not start.");

                // Keep verified files open while the child can load its configuration.
                child.Exited += delegate(object sender, EventArgs args)
                {
                    package.Dispose();
                    ((Process)sender).Dispose();
                };
                child.EnableRaisingEvents = true;
            }
            catch
            {
                if (child != null)
                    child.Dispose();
                package.Dispose();
                throw;
            }
        }

        internal static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }

        private static void Notify(string message)
        {
            MessageBox.Show(message, "Дерево переписки", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
