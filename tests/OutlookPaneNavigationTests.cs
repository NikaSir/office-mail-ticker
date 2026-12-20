using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;

public static class OutlookPaneNavigationTests
{
    private const string ItemUnavailable = "Не удалось получить письмо в Outlook.";
    private const string ItemNotSelectable =
        "Outlook не может выделить письмо в текущем представлении. Раскройте беседу или проверьте фильтр.";

    internal static void Run()
    {
        var assembly = Assembly.LoadFrom(Path.GetFullPath("OfficeMailTicker.Addin.dll"));
        var controller = assembly.GetType("NikaS.OutlookMailTicker.Addin.OutlookPaneController", true);
        MethodInfo select = controller.GetMethod("TrySelectMailInExplorer",
            BindingFlags.Static | BindingFlags.NonPublic);
        Require(select != null, "The conversation pane should have an Explorer navigation entry point.");

        var originalFolder = new Folder("F1", "B1");
        var targetFolder = new Folder("F2", "B2");
        var previous = new Mail("A0", originalFolder);
        var inCurrentFolder = new Mail("A1", originalFolder);
        var inAnotherFolder = new Mail("A2", targetFolder);

        var explorer = new Explorer(previous, inCurrentFolder);
        Require(Navigate(select, explorer, inCurrentFolder) == null &&
            ReferenceEquals(explorer.ReadingItem, inCurrentFolder) &&
            explorer.Changes.SequenceEqual(new[] { "clear", "add", "show" }),
            "The same Explorer should replace its selection and show the selected mail in its Reading Pane.");

        explorer = new Explorer(previous, inAnotherFolder);
        explorer.Session.RejectDifferentIds = true;
        Require(Navigate(select, explorer, inAnotherFolder) == null &&
            ReferenceEquals(explorer.CurrentFolder, targetFolder) &&
            ReferenceEquals(explorer.ReadingItem, inAnotherFolder) &&
            explorer.Changes.SequenceEqual(new[] { "folder", "clear", "add", "show" }),
            "A mail in a different folder should be selected after changing to its folder.");

        explorer = new Explorer(previous, inCurrentFolder) { Filtered = true };
        Require(Navigate(select, explorer, inCurrentFolder) == ItemNotSelectable &&
            ReferenceEquals(explorer.CurrentFolder, originalFolder) &&
            explorer.Selection.Count == 1 && ReferenceEquals(explorer.Selection[1], previous) &&
            explorer.Changes.Count == 0,
            "If the current view filters out the mail, keep the folder, selection and Reading Pane unchanged.");

        explorer = new Explorer(previous, inCurrentFolder) { ConversationView = true, ReadingPaneVisible = true };
        Require(Navigate(select, explorer, inCurrentFolder) == null &&
            ReferenceEquals(explorer.ReadingItem, inCurrentFolder) &&
            explorer.Changes.SequenceEqual(new[] { "clear", "add" }),
            "If Outlook cannot check selectability in Conversation View, try selection and keep the open Reading Pane.");

        explorer = new Explorer(previous, inCurrentFolder)
            { ConversationView = true, HiddenInConversation = inCurrentFolder, ReadingPaneVisible = true };
        Require(Navigate(select, explorer, inCurrentFolder) == ItemNotSelectable &&
            ReferenceEquals(explorer.CurrentFolder, originalFolder) && ReferenceEquals(explorer.ReadingItem, previous) &&
            explorer.Changes.SequenceEqual(new[] { "clear", "clear", "add" }),
            "When Outlook rejects a hidden conversation item, report the selection failure and restore the prior reading item.");

        explorer = new Explorer(previous, inCurrentFolder);
        Require(Navigate(select, explorer, new Mail("A3", originalFolder)) == ItemUnavailable &&
            ReferenceEquals(explorer.CurrentFolder, originalFolder) && explorer.Changes.Count == 0,
            "An item missing from Outlook should report a lookup failure without changing the view or selection.");
    }

    private static string Navigate(MethodInfo select, Explorer explorer, Mail message)
    {
        var args = new object[] { explorer, message.EntryID, message.Parent.StoreID, null };
        bool selected = (bool)select.Invoke(null, args);
        string errorMessage = (string)args[3];
        Require(selected == string.IsNullOrEmpty(errorMessage), "Only a failed navigation should return a diagnostic.");
        return errorMessage;
    }

    private static void Require(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    public sealed class Folder
    {
        public readonly string EntryID;
        public readonly string StoreID;

        public Folder(string entryId, string storeId)
        {
            EntryID = entryId;
            StoreID = storeId;
        }
    }

    public sealed class Mail
    {
        public readonly string EntryID;
        public readonly Folder Parent;

        public Mail(string entryId, Folder parent)
        {
            EntryID = entryId;
            Parent = parent;
        }
    }

    public sealed class Session
    {
        private readonly Mail target;
        public bool RejectDifferentIds;

        public Session(Mail target)
        {
            this.target = target;
        }

        public Mail GetItemFromID(string entryId, object storeId)
        {
            return entryId == target.EntryID && Equals(storeId, target.Parent.StoreID) ? target : null;
        }

        public bool CompareEntryIDs(string first, string second)
        {
            bool same = string.Equals(first, second, StringComparison.OrdinalIgnoreCase);
            if (!same && RejectDifferentIds)
                throw new COMException("Outlook cannot compare these identifiers.", unchecked((int)0x80070057));
            return same;
        }
    }

    public sealed class Selection
    {
        private readonly List<Mail> items = new List<Mail>();

        public int Count { get { return items.Count; } }
        public Mail this[int index] { get { return items[index - 1]; } }
        public void Add(Mail item) { items.Add(item); }
        public void Clear() { items.Clear(); }
    }

    public sealed class Explorer
    {
        public readonly Session Session;
        public readonly Selection Selection = new Selection();
        public readonly List<string> Changes = new List<string>();
        private Folder folder;
        public bool Filtered;
        public bool ConversationView;
        public Mail HiddenInConversation;
        public bool ReadingPaneVisible;

        public Explorer(Mail previous, Mail target)
        {
            Session = new Session(target);
            folder = previous.Parent;
            Selection.Add(previous);
        }

        public object CurrentFolder
        {
            get { return folder; }
            set
            {
                Changes.Add("folder");
                folder = (Folder)value;
                Selection.Clear();
            }
        }

        public Mail ReadingItem { get { return ReadingPaneVisible && Selection.Count == 1 ? Selection[1] : null; } }

        public bool IsItemSelectableInView(object item)
        {
            if (ConversationView)
                throw new COMException("Outlook cannot check item selectability in Conversation View.");
            return !Filtered && ReferenceEquals(((Mail)item).Parent, folder);
        }

        public void ClearSelection()
        {
            Changes.Add("clear");
            Selection.Clear();
        }

        public void AddToSelection(object item)
        {
            var mail = (Mail)item;
            if (Filtered || (ConversationView && ReferenceEquals(mail, HiddenInConversation)) ||
                !ReferenceEquals(mail.Parent, folder))
                throw new COMException("The view does not show this item.");
            Changes.Add("add");
            Selection.Add(mail);
        }

        public bool IsPaneVisible(int pane)
        {
            Require(pane == 3, "The add-in should query the Reading Pane.");
            return ReadingPaneVisible;
        }

        public void ShowPane(int pane, bool visible)
        {
            Require(pane == 3 && visible, "The add-in should show the Reading Pane.");
            Changes.Add("show");
            ReadingPaneVisible = visible;
        }
    }
}
