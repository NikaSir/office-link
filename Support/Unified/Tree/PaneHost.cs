// Derived from Office Mail Ticker, MIT, commit c5a749363a7d424a6ce104e57e73472d58d380cb.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

using NikaS.OfficeLinkText;
namespace OfficeTools.Unified.Tree
{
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

    internal sealed class PaneHost
    {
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

        public void ShowConversation(object control)
        {
            if (!ModuleCommands.TreeEnabled() || opening || shuttingDown)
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
                    throw new InputError("Outlook не предоставил встроенную панель переписки.");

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
            catch (InputError error) { Notify(error.Message); }
            catch (FileNotFoundException)
            {
                Notify("Установите кнопку «Дерево переписки» через Office Launcher → Расширения.");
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
            return ModuleCommands.TickerPath();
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
