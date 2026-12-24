using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.CSharp.RuntimeBinder;

namespace OfficeTools.Unified.Tree
{
    // Outlook's Explorer.Activate activates the window, not a particular pane.
    // The native message grid is an implementation detail of classic Outlook:
    // only a unique visible grid in the exact Explorer, on this UI thread, is eligible.
    internal static class ExplorerMailFocus
    {
        private const uint Root = 2;
        private const int MailGridId = 4704;

        [ComImport, Guid("00000114-0000-0000-C000-000000000046"),
            InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IOleWindow
        {
            [PreserveSig] int GetWindow(out IntPtr handle);
            [PreserveSig] int ContextSensitiveHelp([MarshalAs(UnmanagedType.Bool)] bool enterMode);
        }

        internal static bool TryFocus(object explorer, Control pane, bool docked)
        {
            if (explorer == null || pane == null || pane.IsDisposed || !pane.IsHandleCreated)
                return false;
            try
            {
                IntPtr paneRoot = GetAncestor(pane.Handle, Root);
                IntPtr root = IntPtr.Zero;
                var window = explorer as IOleWindow;
                IntPtr handle;
                if (window != null && window.GetWindow(out handle) == 0 && handle != IntPtr.Zero)
                    root = GetAncestor(handle, Root);
                else if (docked)
                    root = paneRoot; // A docked custom task pane belongs to its Explorer.
                if (!OnCurrentThread(root) || !string.Equals(WindowClass(root), "rctrl_renwnd32", StringComparison.OrdinalIgnoreCase) ||
                    (docked && paneRoot != root))
                    return false;
                IntPtr foreground = GetForegroundWindow();
                if (foreground != root && foreground != paneRoot)
                    return false; // Never steal focus after the user switches applications.
                ((dynamic)explorer).Activate();
                if (GetForegroundWindow() != root || pane.IsDisposed)
                    return false;
                return FocusUniqueGrid(root);
            }
            catch (Exception error)
            {
                if (!(error is COMException || error is InvalidComObjectException ||
                    error is InvalidCastException || error is RuntimeBinderException || error is ArgumentException))
                    throw;
                return false;
            }
        }

        internal static bool IsMailGrid(string name, int id)
        {
            return id == MailGridId &&
                (string.Equals(name, "OutlookGrid", StringComparison.OrdinalIgnoreCase) ||
                 string.Equals(name, "SUPERGRID", StringComparison.OrdinalIgnoreCase));
        }

        internal static IntPtr FindUniqueGrid(IntPtr root)
        {
            if (!OnCurrentThread(root)) return IntPtr.Zero;
            IntPtr grid = IntPtr.Zero;
            bool ambiguous = false;
            EnumChildWindows(root, delegate(IntPtr child, IntPtr unused)
            {
                if (!Eligible(root, child)) return true;
                if (grid != IntPtr.Zero) { ambiguous = true; return false; }
                grid = child;
                return true;
            }, IntPtr.Zero);
            return ambiguous ? IntPtr.Zero : grid;
        }

        internal static bool FocusUniqueGrid(IntPtr root)
        {
            IntPtr grid = FindUniqueGrid(root);
            if (grid == IntPtr.Zero || !Eligible(root, grid)) return false;
            SetFocus(grid);
            IntPtr focused = GetFocus();
            return focused == grid || (focused != IntPtr.Zero && IsChild(grid, focused));
        }

        private static bool Eligible(IntPtr root, IntPtr child)
        {
            return OnCurrentThread(child) && IsChild(root, child) && IsWindowVisible(child) &&
                IsWindowEnabled(child) && IsMailGrid(WindowClass(child), GetDlgCtrlID(child));
        }

        private static bool OnCurrentThread(IntPtr window)
        {
            if (window == IntPtr.Zero || !IsWindow(window)) return false;
            uint process;
            return GetWindowThreadProcessId(window, out process) == GetCurrentThreadId() &&
                process == GetCurrentProcessId();
        }

        private static string WindowClass(IntPtr window)
        {
            var name = new StringBuilder(128);
            return GetClassName(window, name, name.Capacity) > 0 ? name.ToString() : "";
        }

        private delegate bool EnumWindowProc(IntPtr window, IntPtr parameter);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumWindowProc callback, IntPtr parameter);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr window, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern IntPtr SetFocus(IntPtr window);
        [DllImport("user32.dll")] private static extern IntPtr GetFocus();
        [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr window);
        [DllImport("user32.dll")] private static extern int GetDlgCtrlID(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder name, int capacity);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("kernel32.dll")] private static extern uint GetCurrentProcessId();
    }
}
