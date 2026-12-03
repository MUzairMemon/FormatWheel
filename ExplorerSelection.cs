using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media.Imaging;

namespace FormatWheel
{
    /// <summary>Finds the files currently selected in File Explorer or on the Desktop.</summary>
    internal static class ExplorerSelection
    {
        public static bool IsExplorer(string cls) => cls == "CabinetWClass" || cls == "ExploreWClass";
        public static bool IsDesktop(string cls) => cls == "Progman" || cls == "WorkerW";

        /// <summary>Reads the selection of an Explorer window through the Shell COM API (handles Windows 11 tabs).</summary>
        public static List<string> FromExplorerWindow(IntPtr fg)
        {
            var files = new List<string>();
            Type shellType = Type.GetTypeFromProgID("Shell.Application");
            if (shellType == null) return files;

            dynamic shell = Activator.CreateInstance(shellType);
            IntPtr activeTab = Native.FindWindowEx(fg, IntPtr.Zero, "ShellTabWindowClass", null);

            dynamic windows = shell.Windows();
            int count = windows.Count;
            object match = null, fallback = null;

            for (int i = 0; i < count; i++)
            {
                object w;
                try { w = windows.Item(i); } catch { continue; }
                if (w == null) continue;

                long hwnd;
                try { hwnd = Convert.ToInt64(((dynamic)w).HWND); } catch { continue; }
                if (hwnd != fg.ToInt64()) continue;

                if (fallback == null) fallback = w;
                if (activeTab != IntPtr.Zero && TabHwnd(w) == activeTab) { match = w; break; }
            }

            if (match == null) match = fallback;
            if (match == null) return files;

            dynamic items = ((dynamic)match).Document.SelectedItems();
            int n = items.Count;
            for (int i = 0; i < n; i++)
            {
                try
                {
                    string p = items.Item(i).Path;
                    if (!string.IsNullOrEmpty(p) && File.Exists(p)) files.Add(p);
                }
                catch { }
            }
            return files;
        }

        // Returns the ShellTabWindowClass hwnd behind an Explorer browser object (IShellBrowser::GetWindow).
        static IntPtr TabHwnd(object browser)
        {
            try
            {
                var sp = browser as IServiceProviderCom;
                if (sp == null) return IntPtr.Zero;
                Guid sid = new Guid("4C96BE40-915C-11CF-99D3-00AA004AE837"); // SID_STopLevelBrowser
                Guid iid = new Guid("000214E2-0000-0000-C000-000000000046"); // IID_IShellBrowser
                if (sp.QueryService(ref sid, ref iid, out IntPtr ptr) != 0 || ptr == IntPtr.Zero) return IntPtr.Zero;
                try
                {
                    var ow = (IOleWindow)Marshal.GetObjectForIUnknown(ptr);
                    ow.GetWindow(out IntPtr h);
                    return h;
                }
                finally { Marshal.Release(ptr); }
            }
            catch { return IntPtr.Zero; }
        }

        public static async Task WaitForModifiersReleased()
        {
            int[] keys = { 0x12, 0x11, 0x10, 0x5B, 0x5C }; // Alt, Ctrl, Shift, LWin, RWin
            for (int i = 0; i < 40; i++)
            {
                bool any = false;
                foreach (int k in keys) if ((Native.GetAsyncKeyState(k) & 0x8000) != 0) any = true;
                if (!any) return;
                await Task.Delay(25);
            }
        }

        /// <summary>Desktop selection: briefly sends Ctrl+C and reads the copied file list, then restores the clipboard.</summary>
        public static async Task<List<string>> FromDesktopViaClipboard()
        {
            string oldText = null; StringCollection oldFiles = null; BitmapSource oldImage = null;
            try
            {
                if (Clipboard.ContainsText()) oldText = Clipboard.GetText();
                else if (Clipboard.ContainsFileDropList()) oldFiles = Clipboard.GetFileDropList();
                else if (Clipboard.ContainsImage()) oldImage = Clipboard.GetImage();
            }
            catch { }

            try { Clipboard.Clear(); } catch { }

            Native.keybd_event(0x11, 0, 0, UIntPtr.Zero);
            Native.keybd_event(0x43, 0, 0, UIntPtr.Zero);
            Native.keybd_event(0x43, 0, Native.KEYEVENTF_KEYUP, UIntPtr.Zero);
            Native.keybd_event(0x11, 0, Native.KEYEVENTF_KEYUP, UIntPtr.Zero);

            var result = new List<string>();
            for (int i = 0; i < 20; i++)
            {
                await Task.Delay(40);
                try
                {
                    if (Clipboard.ContainsFileDropList())
                    {
                        foreach (string f in Clipboard.GetFileDropList())
                            if (File.Exists(f)) result.Add(f);
                        break;
                    }
                }
                catch { }
            }

            try
            {
                if (oldText != null) Clipboard.SetText(oldText);
                else if (oldFiles != null) Clipboard.SetFileDropList(oldFiles);
                else if (oldImage != null) Clipboard.SetImage(oldImage);
                else Clipboard.Clear();
            }
            catch { }

            return result;
        }
    }
}
