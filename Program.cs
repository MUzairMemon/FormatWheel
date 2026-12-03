using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Interop;
using Microsoft.Win32;
using SD = System.Drawing;
using WF = System.Windows.Forms;
using Wpf = System.Windows;

namespace FormatWheel
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            using (var mutex = new Mutex(true, @"Local\FormatWheel_SingleInstance", out bool isNew))
            {
                if (!isNew)
                {
                    WF.MessageBox.Show("Format Wheel is already running.\n\nLook for its icon in the system tray (near the clock).",
                        "Format Wheel", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information);
                    return;
                }

                WF.Application.EnableVisualStyles();
                var app = new Wpf.Application { ShutdownMode = Wpf.ShutdownMode.OnExplicitShutdown };
                app.DispatcherUnhandledException += (s, e) => { Log.Write(e.Exception); e.Handled = true; };
                AppDomain.CurrentDomain.UnhandledException += (s, e) => Log.Write(e.ExceptionObject as Exception);
                TaskScheduler.UnobservedTaskException += (s, e) => { Log.Write(e.Exception); e.SetObserved(); };

                var tray = new TrayApp(app);
                app.Run();
                GC.KeepAlive(tray);
            }
        }
    }

    internal sealed class TrayApp
    {
        const int HotkeyId = 0x4657;

        readonly Wpf.Application app;
        readonly WF.NotifyIcon icon;
        HwndSource hotkeyWindow;
        string hotkeyText;
        string lastOutput;
        bool wheelOpen;

        public TrayApp(Wpf.Application app)
        {
            this.app = app;

            Startup.EnsureFirstRun();

            icon = new WF.NotifyIcon { Icon = LoadIcon(), Text = "Format Wheel", Visible = true };

            var menu = new WF.ContextMenuStrip();
            var header = new WF.ToolStripMenuItem("Format Wheel") { Enabled = false };
            var help = new WF.ToolStripMenuItem("How to use", null, (s, e) => ShowHelp());
            var startup = new WF.ToolStripMenuItem("Start with Windows") { CheckOnClick = true, Checked = Startup.IsEnabled };
            startup.CheckedChanged += (s, e) => Startup.Set(startup.Checked);
            var log = new WF.ToolStripMenuItem("Open log folder", null, (s, e) => OpenFolder(Log.Folder));
            var exit = new WF.ToolStripMenuItem("Exit", null, (s, e) => Exit());
            menu.Items.AddRange(new WF.ToolStripItem[] { header, new WF.ToolStripSeparator(), help, startup, log, new WF.ToolStripSeparator(), exit });
            icon.ContextMenuStrip = menu;
            icon.DoubleClick += (s, e) => ShowHelp();
            icon.BalloonTipClicked += (s, e) =>
            {
                if (lastOutput != null && File.Exists(lastOutput))
                    Process.Start("explorer.exe", "/select,\"" + lastOutput + "\"");
            };

            RegisterHotkey();

            if (hotkeyText != null)
                Notify("Format Wheel is running", $"Select a file in File Explorer and press {hotkeyText}.");
        }

        static SD.Icon LoadIcon()
        {
            try
            {
                var ico = SD.Icon.ExtractAssociatedIcon(Environment.ProcessPath);
                if (ico != null) return ico;
            }
            catch { }
            return SD.SystemIcons.Application;
        }

        void RegisterHotkey()
        {
            var p = new HwndSourceParameters("FormatWheelHotkeys") { Width = 0, Height = 0, WindowStyle = 0, ParentWindow = new IntPtr(-3) };
            hotkeyWindow = new HwndSource(p);
            hotkeyWindow.AddHook(WndProc);

            var combos = new[]
            {
                (mods: Native.MOD_ALT, text: "Alt+U"),
                (mods: Native.MOD_CONTROL | Native.MOD_ALT, text: "Ctrl+Alt+U"),
                (mods: Native.MOD_ALT | Native.MOD_SHIFT, text: "Alt+Shift+U"),
            };
            foreach (var c in combos)
            {
                if (Native.RegisterHotKey(hotkeyWindow.Handle, HotkeyId, c.mods | Native.MOD_NOREPEAT, 0x55 /* U */))
                {
                    hotkeyText = c.text;
                    break;
                }
            }

            if (hotkeyText == null)
                Notify("Shortcut unavailable", "Another program is using Alt+U. Close it and restart Format Wheel.", WF.ToolTipIcon.Warning);
            else
                icon.Text = "Format Wheel — " + hotkeyText;
        }

        IntPtr WndProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            if (msg == Native.WM_HOTKEY && wParam.ToInt32() == HotkeyId)
            {
                handled = true;
                app.Dispatcher.BeginInvoke(new Action(OnHotkey));
            }
            return IntPtr.Zero;
        }

        async void OnHotkey()
        {
            if (wheelOpen) return;
            try
            {
                IntPtr fg = Native.GetForegroundWindow();
                Native.TapKey(0xE8);   // stops the lone Alt press from opening the app's menu bar

                string cls = Native.ClassOf(fg);
                List<string> files;
                if (ExplorerSelection.IsExplorer(cls))
                {
                    files = ExplorerSelection.FromExplorerWindow(fg);
                }
                else if (ExplorerSelection.IsDesktop(cls))
                {
                    await ExplorerSelection.WaitForModifiersReleased();
                    files = await ExplorerSelection.FromDesktopViaClipboard();
                }
                else
                {
                    Notify("Select a file first", $"Click a file in File Explorer (or on the Desktop), then press {hotkeyText}.");
                    return;
                }

                if (files.Count == 0)
                {
                    Notify("Select a file first", $"Click a file in File Explorer (or on the Desktop), then press {hotkeyText}.");
                    return;
                }

                var options = Converter.OptionsFor(files);
                if (options.Count == 0)
                {
                    string msg = files.Any(Converter.IsOfficeDoc) || files.Any(f => f.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                        ? "Install Microsoft Office or the free LibreOffice to convert documents."
                        : files.Count > 1 ? "These files have no conversion in common." : "This file type isn't supported yet.";
                    Notify("Nothing to convert", msg, WF.ToolTipIcon.Warning);
                    return;
                }

                string centerText = files.Count == 1 ? Path.GetFileName(files[0]) : $"{files.Count} files";
                var wheel = new WheelWindow(options, centerText);
                wheelOpen = true;
                wheel.Closed += (s, e) => wheelOpen = false;
                wheel.Chosen += opt => _ = RunJob(files, opt);
                wheel.Show();
                wheel.Activate();
            }
            catch (Exception ex)
            {
                wheelOpen = false;
                Log.Write(ex);
                Notify("Something went wrong", ex.Message, WF.ToolTipIcon.Error);
            }
        }

        async Task RunJob(List<string> files, ConvOption opt)
        {
            var job = Task.Run(() => Converter.RunAsync(files, opt));
            if (await Task.WhenAny(job, Task.Delay(1200)) != job)
            {
                string what = files.Count == 1 ? Path.GetFileName(files[0]) : $"{files.Count} files";
                Notify("Converting…", $"{what} → {opt.Title}");
            }

            JobResult r;
            try { r = await job; }
            catch (Exception ex)
            {
                Log.Write(ex);
                Notify("Conversion failed", ex.Message, WF.ToolTipIcon.Error);
                return;
            }

            if (r.Outputs.Count > 0) lastOutput = r.Outputs[0];

            if (r.Errors.Count == 0)
            {
                string text = r.Outputs.Count == 1 ? Path.GetFileName(r.Outputs[0]) : $"{r.Outputs.Count} files created";
                Notify("Done ✓", text + "\nClick to show in folder.");
            }
            else
            {
                string title = r.Outputs.Count > 0 ? "Partly done" : "Conversion failed";
                Notify(title, string.Join("\n", r.Errors.Take(3)), r.Outputs.Count > 0 ? WF.ToolTipIcon.Warning : WF.ToolTipIcon.Error);
            }
        }

        void Notify(string title, string text, WF.ToolTipIcon kind = WF.ToolTipIcon.Info)
        {
            if (text.Length > 250) text = text.Substring(0, 249) + "…";
            icon.ShowBalloonTip(4000, title, text, kind);
        }

        void ShowHelp()
        {
            WF.MessageBox.Show(
                "How to use Format Wheel\n\n" +
                $"1. Click a file (or select several) in File Explorer or on the Desktop.\n" +
                $"2. Press {hotkeyText ?? "Alt+U"}.\n" +
                "3. Click a format on the wheel (or press its number key 1–9). Esc cancels.\n\n" +
                "The converted file is saved next to the original with the same name.\n\n" +
                "Images: PNG, JPG, WEBP, BMP, TIFF, ICO, PDF, text (OCR)\n" +
                "PDF: PNG, JPG, text (OCR), Word*\n" +
                "Word / Excel / PowerPoint files: PDF and other office formats*\n\n" +
                "* needs Microsoft Office or the free LibreOffice installed.",
                "Format Wheel", WF.MessageBoxButtons.OK, WF.MessageBoxIcon.Information);
        }

        static void OpenFolder(string path)
        {
            try { Directory.CreateDirectory(path); Process.Start("explorer.exe", "\"" + path + "\""); } catch { }
        }

        void Exit()
        {
            try { Native.UnregisterHotKey(hotkeyWindow.Handle, HotkeyId); } catch { }
            icon.Visible = false;
            icon.Dispose();
            app.Shutdown();
        }
    }

    internal static class Startup
    {
        const string RunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";
        const string Name = "FormatWheel";

        static string ExePath => Environment.ProcessPath;

        public static bool IsEnabled
        {
            get
            {
                using (var k = Registry.CurrentUser.OpenSubKey(RunKey))
                {
                    var v = k?.GetValue(Name) as string;
                    return v != null && v.IndexOf(ExePath, StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
        }

        public static void Set(bool on)
        {
            try
            {
                using (var k = Registry.CurrentUser.CreateSubKey(RunKey))
                {
                    if (on) k.SetValue(Name, "\"" + ExePath + "\"");
                    else k.DeleteValue(Name, false);
                }
            }
            catch (Exception ex) { Log.Write(ex); }
        }

        /// <summary>Turns on "start with Windows" the first time, and keeps the path right if the exe was moved.</summary>
        public static void EnsureFirstRun()
        {
            try
            {
                using (var k = Registry.CurrentUser.CreateSubKey(@"Software\FormatWheel"))
                {
                    if (k.GetValue("FirstRunDone") == null)
                    {
                        Set(true);
                        k.SetValue("FirstRunDone", 1);
                    }
                    else
                    {
                        using (var run = Registry.CurrentUser.OpenSubKey(RunKey))
                            if (run?.GetValue(Name) != null && !IsEnabled) Set(true);
                    }
                }
            }
            catch (Exception ex) { Log.Write(ex); }
        }
    }
}
