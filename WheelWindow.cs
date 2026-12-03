using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Effects;
using System.Windows.Shapes;

namespace FormatWheel
{
    /// <summary>The round pop-up menu that appears at the mouse cursor.</summary>
    internal sealed class WheelWindow : Window
    {
        const double S = 380, C = S / 2, RO = 168, RI = 66;

        public event Action<ConvOption> Chosen;

        readonly IList<ConvOption> options;
        readonly Native.POINT cursor;
        bool done;

        static readonly Brush DiskFill = Frozen(Color.FromArgb(0xF4, 0x12, 0x16, 0x22));
        static readonly Brush SegFill = Frozen(Color.FromArgb(0xFF, 0x22, 0x28, 0x3A));
        static readonly Brush SegHover = Frozen(Color.FromRgb(0x3D, 0x7B, 0xFF));
        static readonly Brush SegStroke = Frozen(Color.FromArgb(0x30, 0xFF, 0xFF, 0xFF));
        static readonly Brush SubText = Frozen(Color.FromArgb(0xB0, 0xFF, 0xFF, 0xFF));
        static readonly Brush CenterFill = Frozen(Color.FromRgb(0x0E, 0x11, 0x1A));

        static Brush Frozen(Color c) { var b = new SolidColorBrush(c); b.Freeze(); return b; }

        public WheelWindow(IList<ConvOption> options, string centerText)
        {
            this.options = options;
            Title = "Format Wheel";
            WindowStyle = WindowStyle.None;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            Topmost = true;
            ShowInTaskbar = false;
            ResizeMode = ResizeMode.NoResize;
            WindowStartupLocation = WindowStartupLocation.Manual;
            Width = S; Height = S;
            Native.GetCursorPos(out cursor);
            Left = -20000; Top = -20000;   // real position is set in PositionAtCursor

            var canvas = new Canvas { Width = S, Height = S };

            var disk = new Ellipse
            {
                Width = RO * 2 + 8, Height = RO * 2 + 8, Fill = DiskFill,
                Effect = new DropShadowEffect { BlurRadius = 26, ShadowDepth = 5, Opacity = 0.5, Color = Colors.Black }
            };
            Canvas.SetLeft(disk, C - RO - 4); Canvas.SetTop(disk, C - RO - 4);
            canvas.Children.Add(disk);

            int n = options.Count;
            double step = 360.0 / n;
            double gap = n > 1 ? 1.6 : 0;

            for (int i = 0; i < n; i++)
            {
                var opt = options[i];
                double a0 = -90 - step / 2 + i * step + gap / 2;
                double a1 = a0 + Math.Min(step - gap, 359.9);

                var seg = new Path
                {
                    Data = Segment(a0, a1),
                    Fill = SegFill, Stroke = SegStroke, StrokeThickness = 1,
                    Cursor = Cursors.Hand
                };
                seg.MouseEnter += (s, e) => seg.Fill = SegHover;
                seg.MouseLeave += (s, e) => seg.Fill = SegFill;
                seg.MouseLeftButtonUp += (s, e) => Choose(opt);
                canvas.Children.Add(seg);

                var label = new StackPanel { IsHitTestVisible = false, Width = 84 };
                label.Children.Add(new TextBlock
                {
                    Text = opt.Title, Foreground = Brushes.White, FontSize = 16, FontWeight = FontWeights.SemiBold,
                    FontFamily = new FontFamily("Segoe UI"), TextAlignment = TextAlignment.Center
                });
                if (!string.IsNullOrEmpty(opt.Sub))
                    label.Children.Add(new TextBlock
                    {
                        Text = opt.Sub, Foreground = SubText, FontSize = 10,
                        FontFamily = new FontFamily("Segoe UI"), TextAlignment = TextAlignment.Center
                    });
                label.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));

                double mid = (a0 + a1) / 2 * Math.PI / 180;
                double rl = (RO + RI) / 2;
                Canvas.SetLeft(label, C + rl * Math.Cos(mid) - label.DesiredSize.Width / 2);
                Canvas.SetTop(label, C + rl * Math.Sin(mid) - label.DesiredSize.Height / 2);
                canvas.Children.Add(label);
            }

            var center = new Ellipse
            {
                Width = (RI - 6) * 2, Height = (RI - 6) * 2, Fill = CenterFill, Stroke = SegStroke, StrokeThickness = 1,
                Cursor = Cursors.Hand, ToolTip = "Cancel (Esc)"
            };
            center.MouseLeftButtonUp += (s, e) => CloseWheel();
            Canvas.SetLeft(center, C - RI + 6); Canvas.SetTop(center, C - RI + 6);
            canvas.Children.Add(center);

            var centerLabel = new StackPanel { IsHitTestVisible = false, Width = (RI - 14) * 2 };
            centerLabel.Children.Add(new TextBlock
            {
                Text = "Convert to", Foreground = SubText, FontSize = 10, TextAlignment = TextAlignment.Center,
                FontFamily = new FontFamily("Segoe UI")
            });
            centerLabel.Children.Add(new TextBlock
            {
                Text = Shorten(centerText, 30), Foreground = Brushes.White, FontSize = 11, TextAlignment = TextAlignment.Center,
                TextWrapping = TextWrapping.Wrap, FontFamily = new FontFamily("Segoe UI"), MaxHeight = 46
            });
            centerLabel.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            Canvas.SetLeft(centerLabel, C - centerLabel.DesiredSize.Width / 2);
            Canvas.SetTop(centerLabel, C - centerLabel.DesiredSize.Height / 2);
            canvas.Children.Add(centerLabel);

            var root = new Grid { RenderTransformOrigin = new Point(0.5, 0.5), Opacity = 0 };
            var scale = new ScaleTransform(0.85, 0.85);
            root.RenderTransform = scale;
            root.Children.Add(canvas);
            Content = root;

            Loaded += (s, e) =>
            {
                var ease = new CubicEase { EasingMode = EasingMode.EaseOut };
                var dur = TimeSpan.FromMilliseconds(150);
                scale.BeginAnimation(ScaleTransform.ScaleXProperty, new DoubleAnimation(0.85, 1, dur) { EasingFunction = ease });
                scale.BeginAnimation(ScaleTransform.ScaleYProperty, new DoubleAnimation(0.85, 1, dur) { EasingFunction = ease });
                root.BeginAnimation(OpacityProperty, new DoubleAnimation(0, 1, dur));
                Activate();
                Focus();
            };

            SourceInitialized += (s, e) => PositionAtCursor();
            Deactivated += (s, e) => CloseWheel();
            PreviewKeyDown += OnKey;
        }

        void OnKey(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape) { CloseWheel(); return; }
            int idx = -1;
            if (e.Key >= Key.D1 && e.Key <= Key.D9) idx = e.Key - Key.D1;
            else if (e.Key >= Key.NumPad1 && e.Key <= Key.NumPad9) idx = e.Key - Key.NumPad1;
            if (idx >= 0 && idx < options.Count) Choose(options[idx]);
        }

        void Choose(ConvOption opt)
        {
            if (done) return;
            done = true;
            Dispatcher.BeginInvoke(new Action(Close));
            Chosen?.Invoke(opt);
        }

        void CloseWheel()
        {
            if (done) return;
            done = true;
            Dispatcher.BeginInvoke(new Action(Close));
        }

        void PositionAtCursor()
        {
            IntPtr hwnd = new WindowInteropHelper(this).Handle;
            IntPtr mon = Native.MonitorFromPoint(cursor, 2);
            uint dpi = 96;
            try { Native.GetDpiForMonitor(mon, 0, out dpi, out _); } catch { }
            int px = (int)Math.Round(S * dpi / 96.0);

            var mi = new Native.MONITORINFO { cbSize = Marshal.SizeOf<Native.MONITORINFO>() };
            int x = cursor.X - px / 2, y = cursor.Y - px / 2;
            if (Native.GetMonitorInfo(mon, ref mi))
            {
                x = Math.Max(mi.rcWork.Left, Math.Min(x, mi.rcWork.Right - px));
                y = Math.Max(mi.rcWork.Top, Math.Min(y, mi.rcWork.Bottom - px));
            }
            Native.SetWindowPos(hwnd, IntPtr.Zero, x, y, 0, 0, Native.SWP_NOSIZE | Native.SWP_NOZORDER | Native.SWP_NOACTIVATE);
        }

        static Geometry Segment(double a0, double a1)
        {
            bool large = (a1 - a0) > 180;
            var fig = new PathFigure { StartPoint = P(RO, a0), IsClosed = true };
            fig.Segments.Add(new ArcSegment(P(RO, a1), new Size(RO, RO), 0, large, SweepDirection.Clockwise, true));
            fig.Segments.Add(new LineSegment(P(RI, a1), true));
            fig.Segments.Add(new ArcSegment(P(RI, a0), new Size(RI, RI), 0, large, SweepDirection.Counterclockwise, true));
            var g = new PathGeometry();
            g.Figures.Add(fig);
            g.Freeze();
            return g;
        }

        static Point P(double r, double deg)
        {
            double a = deg * Math.PI / 180;
            return new Point(C + r * Math.Cos(a), C + r * Math.Sin(a));
        }

        static string Shorten(string s, int max)
        {
            if (string.IsNullOrEmpty(s) || s.Length <= max) return s;
            return s.Substring(0, max - 1) + "…";
        }
    }
}
