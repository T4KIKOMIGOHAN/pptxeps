using System;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using PptxEps.Core;

namespace PptxEps.Viewer
{
    public static class App
    {
        public static bool SnapshotMode;

        [STAThread]
        public static int Main(string[] args)
        {
            args = SafeStart.FullPaths(args); // 作業フォルダを変える前に
            SafeStart.Begin(false);
            Log.Component = "viewer";
            AppDomain.CurrentDomain.UnhandledException += (s, e) =>
            {
                Exception ex = e.ExceptionObject as Exception;
                Log.Write("止まる誤り: " + ex);
            };
            Application app = new Application();
            app.ShutdownMode = ShutdownMode.OnMainWindowClose;
            app.DispatcherUnhandledException += (s, e) =>
            {
                Log.Error("UI", e.Exception);
                if (!SnapshotMode)
                    MessageBox.Show("思わぬ誤りが起きました。\n" + e.Exception.Message + "\n\n詳しい記録: " + Log.FilePath,
                        "pptXeps ビューア", MessageBoxButton.OK, MessageBoxImage.Warning);
                e.Handled = true;
            };

            try
            {
                if (args.Length >= 1 && args[0] == "--snapshot") return Snapshot(app, args);
                string file = null;
                foreach (string a in args)
                {
                    if (a.StartsWith("--", StringComparison.Ordinal)) continue;
                    file = a;
                    break;
                }
                MainWindow w = new MainWindow(file);
                return app.Run(w);
            }
            catch (Exception ex)
            {
                Log.Error("Main", ex);
                MessageBox.Show("ビューアを起動できませんでした。\n" + ex.Message, "pptXeps ビューア", MessageBoxButton.OK, MessageBoxImage.Error);
                return 1;
            }
        }

        /// <summary>
        /// 試験用：--snapshot EPS 出力PNG 倍率(fit または 数) 幅 高さ [ずらすX ずらすY]
        /// ウィンドウを開いて描き終わったら、その中身を PNG に保存して終わる。
        /// </summary>
        static int Snapshot(Application app, string[] a)
        {
            SnapshotMode = true;
            string eps = a[1], outPng = a[2], zoom = a.Length > 3 ? a[3] : "fit";
            double w = a.Length > 4 ? double.Parse(a[4], CultureInfo.InvariantCulture) : 900;
            double h = a.Length > 5 ? double.Parse(a[5], CultureInfo.InvariantCulture) : 650;
            double px = a.Length > 6 ? double.Parse(a[6], CultureInfo.InvariantCulture) : 0;
            double py = a.Length > 7 ? double.Parse(a[7], CultureInfo.InvariantCulture) : 0;
            MainWindow win = new MainWindow(eps);
            win.WindowStartupLocation = WindowStartupLocation.Manual;
            win.WindowState = WindowState.Normal;
            win.Left = SystemParameters.VirtualScreenLeft + 10;
            win.Top = SystemParameters.VirtualScreenTop + 10;
            win.Width = w; win.Height = h;
            win.ShowActivated = false;
            int code = 3;
            bool zoomApplied = false;
            DispatcherTimer timeout = new DispatcherTimer { Interval = TimeSpan.FromSeconds(60) };
            timeout.Tick += (s, e) => { timeout.Stop(); Log.Write("snapshot: 時間切れ"); win.Close(); };
            DispatcherTimer capture = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
            capture.Tick += (s, e) =>
            {
                capture.Stop();
                try
                {
                    FrameworkElement root = (FrameworkElement)win.Content;
                    double ppd = VisualTreeHelper.GetDpi(root).PixelsPerDip;
                    RenderTargetBitmap rtb = new RenderTargetBitmap((int)Math.Ceiling(root.ActualWidth * ppd), (int)Math.Ceiling(root.ActualHeight * ppd),
                        96 * ppd, 96 * ppd, PixelFormats.Pbgra32);
                    rtb.Render(root);
                    PngBitmapEncoder enc = new PngBitmapEncoder();
                    enc.Frames.Add(BitmapFrame.Create(rtb));
                    using (FileStream fs = File.Create(outPng)) enc.Save(fs);
                    code = win.View.Document != null && win.View.RenderError == null ? 0 : 4;
                }
                catch (Exception ex) { Log.Error("snapshot", ex); code = 5; }
                win.Close();
            };
            win.View.StateChanged += (s, e) =>
            {
                if (!zoomApplied && win.View.Document != null)
                {
                    zoomApplied = true;
                    if (zoom != "fit")
                    {
                        win.View.SetZoom(double.Parse(zoom, CultureInfo.InvariantCulture));
                        if (px != 0 || py != 0) win.View.Nudge(px, py);
                    }
                }
            };
            win.View.RenderSettled += (s, e) =>
            {
                if (zoomApplied) { capture.Stop(); capture.Start(); }
            };
            timeout.Start();
            app.Run(win);
            return code;
        }
    }
}
