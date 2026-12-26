using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using PptxEps.Core;

namespace PptxEps.Viewer
{
    /// <summary>
    /// ウィンドウを作るあいだに、別のスレッドで先に読み込んでおく（起動のときに開くファイルだけ）。
    /// ウィンドウができてから読み始めると、その分だけ待ち時間が延びる。
    /// </summary>
    public sealed class Preload
    {
        public readonly string FilePath;
        public readonly TempDir Temp = new TempDir("view");
        public readonly CancellationTokenSource Cts = new CancellationTokenSource();
        public readonly DateTime Write = DateTime.MinValue;   // 読み始めたときのファイルの状態
        public readonly long Length = -1;
        public readonly Task<EpsDocument> Task;

        public Preload(string path)
        {
            try { path = Path.GetFullPath(path); } catch (Exception) { }
            FilePath = path;
            try
            {
                FileInfo fi = new FileInfo(path);
                if (fi.Exists) { Write = fi.LastWriteTimeUtc; Length = fi.Length; }
            }
            catch (Exception) { }
            Task = System.Threading.Tasks.Task.Factory.StartNew(() => EpsDocument.Load(path, Ghostscript.Find(), Temp.Path, Cts.Token),
                Cts.Token, TaskCreationOptions.LongRunning, TaskScheduler.Default);
        }
    }

    public sealed class MainWindow : Window
    {
        readonly EpsView view = new EpsView();
        readonly TextBlock emptyText = new TextBlock();
        readonly Border messageBox = new Border();
        readonly TextBlock messageText = new TextBlock();
        readonly TextBlock statusFrame = new TextBlock();
        readonly TextBlock statusGaps = new TextBlock();
        readonly TextBlock statusWarn = new TextBlock();
        readonly TextBlock statusZoom = new TextBlock();
        readonly TextBlock statusGs = new TextBlock();
        readonly TextBlock zoomLabel = new TextBlock();
        readonly ToggleButton frameToggle = new ToggleButton();
        readonly List<UIElement> needDoc = new List<UIElement>();   // 図を表示しているときだけ使えるもの
        readonly List<UIElement> needPath = new List<UIElement>();  // ファイルを開こうとしたあとなら使えるもの（読み直し、前・次）
        readonly DispatcherTimer watchTimer = new DispatcherTimer();
        readonly TempDir temp;

        const string MissingText = "ファイルが見つかりません（消えたか、名前が変わりました）。";

        GhostscriptInfo gs;
        string gsMissingMessage;
        string currentPath;
        int loadSeq;
        CancellationTokenSource loadCts;
        DateTime pendingWrite;
        long pendingLength = -1;
        // 最後に読み込もうとしたときのファイルの状態（読めたかどうかによらない）。
        // これと違うときだけ読み直す（読めなかったファイルを何度も読み直さないため）
        DateTime triedWrite;
        long triedLength = -1;
        bool loading;
        bool missingNotified;

        static readonly FontFamily IconFont = new FontFamily("Segoe Fluent Icons, Segoe MDL2 Assets");

        public MainWindow(string path)
        {
            Preload preload = string.IsNullOrEmpty(path) ? null : new Preload(path);
            temp = preload != null ? preload.Temp : new TempDir("view");
            Title = "pptXeps ビューア";
            FontFamily = new FontFamily("Yu Gothic UI, Meiryo UI, Segoe UI");
            FontSize = 13;
            Width = 1000; Height = 720;
            MinWidth = 420; MinHeight = 300;
            Background = new SolidColorBrush(Color.FromRgb(0xF7, 0xF8, 0xFA));
            AllowDrop = true;
            try
            {
                Icon = BitmapFrame.Create(new Uri(Path.Combine(AppInfo.InstallDir, "pptxeps.ico")));
            }
            catch (Exception) { }
            RestorePlacement();

            DockPanel root = new DockPanel();
            root.Children.Add(BuildToolbar());
            root.Children.Add(BuildStatusBar());

            Grid center = new Grid();
            center.Children.Add(view);
            emptyText.Text = "EPS ファイルをここにドラッグするか、「開く」（Ctrl+O）を押してください。";
            emptyText.Foreground = new SolidColorBrush(Color.FromRgb(0x55, 0x5B, 0x66));
            emptyText.FontSize = 15;
            emptyText.HorizontalAlignment = HorizontalAlignment.Center;
            emptyText.VerticalAlignment = VerticalAlignment.Center;
            emptyText.TextWrapping = TextWrapping.Wrap;
            emptyText.Margin = new Thickness(24);
            emptyText.IsHitTestVisible = false;
            center.Children.Add(emptyText);

            messageText.TextWrapping = TextWrapping.Wrap;
            messageText.Foreground = new SolidColorBrush(Color.FromRgb(0x5A, 0x1F, 0x1F));
            messageBox.Child = messageText;
            messageBox.Background = new SolidColorBrush(Color.FromRgb(0xFF, 0xEE, 0xEE));
            messageBox.BorderBrush = new SolidColorBrush(Color.FromRgb(0xE0, 0xA0, 0xA0));
            messageBox.BorderThickness = new Thickness(1);
            messageBox.CornerRadius = new CornerRadius(6);
            messageBox.Padding = new Thickness(14, 10, 14, 10);
            messageBox.Margin = new Thickness(24);
            messageBox.MaxWidth = 720;
            messageBox.HorizontalAlignment = HorizontalAlignment.Center;
            messageBox.VerticalAlignment = VerticalAlignment.Center;
            messageBox.Visibility = Visibility.Collapsed;
            center.Children.Add(messageBox);
            root.Children.Add(center);
            Content = root;

            view.StateChanged += (s, e) => UpdateStatus();
            Loaded += (s, e) => OnLoaded(preload);
            Closing += (s, e) => SavePlacement();
            Closed += (s, e) =>
            {
                if (loadCts != null) loadCts.Cancel();
                view.Dispose();
                watchTimer.Stop();
                Ghostscript.KillRunning();
                temp.Dispose();
            };
            PreviewKeyDown += OnKey;
            DragOver += OnDragOver;
            Drop += OnDrop;

            watchTimer.Interval = TimeSpan.FromMilliseconds(700);
            watchTimer.Tick += (s, e) => CheckFileChanged();
            UpdateStatus();
        }

        public EpsView View { get { return view; } }

        void OnLoaded(Preload preload)
        {
            try
            {
                gs = Ghostscript.Find();
                view.Init(temp.Path, gs);
            }
            catch (GhostscriptNotFoundException ex)
            {
                gsMissingMessage = ex.Message;
                ShowMessage(gsMissingMessage);
            }
            UpdateStatus();
            if (preload != null) Open(preload.FilePath, false, preload);
            view.Focus();
        }

        // ===== ツールバー =====

        UIElement BuildToolbar()
        {
            Border bar = new Border();
            bar.Background = Brushes.White;
            bar.BorderBrush = new SolidColorBrush(Color.FromRgb(0xDD, 0xE0, 0xE5));
            bar.BorderThickness = new Thickness(0, 0, 0, 1);
            bar.Padding = new Thickness(6, 4, 6, 4);
            DockPanel.SetDock(bar, Dock.Top);
            WrapPanel p = new WrapPanel();
            bar.Child = p;

            p.Children.Add(MakeButton("", "開く", "EPS ファイルを開く（Ctrl+O）", (s, e) => OpenDialog(), null));
            p.Children.Add(Separator());
            p.Children.Add(MakeButton("", "前", "同じフォルダの前の EPS（←）", (s, e) => OpenSibling(-1), needPath));
            p.Children.Add(MakeButton("", "次", "同じフォルダの次の EPS（→）", (s, e) => OpenSibling(1), needPath));
            p.Children.Add(Separator());
            p.Children.Add(MakeButton("", "全体", "全体を表示（Ctrl+0 またはダブルクリック）", (s, e) => view.FitToWindow(), needDoc));
            p.Children.Add(MakeButton("", "実寸", "実際の大きさ＝100%（Ctrl+1）", (s, e) => view.SetZoom(1.0), needDoc));
            p.Children.Add(MakeButton("", null, "縮小（Ctrl+－ または Ctrl+ホイール）", (s, e) => view.ZoomStep(false), needDoc));
            zoomLabel.MinWidth = 56;
            zoomLabel.TextAlignment = TextAlignment.Center;
            zoomLabel.VerticalAlignment = VerticalAlignment.Center;
            zoomLabel.Foreground = new SolidColorBrush(Color.FromRgb(0x30, 0x34, 0x3A));
            p.Children.Add(zoomLabel);
            p.Children.Add(MakeButton("", null, "拡大（Ctrl+＋ または Ctrl+ホイール）", (s, e) => view.ZoomStep(true), needDoc));
            p.Children.Add(Separator());

            frameToggle.Style = FlatStyle(typeof(ToggleButton));
            frameToggle.Content = IconLabel("", "外枠");
            frameToggle.ToolTip = "外枠（%%BoundingBox）を線で表示（B）";
            frameToggle.IsChecked = Settings.GetRaw("ViewerShowFrame", "1") == "1";
            view.ShowFrame = frameToggle.IsChecked == true;
            frameToggle.Checked += (s, e) => { view.ShowFrame = true; Settings.SetRaw("ViewerShowFrame", "1"); };
            frameToggle.Unchecked += (s, e) => { view.ShowFrame = false; Settings.SetRaw("ViewerShowFrame", "0"); };
            ToolTipService.SetShowOnDisabled(frameToggle, true);
            p.Children.Add(frameToggle);
            needDoc.Add(frameToggle);
            p.Children.Add(MakeButton("", "再読み込み", "ファイルを読み直す（F5）", (s, e) => Reload(true), needPath));
            p.Children.Add(Separator());
            p.Children.Add(MakeButton("", null, "操作のしかた", (s, e) => ShowHelp(), null));
            return bar;
        }

        static UIElement Separator()
        {
            Border b = new Border();
            b.Width = 1;
            b.Margin = new Thickness(6, 4, 6, 4);
            b.Background = new SolidColorBrush(Color.FromRgb(0xDD, 0xE0, 0xE5));
            return b;
        }

        static object IconLabel(string glyph, string label)
        {
            StackPanel sp = new StackPanel();
            sp.Orientation = Orientation.Horizontal;
            TextBlock g = new TextBlock();
            g.Text = glyph;
            g.FontFamily = IconFont;
            g.FontSize = 15;
            g.VerticalAlignment = VerticalAlignment.Center;
            sp.Children.Add(g);
            if (label != null)
            {
                TextBlock t = new TextBlock();
                t.Text = label;
                t.Margin = new Thickness(6, 0, 0, 0);
                t.VerticalAlignment = VerticalAlignment.Center;
                sp.Children.Add(t);
            }
            return sp;
        }

        /// <summary>group：使えるときが決まっているボタンの組（needDoc か needPath）。null ならいつでも使える。</summary>
        static Button MakeButton(string glyph, string label, string tip, RoutedEventHandler click, List<UIElement> group)
        {
            Button b = new Button();
            b.Style = FlatStyle(typeof(Button));
            b.Content = IconLabel(glyph, label);
            b.ToolTip = tip;
            b.Click += click;
            // 使えないときも説明を見られるように
            ToolTipService.SetShowOnDisabled(b, true);
            if (group != null) group.Add(b);
            return b;
        }

        static readonly Dictionary<Type, Style> styles = new Dictionary<Type, Style>();

        /// <summary>平らなボタンの見た目（マウスが乗ると色が付く）。</summary>
        static Style FlatStyle(Type t)
        {
            Style st;
            if (styles.TryGetValue(t, out st)) return st;
            ControlTemplate tpl = new ControlTemplate(t);
            FrameworkElementFactory bd = new FrameworkElementFactory(typeof(Border));
            bd.SetValue(Border.CornerRadiusProperty, new CornerRadius(5));
            bd.SetValue(Border.BackgroundProperty, new TemplateBindingExtension(Control.BackgroundProperty));
            bd.SetValue(Border.BorderBrushProperty, new TemplateBindingExtension(Control.BorderBrushProperty));
            bd.SetValue(Border.BorderThicknessProperty, new TemplateBindingExtension(Control.BorderThicknessProperty));
            bd.SetValue(Border.PaddingProperty, new TemplateBindingExtension(Control.PaddingProperty));
            FrameworkElementFactory cp = new FrameworkElementFactory(typeof(ContentPresenter));
            cp.SetValue(ContentPresenter.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            cp.SetValue(ContentPresenter.VerticalAlignmentProperty, VerticalAlignment.Center);
            bd.AppendChild(cp);
            tpl.VisualTree = bd;

            Trigger hover = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
            hover.Setters.Add(new Setter(Control.BackgroundProperty, new SolidColorBrush(Color.FromRgb(0xE8, 0xEE, 0xF6))));
            tpl.Triggers.Add(hover);
            if (t == typeof(ToggleButton))
            {
                Trigger chk = new Trigger { Property = ToggleButton.IsCheckedProperty, Value = true };
                chk.Setters.Add(new Setter(Control.BackgroundProperty, new SolidColorBrush(Color.FromRgb(0xD5, 0xE4, 0xF5))));
                chk.Setters.Add(new Setter(Control.BorderBrushProperty, new SolidColorBrush(Color.FromRgb(0x8D, 0xB3, 0xDE))));
                tpl.Triggers.Add(chk);
            }
            Trigger press = new Trigger { Property = ButtonBase.IsPressedProperty, Value = true };
            press.Setters.Add(new Setter(Control.BackgroundProperty, new SolidColorBrush(Color.FromRgb(0xC9, 0xD9, 0xEE))));
            tpl.Triggers.Add(press);
            Trigger dis = new Trigger { Property = UIElement.IsEnabledProperty, Value = false };
            dis.Setters.Add(new Setter(UIElement.OpacityProperty, 0.4));
            tpl.Triggers.Add(dis);

            st = new Style(t);
            st.Setters.Add(new Setter(Control.TemplateProperty, tpl));
            st.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.Transparent));
            st.Setters.Add(new Setter(Control.BorderBrushProperty, Brushes.Transparent));
            st.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
            st.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(9, 5, 9, 5)));
            st.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(1)));
            st.Setters.Add(new Setter(UIElement.FocusableProperty, false));
            st.Setters.Add(new Setter(Control.ForegroundProperty, new SolidColorBrush(Color.FromRgb(0x24, 0x28, 0x2E))));
            styles[t] = st;
            return st;
        }

        UIElement BuildStatusBar()
        {
            Border bar = new Border();
            bar.Background = Brushes.White;
            bar.BorderBrush = new SolidColorBrush(Color.FromRgb(0xDD, 0xE0, 0xE5));
            bar.BorderThickness = new Thickness(0, 1, 0, 0);
            bar.Padding = new Thickness(10, 5, 10, 5);
            DockPanel.SetDock(bar, Dock.Bottom);
            DockPanel dp = new DockPanel();
            bar.Child = dp;

            StackPanel right = new StackPanel();
            right.Orientation = Orientation.Horizontal;
            DockPanel.SetDock(right, Dock.Right);
            statusGs.Margin = new Thickness(14, 0, 0, 0);
            statusGs.Foreground = new SolidColorBrush(Color.FromRgb(0x77, 0x7D, 0x87));
            right.Children.Add(statusZoom);
            right.Children.Add(statusGs);
            dp.Children.Add(right);

            WrapPanel left = new WrapPanel();
            statusFrame.Margin = new Thickness(0, 0, 18, 0);
            statusGaps.Margin = new Thickness(0, 0, 18, 0);
            statusGaps.Foreground = new SolidColorBrush(Color.FromRgb(0x4A, 0x50, 0x5A));
            statusWarn.Foreground = new SolidColorBrush(Color.FromRgb(0xB4, 0x50, 0x00));
            statusWarn.TextWrapping = TextWrapping.Wrap;
            left.Children.Add(statusFrame);
            left.Children.Add(statusGaps);
            left.Children.Add(statusWarn);
            dp.Children.Add(left);
            return bar;
        }

        // ===== 開く =====

        void OpenDialog()
        {
            Microsoft.Win32.OpenFileDialog d = new Microsoft.Win32.OpenFileDialog();
            d.Title = "EPS ファイルを開く";
            d.Filter = "EPS ファイル (*.eps;*.epsf;*.epsi)|*.eps;*.epsf;*.epsi|すべてのファイル (*.*)|*.*";
            d.CheckFileExists = true;
            string dir = currentPath != null ? Path.GetDirectoryName(currentPath) : Settings.GetRaw("ViewerLastFolder", "");
            // 何も決めないと作業フォルダ（System32）が出ることがあるので、なければ「ドキュメント」
            d.InitialDirectory = !string.IsNullOrEmpty(dir) && Directory.Exists(dir) ? dir : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            bool ok = d.ShowDialog(this) == true;
            SafeStart.LeaveFolder(); // この画面は、作業フォルダを選んだ所に変えることがある
            if (ok) Open(d.FileName, false);
        }

        public void Open(string path, bool keepView)
        {
            Open(path, keepView, null);
        }

        void Open(string path, bool keepView, Preload preload)
        {
            try { path = Path.GetFullPath(path); } catch (Exception) { }
            currentPath = path;
            missingNotified = false;
            Title = Path.GetFileName(path) + " - pptXeps ビューア";
            try { Settings.SetRaw("ViewerLastFolder", Path.GetDirectoryName(path)); } catch (Exception) { }
            if (gs == null)
            {
                ShowMessage(gsMissingMessage ?? "Ghostscript が見つからないため、表示できません。");
                UpdateStatus();
                return;
            }
            // 読み込もうとしたときのファイルの状態を覚える（読めなくても、ファイルが変わるまでは読み直さない）
            try
            {
                FileInfo fi = new FileInfo(path);
                triedWrite = fi.Exists ? fi.LastWriteTimeUtc : DateTime.MinValue;
                triedLength = fi.Exists ? fi.Length : -1;
            }
            catch (Exception) { triedWrite = DateTime.MinValue; triedLength = -1; }
            if (preload != null) { triedWrite = preload.Write; triedLength = preload.Length; }
            if (loadCts != null) loadCts.Cancel();
            CancellationTokenSource cts = preload != null ? preload.Cts : new CancellationTokenSource();
            loadCts = cts;
            int my = ++loadSeq;
            loading = true;
            if (!keepView) HideMessage();
            UpdateStatus();
            string work = temp.Path;
            GhostscriptInfo g = gs;
            Task<EpsDocument> task = preload != null ? preload.Task
                : Task.Factory.StartNew(() => EpsDocument.Load(path, g, work, cts.Token), cts.Token, TaskCreationOptions.LongRunning, TaskScheduler.Default);
            task.ContinueWith(t => Dispatcher.BeginInvoke(new Action(() =>
                {
                    if (my != loadSeq) return;
                    loading = false;
                    if (t.IsCanceled) { UpdateStatus(); return; }
                    if (t.IsFaulted)
                    {
                        Exception ex = t.Exception.Flatten().InnerExceptions[0];
                        if (ex is OperationCanceledException) { UpdateStatus(); return; }
                        Log.Write("開けなかった: " + path + ": " + ex);
                        view.Clear();
                        ShowMessage(Path.GetFileName(path) + " を開けませんでした。\n" + Friendly(ex));
                        UpdateStatus();
                        StartWatching(path);
                        return;
                    }
                    HideMessage();
                    view.SetDocument(t.Result, keepView);
                    if (preload != null)
                    {
                        try { Log.Write("時間（起動から表示まで）: " + (int)(DateTime.Now - System.Diagnostics.Process.GetCurrentProcess().StartTime).TotalMilliseconds + " ms"); }
                        catch (Exception) { }
                    }
                    UpdateStatus();
                    StartWatching(path);
                })), TaskScheduler.Default);
        }

        static string Friendly(Exception ex)
        {
            if (ex is FileNotFoundException) return "ファイルが見つかりません。";
            if (ex is UnauthorizedAccessException) return "読む権限がありません。";
            if (ex is PathTooLongException) return "ファイルの場所のパスが長すぎます（Windows の上限は 259 文字）。浅いフォルダに移すか、名前を短くしてください。";
            if (ex is DirectoryNotFoundException) return "フォルダが見つかりません。ネットワークや USB のドライブなら、つながっているかを確かめてください。";
            if (ex is IOException) return "読めませんでした（ほかのソフトが使っているかもしれません）。\n" + ex.Message;
            return ex.Message;
        }

        void Reload(bool keepView)
        {
            if (currentPath != null) Open(currentPath, keepView);
        }

        void StartWatching(string path)
        {
            try
            {
                FileInfo fi = new FileInfo(path);
                pendingWrite = fi.Exists ? fi.LastWriteTimeUtc : DateTime.MinValue;
                pendingLength = fi.Exists ? fi.Length : -1;
            }
            catch (Exception) { }
            watchTimer.Start();
        }

        /// <summary>
        /// ファイルが書き換えられたら読み直す（PowerPoint から書き出し直したとき）。
        /// 書き込みの途中で読まないよう、2 回続けて同じ状態になってから読む。
        /// 比べる相手は、最後に読み込もうとしたときの状態（読めなかったファイルも、変わるまでは読み直さない）。
        /// </summary>
        void CheckFileChanged()
        {
            if (currentPath == null || loading) return;
            try
            {
                FileInfo fi = new FileInfo(currentPath);
                if (!fi.Exists)
                {
                    if (!missingNotified)
                    {
                        missingNotified = true;
                        UpdateStatus();
                    }
                    pendingLength = -1;
                    return;
                }
                DateTime w = fi.LastWriteTimeUtc;
                long len = fi.Length;
                // 消えていたファイルが戻ってきたときは、中身が同じでも読み直す
                bool same = w == triedWrite && len == triedLength && !missingNotified;
                if (!same && w == pendingWrite && len == pendingLength)
                {
                    // 前回の確認から変わっていない＝書き終わった
                    Log.Write("ファイルが変わったので読み直す: " + currentPath);
                    Open(currentPath, true);
                }
                pendingWrite = w;
                pendingLength = len;
            }
            catch (Exception) { }
        }

        void OpenSibling(int dir)
        {
            if (currentPath == null) return;
            try
            {
                string folder = Path.GetDirectoryName(currentPath);
                List<string> files = new List<string>();
                foreach (string f in Directory.GetFiles(folder))
                {
                    string e = Path.GetExtension(f).ToLowerInvariant();
                    if (e == ".eps" || e == ".epsf" || e == ".epsi") files.Add(f);
                }
                if (files.Count == 0) return;
                files.Sort((a, b) => StrCmpLogicalW(Path.GetFileName(a), Path.GetFileName(b)));
                int i = files.FindIndex(f => string.Equals(f, currentPath, StringComparison.OrdinalIgnoreCase));
                int next;
                if (i < 0) next = dir > 0 ? 0 : files.Count - 1;
                else
                {
                    next = i + dir;
                    if (next < 0 || next >= files.Count) { System.Media.SystemSounds.Beep.Play(); return; }
                }
                Open(files[next], false);
            }
            catch (Exception ex) { Log.Error("OpenSibling", ex); }
        }

        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
        static extern int StrCmpLogicalW(string a, string b);

        // ===== 表示 =====

        void ShowMessage(string text)
        {
            messageText.Text = text;
            messageBox.Visibility = Visibility.Visible;
        }

        void HideMessage()
        {
            messageBox.Visibility = Visibility.Collapsed;
        }

        void UpdateStatus()
        {
            EpsDocument d = view.Document;
            emptyText.Visibility = (d == null && currentPath == null && messageBox.Visibility != Visibility.Visible) ? Visibility.Visible : Visibility.Collapsed;
            foreach (UIElement e in needDoc) e.IsEnabled = d != null;
            foreach (UIElement e in needPath) e.IsEnabled = currentPath != null;
            // 図がないときも欄を空にしない（空だと、縮小と拡大のボタンのあいだにすき間が空いて見える）
            zoomLabel.Text = d != null ? FormatZoom(view.View.Zoom) : "—";
            zoomLabel.Opacity = d != null ? 1.0 : 0.4;
            statusZoom.Text = d != null ? "倍率 " + FormatZoom(view.View.Zoom) : "";
            if (gs != null) statusGs.Text = "Ghostscript " + gs.VersionText;

            if (loading && d == null) { statusFrame.Text = "読み込んでいます…"; statusGaps.Text = ""; statusWarn.Text = ""; return; }
            if (d == null)
            {
                statusFrame.Text = ""; statusGaps.Text = "";
                statusWarn.Text = missingNotified ? MissingText : "";
                statusFrame.ToolTip = null;
                return;
            }

            if (d.HasFrame)
            {
                statusFrame.Text = string.Format(CultureInfo.InvariantCulture, "外枠 {0:0.0} × {1:0.0} mm（{2:0.##} × {3:0.##} pt）",
                    BBox.PtToMm(d.Frame.Width), BBox.PtToMm(d.Frame.Height), d.Frame.Width, d.Frame.Height);
            }
            else statusFrame.Text = "外枠なし";
            double t, b, l, r;
            if (d.TryGetGaps(out t, out b, out l, out r))
                statusGaps.Text = string.Format(CultureInfo.InvariantCulture, "外枠と図のすき間 上 {0:0.0} / 下 {1:0.0} / 左 {2:0.0} / 右 {3:0.0} mm", t, b, l, r);
            else statusGaps.Text = "";
            List<string> w = new List<string>(d.Warnings);
            if (d.PageRasterized) w.Add("図全体（線や文字も）が 1 枚の画像（約 " + d.RasterDpi + " dpi）になっています");
            else if (d.HasRaster) w.Add("画像（ピクセル）が入っています");
            if (view.RenderError != null) w.Add("描けませんでした: " + FirstLine(view.RenderError));
            if (loading) w.Insert(0, "読み直しています…");
            if (missingNotified) w.Insert(0, MissingText);
            statusWarn.Text = string.Join("　", w.ToArray());
            statusFrame.ToolTip = d.Path;
        }

        static string FirstLine(string s)
        {
            int i = s.IndexOf('\n');
            return i < 0 ? s : s.Substring(0, i);
        }

        static string FormatZoom(double z)
        {
            double p = z * 100;
            return (p < 10 ? p.ToString("0.#", CultureInfo.InvariantCulture) : p.ToString("0", CultureInfo.InvariantCulture)) + "%";
        }

        void ShowHelp()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("【操作のしかた】");
            sb.AppendLine("拡大・縮小：Ctrl＋マウスのホイール（マウスの位置を中心に）");
            sb.AppendLine("　　　　　　Ctrl＋＋ / Ctrl＋－、タッチパッドのピンチ");
            sb.AppendLine("移動：クリックしたままドラッグ、ホイール（上下）、Shift＋ホイール（左右）");
            sb.AppendLine("全体を表示：ダブルクリック、Ctrl＋0");
            sb.AppendLine("実寸（100%）：Ctrl＋1");
            sb.AppendLine("前・次の EPS（同じフォルダ）：← / →");
            sb.AppendLine("外枠の線の表示：B　　読み直し：F5　　開く：Ctrl＋O");
            sb.AppendLine("ファイルをウィンドウにドラッグしても開けます。");
            sb.AppendLine();
            sb.AppendLine("【見方】");
            sb.AppendLine("赤い破線：外枠（%%BoundingBox）。LaTeX はこの範囲を図として貼ります。");
            sb.AppendLine("灰色の部分：外枠の外。ここに描かれたものは LaTeX では切れます。");
            sb.AppendLine("下の「すき間」：外枠と、実際に描かれている図とのあいだの余白です。");
            sb.AppendLine("ファイルが書き換えられると、自動で読み直します。");
            sb.AppendLine();
            sb.AppendLine("pptXeps " + AppInfo.Version + "　記録：" + Log.FilePath);
            sb.AppendLine(AppInfo.LicenseText);
            MessageBox.Show(this, sb.ToString(), "pptXeps ビューア", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        // ===== キー・ドラッグ =====

        void OnKey(object sender, KeyEventArgs e)
        {
            bool ctrl = (Keyboard.Modifiers & ModifierKeys.Control) != 0;
            Key k = e.Key == Key.System ? e.SystemKey : e.Key;
            if (ctrl)
            {
                switch (k)
                {
                    case Key.O: OpenDialog(); e.Handled = true; return;
                    case Key.D0: case Key.NumPad0: view.FitToWindow(); e.Handled = true; return;
                    case Key.D1: case Key.NumPad1: view.SetZoom(1.0); e.Handled = true; return;
                    case Key.OemPlus: case Key.Add: case Key.OemSemicolon: view.ZoomStep(true); e.Handled = true; return;
                    case Key.OemMinus: case Key.Subtract: view.ZoomStep(false); e.Handled = true; return;
                    case Key.W: Close(); e.Handled = true; return;
                }
                return;
            }
            switch (k)
            {
                case Key.Left: case Key.PageUp: OpenSibling(-1); e.Handled = true; break;
                case Key.Right: case Key.PageDown: OpenSibling(1); e.Handled = true; break;
                case Key.Up: view.Nudge(0, 40); e.Handled = true; break;
                case Key.Down: view.Nudge(0, -40); e.Handled = true; break;
                case Key.F5: Reload(true); e.Handled = true; break;
                case Key.B: if (frameToggle.IsEnabled) frameToggle.IsChecked = frameToggle.IsChecked != true; e.Handled = true; break;
                case Key.Home: view.FitToWindow(); e.Handled = true; break;
            }
        }

        void OnDragOver(object sender, DragEventArgs e)
        {
            e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
            e.Handled = true;
        }

        void OnDrop(object sender, DragEventArgs e)
        {
            try
            {
                string[] files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0 && File.Exists(files[0])) Open(files[0], false);
            }
            catch (Exception ex) { Log.Error("Drop", ex); }
        }

        // ===== ウィンドウの位置を覚える =====

        void RestorePlacement()
        {
            try
            {
                string s = Settings.GetRaw("ViewerWindow", "");
                string[] p = s.Split(',');
                if (p.Length < 5) { WindowStartupLocation = WindowStartupLocation.CenterScreen; return; }
                double l = double.Parse(p[0], CultureInfo.InvariantCulture), t = double.Parse(p[1], CultureInfo.InvariantCulture);
                double w = double.Parse(p[2], CultureInfo.InvariantCulture), h = double.Parse(p[3], CultureInfo.InvariantCulture);
                Rect screen = new Rect(SystemParameters.VirtualScreenLeft, SystemParameters.VirtualScreenTop,
                    SystemParameters.VirtualScreenWidth, SystemParameters.VirtualScreenHeight);
                Rect win = new Rect(l, t, Math.Max(MinWidth, w), Math.Max(MinHeight, h));
                // 画面の外（前に使っていたモニターが今はない など）なら、真ん中に出す
                Rect inter = Rect.Intersect(screen, win);
                if (inter.IsEmpty || inter.Width < 100 || inter.Height < 60) { WindowStartupLocation = WindowStartupLocation.CenterScreen; return; }
                WindowStartupLocation = WindowStartupLocation.Manual;
                Left = l; Top = t; Width = win.Width; Height = win.Height;
                if (p[4] == "1") WindowState = WindowState.Maximized;
            }
            catch (Exception) { WindowStartupLocation = WindowStartupLocation.CenterScreen; }
        }

        void SavePlacement()
        {
            try
            {
                if (App.SnapshotMode) return;
                Rect r = RestoreBounds;
                if (r.IsEmpty) return;
                Settings.SetRaw("ViewerWindow", string.Format(CultureInfo.InvariantCulture, "{0},{1},{2},{3},{4}",
                    r.Left, r.Top, r.Width, r.Height, WindowState == WindowState.Maximized ? 1 : 0));
            }
            catch (Exception) { }
        }
    }
}
