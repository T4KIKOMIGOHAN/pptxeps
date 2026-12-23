using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using PptxEps.Core;

namespace PptxEps.Viewer
{
    /// <summary>
    /// EPS を表示する部品。Ctrl＋ホイールで拡大・縮小、ドラッグで移動。
    /// 全体の画像（ベース）と、拡大したときに見えている部分だけを細かく描いた画像（詳細）を重ねて、
    /// どこまで拡大しても荒れないようにする。
    /// </summary>
    public sealed class EpsView : FrameworkElement
    {
        public readonly ViewState View = new ViewState();
        EpsDocument doc;
        RenderedImage baseImg, detailImg;
        bool autoFit = true;
        bool showFrame = true;
        string workDir;
        GhostscriptInfo gs;

        CancellationTokenSource baseCts, detailCts;
        int baseSeq, detailSeq;
        readonly DispatcherTimer detailTimer;

        bool dragging;
        Point dragLast;

        static readonly Brush Background = Freeze(new SolidColorBrush(Color.FromRgb(0xE4, 0xE6, 0xEA)));
        static readonly Brush Paper = Brushes.White;
        static readonly Brush OutsideTint = Freeze(new SolidColorBrush(Color.FromArgb(0x3A, 0x60, 0x66, 0x70)));
        static readonly Brush ShadowBrush = Freeze(new SolidColorBrush(Color.FromArgb(0x28, 0, 0, 0)));
        static readonly Pen FramePen;
        static readonly Pen FramePenBack;

        static EpsView()
        {
            Pen p = new Pen(new SolidColorBrush(Color.FromRgb(0xD6, 0x23, 0x6A)), 1.0);
            p.DashStyle = new DashStyle(new double[] { 4, 3 }, 0);
            p.Freeze();
            FramePen = p;
            Pen b = new Pen(Brushes.White, 1.0);
            b.Freeze();
            FramePenBack = b;
        }

        static Brush Freeze(Brush b) { b.Freeze(); return b; }

        public event EventHandler StateChanged;
        /// <summary>描画（ベースと必要な詳細）が終わったとき。試験で使う。</summary>
        public event EventHandler RenderSettled;

        public EpsView()
        {
            ClipToBounds = true;
            Focusable = true;
            FocusVisualStyle = null;
            Cursor = Cursors.Hand;
            detailTimer = new DispatcherTimer(DispatcherPriority.Background);
            detailTimer.Interval = TimeSpan.FromMilliseconds(120);
            detailTimer.Tick += (s, e) => { detailTimer.Stop(); RequestDetail(); };
            SnapsToDevicePixels = true;
            // 縮小して見せるときもきれいに
            RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.HighQuality);
        }

        public void Init(string workDir, GhostscriptInfo gs)
        {
            this.workDir = workDir;
            this.gs = gs;
        }

        public EpsDocument Document { get { return doc; } }
        public bool IsRendering { get; private set; }
        public string RenderError { get; private set; }

        public bool ShowFrame
        {
            get { return showFrame; }
            set { showFrame = value; InvalidateVisual(); }
        }

        double PixelsPerDip
        {
            get
            {
                PresentationSource src = PresentationSource.FromVisual(this);
                if (src != null && src.CompositionTarget != null) return src.CompositionTarget.TransformToDevice.M11;
                return 1.0;
            }
        }

        /// <summary>新しい文書を表示する。keepView なら、倍率と位置をそのままにする（書き出し直したときの自動の読み直し）。</summary>
        public void SetDocument(EpsDocument d, bool keepView)
        {
            CancelAll();
            doc = d;
            baseImg = null;
            detailImg = null;
            RenderError = null;
            if (d == null) { InvalidateVisual(); Raise(); return; }
            if (!keepView || autoFit) { autoFit = true; FitNow(); }
            else ClampView();
            if (d.Prerendered != null)
            {
                // 読み込みと同時に描いてあった
                baseSeq++;
                baseImg = d.Prerendered;
                d.Prerendered = null;
                InvalidateVisual();
                Raise();
                RequestDetail();
                return;
            }
            RequestBase();
            InvalidateVisual();
            Raise();
        }

        public void Clear()
        {
            SetDocument(null, false);
        }

        void Raise()
        {
            EventHandler h = StateChanged;
            if (h != null) h(this, EventArgs.Empty);
        }

        void CancelAll()
        {
            if (baseCts != null) { baseCts.Cancel(); baseCts = null; }
            if (detailCts != null) { detailCts.Cancel(); detailCts = null; }
            detailTimer.Stop();
            IsRendering = false;
        }

        // ===== 倍率の操作 =====

        public void FitToWindow()
        {
            autoFit = true;
            FitNow();
            AfterViewChange();
        }

        void FitNow()
        {
            if (doc == null) return;
            View.Fit(doc.Region, ActualWidth, ActualHeight, 16);
        }

        public void SetZoom(double zoom)
        {
            if (doc == null) return;
            autoFit = false;
            View.SetScaleAt(zoom * ViewState.ActualSize, ActualWidth / 2, ActualHeight / 2);
            ClampView();
            AfterViewChange();
        }

        public void ZoomStep(bool up)
        {
            if (doc == null) return;
            SetZoom(ViewState.NextZoomStep(View.Zoom, up));
        }

        void ClampView()
        {
            if (doc == null) return;
            View.Clamp(doc.Region, ActualWidth, ActualHeight, 48);
        }

        void AfterViewChange()
        {
            InvalidateVisual();
            detailTimer.Stop();
            detailTimer.Start();
            Raise();
        }

        protected override void OnRenderSizeChanged(SizeChangedInfo info)
        {
            base.OnRenderSizeChanged(info);
            if (doc == null) return;
            if (autoFit) FitNow();
            else
            {
                // 大きさが変わっても、真ん中に見えていた点を真ん中に保つ
                double cx = View.ToDocX(info.PreviousSize.Width / 2), cy = View.ToDocY(info.PreviousSize.Height / 2);
                if (info.PreviousSize.Width > 0 && info.PreviousSize.Height > 0) View.CenterOn(cx, cy, ActualWidth, ActualHeight);
                ClampView();
            }
            AfterViewChange();
        }

        // ===== 描画の依頼（Ghostscript は別のスレッドで動かす） =====

        void RequestBase()
        {
            if (doc == null || gs == null) return;
            BBox region = doc.Region.RoundOutward();
            int idpi = EpsRenderer.BaseDpi(region);

            if (baseCts != null) baseCts.Cancel();
            CancellationTokenSource cts = new CancellationTokenSource();
            baseCts = cts;
            int my = ++baseSeq;
            EpsDocument d = doc;
            IsRendering = true;
            Raise();
            Task.Factory.StartNew(() => EpsRenderer.Render(gs, d.Ps, region, idpi, workDir, cts.Token), cts.Token,
                TaskCreationOptions.LongRunning, TaskScheduler.Default)
                .ContinueWith(t => Dispatcher.BeginInvoke(new Action(() =>
                {
                    if (my != baseSeq || d != doc) return;
                    IsRendering = false;
                    if (t.IsFaulted)
                    {
                        Exception ex = t.Exception.Flatten().InnerExceptions[0];
                        if (!(ex is OperationCanceledException))
                        {
                            RenderError = ex.Message;
                            Log.Write("描けなかった: " + ex);
                        }
                    }
                    else if (!t.IsCanceled)
                    {
                        baseImg = t.Result;
                        RenderError = null;
                    }
                    InvalidateVisual();
                    Raise();
                    RequestDetail();
                })), TaskScheduler.Default);
        }

        /// <summary>今の倍率で、ベースの画像では粗いときに、見えている部分だけを細かく描く。</summary>
        void RequestDetail()
        {
            if (doc == null || gs == null || baseImg == null) { SettleCheck(); return; }
            double ppd = PixelsPerDip;
            double neededDpi = View.Scale * ppd * 72.0;
            if (neededDpi <= baseImg.Dpi * 1.05)
            {
                if (detailImg != null) { detailImg = null; InvalidateVisual(); }
                if (detailCts != null) { detailCts.Cancel(); detailCts = null; }
                SettleCheck();
                return;
            }
            BBox vis = View.Visible(ActualWidth, ActualHeight);
            vis = vis.Expand(0.15 * Math.Max(vis.Width, vis.Height));
            BBox region;
            if (!ViewState.Intersect(vis, doc.Region, out region)) { SettleCheck(); return; }
            region = region.RoundOutward();
            int idpi = (int)Math.Ceiling(neededDpi);
            double px = (region.Width * idpi / 72) * (region.Height * idpi / 72);
            if (px > 40e6) { SettleCheck(); return; } // 念のため（ふつうは画面の大きさ程度）

            // すでに同じものを描いてあれば何もしない
            if (detailImg != null && Math.Abs(detailImg.Dpi - idpi) < 1 && detailImg.Region.Contains(View.Visible(ActualWidth, ActualHeight), 0) )
            { SettleCheck(); return; }

            if (detailCts != null) detailCts.Cancel();
            CancellationTokenSource cts = new CancellationTokenSource();
            detailCts = cts;
            int my = ++detailSeq;
            EpsDocument d = doc;
            Task.Factory.StartNew(() => EpsRenderer.Render(gs, d.Ps, region, idpi, workDir, cts.Token), cts.Token,
                TaskCreationOptions.LongRunning, TaskScheduler.Default)
                .ContinueWith(t => Dispatcher.BeginInvoke(new Action(() =>
                {
                    if (my != detailSeq || d != doc) return;
                    detailCts = null;
                    if (!t.IsFaulted && !t.IsCanceled)
                    {
                        detailImg = t.Result;
                        InvalidateVisual();
                    }
                    else if (t.IsFaulted)
                    {
                        Exception ex = t.Exception.Flatten().InnerExceptions[0];
                        if (!(ex is OperationCanceledException)) Log.Write("詳細を描けなかった: " + ex.Message);
                    }
                    SettleCheck();
                })), TaskScheduler.Default);
        }

        void SettleCheck()
        {
            if (IsRendering || detailCts != null || detailTimer.IsEnabled) return;
            EventHandler h = RenderSettled;
            if (h != null) h(this, EventArgs.Empty);
        }

        // ===== 描く =====

        Rect DocRect(BBox b)
        {
            double x1 = View.ToScreenX(b.Llx), x2 = View.ToScreenX(b.Urx);
            double y1 = View.ToScreenY(b.Ury), y2 = View.ToScreenY(b.Lly);
            return new Rect(new Point(x1, y1), new Point(x2, y2));
        }

        protected override void OnRender(DrawingContext dc)
        {
            Rect all = new Rect(0, 0, ActualWidth, ActualHeight);
            dc.DrawRectangle(Background, null, all);
            if (doc == null) return;

            Rect region = DocRect(doc.Region);
            dc.DrawRectangle(ShadowBrush, null, new Rect(region.X + 2, region.Y + 2, region.Width, region.Height));
            dc.DrawRectangle(Paper, null, region);

            if (baseImg != null)
            {
                dc.DrawImage(baseImg.Bitmap, DocRect(baseImg.Region));
            }
            if (detailImg != null)
            {
                dc.DrawImage(detailImg.Bitmap, DocRect(detailImg.Region));
            }

            if (doc.HasFrame)
            {
                Rect frame = DocRect(doc.Frame);
                // 外枠の外を少し暗くする（LaTeX では入らない部分）
                Geometry outside = new CombinedGeometry(GeometryCombineMode.Exclude, new RectangleGeometry(region), new RectangleGeometry(frame));
                dc.DrawGeometry(OutsideTint, null, outside);
                if (showFrame)
                {
                    double ppd = PixelsPerDip;
                    double half = 0.5 / ppd;
                    // ピクセルにそろえて、くっきりした 1 ピクセルの線にする
                    double l = Snap(frame.Left, ppd) + half, t = Snap(frame.Top, ppd) + half;
                    double r = Snap(frame.Right, ppd) - half, b = Snap(frame.Bottom, ppd) - half;
                    Rect fr = new Rect(new Point(l, t), new Point(Math.Max(l, r), Math.Max(t, b)));
                    Pen back = FramePenBack.CloneCurrentValue(); back.Thickness = 1.0 / ppd;
                    Pen front = FramePen.CloneCurrentValue(); front.Thickness = 1.0 / ppd;
                    dc.DrawRectangle(null, back, fr);
                    dc.DrawRectangle(null, front, fr);
                }
            }
        }

        static double Snap(double v, double ppd)
        {
            return Math.Round(v * ppd) / ppd;
        }

        // ===== マウス =====

        protected override void OnMouseWheel(MouseWheelEventArgs e)
        {
            base.OnMouseWheel(e);
            if (doc == null) return;
            Point p = e.GetPosition(this);
            if ((Keyboard.Modifiers & ModifierKeys.Control) != 0)
            {
                autoFit = false;
                View.ZoomAt(Math.Pow(1.0015, e.Delta), p.X, p.Y);
            }
            else if ((Keyboard.Modifiers & ModifierKeys.Shift) != 0)
            {
                View.Pan(e.Delta * 0.6, 0);
                autoFit = false;
            }
            else
            {
                View.Pan(0, e.Delta * 0.6);
                autoFit = false;
            }
            ClampView();
            AfterViewChange();
            e.Handled = true;
        }

        protected override void OnMouseDown(MouseButtonEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            if (doc == null) return;
            if (e.ChangedButton == MouseButton.Left && e.ClickCount == 2)
            {
                FitToWindow();
                e.Handled = true;
                return;
            }
            if (e.ChangedButton == MouseButton.Left || e.ChangedButton == MouseButton.Middle)
            {
                dragging = true;
                dragLast = e.GetPosition(this);
                CaptureMouse();
                Cursor = Cursors.ScrollAll;
                e.Handled = true;
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!dragging) return;
            Point p = e.GetPosition(this);
            double dx = p.X - dragLast.X, dy = p.Y - dragLast.Y;
            dragLast = p;
            if (dx == 0 && dy == 0) return;
            autoFit = false;
            View.Pan(dx, dy);
            ClampView();
            AfterViewChange();
        }

        protected override void OnMouseUp(MouseButtonEventArgs e)
        {
            base.OnMouseUp(e);
            EndDrag();
        }

        protected override void OnLostMouseCapture(MouseEventArgs e)
        {
            base.OnLostMouseCapture(e);
            EndDrag();
        }

        void EndDrag()
        {
            if (!dragging) return;
            dragging = false;
            if (IsMouseCaptured) ReleaseMouseCapture();
            Cursor = Cursors.Hand;
        }

        /// <summary>キーボードで少し動かす（矢印キー＋Ctrl など）。</summary>
        public void Nudge(double dx, double dy)
        {
            if (doc == null) return;
            autoFit = false;
            View.Pan(dx, dy);
            ClampView();
            AfterViewChange();
        }

        public void Dispose()
        {
            CancelAll();
        }
    }
}
