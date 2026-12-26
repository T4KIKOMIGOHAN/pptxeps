using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>窓を閉じようとしたときの動き。Free：閉じる　Ask：中止してよいかを聞く　Never：閉じさせない（処理の途中）</summary>
    public enum CloseRule { Free, Ask, Never }

    /// <summary>
    /// インストーラとアンインストーラの窓（ウィザード）。上が 1 ページ分の中身、下がボタンの段。
    /// ページは 2 種類：Cover（左に絵の帯。最初と最後）と Inner（上に見出しの帯。途中）。どちらも、前のページを捨てて作り直す。
    /// ボタンの段は同じものを使い続け、文と動きだけを差し替える。
    /// 大きさは 96 dpi のピクセルで書き、S() で画面の拡大率に合わせる（あとから作るページも、書体も、絵も、同じ率になる）。
    /// </summary>
    public sealed class WizardForm : Form
    {
        const int PageWidth = 520, PageHeight = 342, FooterHeight = 48, SideWidth = 164, HeadHeight = 58;

        static float zoom; // 画面の拡大率（1 = 96 dpi）。0 なら、最初に使うときに画面から読む

        readonly Panel page = new Panel();
        readonly Button back = new Button(), main = new Button(), sub = new Button();
        readonly Font strong, head;
        ProgressBar bar;
        Label doing;
        int shown = -1;
        Action onBack, onMain, onSub;
        CloseRule rule = CloseRule.Free;

        internal static int S(double v)
        {
            if (zoom == 0) using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) zoom = g.DpiX / 96f;
            return (int)Math.Round(v * zoom);
        }

        static Font NewFont(float pt, FontStyle style)
        {
            S(0);
            float px = pt * zoom * 96 / 72;
            try { return new Font("Yu Gothic UI", px, style, GraphicsUnit.Pixel); }
            catch (Exception) { return new Font(SystemFonts.MessageBoxFont.FontFamily, px, style, GraphicsUnit.Pixel); }
        }

        public WizardForm(string caption)
        {
            Text = caption;
            Font = NewFont(9.75f, FontStyle.Regular);
            strong = NewFont(9.75f, FontStyle.Bold);
            head = NewFont(15f, FontStyle.Bold);
            try { Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location); } catch (Exception) { }
            AutoScaleMode = AutoScaleMode.None; // S() で自分で合わせる
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = SystemColors.Control;
            ForeColor = SystemColors.ControlText;
            ClientSize = new Size(S(PageWidth), S(PageHeight + FooterHeight));

            page.SetBounds(0, 0, ClientSize.Width, S(PageHeight));
            page.BackColor = SystemColors.Window;
            page.ForeColor = SystemColors.WindowText;
            Controls.Add(page);
            Controls.Add(Line(0, S(PageHeight), ClientSize.Width));
            foreach (Button b in new[] { back, main, sub }) { b.UseVisualStyleBackColor = true; Controls.Add(b); }
            back.Click += (s, e) => { if (onBack != null) onBack(); };
            main.Click += (s, e) => { if (onMain != null) onMain(); };
            sub.Click += (s, e) => { if (onSub != null) onSub(); };
            AcceptButton = main;
            CancelButton = sub;
            FormClosing += OnClosingByUser;
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing) { strong.Dispose(); head.Dispose(); }
        }

        // ===== 閉じる =====

        void OnClosingByUser(object sender, FormClosingEventArgs e)
        {
            if (e.CloseReason != CloseReason.UserClosing) return; // Windows の終了などは止めない
            if (rule == CloseRule.Never) e.Cancel = true; // 半端な所で止めない
            else if (rule == CloseRule.Ask)
                e.Cancel = MessageBox.Show(this, "インストールは、まだ終わっていません。\nセットアップを中止しますか？", Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes;
        }

        [DllImport("user32.dll")]
        static extern IntPtr GetSystemMenu(IntPtr h, bool revert);
        [DllImport("user32.dll")]
        static extern int EnableMenuItem(IntPtr menu, uint item, uint flags);

        void SetCloseRule(CloseRule r)
        {
            rule = r;
            const uint ScClose = 0xF060, Grayed = 1;
            EnableMenuItem(GetSystemMenu(Handle, false), ScClose, r == CloseRule.Never ? Grayed : 0);
        }

        // ===== ページ =====

        static Panel Line(int x, int y, int w)
        {
            Panel p = new Panel();
            p.BackColor = SystemColors.ControlDark;
            p.SetBounds(x, y, w, 1);
            return p;
        }

        void Clear()
        {
            bar = null; doing = null;
            while (page.Controls.Count > 0) page.Controls[0].Dispose();
        }

        WizardPage NewArea(int x, int y, int left, int right, int top)
        {
            Panel area = new Panel();
            area.SetBounds(x, y, page.Width - x, page.Height - y);
            area.AutoScroll = true; // 誤りの文などが長くて入りきらないときだけ、つまみが出る
            page.Controls.Add(area);
            return new WizardPage(area, strong, S(left), S(top), area.Width - S(left + right));
        }

        /// <summary>最初と最後のページ。左に絵の帯、右に大きな見出し。</summary>
        public WizardPage Cover(string title)
        {
            Clear();
            Artwork art = new Artwork(Artwork.PaintSide);
            art.SetBounds(0, 0, S(SideWidth), page.Height);
            page.Controls.Add(art);
            WizardPage p = NewArea(art.Width, 0, 20, 22, 20);
            p.Text(title, 0, head);
            p.Gap(4);
            return p;
        }

        /// <summary>途中のページ。上に見出しの帯（題、1 行の副題、アイコン）。</summary>
        public WizardPage Inner(string title, string subtitle)
        {
            Clear();
            Label t = new Label(), s = new Label();
            t.Text = title; s.Text = subtitle;
            t.UseMnemonic = s.UseMnemonic = false;
            t.Font = strong;
            t.SetBounds(S(20), S(10), S(420), S(20));
            s.SetBounds(S(32), S(31), S(420), S(20));
            Artwork icon = new Artwork(Artwork.PaintIcon);
            icon.SetBounds(page.Width - S(54), S(9), S(40), S(40));
            page.Controls.Add(t); page.Controls.Add(s); page.Controls.Add(icon);
            page.Controls.Add(Line(0, S(HeadHeight), page.Width));
            return NewArea(0, S(HeadHeight) + 1, 32, 32, 16);
        }

        /// <summary>
        /// 下のボタンの段。文が null なら出さない。文があって動きが null なら、押せない形で出す。
        /// </summary>
        public void Buttons(CloseRule close, string backText, Action backClick, string mainText, Action mainClick, string subText, Action subClick)
        {
            SetCloseRule(close);
            onBack = backClick; onMain = mainClick; onSub = subClick;
            int right = ClientSize.Width - S(14);
            Action<Button, string, Action, int> put = (b, text, click, gap) =>
            {
                b.Text = text ?? "";
                b.Visible = text != null;
                b.Enabled = click != null;
                if (text == null) return;
                int w = Math.Max(S(98), TextRenderer.MeasureText(text, Font).Width + S(14));
                b.SetBounds(right - w, S(PageHeight + 10), w, S(28));
                right -= w + S(gap);
            };
            put(sub, subText, subClick, 12);
            put(main, mainText, mainClick, 4);
            put(back, backText, backClick, 0);
            if (main.Visible && main.Enabled) main.Focus(); else if (sub.Visible && sub.Enabled) sub.Focus();
        }

        // ===== 処理中 =====

        /// <summary>
        /// 裏で work を動かし、終わったら done を画面のスレッドで呼ぶ（失敗していれば誤りを渡す）。その間は閉じさせない。
        /// work には、進み具合（0〜1）と、今していることの 1 行を知らせる口を渡す。使わなければ、流れる棒のまま。
        /// </summary>
        public void Work(string title, string subtitle, string first, bool wizardButtons, Action<Action<double, string>> work, Action<Exception> done)
        {
            WizardPage p = Inner(title, subtitle);
            p.Gap(20);
            doing = p.Text(first, 0);
            bar = p.Bar();
            shown = -1;
            Buttons(CloseRule.Never, wizardButtons ? "< 戻る(&B)" : null, null, wizardButtons ? "次へ(&N) >" : null, null, "キャンセル", null);
            Task.Factory.StartNew(() => work(Report), TaskCreationOptions.LongRunning).ContinueWith(t =>
            {
                Exception ex = t.IsFaulted ? t.Exception.GetBaseException() : null;
                BeginInvoke(new Action(() => { SetCloseRule(CloseRule.Free); done(ex); }));
            });
        }

        /// <summary>裏のスレッドから呼ばれる。画面の都合で、入れる処理を失敗させない。</summary>
        void Report(double fraction, string text)
        {
            int v = Math.Max(0, Math.Min(1000, (int)(fraction * 1000)));
            if (v / 5 == shown / 5 && shown >= 0 && text == null) return; // 細かすぎる知らせは捨てる
            shown = v;
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (bar == null) return;
                    if (text != null) doing.Text = text;
                    bar.Style = ProgressBarStyle.Continuous;
                    // 増やすときはゆっくり動く絵になって遅れるので、1 つ行き過ぎてから戻す（減らすときは、すぐに変わる）
                    bar.Value = Math.Min(bar.Maximum, v + 1);
                    bar.Value = v;
                }));
            }
            catch (InvalidOperationException) { } // 窓がもうない（Windows の終了など）
        }
    }

    /// <summary>1 ページの中身。上から順に足していく。</summary>
    public sealed class WizardPage
    {
        readonly Panel area;
        readonly Font strong;
        readonly int left, width;
        int y;

        internal WizardPage(Panel area, Font strong, int left, int top, int width)
        {
            this.area = area; this.strong = strong; this.left = left; this.width = width;
            y = top;
        }

        public void Gap(int px) { y += WizardForm.S(px); }

        void Put(Control c, int height)
        {
            c.SetBounds(left, y, width, height);
            area.Controls.Add(c);
            y += height;
        }

        /// <summary>文。長さに合わせて高さが決まる。gap は、前のものとの間（96 dpi のピクセル）。</summary>
        public Label Text(string text, int gap = 10, Font font = null)
        {
            Gap(gap);
            Label l = new Label();
            l.UseMnemonic = false;
            if (font != null) l.Font = font;
            l.AutoSize = true;
            l.MaximumSize = new Size(width, 0);
            l.Location = new Point(left, y);
            l.Text = text;
            area.Controls.Add(l);
            y += l.PreferredHeight;
            return l;
        }

        /// <summary>太字の小見出し。</summary>
        public void Title(string text, int gap = 12) { Text(text, gap, strong); }

        /// <summary>「・」で始まる項目。2 行目からも、文の頭をそろえる。</summary>
        public void Item(string text, int gap = 5)
        {
            Gap(gap);
            int indent = WizardForm.S(14);
            Label dot = new Label(), l = new Label();
            dot.Text = "・"; dot.AutoSize = true; dot.Location = new Point(left - WizardForm.S(4), y);
            l.UseMnemonic = false;
            l.AutoSize = true;
            l.MaximumSize = new Size(width - indent, 0);
            l.Location = new Point(left + indent, y);
            l.Text = text;
            area.Controls.Add(l); area.Controls.Add(dot);
            y += l.PreferredHeight;
        }

        /// <summary>写し取れる文（場所など）。書き換えはできない。1 行に入らなければ 2 行にする。</summary>
        public void Field(string text, int gap = 4)
        {
            Gap(gap);
            TextBox t = new TextBox();
            t.ReadOnly = true;
            t.BackColor = SystemColors.Control;
            t.Text = text;
            t.Font = area.Font; // 高さを決める前に
            t.Multiline = TextRenderer.MeasureText(text, t.Font).Width > width - WizardForm.S(8);
            Put(t, t.Multiline ? 2 * TextRenderer.MeasureText("X", t.Font).Height + WizardForm.S(8) : t.PreferredHeight);
        }

        /// <summary>残りの高さいっぱいの、長い文の枠。</summary>
        public void Box(string text)
        {
            Gap(8);
            TextBox t = new TextBox();
            t.Multiline = true;
            t.ReadOnly = true;
            t.ScrollBars = ScrollBars.Vertical;
            t.BackColor = SystemColors.Window;
            t.MaxLength = 0;
            t.Text = text.Replace("\r\n", "\n").Replace("\n", "\r\n");
            t.GotFocus += (s, e) => { if (t.SelectionLength == t.TextLength) t.Select(0, 0); }; // 移ったときに全部が選ばれるのを防ぐ
            Put(t, area.Height - y - WizardForm.S(12));
        }

        public CheckBox Check(string text, bool on, int gap = 14)
        {
            Gap(gap);
            CheckBox c = new CheckBox();
            c.Text = text;
            c.Checked = on;
            Put(c, WizardForm.S(24));
            return c;
        }

        public void Link(string text, string url)
        {
            Gap(10);
            LinkLabel l = new LinkLabel();
            l.Text = text;
            l.LinkClicked += (s, e) => { try { System.Diagnostics.Process.Start(url); } catch (Exception ex) { Log.Error("リンク", ex); } };
            Put(l, WizardForm.S(22));
        }

        internal ProgressBar Bar()
        {
            Gap(8);
            ProgressBar b = new ProgressBar();
            b.Maximum = 1000;
            b.Style = ProgressBarStyle.Marquee;
            Put(b, WizardForm.S(20));
            return b;
        }
    }

    /// <summary>コードで描く絵。画像のファイルを持たないので、どの拡大率でもぼけない。</summary>
    sealed class Artwork : Control
    {
        // 色は、アプリのアイコン（tools\make_icon.ps1）に合わせる
        static readonly Color Blue = Color.FromArgb(31, 94, 140), Dark = Color.FromArgb(24, 74, 112), Pale = Color.FromArgb(150, 190, 220), Yellow = Color.FromArgb(255, 205, 80);
        readonly Action<Graphics, Size> paint;

        public Artwork(Action<Graphics, Size> paint)
        {
            this.paint = paint;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            SetStyle(ControlStyles.Selectable, false);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            e.Graphics.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            paint(e.Graphics, ClientSize);
        }

        public static void PaintIcon(Graphics g, Size size) { Icon(g, 0, 0, Math.Min(size.Width, size.Height), Blue); }

        /// <summary>アプリのアイコンと同じ形：角の丸い四角、破線の外枠、「EPS」の文字。</summary>
        static void Icon(Graphics g, float x, float y, float s, Color ground)
        {
            float m = s * 0.04f, w = s - 2 * m, d = s * 0.36f, inset = s * 0.17f;
            using (System.Drawing.Drawing2D.GraphicsPath p = new System.Drawing.Drawing2D.GraphicsPath())
            using (SolidBrush b = new SolidBrush(ground))
            {
                p.AddArc(x + m, y + m, d, d, 180, 90);
                p.AddArc(x + m + w - d, y + m, d, d, 270, 90);
                p.AddArc(x + m + w - d, y + m + w - d, d, d, 0, 90);
                p.AddArc(x + m, y + m + w - d, d, d, 90, 90);
                p.CloseFigure();
                g.FillPath(b, p);
            }
            using (Pen pen = new Pen(Yellow, Math.Max(1f, s / 24)))
            {
                pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dash;
                g.DrawRectangle(pen, x + inset, y + inset, s - 2 * inset, s - 2 * inset);
            }
            using (Font f = new Font("Segoe UI", s * 0.30f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat sf = new StringFormat())
            {
                sf.Alignment = StringAlignment.Center;
                sf.LineAlignment = StringAlignment.Center;
                g.DrawString("EPS", f, Brushes.White, new RectangleF(x, y + s * 0.02f, s, s), sf);
            }
        }

        /// <summary>左の帯：アイコン、名前、版。下に、制御点の付いた曲線と破線の外枠（線画と BoundingBox）。</summary>
        public static void PaintSide(Graphics g, Size size)
        {
            float u = size.Width / 164f;
            g.Clear(Blue);
            Icon(g, 16 * u, 22 * u, 76 * u, Dark);
            using (Font name = new Font("Segoe UI", 25 * u, FontStyle.Bold, GraphicsUnit.Pixel))
            using (Font ver = new Font("Segoe UI", 13 * u, FontStyle.Regular, GraphicsUnit.Pixel))
            using (SolidBrush pale = new SolidBrush(Pale))
            {
                g.DrawString(AppInfo.DisplayName, name, Brushes.White, 13 * u, 106 * u);
                g.DrawString("Version " + AppInfo.Version, ver, pale, 16 * u, 140 * u);
            }

            float l = 22 * u, r = 142 * u, t = size.Height - 112 * u, b = size.Height - 32 * u, k = 3 * u;
            PointF a = new PointF(l, b), c1 = new PointF(l + 34 * u, t), c2 = new PointF(r - 34 * u, b), z = new PointF(r, t);
            using (Pen frame = new Pen(Yellow, 1.5f * u))
            using (Pen thin = new Pen(Pale, u))
            using (Pen curve = new Pen(Color.White, 2.5f * u))
            using (SolidBrush ground = new SolidBrush(Blue))
            {
                frame.DashStyle = System.Drawing.Drawing2D.DashStyle.Dash;
                g.DrawRectangle(frame, l, t, r - l, b - t);
                g.DrawLine(thin, a, c1);
                g.DrawLine(thin, z, c2);
                g.DrawBezier(curve, a, c1, c2, z);
                foreach (PointF p in new[] { c1, c2 }) { g.FillEllipse(ground, p.X - k, p.Y - k, 2 * k, 2 * k); g.DrawEllipse(thin, p.X - k, p.Y - k, 2 * k, 2 * k); }
                foreach (PointF p in new[] { a, z }) g.FillRectangle(Brushes.White, p.X - k, p.Y - k, 2 * k, 2 * k);
            }
        }
    }
}
