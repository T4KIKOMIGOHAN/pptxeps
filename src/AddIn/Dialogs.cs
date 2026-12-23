using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using PptxEps.Core;

namespace PptxEps.AddIn
{
    /// <summary>PowerPoint のウィンドウを、ダイアログの持ち主にする。</summary>
    public sealed class OwnerWindow : IWin32Window
    {
        readonly IntPtr handle;
        public OwnerWindow(IntPtr h) { handle = h; }
        public IntPtr Handle { get { return handle; } }
    }

    static class Ui
    {
        public static Font BaseFont()
        {
            try { return new Font("Yu Gothic UI", 9.75f); } catch (Exception) { return SystemFonts.MessageBoxFont; }
        }

        public static void Error(IWin32Window owner, string message)
        {
            MessageBox.Show(owner, message, "EPS の書き出し", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        public static void OpenViewer(string epsPath)
        {
            string exe = Path.Combine(AppInfo.InstallDir, Registered.ViewerExe);
            if (!File.Exists(exe)) throw new FileNotFoundException("ビューアが見つかりません: " + exe);
            ProcessStartInfo psi = new ProcessStartInfo(exe, epsPath == null ? "" : Ghostscript.QuoteArg(epsPath));
            psi.UseShellExecute = false;
            psi.WorkingDirectory = AppInfo.InstallDir;
            Process.Start(psi);
        }
    }

    /// <summary>
    /// 時間のかかる変換を別のスレッドで動かし、その間「書き出しています」を出す。
    /// PowerPoint の画面が固まらないよう、待つ間もメッセージを処理する。
    /// </summary>
    sealed class BusyForm : Form
    {
        readonly CancellationTokenSource cts = new CancellationTokenSource();
        readonly Label label;
        readonly Button cancel;
        bool done; // 変換が終わった（閉じてよい）

        BusyForm(string text)
        {
            Text = "pptXeps";
            Font = Ui.BaseFont();
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ControlBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(340, 110);
            label = new Label { Text = text, AutoSize = false, Location = new Point(16, 14), Size = new Size(308, 24) };
            ProgressBar bar = new ProgressBar { Style = ProgressBarStyle.Marquee, Location = new Point(16, 42), Size = new Size(308, 16), MarqueeAnimationSpeed = 30 };
            cancel = new Button { Text = "取り消す", Location = new Point(234, 70), Size = new Size(90, 28) };
            cancel.Click += (s, e) => RequestCancel();
            Controls.Add(label); Controls.Add(bar); Controls.Add(cancel);
            CancelButton = cancel;
        }

        void RequestCancel()
        {
            cts.Cancel();
            label.Text = "取り消しています…";
            cancel.Enabled = false;
        }

        void CloseWhenDone()
        {
            done = true;
            Close();
        }

        /// <summary>
        /// 変換の途中で Alt+F4 などで閉じられたら、閉じずに取り消す
        /// （閉じてしまうと、変換が終わるまで PowerPoint が固まったように見えるため）。
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!done && e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; if (!cts.IsCancellationRequested) RequestCancel(); }
            base.OnFormClosing(e);
        }

        public static T Run<T>(IWin32Window owner, string text, Func<CancellationToken, T> work)
        {
            using (BusyForm f = new BusyForm(text))
            {
                Task<T> task = Task.Factory.StartNew(() => work(f.cts.Token), CancellationToken.None,
                    TaskCreationOptions.LongRunning, TaskScheduler.Default);
                // 短い処理では画面を出さない（ちらつき防止）
                if (!task.Wait(400))
                {
                    task.ContinueWith(_ => { try { f.BeginInvoke(new Action(f.CloseWhenDone)); } catch (Exception) { } },
                        TaskScheduler.Default);
                    f.Shown += (s, e) => { if (task.IsCompleted) f.CloseWhenDone(); };
                    if (!task.IsCompleted) f.ShowDialog(owner);
                }
                try
                {
                    return task.Result;
                }
                catch (AggregateException ae)
                {
                    // 別のスレッドで起きた例外を、元の種類のまま投げ直す
                    Exception inner = ae.Flatten().InnerExceptions.Count == 1 ? ae.Flatten().InnerExceptions[0] : ae;
                    System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(inner).Throw();
                    throw; // ここには来ない
                }
            }
        }
    }

    /// <summary>
    /// 角の丸い平らなボタン。primary は色で塗る（いちばん押しそうなボタン）。
    /// ハイコントラストのときは、Windows のふつうのボタンとして描く。
    /// </summary>
    sealed class FlatButton : Button
    {
        public static readonly Color Accent = Color.FromArgb(31, 94, 140); // リボンの絵と同じ青
        readonly bool primary;
        readonly float scale;
        bool hover, down;

        public FlatButton(string text, bool primary, float scale)
        {
            this.primary = primary;
            this.scale = scale;
            Text = text;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

        public static GraphicsPath Round(RectangleF r, float radius)
        {
            float d = radius * 2;
            GraphicsPath p = new GraphicsPath();
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (SystemInformation.HighContrast) { base.OnPaint(e); return; }
            Color fill, border, fore;
            if (primary)
            {
                fill = down ? Color.FromArgb(20, 66, 101) : hover ? Color.FromArgb(26, 80, 120) : Accent;
                border = fill;
                fore = Color.White;
            }
            else
            {
                fill = down ? Color.FromArgb(224, 228, 233) : hover ? Color.FromArgb(242, 245, 248) : Color.White;
                border = Color.FromArgb(200, 205, 212);
                fore = Color.FromArgb(36, 40, 46);
            }
            Graphics g = e.Graphics;
            g.Clear(Parent == null ? SystemColors.Control : Parent.BackColor);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath p = Round(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), 4 * scale))
            {
                using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p);
                using (Pen pen = new Pen(border)) g.DrawPath(pen, p);
            }
            // キーボードで選んでいるときだけ、内側に枠を出す
            if (Focused && ShowFocusCues)
            {
                float m = 2.5f * scale;
                using (GraphicsPath p = Round(new RectangleF(m, m, Width - 1 - 2 * m, Height - 1 - 2 * m), 2.5f * scale))
                using (Pen pen = new Pen(primary ? Color.White : Accent, scale)) g.DrawPath(pen, p);
            }
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, fore,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }
    }

    /// <summary>
    /// 自分で描くチェックボックス。Office の中では Windows の新しい見た目（visual styles）が使われず、
    /// ふつうのチェックボックスは古い見た目になるため。
    /// </summary>
    sealed class FlatCheckBox : CheckBox
    {
        readonly float scale;
        bool hover;

        public FlatCheckBox(string text, Font font, float scale)
        {
            this.scale = scale;
            Text = text;
            Font = font;
            AutoSize = false;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Size ts = TextRenderer.MeasureText(text, font);
            Size = new Size(Box + (int)(8 * scale) + ts.Width, Math.Max(ts.Height, Box) + (int)(8 * scale));
        }

        int Box { get { return (int)Math.Round(16 * scale); } }

        protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (SystemInformation.HighContrast) { base.OnPaint(e); return; }
            Graphics g = e.Graphics;
            g.Clear(Parent == null ? SystemColors.Control : Parent.BackColor);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int top = (Height - Box) / 2;
            RectangleF r = new RectangleF(0.5f, top + 0.5f, Box - 1, Box - 1);
            bool focus = Focused && ShowFocusCues;
            Color border = Checked || hover || focus ? FlatButton.Accent : Color.FromArgb(130, 138, 148);
            using (GraphicsPath p = FlatButton.Round(r, 3 * scale))
            {
                using (SolidBrush b = new SolidBrush(Checked ? FlatButton.Accent : Color.White)) g.FillPath(b, p);
                using (Pen pen = new Pen(border, focus ? 2 * scale : 1)) g.DrawPath(pen, p);
            }
            if (Checked)
            {
                using (Pen pen = new Pen(Color.White, 1.8f * scale))
                {
                    pen.StartCap = pen.EndCap = LineCap.Round;
                    pen.LineJoin = LineJoin.Round;
                    g.DrawLines(pen, new[] {
                        new PointF(Box * 0.25f, top + Box * 0.52f), new PointF(Box * 0.43f, top + Box * 0.70f), new PointF(Box * 0.76f, top + Box * 0.32f) });
                }
            }
            int x = Box + (int)(6 * scale);
            TextRenderer.DrawText(g, Text, Font, new Rectangle(x, 0, Width - x, Height), focus ? FlatButton.Accent : ForeColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }
    }
    /// <summary>
    /// 書き出したあとの画面。「ビューアで確認しますか？」（はい／いいえ、次回から表示しない）。
    /// 書き出しに注意があるときは、その文も出す。ask が false なら、注意だけを見せる（「次回から表示しない」のあと用）。
    /// </summary>
    sealed class AfterExportForm : Form
    {
        readonly CheckBox dontAsk;

        /// <summary>「次回から表示しない」にチェックを入れて「はい」か「いいえ」を押した。</summary>
        public bool DontAskAgain
        {
            get { return dontAsk != null && dontAsk.Checked && (DialogResult == DialogResult.Yes || DialogResult == DialogResult.No); }
        }

        /// <summary>書き出しの注意（なければ空）。</summary>
        public static List<string> NotesOf(string path, ConvertResult r)
        {
            List<string> notes = new List<string>(r.Warnings);
            string nameWarn = FileUtil.LatexNameWarning(path);
            if (nameWarn != null) notes.Add(nameWarn);
            return notes;
        }

        public AfterExportForm(List<string> notes, bool ask)
        {
            float s = 1f;
            try { using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) s = Math.Max(1f, g.DpiX / 96f); } catch (Exception) { }
            Func<int, int> px = v => (int)Math.Round(v * s);

            Text = "EPS を書き出しました";
            Font = Ui.BaseFont();
            AutoScaleMode = AutoScaleMode.None; // 大きさは画面の拡大率に合わせて自分で決める
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ControlBox = false; // 選べるのはボタンだけにする（Esc は「いいえ」）
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            BackColor = SystemInformation.HighContrast ? SystemColors.Window : Color.White;
            ForeColor = SystemInformation.HighContrast ? SystemColors.WindowText : Color.FromArgb(36, 40, 46);

            int width = px(notes.Count > 0 ? 480 : 400), margin = px(24), y = px(24);

            Label title = new Label
            {
                Text = ask ? "ビューアで確認しますか？" : "書き出しの注意",
                Font = new Font(Font.FontFamily, 13f),
                UseCompatibleTextRendering = false, // Office の中では既定が古い描き方になる
                AutoSize = true,
                Location = new Point(margin - px(3), y)
            };
            Controls.Add(title);
            y += title.PreferredHeight;

            if (notes.Count > 0)
            {
                y += px(14);
                Label note = new Label
                {
                    Text = (ask ? "注意：" : "") + string.Join("\n", notes.ToArray()),
                    AutoSize = true,
                    MinimumSize = new Size(width - 2 * margin, 0),
                    MaximumSize = new Size(width - 2 * margin, 0),
                    Location = new Point(margin, y),
                    Padding = new Padding(px(10)),
                    UseMnemonic = false,
                    UseCompatibleTextRendering = false
                };
                if (!SystemInformation.HighContrast) { note.BackColor = Color.FromArgb(255, 247, 224); note.ForeColor = Color.FromArgb(92, 67, 0); }
                Controls.Add(note);
                y += note.PreferredHeight;
            }
            y += px(26);

            int barH = px(60);
            Panel bar = new Panel { Location = new Point(0, y), Size = new Size(width, barH) };
            if (!SystemInformation.HighContrast) bar.BackColor = Color.FromArgb(243, 245, 247);
            bar.Paint += (o, e) => { using (Pen p = new Pen(Color.FromArgb(225, 228, 233))) e.Graphics.DrawLine(p, 0, 0, bar.Width, 0); };
            Controls.Add(bar);

            Size bs = new Size(px(92), px(32));
            int by = (barH - bs.Height) / 2;
            if (ask)
            {
                FlatButton no = new FlatButton("いいえ", false, s) { Size = bs, Location = new Point(width - margin - bs.Width, by), DialogResult = DialogResult.No, TabIndex = 1 };
                FlatButton yes = new FlatButton("はい", true, s) { Size = bs, Location = new Point(no.Left - px(8) - bs.Width, by), DialogResult = DialogResult.Yes, TabIndex = 0 };
                dontAsk = new FlatCheckBox("次回から表示しない", Font, s) { TabIndex = 2 };
                bar.Controls.Add(yes); bar.Controls.Add(no); bar.Controls.Add(dontAsk);
                dontAsk.Location = new Point(margin, (barH - dontAsk.Height) / 2);
                AcceptButton = yes;
                CancelButton = no;
                ActiveControl = yes;
            }
            else
            {
                FlatButton close = new FlatButton("閉じる", true, s) { Size = bs, Location = new Point(width - margin - bs.Width, by), DialogResult = DialogResult.OK };
                bar.Controls.Add(close);
                AcceptButton = close;
                CancelButton = close;
                ActiveControl = close;
            }
            ClientSize = new Size(width, y + barH);
        }
    }
}
