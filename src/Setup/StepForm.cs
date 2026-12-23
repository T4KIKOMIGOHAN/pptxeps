using System;
using System.Drawing;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>入れる・外すの画面。見出し、文、ボタン 2 つだけの窓を、中身を差し替えながら使う。</summary>
    public sealed class StepForm : Form
    {
        readonly Label title = new Label(), body = new Label();
        readonly LinkLabel link = new LinkLabel();
        readonly ProgressBar bar = new ProgressBar();
        readonly Button main = new Button(), sub = new Button();
        public readonly CheckBox Check = new CheckBox();
        Action onMain, onSub;
        bool busy;

        public StepForm(string caption)
        {
            Text = caption;
            try { Font = new Font("Yu Gothic UI", 9.75f); } catch (Exception) { Font = SystemFonts.MessageBoxFont; }
            try { Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location); } catch (Exception) { }
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96, 96);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = SystemColors.Window;
            ForeColor = SystemColors.WindowText;
            ClientSize = new Size(500, 300);

            title.Font = new Font(Font.FontFamily, 14f);
            title.SetBounds(22, 18, 456, 32);
            body.SetBounds(24, 58, 452, 146);
            body.UseMnemonic = false;
            link.SetBounds(24, 206, 452, 22);
            link.LinkClicked += (s, e) => { try { System.Diagnostics.Process.Start((string)link.Tag); } catch (Exception ex) { Log.Error("リンク", ex); } };
            bar.SetBounds(24, 210, 452, 14);
            bar.Style = ProgressBarStyle.Marquee;
            Check.SetBounds(24, 206, 452, 24);
            main.SetBounds(270, 252, 100, 32);
            sub.SetBounds(378, 252, 100, 32);
            foreach (Button b in new[] { main, sub }) { b.UseVisualStyleBackColor = true; Controls.Add(b); }
            main.Click += (s, e) => { if (onMain != null) onMain(); };
            sub.Click += (s, e) => { if (onSub != null) onSub(); };
            Controls.Add(title); Controls.Add(body); Controls.Add(link); Controls.Add(bar); Controls.Add(Check);
            AcceptButton = main;
            CancelButton = sub;
            // 途中で閉じさせない（半端な所で止めないため）
            FormClosing += (s, e) => { if (busy && e.CloseReason == CloseReason.UserClosing) e.Cancel = true; };
            Page("", "", null, null, null, null);
        }

        /// <summary>画面の中身を替える。ボタンの文が null なら、そのボタンは出さない。</summary>
        public void Page(string head, string text, string mainText, Action mainClick, string subText, Action subClick)
        {
            busy = false;
            title.Text = head; body.Text = text;
            bar.Visible = false; Check.Visible = false; link.Visible = false;
            main.Visible = mainText != null; main.Text = mainText ?? ""; onMain = mainClick;
            sub.Visible = subText != null; sub.Text = subText ?? ""; onSub = subClick;
            if (mainText != null) main.Focus(); else if (subText != null) sub.Focus();
        }

        public void ShowLink(string text, string url) { link.Text = text; link.Tag = url; link.Visible = true; }

        /// <summary>裏で work を動かし、終わったら done を画面のスレッドで呼ぶ（失敗していれば誤りを渡す）。</summary>
        public void Work(string head, Action work, Action<Exception> done)
        {
            Page(head, "しばらくお待ちください。", null, null, null, null);
            bar.Visible = true;
            busy = true;
            Task.Factory.StartNew(work, TaskCreationOptions.LongRunning).ContinueWith(t =>
            {
                Exception ex = t.IsFaulted ? t.Exception.GetBaseException() : null;
                BeginInvoke(new Action(() => { busy = false; done(ex); }));
            });
        }
    }
}
