using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using Microsoft.Win32;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>
    /// インストーラの画面の流れ：ようこそ → ライセンス → 準備 → インストール中 → 完了。
    /// 途中で止まる理由（開いているソフト、Microsoft の部品、失敗）は、インストール中のあとのページで出す。
    /// </summary>
    sealed class Pages
    {
        const string BackText = "< 戻る(&B)", NextText = "次へ(&N) >", RetryText = "再試行(&R)", CancelText = "キャンセル";
        readonly WizardForm f;
        /// <summary>始めたときに、前の名前の SlideEps が入っていたか。</summary>
        readonly bool old;
        string license;
        long size;
        /// <summary>Microsoft の部品を入れて、Windows の再起動が要ると言われたか。</summary>
        bool restart;
        /// <summary>窓を閉じたときの終了コード。</summary>
        public int Code = ExitCodes.Cancelled;

        public Pages(WizardForm form)
        {
            f = form;
            old = SlideEpsMigration.NeedsWork();
            try
            {
                using (Payload p = Program.OpenPayload()) { license = p.ReadText("LICENSE.txt"); size = p.TotalSize; }
                Welcome();
            }
            catch (SetupException ex) { Failed(ex); } // 落とす途中で壊れたものは、最初にわかる
        }

        // ===== 進む順のページ =====

        void Welcome()
        {
            Version cur = InstallCore.CurrentVersion(), mine = VersionText.Parse(AppInfo.Version);
            WizardPage p = f.Cover(AppInfo.DisplayName + " セットアップへようこそ");
            p.Text(AppInfo.DisplayName + " バージョン " + mine + " をインストールします。");
            p.Text("PowerPoint のスライドを EPS で書き出すアドインと、EPS を見るビューアです。");
            if (cur != null && cur < mine) p.Text("この PC のバージョン " + cur + " を更新します。設定は残ります。");
            else if (cur != null && cur == mine) p.Text("この PC には、同じバージョンが入っています。続けると、インストールし直します。設定は残ります。");
            else if (cur != null) p.Text("この PC には、もっと新しいバージョン " + cur + " が入っています。");
            if (old) p.Text("前の版の SlideEps は、設定を引き継いで、" + AppInfo.DisplayName + " に置き換えます。");
            p.Text("PowerPoint が開いていれば、先に閉じてください。");
            p.Text("続けるには「次へ」を押してください。");
            f.Buttons(CloseRule.Ask, BackText, null, NextText, License, CancelText, f.Close);
        }

        void License()
        {
            WizardPage p = f.Inner("ライセンス", "このソフトのライセンス（使用条件）です。");
            p.Text("GNU AGPL 第 3 版（AGPL-3.0）です。使う・写す・直す・配ることができます。無保証です。"
                + "同梱の Ghostscript（Artifex Software, Inc.）も同じライセンスです。", 0);
            p.Box(license);
            f.Buttons(CloseRule.Ask, BackText, Welcome, NextText, Ready, CancelText, f.Close);
        }

        void Ready()
        {
            WizardPage p = f.Inner("インストールの準備ができました", "内容を確かめて「インストール」を押してください。");
            p.Title("インストール先", 0);
            p.Field(Layout.Root);
            p.Text("必要な空き容量：約 " + (InstallCore.NeededSpace(size) + 1024 * 1024 - 1) / (1024 * 1024) + " MB", 6);
            p.Gap(8);
            if (VcRuntime.Missing().Count == 0) p.Item("あなたのアカウントにだけインストールします。管理者の権限は必要ありません。");
            else
            {
                p.Item("あなたのアカウントにだけインストールします。");
                p.Item("Microsoft の部品（Visual C++ ランタイム）がないので、途中で、それもインストールするかを確認します。そのときだけ、管理者の確認が出ます。");
            }
            p.Item("新しい版が出ると、自動で更新します。止めるときは、PowerPoint の「EPS」タブにある「自動で更新」のチェックを外します。");
            if (old) p.Item("前の版の SlideEps は、設定を引き継いで、" + AppInfo.DisplayName + " に置き換えます。");
            f.Buttons(CloseRule.Ask, BackText, License, "インストール(&I)", Install, CancelText, f.Close);
        }

        void Install()
        {
            f.Work("インストール中", AppInfo.DisplayName + " をインストールしています。しばらくお待ちください。", "準備しています…", true, Program.Install, ex =>
            {
                if (ex == null) { Code = ExitCodes.Ok; Finished(); return; }
                SetupException se = ex as SetupException;
                Code = se == null ? ExitCodes.Failed : se.Code;
                if (Code == ExitCodes.Busy) Busy(ex.Message);
                else if (Code == ExitCodes.NoVcRuntime) AskVcRuntime(ex.Message);
                else Failed(ex);
            });
        }

        void Finished()
        {
            WizardPage p = f.Cover(AppInfo.DisplayName + " セットアップの完了");
            p.Text(AppInfo.DisplayName + " をインストールしました。PowerPoint を開くと、リボンに「EPS」タブが出ます。");
            p.Title("EPS をダブルクリックでビューアに開くには");
            p.Text("EPS ファイルを右クリック →「プログラムから開く」→「別のプログラムを選択」→「" + AppInfo.DisplayName + " ビューア」を選び、「常に使う」を押します。", 3);
            if (restart) p.Text("Microsoft の部品のインストールを終えるために、都合のよいときに Windows を再起動してください。");
            if (old && SlideEpsMigration.NeedsWork()) p.Text("前の版の SlideEps の片付けが残りました。次に PowerPoint を開いたときに、自動でやり直します。");
            string exe = PowerPointPath();
            CheckBox open = exe == null ? null : p.Check("PowerPoint を開く(&P)", true);
            f.Buttons(CloseRule.Free, BackText, null, "完了(&F)", () => { if (open != null && open.Checked) Open(exe); f.Close(); }, CancelText, null);
        }

        // ===== 途中で止まったときのページ =====

        void Busy(string message)
        {
            WizardPage p = f.Inner("インストールを始められません", "次のことを済ませてから「再試行」を押してください。");
            p.Text(message, 4);
            f.Buttons(CloseRule.Ask, BackText, Ready, RetryText, Install, CancelText, f.Close);
        }

        /// <summary>Microsoft の部品がないとき。「はい」のときだけ取りに行き、「いいえ」なら自分で入れるための案内を出す。</summary>
        void AskVcRuntime(string guide)
        {
            WizardPage p = f.Inner("Microsoft の部品が必要です", "Visual C++ ランタイムがないと、EPS に変換できません。");
            p.Text("Microsoft の部品（Visual C++ ランタイム）がありません。Microsoft の公式の場所からダウンロードして、インストールしますか？ 管理者の確認が 1 回出ます。", 0);
            p.Gap(8);
            p.Item("ダウンロードしたファイルは、Microsoft の署名を確かめてから実行します。");
            p.Item("この部品には Microsoft の使用条件があります。「はい」を押すと、使用条件の画面を出さずにインストールします。");
            p.Item("「いいえ」を押すと、自分でインストールするための案内を出します。");
            // 質問のページなので、「戻る」「次へ」の代わりに「はい」「いいえ」を置く。Enter は「はい」、Esc はキャンセル
            f.Buttons(CloseRule.Ask, "いいえ(&N)", () => GuideVcRuntime(guide), "はい(&Y)", InstallVcRuntime, CancelText, f.Close);
        }

        void InstallVcRuntime()
        {
            f.Work("インストール中", "Microsoft の部品（Visual C++ ランタイム）をインストールしています。", "Microsoft からダウンロードして、インストールしています…", true, r => { if (VcRedist.Install()) restart = true; }, ex =>
            {
                if (ex == null) { Install(); return; }
                if (!(ex is SetupException)) Log.Error("Visual C++ ランタイム", ex);
                GuideVcRuntime(ex.Message + "\n\n" + VcRuntime.Guide);
            });
        }

        void GuideVcRuntime(string text)
        {
            WizardPage p = f.Inner("Microsoft の部品が必要です", "インストールしてから「再試行」を押してください。");
            p.Text(text, 4);
            p.Link("Microsoft の公式の場所からダウンロードする（vc_redist.x64.exe）", VcRuntime.Url);
            f.Buttons(CloseRule.Ask, BackText, Ready, RetryText, Install, CancelText, f.Close);
        }

        void Failed(Exception ex)
        {
            SetupException se = ex as SetupException;
            Code = se == null ? ExitCodes.Failed : se.Code;
            WizardPage p = f.Inner("インストールできませんでした", "理由を確かめてください。");
            p.Text(ex.Message, 4);
            p.Text(InstallCore.StateAfterFailure(ex));
            if (restart) p.Text("Microsoft の部品のインストールを終えるために、都合のよいときに Windows を再起動してください。");
            p.Text("記録の場所：", 14);
            p.Field(Log.FilePath);
            f.Buttons(CloseRule.Free, BackText, null, "完了(&F)", f.Close, CancelText, null);
        }

        // ===== PowerPoint =====

        /// <summary>PowerPoint の exe。見つからなければ null（チェックを出さない）。</summary>
        static string PowerPointPath()
        {
            try
            {
                using (RegistryKey h = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (RegistryKey k = h.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE"))
                {
                    string s = k == null ? null : k.GetValue("") as string;
                    s = s == null ? null : s.Trim().Trim('"');
                    return !string.IsNullOrEmpty(s) && Path.IsPathRooted(s) && File.Exists(s) ? s : null;
                }
            }
            catch (Exception ex) { Log.Error("PowerPoint の場所", ex); return null; }
        }

        /// <summary>使う人が自分で開いたときと同じに起動する（スクリプトからの起動の形にすると、アドインが読み込まれない）。</summary>
        static void Open(string exe)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(exe);
                psi.UseShellExecute = true;
                psi.WorkingDirectory = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                using (Process.Start(psi)) { }
            }
            catch (Exception ex) { Log.Error("PowerPoint の起動", ex); }
        }
    }
}
