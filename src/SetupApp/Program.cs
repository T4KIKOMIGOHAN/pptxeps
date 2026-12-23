using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>
    /// pptXeps-Setup-版.exe。中に入っている配布物（payload.zip）を、今の利用者のフォルダに入れる。管理者の権限は使わない。
    /// 引数 /quiet：画面を出さない。Microsoft の部品がなくても、取りに行かずに終わる（結果は終了コード。ExitCodes を参照）。
    /// </summary>
    static class Program
    {
        /// <summary>Microsoft の部品を入れて、Windows の再起動が要ると言われたか。</summary>
        static bool restart;

        [STAThread]
        static int Main(string[] args)
        {
            SafeStart.Begin(true);
            Log.Component = "setup";
            bool quiet = Array.IndexOf(args, "/quiet") >= 0;
            try
            {
                Cli.Init(args);
                if (quiet) { Install(); return ExitCodes.Ok; }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                using (StepForm f = new StepForm(AppInfo.DisplayName + " " + AppInfo.Version + " を入れる"))
                {
                    int code = ExitCodes.Cancelled;
                    Start(f, c => code = c);
                    Application.Run(f);
                    return code;
                }
            }
            catch (Exception ex)
            {
                Log.Error("Setup", ex);
                if (!quiet) MessageBox.Show(ex.Message, AppInfo.DisplayName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                else Console.Error.WriteLine(ex.Message + "\n" + InstallCore.StateAfterFailure(ex));
                SetupException se = ex as SetupException;
                return se == null ? ExitCodes.Failed : se.Code;
            }
        }

        static void Start(StepForm f, Action<int> result)
        {
            bool old = SlideEpsMigration.NeedsWork();
            Version cur = InstallCore.CurrentVersion();
            f.Page(cur == null ? AppInfo.DisplayName + " を入れます" : AppInfo.DisplayName + " を入れ直します",
                "PowerPoint のスライドを EPS で書き出すアドインと、EPS を見るビューアです。\n\n"
                + "・この PC の、あなたのアカウントにだけ入ります（管理者の権限は要りません）。\n"
                + "・新しい版が出ると、自動で更新します（リボンの「EPS」タブで止められます）。\n"
                + (old ? "・前の版の SlideEps は、設定を引き継いで、pptXeps に置き換えます。\n" : "")
                + "\nPowerPoint を開いていたら、先に保存して閉じてください。",
                "入れる", () => Work(f, old, result), "やめる", f.Close);
        }

        static void Work(StepForm f, bool old, Action<int> result)
        {
            f.Work("入れています…", Install, ex =>
            {
                if (ex == null)
                {
                    result(ExitCodes.Ok);
                    f.Page("入りました", "PowerPoint を開くと、リボンに「EPS」タブが出ます。\n\n"
                        + "EPS ファイルをダブルクリックでビューアに開くには、EPS ファイルを右クリック →「プログラムから開く」→「別のプログラムを選択」→"
                        + "「" + AppInfo.DisplayName + " ビューア」を選び、「常に使う」を押してください。"
                        + RestartNote() + (old && SlideEpsMigration.NeedsWork() ? "\n\n前の版の SlideEps の片付けが残りました。次に PowerPoint を開いたときに、自動でやり直します。" : ""),
                        "閉じる", f.Close, null, null);
                    return;
                }
                SetupException se = ex as SetupException;
                int code = se == null ? ExitCodes.Failed : se.Code;
                result(code);
                if (code == ExitCodes.Busy) f.Page("先に閉じてください", ex.Message, "再試行", () => Work(f, old, result), "中止", f.Close);
                else if (code == ExitCodes.NoVcRuntime) AskVcRuntime(f, old, ex.Message, result);
                else f.Page("入れられませんでした", ex.Message + "\n\n" + InstallCore.StateAfterFailure(ex) + "\n記録: " + Log.FilePath + RestartNote(), null, null, "閉じる", f.Close);
            });
        }

        static string RestartNote() { return restart ? "\n\nMicrosoft の部品を入れ終えるために、都合のよいときに Windows を再起動してください。" : ""; }

        /// <summary>Microsoft の部品がないとき。「はい」のときだけ取りに行き、「いいえ」なら自分で入れるための案内を出す。</summary>
        static void AskVcRuntime(StepForm f, bool old, string guide, Action<int> result)
        {
            f.Page("先に入れるものがあります",
                "Microsoft の部品（Visual C++ ランタイム）が入っていません。Microsoft の公式の場所から取って入れますか？ 管理者の確認が 1 回出ます。\n\n"
                + "取ったファイルは、Microsoft の署名を確かめてから実行します。\n"
                + "この部品には Microsoft の使用条件があります。「はい」を押すと、使用条件の画面を出さずに入れます。\n「いいえ」を押すと、自分で入れるための案内を出します。",
                "はい", () => f.Work("Microsoft の部品を入れています…", () => { if (VcRedist.Install()) restart = true; }, ex =>
                {
                    if (ex == null) { Work(f, old, result); return; }
                    if (!(ex is SetupException)) Log.Error("Visual C++ ランタイム", ex);
                    GuideVcRuntime(f, old, ex.Message + "\n\n" + VcRuntime.Guide, result);
                }),
                "いいえ", () => GuideVcRuntime(f, old, guide, result));
        }

        static void GuideVcRuntime(StepForm f, bool old, string text, Action<int> result)
        {
            f.Page("先に入れるものがあります", text, "再試行", () => Work(f, old, result), "中止", f.Close);
            f.ShowLink("Microsoft の公式の場所から取る（vc_redist.x64.exe）", VcRuntime.Url);
        }

        static void Install()
        {
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("payload.zip"))
            using (Payload p = new Payload(s))
            {
                InstallCore.CheckRequirements(p.TotalSize);
                CheckBusy();
                using (Gate.StopUpdater())
                using (Gate g = Gate.TryEnter(Gate.SetupName, 30000))
                {
                    if (g == null) throw new SetupException(ExitCodes.Busy, "別の " + AppInfo.DisplayName + " のインストールか更新が動いています。終わってから、もう一度試してください。");
                    CheckBusy();
                    Version cur = InstallCore.CurrentVersion(), mine = VersionText.Parse(p.Manifest.Version);
                    if (cur != null && cur > mine && File.Exists(Path.Combine(InstallCore.CurrentDir(), Registered.AddInDll)))
                        throw new SetupException(ExitCodes.NewerInstalled, "もっと新しい版（" + cur + "）が入っています。この版（" + mine + "）に戻すときは、先に Windows の「設定」→「アプリ」で " + AppInfo.DisplayName + " を外してください。");
                    InstallCore.Install(p, false);
                    SlideEpsMigration.Run(); // 失敗しても、新しい版は使える。次の起動でやり直す
                }
            }
        }

        static void CheckBusy()
        {
            List<string> open = InstallCore.BusyApps();
            if (open.Count > 0) throw new SetupException(ExitCodes.Busy, string.Join(" と ", open.ToArray()) + " が開いています。\n保存して、すべて閉じてから「再試行」を押してください。");
        }
    }
}
