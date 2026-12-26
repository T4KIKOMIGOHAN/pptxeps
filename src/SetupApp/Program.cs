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
        [STAThread]
        static int Main(string[] args)
        {
            SafeStart.Begin(true);
            Log.Component = "setup";
            bool quiet = Array.IndexOf(args, "/quiet") >= 0;
            try
            {
                Cli.Init(args);
                if (quiet) { Install((v, s) => { }); return ExitCodes.Ok; }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                using (WizardForm f = new WizardForm(AppInfo.DisplayName + " " + AppInfo.Version + " セットアップ"))
                {
                    Pages pages = new Pages(f);
                    Application.Run(f);
                    return pages.Code;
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

        internal static Payload OpenPayload() { return new Payload(Assembly.GetExecutingAssembly().GetManifestResourceStream("payload.zip")); }

        /// <summary>入れる（画面のスレッドでも、裏のスレッドでもよい）。progress は InstallCore.Install を参照。</summary>
        internal static void Install(Action<double, string> progress)
        {
            using (Payload p = OpenPayload())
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
                        throw new SetupException(ExitCodes.NewerInstalled, "もっと新しい版（" + cur + "）が入っています。この版（" + mine + "）に戻すときは、先に Windows の「設定」→「アプリ」で " + AppInfo.DisplayName + " をアンインストールしてください。");
                    InstallCore.Install(p, false, progress);
                    progress(0.97, "仕上げています…");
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
