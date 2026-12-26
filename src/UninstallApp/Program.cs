using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>
    /// pptXepsUninstall.exe。自分のいるフォルダも消すので、まず自分を一時フォルダに写し、写したほうが本当の仕事をする。
    /// 引数 /quiet：画面を出さない（終わるまで待ち、結果を終了コードで返す。ExitCodes を参照）。/removedata：/quiet のとき、設定と記録も消す。
    /// </summary>
    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            SafeStart.Begin(true);
            Log.Component = "uninstall";
            bool quiet = Array.IndexOf(args, "/quiet") >= 0;
            try
            {
                List<string> a = Cli.Init(args);
                string stage2 = a.Find(x => x.StartsWith("/stage2:", StringComparison.Ordinal));
                if (stage2 == null) return StartCopy(a, quiet);
                try
                {
                    WaitForExit(stage2.Substring(8));
                    if (quiet) { Remove(a.Contains("/removedata")); return ExitCodes.Ok; }
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    using (WizardForm f = new WizardForm(AppInfo.DisplayName + " アンインストール"))
                    {
                        int code = ExitCodes.Cancelled;
                        Start(f, c => code = c);
                        Application.Run(f);
                        return code;
                    }
                }
                finally { DeleteSelfLater(); }
            }
            catch (Exception ex)
            {
                Log.Error("Uninstall", ex);
                if (!quiet) MessageBox.Show(ex.Message, AppInfo.DisplayName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                SetupException se = ex as SetupException;
                return se == null ? ExitCodes.Failed : se.Code;
            }
        }

        /// <summary>自分を写して動かす。wait なら、写したほうの結果を返す（写したほうは、こちらが終わるのを待たない。/stage2:0 がその印）。</summary>
        static int StartCopy(List<string> args, bool wait)
        {
            TempDir t = new TempDir("setup"); // 消すのは、写したほうが終わってから
            string self = Assembly.GetExecutingAssembly().Location, copy = t.File(Path.GetFileName(self));
            File.Copy(self, copy);
            string rest = "";
            foreach (string s in args) rest += " " + Ghostscript.QuoteArg(s);
            ProcessStartInfo psi = new ProcessStartInfo(copy, "/stage2:" + (wait ? 0 : Process.GetCurrentProcess().Id) + rest);
            psi.UseShellExecute = false;
            psi.WorkingDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Windows); // 消すフォルダを、作業フォルダとしてつかまないように
            using (Process p = Process.Start(psi))
            {
                if (!wait) return ExitCodes.Ok;
                p.WaitForExit();
                return p.ExitCode;
            }
        }

        static void WaitForExit(string pid)
        {
            int id;
            if (!int.TryParse(pid, out id) || id == 0) return;
            try { using (Process p = Process.GetProcessById(id)) p.WaitForExit(10000); } catch (Exception) { } // もう終わっている
        }

        const string FinishText = "完了(&F)", CancelText = "キャンセル";

        static void Start(WizardForm f, Action<int> result)
        {
            WizardPage p = f.Inner(AppInfo.DisplayName + " をアンインストールします", "PowerPoint の「EPS」タブと、EPS ビューアを、この PC から削除します。");
            p.Text("これまでに書き出した EPS ファイルは、そのまま残ります。", 4);
            p.Text("PowerPoint を開いているときは、先に保存して閉じてください。");
            CheckBox data = p.Check("設定と記録も消す(&D)", false, 18);
            f.Buttons(CloseRule.Free, null, null, "アンインストール(&U)", () => Work(f, data.Checked, result), CancelText, f.Close);
        }

        static void Work(WizardForm f, bool data, Action<int> result)
        {
            f.Work("アンインストール中", AppInfo.DisplayName + " をアンインストールしています。しばらくお待ちください。", "削除しています…", false, r => Remove(data), ex =>
            {
                SetupException se = ex as SetupException;
                result(ex == null ? ExitCodes.Ok : se == null ? ExitCodes.Failed : se.Code);
                if (ex == null)
                {
                    WizardPage p = f.Inner("アンインストールが完了しました", AppInfo.DisplayName + " を、この PC から削除しました。");
                    p.Text(data ? "設定と記録も消しました。" : "設定と記録は残してあります。もう一度インストールすると、同じ設定で使えます。", 4);
                    f.Buttons(CloseRule.Free, null, null, FinishText, f.Close, null, null);
                }
                else if (se != null && se.Code == ExitCodes.Busy)
                {
                    f.Inner("アンインストールを始められません", "次のことを済ませてから「再試行」を押してください。").Text(ex.Message, 4);
                    f.Buttons(CloseRule.Free, null, null, "再試行(&R)", () => Work(f, data, result), CancelText, f.Close);
                }
                else
                {
                    f.Inner("アンインストールできませんでした", "一部が残っています。").Text(ex.Message, 4);
                    f.Buttons(CloseRule.Free, null, null, FinishText, f.Close, null, null);
                }
            });
        }

        static void Remove(bool data)
        {
            Action busy = () =>
            {
                List<string> open = InstallCore.BusyApps();
                if (open.Count > 0) throw new SetupException(ExitCodes.Busy, string.Join(" と ", open.ToArray()) + " が開いています。\n保存して、すべて閉じてから「再試行」を押してください。");
            };
            busy();
            using (Gate.StopUpdater())
            using (Gate g = Gate.TryEnter(Gate.SetupName, 30000))
            {
                if (g == null) throw new SetupException(ExitCodes.Busy, "インストールか更新が動いています。終わってから、もう一度試してください。");
                busy();
                List<string> left = InstallCore.Uninstall(data, OwnTempDir());
                if (left.Count > 0) throw new SetupException(ExitCodes.Failed, "次のものを消せませんでした。"
                    + (File.Exists(Layout.Uninstaller) ? "Windows を再起動してから、もう一度「アプリ」の一覧からアンインストールしてください。" : "手で消してください。") + "\n\n" + string.Join("\n", left.ToArray()));
            }
        }

        /// <summary>自分（写し）のいる一時フォルダ。写しでなければ null。</summary>
        static string OwnTempDir()
        {
            string dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            return Path.GetFileName(dir).StartsWith("setup-", StringComparison.Ordinal) ? dir : null;
        }

        /// <summary>自分（一時フォルダの写し）を、終わったあとで消してもらう。動いている間は、自分では消せない。</summary>
        static void DeleteSelfLater()
        {
            try
            {
                string dir = OwnTempDir();
                if (dir == null) return;
                // パスは環境変数で渡す（パスの中の記号が、コマンドとして読まれないように）
                ProcessStartInfo psi = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "cmd.exe"),
                    "/d /c \"for /l %i in (1,1,30) do @if exist \"%PPTXEPS_DEL%\" (rd /s /q \"%PPTXEPS_DEL%\" 2>nul & ping -n 2 127.0.0.1 >nul) & rd \"%PPTXEPS_DEL1%\" 2>nul & rd \"%PPTXEPS_DEL2%\" 2>nul\"");
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.WorkingDirectory = Environment.SystemDirectory;
                psi.EnvironmentVariables["PPTXEPS_DEL"] = dir;
                psi.EnvironmentVariables["PPTXEPS_DEL1"] = Path.GetDirectoryName(dir);               // tmp（空のときだけ消える）
                psi.EnvironmentVariables["PPTXEPS_DEL2"] = Path.GetDirectoryName(Path.GetDirectoryName(dir)); // データのフォルダ（同じ）
                using (Process.Start(psi)) { }
            }
            catch (Exception ex) { Log.Error("DeleteSelfLater", ex); }
        }
    }
}
