using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using PptxEps.Core;
using PptxEps.Setup;

namespace PptxEps.Launcher
{
    /// <summary>
    /// 関連付けとスタートメニューから呼ばれる、小さな起動役。今の版のビューアを、同じ引数で開いてすぐ終わる。
    /// これがあるので、更新で版のフォルダが変わっても、関連付けを書き直さずに済む。
    /// </summary>
    static class Launcher
    {
        [STAThread]
        static int Main(string[] args)
        {
            args = SafeStart.FullPaths(args); // 作業フォルダを変える前に
            SafeStart.Begin(true);
            Log.Component = "launcher";
            try
            {
                string dir = InstallCore.CurrentDir();
                string exe = dir == null ? null : Path.Combine(dir, Registered.ViewerExe);
                if (exe == null || !File.Exists(exe)) throw new FileNotFoundException("ビューアが見つかりません。" + AppInfo.DisplayName + " を入れ直してください。");
                StringBuilder a = new StringBuilder();
                foreach (string s in args) { if (a.Length > 0) a.Append(' '); a.Append(Ghostscript.QuoteArg(s)); }
                ProcessStartInfo psi = new ProcessStartInfo(exe, a.ToString());
                psi.UseShellExecute = false;
                psi.WorkingDirectory = Environment.SystemDirectory;
                using (Process p = Process.Start(psi))
                {
                    if (Places.Testing && Environment.GetEnvironmentVariable("PPTXEPS_TEST_WAIT") == "1") { p.WaitForExit(); return p.ExitCode; }
                }
                return 0;
            }
            catch (Exception ex)
            {
                Log.Error("起動役", ex);
                if (Places.Redirected) return 1;
                MessageBox.Show(ex.Message, AppInfo.DisplayName + " ビューア", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return 1;
            }
        }
    }
}
