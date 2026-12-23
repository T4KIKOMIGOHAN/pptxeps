using System;
using System.Collections.Generic;
using System.IO;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>
    /// 前の名前（SlideEps 1.0.1 まで）からの移行。設定を写し、前の登録とフォルダを消す。
    /// 何度実行しても同じ結果になる。途中で失敗したら、次の起動のときに残りをやり直す（NeedsWork が true のまま残る）。
    /// </summary>
    public static class SlideEpsMigration
    {
        public const string ViewerProcess = "SlideEpsViewer", ViewerTitle = "SlideEps ビューア";
        const string Classes = @"Software\Classes";
        const string OldClsid = @"CLSID\{6C1B2E4A-7F3D-4B8E-9A51-2D7E0C93F4A1}";
        const string OldAddIn = @"Software\Microsoft\Office\PowerPoint\Addins\SlideEps.Connect";
        const string OldEpsFile = "SlideEps.EpsFile";
        const string OldSettings = @"Software\SlideEps";
        static readonly string[] SettingNames = { "FrameMode", "MarginMm", "LastFolder", "AfterExport", "ViewerLastFolder", "ViewerShowFrame", "ViewerWindow" };
        static readonly string[] OldKeys = { Classes + "\\" + OldClsid, Classes + @"\Wow6432Node\" + OldClsid, Classes + @"\SlideEps.Connect",
            Classes + "\\" + OldEpsFile, Classes + @"\Applications\SlideEpsViewer.exe" };

        static string[] OldDirs { get { return new[] { Path.Combine(Places.LocalAppData, @"Programs\SlideEps"), Path.Combine(Places.LocalAppData, "SlideEps") }; } }

        public static bool NeedsWork()
        {
            if (RegWriter.Exists(OldAddIn) || RegWriter.Exists(OldSettings)) return true;
            foreach (string k in OldKeys) if (RegWriter.Exists(k)) return true;
            foreach (string d in OldDirs) if (Directory.Exists(d)) return true;
            return false;
        }

        /// <summary>移行する。残りがなければ true。失敗しても誤りは投げない（新しい版はもう使えるので）。</summary>
        public static bool Run()
        {
            try
            {
                if (!NeedsWork()) return true;
                RegWriter r = new RegWriter(new Undo());

                // 設定を写す（新しい側にもうある値は変えない）
                foreach (string n in SettingNames)
                {
                    object v = RegWriter.Get(OldSettings, n);
                    if (v != null && RegWriter.Get(@"Software\" + AppInfo.Id, n) == null) r.Set(@"Software\" + AppInfo.Id, n, v.ToString());
                }
                Fault.Point("migrate-settings");

                // .eps の既定を、SlideEps を入れる前のものに戻す。前の値はアドインのキーに書いてあるので、そのキーを消す前にする
                if (RegWriter.Get(Classes + @"\.eps", "") as string == OldEpsFile)
                {
                    string prev = RegWriter.Get(OldAddIn, "PreviousEpsProgId") as string;
                    // 前の値が SlideEps 自身なら（SlideEps を 2 回入れたときなど）、前の値はなかったのと同じ。
                    // 戻すと、これから消す登録を指したままになる
                    if (string.IsNullOrEmpty(prev) || string.Equals(prev, OldEpsFile, StringComparison.OrdinalIgnoreCase)) r.DeleteValue(Classes + @"\.eps", "");
                    else r.Set(Classes + @"\.eps", "", prev);
                }
                foreach (string ext in InstallCore.Extensions) r.DeleteValue(Classes + "\\" + ext + @"\OpenWithProgids", OldEpsFile);
                Fault.Point("migrate-eps");

                r.DeleteTree(OldAddIn);
                foreach (string k in OldKeys) r.DeleteTree(k);
                Fault.Point("migrate-keys");

                foreach (string d in OldDirs) Files.DeleteTree(d);
                Fault.Point("migrate-dirs");
                r.DeleteTree(OldSettings);
                InstallCore.NotifyShell();
                Log.Write("SlideEps からの移行が終わった");
                return true;
            }
            catch (Exception ex)
            {
                Log.Error("SlideEps からの移行（次の起動でやり直す）", ex);
                return false;
            }
        }
    }
}
