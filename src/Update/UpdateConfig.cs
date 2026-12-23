using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using PptxEps.Core;

namespace PptxEps.Update
{
    /// <summary>自動更新で、どこから取り、どの鍵を信じるか。</summary>
    static class UpdateConfig
    {
        /// <summary>
        /// GitHub の持ち主の名前（https://github.com/持ち主/pptxeps）。公開するときに、ここだけを書き換える。
        /// 空のうちは、更新の確認をしない（決まっていない名前の場所へ取りに行かないように）。
        /// </summary>
        public const string Owner = "T4KIKOMIGOHAN";

#if TEST_UPDATE
        // 試験用の組み立て（build.ps1 -TestUpdate）だけ：この PC の中の試験サーバーから取る
        static string Base
        {
            get
            {
                string u = Environment.GetEnvironmentVariable("PPTXEPS_TEST_URL") ?? "";
                return u.StartsWith("http://127.0.0.1:", StringComparison.Ordinal) ? u : "";
            }
        }
        public static bool Ready { get { return Base.Length > 0 && Keys().Count > 0; } }
        public const string Scheme = "http";
        public static string InfoUrl { get { return Base + "latest/update.txt"; } }
        public static string ZipUrl(string version) { return Base + "v" + version + "/" + ZipName(version); }
        public static int DelayMs { get { int d; return int.TryParse(Environment.GetEnvironmentVariable("PPTXEPS_TEST_DELAY"), out d) ? d : 0; } }
#else
        const string Base = "https://github.com/" + Owner + "/" + AppInfo.Id + "/releases/";
        public static bool Ready { get { return Owner.Length > 0 && Keys().Count > 0; } }
        public const string Scheme = "https";
        public static string InfoUrl { get { return Base + "latest/download/update.txt"; } }
        /// <summary>zip の場所は、更新の情報に書かせず、版からここで組み立てる。</summary>
        public static string ZipUrl(string version) { return Base + "download/v" + version + "/" + ZipName(version); }
        /// <summary>PowerPoint の起動の邪魔をしないように、少し待ってから始める。</summary>
        public const int DelayMs = 60000;
#endif
        public static string ZipName(string version) { return AppInfo.Id + "-" + version + ".zip"; }

        /// <summary>信じる公開鍵（keys フォルダの *.pub.xml が、組み立てのときに入る。ふだん用と予備）。</summary>
        public static List<string> Keys()
        {
            List<string> keys = new List<string>();
            Assembly a = Assembly.GetExecutingAssembly();
            foreach (string n in a.GetManifestResourceNames())
            {
                if (!n.EndsWith(".pub.xml", StringComparison.Ordinal)) continue;
                using (StreamReader r = new StreamReader(a.GetManifestResourceStream(n))) keys.Add(r.ReadToEnd());
            }
            return keys;
        }
    }
}
