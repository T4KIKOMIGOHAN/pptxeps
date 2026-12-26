using System;
using System.IO;
using System.Text.RegularExpressions;

namespace PptxEps.Core
{
    /// <summary>
    /// 書き込む場所（%LOCALAPPDATA% と HKCU）の入口。ファイルもレジストリも、必ずここを通して場所を決める。
    /// 試験のときだけ（環境変数 PPTXEPS_TEST=1）、両方をまとめて別の場所に替えられる。
    /// 片方だけ替えることはできない（試験のつもりで、本物の環境に書いてしまうのを防ぐため）。
    /// </summary>
    public static class Places
    {
        public const string TestVar = "PPTXEPS_TEST", RootVar = "PPTXEPS_TEST_ROOT", RegVar = "PPTXEPS_TEST_REG";

        // 試験用のレジストリの根は、この形だけ（ほかのソフトのキーを根にしてしまうのを防ぐ）
        static readonly Regex TestReg = new Regex(@"^Software\\pptxeps-test\\[A-Za-z0-9_-]+$", RegexOptions.CultureInvariant);

        /// <summary>試験用の入口を使えるようにして起動されたか。</summary>
        public static readonly bool Testing = Environment.GetEnvironmentVariable(TestVar) == "1";

        static string Var(string name) { return Testing ? Environment.GetEnvironmentVariable(name) : null; }

        /// <summary>場所を試験用に替えてあるか。</summary>
        public static bool Redirected
        {
            get
            {
                string root = Var(RootVar), reg = Var(RegVar);
                if (string.IsNullOrEmpty(root) && string.IsNullOrEmpty(reg)) return false;
                if (string.IsNullOrEmpty(root) || string.IsNullOrEmpty(reg) || !Path.IsPathRooted(root) || !TestReg.IsMatch(reg))
                    throw new InvalidOperationException("試験用の場所の指定がおかしい（" + RootVar + " と " + RegVar + "）");
                return true;
            }
        }

        /// <summary>試験用の場所に替える（このプロセスと、ここから起動するプロセス）。PPTXEPS_TEST=1 のときだけ使える。</summary>
        public static void Redirect(string root, string reg)
        {
            if (!Testing) throw new InvalidOperationException("試験用の場所は、環境変数 " + TestVar + "=1 のときだけ使えます");
            Environment.SetEnvironmentVariable(RootVar, Path.GetFullPath(root));
            Environment.SetEnvironmentVariable(RegVar, reg);
            if (!Redirected) throw new InvalidOperationException("試験用の場所が空です");
        }

        /// <summary>%LOCALAPPDATA%</summary>
        public static string LocalAppData
        {
            get
            {
                string d = Redirected ? Var(RootVar) : Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                // フォルダがないと空が返る。そのままつなぐと、今の作業フォルダの中に作ってしまう
                if (string.IsNullOrEmpty(d)) throw new IOException("利用者のデータのフォルダ（%LOCALAPPDATA%）が見つかりません。");
                return d;
            }
        }

        /// <summary>HKCU の下のキーの名前（path は Software\… の形）。</summary>
        public static string Reg(string path)
        {
            return Redirected ? Var(RegVar) + "\\" + path : path;
        }
    }
}