using System;
using System.IO;
using System.Runtime.InteropServices;

namespace PptxEps.Core
{
    /// <summary>
    /// exe の Main のいちばん最初に呼ぶ守り。
    /// 渡された .eps のあるフォルダや、Setup を落としたフォルダに、だれかが DLL を置いていても、それを読み込まないようにする。
    /// 作業フォルダにしたままだと、開いている間そのフォルダを消せなくなるのも防ぐ。
    /// </summary>
    public static class SafeStart
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        static extern bool SetDllDirectoryW(string path);
        [DllImport("kernel32.dll")]
        static extern bool SetDefaultDllDirectories(uint flags);
        const uint System32Only = 0x800; // LOAD_LIBRARY_SEARCH_SYSTEM32

        /// <summary>
        /// system32Only：場所を書かずに読む DLL を、System32 からだけ探す。
        /// ビューアでは使わない（WPF が読む部品の探し方まで変わるため）。
        /// </summary>
        public static void Begin(bool system32Only)
        {
            try
            {
                SetDllDirectoryW(""); // 作業フォルダを、DLL を探す場所から外す
                if (system32Only) SetDefaultDllDirectories(System32Only);
            }
            catch (EntryPointNotFoundException) { } // 古い Windows にはない
            LeaveFolder();
        }

        /// <summary>作業フォルダを、だれでも書ける所から、Windows のフォルダに移す。</summary>
        public static void LeaveFolder()
        {
            try { Environment.CurrentDirectory = Environment.SystemDirectory; } catch (Exception) { }
        }

        /// <summary>ビューアの引数の中のファイル名を、今の作業フォルダからの絶対パスに直す。直せない形なら、そのまま。</summary>
        public static string[] FullPaths(string[] args)
        {
            string[] r = (string[])args.Clone();
            if (r.Length > 0 && r[0] == "--snapshot") { Fix(r, 1); Fix(r, 2); }
            else Fix(r, Array.FindIndex(r, a => !a.StartsWith("--", StringComparison.Ordinal)));
            return r;
        }

        static void Fix(string[] a, int i)
        {
            if (i < 0 || i >= a.Length || a[i].Length == 0) return;
            // 「\\?\」の付いた形は、.NET の古いパスの扱い（ビューアはこちら）では開けないので、ふつうの形に直す
            if (a[i].StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) a[i] = @"\\" + a[i].Substring(8);
            else if (a[i].StartsWith(@"\\?\", StringComparison.Ordinal) && a[i].Length > 6 && a[i][5] == ':') a[i] = a[i].Substring(4);
            try { a[i] = Path.GetFullPath(a[i]); } catch (Exception) { }
        }
    }
}
