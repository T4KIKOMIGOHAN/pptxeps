using System;
using System.Collections.Generic;
using System.IO;

namespace PptxEps.Core
{
    /// <summary>
    /// Ghostscript が使う Microsoft の部品（Visual C++ 再頒布可能パッケージ）が、この PC にあるかを調べる。
    /// 多くの PC には、ほかのソフトと一緒にもう入っている。再配布の条件があるので、こちらでは配らない。
    /// </summary>
    public static class VcRuntime
    {
        /// <summary>Microsoft の公式の、変わらない入手先。案内に出すほか、Setup が（聞いたうえで）取りに行くのもここだけ。</summary>
        public const string Url = "https://aka.ms/vs/17/release/vc_redist.x64.exe";
        public const string Guide = "Microsoft の「Visual C++ 再頒布可能パッケージ（x64）」が、この PC に入っていません。\n"
            + "Microsoft の公式の場所 " + Url + " から取って入れてから、もう一度試してください。";

        static readonly string[] Files = { "vcruntime140.dll", "vcruntime140_1.dll", "msvcp140.dll" };

        /// <summary>足りない部品の名前（そろっていれば空）。</summary>
        public static List<string> Missing()
        {
            if (Places.Testing && Environment.GetEnvironmentVariable("PPTXEPS_TEST_NOVC") == "1") return new List<string>(Files);
            // 32 ビットのプロセス（32 ビット版の PowerPoint）から見る System32 は、32 ビット用のフォルダにすり替わる
            string win = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            bool wow = !Environment.Is64BitProcess && Environment.Is64BitOperatingSystem;
            return MissingIn(Path.Combine(win, wow ? "Sysnative" : "System32"));
        }

        internal static List<string> MissingIn(string dir)
        {
            List<string> m = new List<string>();
            foreach (string f in Files) if (!File.Exists(Path.Combine(dir, f))) m.Add(f);
            return m;
        }
    }
}
