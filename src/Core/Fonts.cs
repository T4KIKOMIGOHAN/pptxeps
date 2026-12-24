using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace PptxEps.Core
{
    /// <summary>
    /// PowerPoint の PDF には、Times New Roman と Arial の英数字だけは、書体が埋め込まれず、名前しか入らない
    /// （どの PC にもあるとみなすため。2026-12-24 に確かめた。ほかの書体は埋め込まれる）。
    /// そのままだと Ghostscript は、自分の持つ似た書体（Nimbus）で描くので、字の形が画面と少し違う。
    /// そこで、名前と、この PC にある書体のファイルの対応を Ghostscript に渡す。
    /// </summary>
    public static class FontMap
    {
        const string FileName = "fontmap";
        internal const string Include = "-I."; // 作業フォルダの中の対応表を読ませる
        // 2 つ目は、Ghostscript がもともと持つ対応表。これがないと、ほかの名前の書体を描けない。
        // 1 つ目の中から「(Fontmap.GS) .runlibfile」で読ませる書き方は使わない（10.08.1 では、文字が黙って抜けた。2026-12-24 に確かめた）
        internal const string Use = "-sFONTMAP=" + FileName + ";Fontmap.GS";

        static readonly string[] Names =
        {
            "TimesNewRomanPSMT", "times.ttf", "TimesNewRomanPS-BoldMT", "timesbd.ttf",
            "TimesNewRomanPS-ItalicMT", "timesi.ttf", "TimesNewRomanPS-BoldItalicMT", "timesbi.ttf",
            "ArialMT", "arial.ttf", "Arial-BoldMT", "arialbd.ttf",
            "Arial-ItalicMT", "ariali.ttf", "Arial-BoldItalicMT", "arialbi.ttf"
        };

        static readonly string Folder = Environment.GetFolderPath(Environment.SpecialFolder.Fonts).Replace('\\', '/').TrimEnd('/') + "/";

        /// <summary>-dSAFER のままで、上の書体のファイルだけを読めるようにする。</summary>
        internal static string Permit
        {
            get
            {
                StringBuilder sb = new StringBuilder("--permit-file-read=");
                for (int i = 1; i < Names.Length; i += 2) { if (i > 1) sb.Append(';'); sb.Append(Folder).Append(Names[i]); }
                return sb.ToString();
            }
        }

        /// <summary>対応表の中身。folder にないファイルは書かない（そのときは、今までどおり似た書体になる）。</summary>
        internal static string Text(string folder)
        {
            StringBuilder sb = new StringBuilder("% pptXeps\n");
            foreach (char c in folder) if (c < ' ' || c > '~' || c == '(' || c == ')' || c == '\\') return sb.ToString();
            for (int i = 0; i < Names.Length; i += 2)
                if (File.Exists(folder + Names[i + 1])) sb.Append('/').Append(Names[i]).Append(" (").Append(folder).Append(Names[i + 1]).Append(") ;\n");
            return sb.ToString();
        }

        internal static void Write(string dir)
        {
            File.WriteAllText(Path.Combine(dir, FileName), Text(Folder), Encoding.ASCII);
        }
    }

    /// <summary>書体が、PowerPoint の PDF で画面どおりにならないものかを、Windows に聞いて調べる。</summary>
    public static class FontCheck
    {
        /// <summary>
        /// 太さを変えられる書体（可変フォント）で、選んだ太さが、ファイルのもとの太さと違うか。
        /// PowerPoint は、こういう書体を、いつももとの太さで PDF に入れる（Noto Sans JP では、標準も太字も、いちばん細い字になる。2026-12-24 に確かめた）。
        /// </summary>
        public static bool WeightIsLost(string face, bool bold)
        {
            return With(face, bold, false, dc =>
            {
                double normal;
                byte[] fvar = Table(dc, "fvar");
                if (fvar == null || !TryDefaultWeight(fvar, out normal)) return false;
                byte[] tm = new byte[60]; // TEXTMETRICW。太さは 7 つ目の数
                return GetTextMetricsW(dc, tm) && Math.Abs(BitConverter.ToInt32(tm, 28) - normal) >= 50;
            });
        }

        /// <summary>PDF への埋め込みが許されていない書体か（OS/2 表の fsType）。</summary>
        public static bool IsRestricted(string face)
        {
            return With(face, false, false, dc => { byte[] os2 = Table(dc, "OS/2"); return os2 != null && os2.Length >= 10 && IsRestrictedType(os2[8] << 8 | os2[9]); });
        }

        /// <summary>下の 4 ビットが 2 だけなら「埋め込み禁止」。ほかの印もあれば、ゆるいほうに従う決まり。</summary>
        internal static bool IsRestrictedType(int fsType) { return (fsType & 0xF) == 2; }

        /// <summary>fvar 表から、太さ（wght）のもとの値を読む。</summary>
        internal static bool TryDefaultWeight(byte[] t, out double weight)
        {
            weight = 0;
            if (t == null || t.Length < 16) return false;
            int start = U16(t, 4), count = U16(t, 8), size = U16(t, 10);
            if (size < 20) return false;
            for (int i = 0; i < count; i++)
            {
                int p = start + i * size;
                if (p + 20 > t.Length) return false;
                if (t[p] == 'w' && t[p + 1] == 'g' && t[p + 2] == 'h' && t[p + 3] == 't') { weight = U16(t, p + 8) + U16(t, p + 10) / 65536.0; return true; }
            }
            return false;
        }

        static int U16(byte[] b, int i) { return b[i] << 8 | b[i + 1]; }

        static bool With(string face, bool bold, bool ifFailed, Func<IntPtr, bool> f)
        {
            if (string.IsNullOrEmpty(face) || face.Length > 31) return ifFailed;
            IntPtr dc = CreateCompatibleDC(IntPtr.Zero);
            if (dc == IntPtr.Zero) return ifFailed;
            IntPtr font = CreateFontW(-100, 0, 0, 0, bold ? 700 : 400, 0, 0, 0, 1 /* DEFAULT_CHARSET */, 0, 0, 0, 0, face);
            try
            {
                if (font == IntPtr.Zero) return ifFailed;
                IntPtr old = SelectObject(dc, font);
                try { return f(dc); }
                finally { SelectObject(dc, old); }
            }
            finally
            {
                if (font != IntPtr.Zero) DeleteObject(font);
                DeleteDC(dc);
            }
        }

        static byte[] Table(IntPtr dc, string tag)
        {
            uint t = (uint)(tag[0] | tag[1] << 8 | tag[2] << 16 | tag[3] << 24);
            uint n = GetFontData(dc, t, 0, null, 0);
            if (n == 0 || n > 1024 * 1024) return null; // ない（0xFFFFFFFF）か、大きすぎる
            byte[] b = new byte[n];
            return GetFontData(dc, t, 0, b, n) == n ? b : null;
        }

        [DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr dc);
        [DllImport("gdi32.dll")] static extern bool DeleteDC(IntPtr dc);
        [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr o);
        [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
        static extern IntPtr CreateFontW(int h, int w, int esc, int ori, int weight, uint it, uint ul, uint so, uint cs, uint op, uint cp, uint q, uint pf, string face);
        [DllImport("gdi32.dll")] static extern uint GetFontData(IntPtr dc, uint table, uint offset, byte[] buf, uint n);
        [DllImport("gdi32.dll")] static extern bool GetTextMetricsW(IntPtr dc, byte[] tm);
    }
}