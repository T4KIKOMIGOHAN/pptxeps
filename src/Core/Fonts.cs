using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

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

        // Windows は、入っていない Helvetica を Arial で描く。PDF には、中身を入れずに Helvetica という名前だけが入る（2026-12-26 に確かめた）
        static readonly string[] Helvetica =
        {
            "Helvetica,BoldItalic", "Arial-BoldItalicMT", "Helvetica,Italic", "Arial-ItalicMT", "Helvetica,Bold", "Arial-BoldMT", "Helvetica", "ArialMT"
        };

        /// <summary>
        /// 中身の入っていない Helvetica を、画面と同じ Arial の名前にする（長さは変えない。変えるものがなければ、同じ配列を返す）。
        /// Helvetica という名前は、上の対応表に書いても、Ghostscript が自分の持つ似た書体（Nimbus Sans）を先に使うため。
        /// 中身が入っていれば、名前の前に「BCDEEE+」が付くので、当たらない。
        /// </summary>
        public static byte[] RenameHelvetica(byte[] pdf)
        {
            byte[] result = null;
            foreach (string key in new[] { "/BaseFont/", "/FontName/" })
                for (int i = PdfStencil.Find(pdf, key + "Helvetica", 0); i >= 0; i = PdfStencil.Find(pdf, key + "Helvetica", i + 1))
                    for (int k = 0; k < Helvetica.Length; k += 2)
                    {
                        string from = key + Helvetica[k];
                        int end = i + from.Length;
                        if (PdfStencil.Find(pdf, from, i, Math.Min(pdf.Length, end)) != i || end >= pdf.Length) continue;
                        if ("/> \r\n[<(".IndexOf((char)pdf[end]) < 0) continue; // 「Helvetica-Light」などの続き
                        if (result == null) result = (byte[])pdf.Clone();
                        PdfStencil.Put(result, i + key.Length, Helvetica[k + 1].PadRight(Helvetica[k].Length));
                        break;
                    }
            return result ?? pdf;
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

        /// <summary>
        /// この PC にある書体か。ない書体は、PowerPoint が黙って別の書体で描く。
        /// 「見つからない」と言い切れるときだけ false にする（あるのに注意を出しても、利用者には直しようがないため）。
        /// </summary>
        public static bool IsInstalled(string face)
        {
            if (string.IsNullOrEmpty(face)) return true;
            if (face[0] == '@') face = face.Substring(1); // 縦書き用の名前
            if (face.Length == 0 || face[0] == '+') return true; // 「+mn-ea」などは、テーマの書体を指す印
            // 前の Windows での名前「UD デジタル 教科書体 N-R」は、もう Windows にはないが、PowerPoint は今の「…N」で描く（2026-12-26 に確かめた）
            if (face.StartsWith("UD デジタル 教科書体 ", StringComparison.Ordinal) && (face.EndsWith("-R", StringComparison.Ordinal) || face.EndsWith("-B", StringComparison.Ordinal)))
                face = face.Substring(0, face.Length - 2);
            try { return InGdi(face) || InDirectWrite(face) || InCloudFonts(face); }
            catch (Exception ex) { Log.Write("書体の有無を調べられませんでした: " + ex.GetType().Name + ": " + ex.Message); return true; }
        }

        static bool InGdi(string face)
        {
            if (face.Length > 31) return false; // GDI の書体の名前の上限
            IntPtr dc = CreateCompatibleDC(IntPtr.Zero);
            if (dc == IntPtr.Zero) return true;
            try
            {
                byte[] lf = new byte[92]; // LOGFONTW。名前は 28 バイト目から
                lf[23] = 1; // DEFAULT_CHARSET
                Encoding.Unicode.GetBytes(face, 0, face.Length, lf, 28);
                bool found = false;
                EnumFontProc f = (a, b, c, d) => { found = true; return 0; };
                EnumFontFamiliesExW(dc, lf, f, IntPtr.Zero, 0);
                GC.KeepAlive(f);
                return found;
            }
            finally { DeleteDC(dc); }
        }

        /// <summary>GDI で見つからない名前を、DirectWrite にも聞く（ほかの表示の言語での名前も持っているため）。</summary>
        static bool InDirectWrite(string face)
        {
            Guid iid = typeof(IDWriteFactory).GUID;
            object o = null;
            IDWriteFontCollection c = null;
            try
            {
                if (DWriteCreateFactory(0, ref iid, out o) != 0 || o == null) return false;
                if (((IDWriteFactory)o).GetSystemFontCollection(out c, false) != 0 || c == null) return false;
                uint index;
                bool exists;
                return c.FindFamilyName(face, out index, out exists) == 0 && exists;
            }
            finally
            {
                if (c != null) Marshal.ReleaseComObject(c);
                if (o != null) Marshal.ReleaseComObject(o);
            }
        }

        /// <summary>Office が、使うときに取ってくる書体（Windows には入らないが、PowerPoint では使える）。書体の名前のフォルダに入る。</summary>
        static bool InCloudFonts(string face)
        {
            if (face.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || face.Trim('.', ' ').Length == 0) return false;
            string cache = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Microsoft", "FontCache");
            if (!Directory.Exists(cache)) return false;
            foreach (string version in Directory.GetDirectories(cache))
            {
                string dir = Path.Combine(version, "CloudFonts", face);
                if (Directory.Exists(dir) && Directory.GetFiles(dir).Length > 0) return true;
            }
            return false;
        }

        /// <summary>プレゼンテーションの中身（ppt/presentation.xml）から、埋め込まれた書体の名前を読む。</summary>
        public static List<string> EmbeddedFonts(string xml)
        {
            List<string> names = new List<string>();
            foreach (Match m in Regex.Matches(xml, "<p:embeddedFont>\\s*<p:font [^>]*?typeface=\"([^\"]*)\""))
                names.Add(m.Groups[1].Value.Replace("&lt;", "<").Replace("&gt;", ">").Replace("&quot;", "\"").Replace("&amp;", "&"));
            return names;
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
        delegate int EnumFontProc(IntPtr logFont, IntPtr metrics, uint type, IntPtr param);
        [DllImport("gdi32.dll")] static extern int EnumFontFamiliesExW(IntPtr dc, byte[] logFont, EnumFontProc f, IntPtr param, uint flags);
        [DllImport("dwrite.dll")] static extern int DWriteCreateFactory(int type, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object factory);

        [ComImport, Guid("b859ee5a-d838-4b5b-a2e8-1adc7d93db48"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IDWriteFactory
        {
            [PreserveSig] int GetSystemFontCollection(out IDWriteFontCollection c, [MarshalAs(UnmanagedType.Bool)] bool checkForUpdates);
        }

        [ComImport, Guid("a84cee02-3eea-4eee-a827-87c1a02a0fcc"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IDWriteFontCollection
        {
            [PreserveSig] uint GetFontFamilyCount();
            [PreserveSig] int GetFontFamily(uint index, out IntPtr family);
            [PreserveSig] int FindFamilyName([MarshalAs(UnmanagedType.LPWStr)] string name, out uint index, [MarshalAs(UnmanagedType.Bool)] out bool exists);
        }
    }
}