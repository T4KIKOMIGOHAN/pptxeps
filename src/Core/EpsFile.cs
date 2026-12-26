using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace PptxEps.Core
{
    /// <summary>EPS の本体で見つけた画像（ピクセルの数。読めなければ 0）。</summary>
    public struct ImageInfo
    {
        public int Width;
        public int Height;
    }

    /// <summary>EPS の先頭のコメント（DSC）から読んだ情報。</summary>
    public sealed class EpsInfo
    {
        public bool IsDosBinary;          // 先頭に TIFF などのプレビューが付いた形式（C5 D0 D3 C6）
        public bool HasEpsfMarker;        // 1 行目が "%!PS-Adobe-x.x EPSF-x.x"
        public string FirstLine = "";
        public bool HasBoundingBox;
        public BBox BoundingBox;          // %%BoundingBox（整数）
        public bool HasHiResBoundingBox;
        public BBox HiResBoundingBox;     // %%HiResBoundingBox
        public bool BoundingBoxAtEnd;     // "(atend)" で、末尾から読んだ
        public string Title = "";
        public string Creator = "";
        public string CreationDate = "";

        /// <summary>
        /// LaTeX（graphicx）や dvipdfmx の -dEPSCrop が使う外枠は、ふつう整数の %%BoundingBox。
        /// 表示ではこちらを「外枠」として扱う。
        /// </summary>
        public BBox FrameBox
        {
            get
            {
                if (HasBoundingBox) return BoundingBox;
                if (HasHiResBoundingBox) return HiResBoundingBox;
                throw new InvalidOperationException("外枠（%%BoundingBox）がありません。");
            }
        }
    }

    public sealed class EpsFormatException : Exception
    {
        public EpsFormatException(string message) : base(message) { }
    }

    /// <summary>EPS ファイルを読む・外枠を書き換える。</summary>
    public static class EpsFile
    {
        // バイトをそのまま 1 文字ずつ対応させる（書き戻したときにバイトが変わらない）
        static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

        // 読んだものは文字列にもするので、使うメモリはこの何倍にもなる（pptXeps の EPS は、大きくても数 MB）
        internal const int MaxFileMB = 128;
        const int MaxFileBytes = MaxFileMB * 1024 * 1024;

        /// <summary>ファイルを読み、PostScript の部分だけを返す（DOS 形式ならプレビューを除く）。</summary>
        public static byte[] ReadPostScript(string path, out bool isDosBinary)
        {
            bool bom;
            return ReadPostScript(path, out isDosBinary, out bom);
        }

        /// <summary>hasBom は、先頭に UTF-8 の BOM が付いていたか（付いていると、LaTeX の道具では描けない）。</summary>
        public static byte[] ReadPostScript(string path, out bool isDosBinary, out bool hasBom)
        {
            FileInfo fi = new FileInfo(path);
            if (!fi.Exists) throw new FileNotFoundException("ファイルが見つかりません。", path);
            if (fi.Length == 0) throw new EpsFormatException("ファイルが空です。");
            if (fi.Length > MaxFileBytes) throw new EpsFormatException("ファイルが大きすぎます（" + MaxFileMB + " MB 超）。");
            byte[] all = ReadAllBytesShared(path);
            return SkipLead(ExtractPostScript(all, out isDosBinary), out hasBom);
        }

        /// <summary>
        /// 「%!」の前に付いたものを除く：UTF-8 の BOM、空行、プリンタのドライバが付ける Ctrl+D と、プリンタへの指示（PJL）。
        /// 「%!」が見つからなければ、そのまま返す（PostScript でないことは Parse が知らせる）。
        /// </summary>
        internal static byte[] SkipLead(byte[] ps, out bool hasBom)
        {
            int i = 0;
            hasBom = ps.Length >= 3 && ps[0] == 0xEF && ps[1] == 0xBB && ps[2] == 0xBF;
            if (hasBom) i = 3;
            while (i < ps.Length && (ps[i] == 4 || ps[i] == ' ' || ps[i] == '\t' || ps[i] == '\r' || ps[i] == '\n')) i++;
            if (i < ps.Length && ps[i] == 0x1B)
            {
                int at = Latin1.GetString(ps, i, Math.Min(ps.Length - i, 4096)).IndexOf("\n%!", StringComparison.Ordinal);
                if (at >= 0) i += at + 1;
            }
            if (i == 0 || i + 1 >= ps.Length || ps[i] != '%' || ps[i + 1] != '!') return ps;
            byte[] r = new byte[ps.Length - i];
            Buffer.BlockCopy(ps, i, r, 0, r.Length);
            return r;
        }

        /// <summary>ほかのプログラムが書き込み中・開いている途中でも読めるように共有モードで読む。</summary>
        public static byte[] ReadAllBytesShared(string path)
        {
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                long len = fs.Length;
                if (len > MaxFileBytes) throw new EpsFormatException("ファイルが大きすぎます（" + MaxFileMB + " MB 超）。");
                byte[] buf = new byte[len];
                int off = 0;
                while (off < len)
                {
                    int n = fs.Read(buf, off, (int)(len - off));
                    if (n <= 0) break;
                    off += n;
                }
                if (off != len) Array.Resize(ref buf, off);
                return buf;
            }
        }

        public static byte[] ExtractPostScript(byte[] all, out bool isDosBinary)
        {
            isDosBinary = false;
            if (all.Length >= 30 && all[0] == 0xC5 && all[1] == 0xD0 && all[2] == 0xD3 && all[3] == 0xC6)
            {
                isDosBinary = true;
                long off = BitConverter.ToUInt32(all, 4);
                long len = BitConverter.ToUInt32(all, 8);
                if (off < 30 || len <= 0 || off + len > all.Length)
                    throw new EpsFormatException("EPS のプレビュー付きの形式（DOS EPS）の見出しが壊れています。");
                byte[] ps = new byte[len];
                Buffer.BlockCopy(all, (int)off, ps, 0, (int)len);
                return ps;
            }
            return all;
        }

        sealed class Line
        {
            public int Start;     // 行の始まり（バイト位置）
            public int End;       // 改行の直前
            public int Next;      // 次の行の始まり
            public string Text;
        }

        static List<Line> SplitLines(string s, int maxLines, int startAt)
        {
            List<Line> lines = new List<Line>();
            int i = startAt;
            while (i < s.Length && lines.Count < maxLines)
            {
                int j = i;
                while (j < s.Length && s[j] != '\r' && s[j] != '\n') j++;
                // "\n" 単独、"\r" 単独、"\r\n" のどれにも対応
                int next = j;
                if (next < s.Length)
                {
                    if (s[next] == '\r')
                    {
                        next++;
                        if (next < s.Length && s[next] == '\n') next++;
                    }
                    else next++;
                }
                Line ln = new Line();
                ln.Start = i; ln.End = j; ln.Next = next;
                ln.Text = s.Substring(i, j - i);
                lines.Add(ln);
                if (next <= i) break;
                i = next;
            }
            return lines;
        }

        /// <summary>見出し（DSC のコメント）が続く範囲の行。</summary>
        static List<Line> HeaderLines(string s)
        {
            List<Line> lines = SplitLines(s, 400, 0);
            List<Line> header = new List<Line>();
            for (int k = 0; k < lines.Count; k++)
            {
                string t = lines[k].Text;
                if (k == 0) { header.Add(lines[k]); continue; }
                if (t.StartsWith("%%EndComments", StringComparison.Ordinal)) { header.Add(lines[k]); break; }
                // DSC の決まりでは「% 」だけの注釈で見出しは終わるが、LaTeX（graphicx、dvipdfmx）も Ghostscript も、注釈のあとの外枠を読む。
                // 合わせないと、貼れる EPS を「外枠がないので貼れない」と言ってしまう（2026-12-26 に確かめた）
                if (t.Length > 0 && t[0] != '%') break;
                header.Add(lines[k]);
            }
            return header;
        }

        public static EpsInfo Parse(byte[] ps)
        {
            if (ps == null || ps.Length < 4) throw new EpsFormatException("PostScript のファイルではありません（短すぎます）。");
            string s = Latin1.GetString(ps, 0, Math.Min(ps.Length, 256 * 1024));
            EpsInfo info = new EpsInfo();
            List<Line> header = HeaderLines(s);
            if (header.Count == 0) throw new EpsFormatException("PostScript のファイルではありません。");
            string first = header[0].Text;
            // UTF-8 の BOM が付いていたら飛ばす
            if (first.StartsWith("ï»¿", StringComparison.Ordinal)) first = first.Substring(3);
            info.FirstLine = first;
            if (!first.StartsWith("%!", StringComparison.Ordinal))
                throw new EpsFormatException("PostScript のファイルではありません（先頭が %! ではありません）。");
            info.HasEpsfMarker = first.IndexOf("EPSF", StringComparison.Ordinal) >= 0;

            foreach (Line ln in header)
            {
                string t = ln.Text;
                string v;
                if (TryValue(t, "%%BoundingBox:", out v))
                {
                    if (v.Trim().StartsWith("(atend)", StringComparison.Ordinal)) info.BoundingBoxAtEnd = true;
                    else if (!info.HasBoundingBox) { BBox b; if (BBox.TryParse(v, out b)) { info.BoundingBox = b; info.HasBoundingBox = true; } }
                }
                else if (TryValue(t, "%%HiResBoundingBox:", out v))
                {
                    if (!info.HasHiResBoundingBox) { BBox b; if (BBox.TryParse(v, out b)) { info.HiResBoundingBox = b; info.HasHiResBoundingBox = true; } }
                }
                else if (TryValue(t, "%%Title:", out v)) info.Title = v.Trim();
                else if (TryValue(t, "%%Creator:", out v)) info.Creator = v.Trim();
                else if (TryValue(t, "%%CreationDate:", out v)) info.CreationDate = v.Trim();
            }

            if (info.BoundingBoxAtEnd && !info.HasBoundingBox)
            {
                // 末尾（%%Trailer のあと）から探す
                int tailStart = Math.Max(0, ps.Length - 64 * 1024);
                string tail = Latin1.GetString(ps, tailStart, ps.Length - tailStart);
                List<Line> tl = SplitLines(tail, int.MaxValue, 0);
                for (int k = tl.Count - 1; k >= 0; k--)
                {
                    string v;
                    if (TryValue(tl[k].Text, "%%BoundingBox:", out v))
                    {
                        BBox b;
                        if (BBox.TryParse(v, out b)) { info.BoundingBox = b; info.HasBoundingBox = true; break; }
                    }
                }
            }
            return info;
        }

        static bool TryValue(string line, string key, out string value)
        {
            if (line.StartsWith(key, StringComparison.Ordinal)) { value = line.Substring(key.Length); return true; }
            value = null;
            return false;
        }

        /// <summary>
        /// 見出しの %%BoundingBox と %%HiResBoundingBox を書き換えた PostScript を返す。
        /// integerBox は LaTeX などが読む整数の外枠、hiRes は小数の外枠。
        /// 見出しにない行は 1 行目のすぐあとに足す。ほかのバイトは一切変えない。
        /// </summary>
        public static byte[] WithBoundingBox(byte[] ps, BBox integerBox, BBox hiRes)
        {
            string s = Latin1.GetString(ps);
            List<Line> header = HeaderLines(s);
            if (header.Count == 0) throw new EpsFormatException("PostScript のファイルではありません。");
            string nl = DetectNewline(s, header[0]);
            string bbLine = "%%BoundingBox: " + integerBox.ToIntegerString();
            string hrLine = "%%HiResBoundingBox: " + hiRes.ToHiResString();

            bool hasBb = false, hasHr = false;
            foreach (Line ln in header)
            {
                if (ln.Text.StartsWith("%%BoundingBox:", StringComparison.Ordinal)) hasBb = true;
                else if (ln.Text.StartsWith("%%HiResBoundingBox:", StringComparison.Ordinal)) hasHr = true;
            }

            StringBuilder sb = new StringBuilder(s.Length + 128);
            bool wroteBb = false, wroteHr = false;
            int pos = 0;
            for (int k = 0; k < header.Count; k++)
            {
                Line ln = header[k];
                if (ln.Text.StartsWith("%%BoundingBox:", StringComparison.Ordinal))
                {
                    sb.Append(s, pos, ln.Start - pos);
                    if (!wroteBb)
                    {
                        string eol = ln.Next > ln.End ? s.Substring(ln.End, ln.Next - ln.End) : nl;
                        sb.Append(bbLine); sb.Append(eol); wroteBb = true;
                        // %%HiResBoundingBox がない EPS には、すぐあとに足す
                        if (!hasHr) { sb.Append(hrLine); sb.Append(eol); wroteHr = true; }
                    }
                    // 2 つ目以降の %%BoundingBox 行は消す（改行ごと）
                    pos = ln.Next;
                }
                else if (ln.Text.StartsWith("%%HiResBoundingBox:", StringComparison.Ordinal))
                {
                    sb.Append(s, pos, ln.Start - pos);
                    if (!wroteHr)
                    {
                        string eol = ln.Next > ln.End ? s.Substring(ln.End, ln.Next - ln.End) : nl;
                        if (!hasBb && !wroteBb) { sb.Append(bbLine); sb.Append(eol); wroteBb = true; }
                        sb.Append(hrLine); sb.Append(eol); wroteHr = true;
                    }
                    pos = ln.Next;
                }
            }
            sb.Append(s, pos, s.Length - pos);
            string result = sb.ToString();

            if (!wroteBb || !wroteHr)
            {
                // 1 行目のあとに足す
                List<Line> h2 = HeaderLines(result);
                int insertAt = h2[0].Next;
                string add = "";
                if (!wroteBb) add += bbLine + nl;
                if (!wroteHr) add += hrLine + nl;
                if (h2[0].Next == h2[0].End) { add = nl + add; } // 1 行目の後に改行がない（ありえないが念のため）
                result = result.Substring(0, insertAt) + add + result.Substring(insertAt);
            }
            return Latin1.GetBytes(result);
        }

        static string DetectNewline(string s, Line first)
        {
            if (first.Next > first.End)
                return s.Substring(first.End, first.Next - first.End);
            return "\n";
        }

        /// <summary>PostScript の本体にラスター画像が入っているか（eps2write の出力の目安）。</summary>
        public static bool ContainsRasterImage(byte[] ps)
        {
            return FindImages(ps).Count > 0;
        }

        static readonly System.Text.RegularExpressions.Regex ImageMarker = new System.Text.RegularExpressions.Regex(
            @"(?<![^\s\]>])BI(?=\s)|/Subtype\s*/Image\b|/ImageType\b", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        static readonly System.Text.RegularExpressions.Regex InlineData = new System.Text.RegularExpressions.Regex(
            @"(?<=\s)ID(?=\s)", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        static readonly System.Text.RegularExpressions.Regex InlineEnd = new System.Text.RegularExpressions.Regex(
            @"(?<=\s)EI(?=\s|$)", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        static readonly System.Text.RegularExpressions.Regex ImageWidth =new System.Text.RegularExpressions.Regex(
            @"/W(?:idth)?\s+(\d+)|/W(?:idth)?(\d+)", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        static readonly System.Text.RegularExpressions.Regex ImageHeight = new System.Text.RegularExpressions.Regex(
            @"/H(?:eight)?\s+(\d+)|/H(?:eight)?(\d+)", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        /// <summary>
        /// 本体（%%EndProlog のあと）に入っている画像を探し、ピクセルの数（読めれば）を返す。
        /// eps2write は画像を PDF の書き方のインライン画像（BI … ID … EI）で書く。
        /// PostScript の画像の辞書（/ImageType）と、XObject の画像（/Subtype/Image）にも対応する。
        /// </summary>
        public static List<ImageInfo> FindImages(byte[] ps)
        {
            List<ImageInfo> list = new List<ImageInfo>();
            if (ps == null) return list;
            string s = Latin1.GetString(ps);
            int body = s.IndexOf("%%EndProlog", StringComparison.Ordinal);
            if (body < 0) body = 0;
            System.Text.RegularExpressions.Match m = ImageMarker.Match(s, body);
            while (m.Success && list.Count < 10000)
            {
                // 画像の見出し（辞書）は、印のすぐあとの数百文字にある
                int end = Math.Min(s.Length, m.Index + 600);
                int next = m.Index + m.Length;
                if (m.Value == "BI")
                {
                    System.Text.RegularExpressions.Match id = InlineData.Match(s, m.Index + 2, end - m.Index - 2);
                    if (id.Success)
                    {
                        end = id.Index;
                        // インライン画像のデータは EI で終わる。データの中の文字を印と取り違えないよう、EI の先まで飛ばす
                        System.Text.RegularExpressions.Match ei = InlineEnd.Match(s, id.Index + id.Length);
                        next = ei.Success ? ei.Index + ei.Length : s.Length;
                    }
                }
                string head = s.Substring(m.Index, end - m.Index);
                ImageInfo info = new ImageInfo();
                info.Width = FirstInt(ImageWidth.Match(head));
                info.Height = FirstInt(ImageHeight.Match(head));
                list.Add(info);
                m = next < s.Length ? ImageMarker.Match(s, next) : System.Text.RegularExpressions.Match.Empty;
            }
            return list;
        }

        /// <summary>
        /// ページ全体が 1 枚の画像になっているか。Ghostscript は透明度のあるページを PostScript で表せないので、
        /// ページごと画像にする。page はページ（スライド）の範囲。dpi はその画像の解像度。
        /// 書き出し（PdfToEps）とビューアの両方で使う。
        /// </summary>
        public static bool IsPageRasterized(List<ImageInfo> images, BBox page, out int dpi)
        {
            dpi = 0;
            if (images == null || page.IsEmpty) return false;
            bool found = false;
            foreach (ImageInfo im in images)
            {
                if (im.Width <= 0 || im.Height <= 0) continue;
                double aspect = ((double)im.Width / im.Height) / (page.Width / page.Height);
                double d = im.Width * 72.0 / page.Width;
                if (Math.Abs(aspect - 1) < 0.02 && d >= 150)
                {
                    found = true;
                    dpi = Math.Max(dpi, (int)Math.Round(d));
                }
            }
            return found;
        }

        /// <summary>最後まで書かれているか（末尾が %%EOF）。</summary>
        public static bool EndsWithEof(byte[] ps)
        {
            if (ps == null) return false;
            int n = Math.Min(ps.Length, 1024);
            return Latin1.GetString(ps, ps.Length - n, n).TrimEnd().EndsWith("%%EOF", StringComparison.Ordinal);
        }

        static int FirstInt(System.Text.RegularExpressions.Match m)
        {
            if (!m.Success) return 0;
            string v = m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value;
            int n;
            return int.TryParse(v, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out n) ? n : 0;
        }

        /// <summary>PostScript の本体に書体（フォント）が入っているか（アウトライン化されていない文字）。</summary>
        public static bool ContainsFont(byte[] ps)
        {
            string s = Latin1.GetString(ps);
            int body = s.IndexOf("%%EndProlog", StringComparison.Ordinal);
            if (body < 0) body = 0;
            string b = s.Substring(body);
            return b.IndexOf("/Type/Font", StringComparison.Ordinal) >= 0
                || b.IndexOf("/Type /Font", StringComparison.Ordinal) >= 0
                || b.IndexOf("/FontFile", StringComparison.Ordinal) >= 0;
        }

        /// <summary>eps2write が書くページの /MediaBox を読む（スライドの大きさ）。</summary>
        public static bool TryReadMediaBox(byte[] ps, out BBox box)
        {
            box = new BBox();
            string s = Latin1.GetString(ps);
            int i = s.IndexOf("/MediaBox", StringComparison.Ordinal);
            while (i >= 0)
            {
                // すぐあとの短い範囲だけを見る（毎回ファイルの終わりまで探すと、/MediaBox が並んだファイルで時間が 2 乗で延びる）
                int a = s.IndexOf('[', i, Math.Min(16, s.Length - i));
                int b = a >= 0 ? s.IndexOf(']', a, Math.Min(200, s.Length - a)) : -1;
                if (b > a)
                {
                    if (BBox.TryParse(s.Substring(a + 1, b - a - 1), out box) && !box.IsEmpty) return true;
                }
                i = s.IndexOf("/MediaBox", i + 9, StringComparison.Ordinal);
            }
            return false;
        }
    }
}
