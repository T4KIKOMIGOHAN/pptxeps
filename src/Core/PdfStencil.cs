using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace PptxEps.Core
{
    /// <summary>
    /// PowerPoint は、PDF に埋め込めない文字（外字の領域 U+E000〜 の字、埋め込みが許されていない書体の字）を、
    /// 「1 色の小さな画像」＋「字の形の、1 ビットの透明度（SMask）」にする（2026-12-26 に外字で確かめた）。
    /// そのままだと Ghostscript は「透明度のあるページ」と見て、1 文字のためにページ全体を 1 枚の画像にする。
    /// 1 ビットの透明度は、描くか描かないかしかないので、EPS でも表せる「型抜き」（Mask）と同じ意味になる。そこで、書き方だけを変える。
    /// 長さを変えずに書き換えるので、PDF の相互参照表（場所の一覧）は直さなくてよい。
    /// </summary>
    public static class PdfStencil
    {
        static readonly Encoding Latin1 = Encoding.GetEncoding(28591);
        static readonly Regex Use = new Regex(@"/SMask (\d+) 0 R(?!\d)", RegexOptions.CultureInvariant);
        // 型紙の側の書き換え（どちらも、もとより短い）。辞書の中の並びは決まっていないので、別々に探す
        static readonly Regex Gray = new Regex(@"/ColorSpace ?/DeviceGray(?=[/>\s])", RegexOptions.CultureInvariant);
        static readonly Regex Bits = new Regex(@"/BitsPerComponent 1(?=[/>\s])", RegexOptions.CultureInvariant);
        static readonly Regex Other = new Regex(@"/(Decode|Matte|ImageMask|SMask|Mask)(?=[\[/>\s])", RegexOptions.CultureInvariant); // あると意味が変わるもの
        const string Stencil = "/ImageMask true", Reverse = "/Decode[1 0]";

        /// <summary>書き換えた PDF を返す。書き換えるものがなければ、同じ配列をそのまま返す。形が想定と違うものには手を付けない。</summary>
        public static byte[] Rewrite(byte[] pdf, out int count)
        {
            count = 0;
            if (pdf == null) return pdf;
            // 番号 → 辞書の場所。ストリームの中身に同じ並びが偶然あっても当たらないように、「obj から stream まで」の形だけを見る
            Dictionary<int, int[]> images = new Dictionary<int, int[]>();
            HashSet<int> twice = new HashSet<int>();
            for (int i = Find(pdf, " 0 obj", 0); i >= 0; i = Find(pdf, " 0 obj", i + 6))
            {
                int s = i;
                while (s > 0 && i - s < 9 && pdf[s - 1] >= '0' && pdf[s - 1] <= '9') s--;
                if (s == i || (s > 0 && pdf[s - 1] != '\n' && pdf[s - 1] != '\r')) continue;
                int no = int.Parse(Latin1.GetString(pdf, s, i - s));
                int from = i + 6;
                while (from < pdf.Length && (pdf[from] == '\r' || pdf[from] == '\n' || pdf[from] == ' ')) from++;
                int limit = Math.Min(pdf.Length, from + 2048), end = Find(pdf, "stream", from, limit);
                if (from + 1 >= pdf.Length || pdf[from] != '<' || pdf[from + 1] != '<' || end < 0) continue;
                string d = Latin1.GetString(pdf, from, end - from);
                if (d.IndexOf("endobj", StringComparison.Ordinal) >= 0 || d.IndexOf("/Subtype/Image", StringComparison.Ordinal) < 0) continue;
                if (images.ContainsKey(no)) twice.Add(no); else images.Add(no, new[] { from, end });
            }

            byte[] result = null;
            HashSet<int> done = new HashSet<int>(), notUsable = new HashSet<int>(twice);
            // 型紙は、使う画像の全部が書き換えられるときだけ変える（同じ型紙を、別の画像が透明度として使うことがあるため）
            Dictionary<int, List<int>> uses = new Dictionary<int, List<int>>(); // 型紙の番号 → 「/SMask n 0 R」の場所
            foreach (KeyValuePair<int, int[]> e in images)
            {
                string d = Latin1.GetString(pdf, e.Value[0], e.Value[1] - e.Value[0]);
                foreach (Match m in Use.Matches(d))
                {
                    int mask = int.Parse(m.Groups[1].Value);
                    if (twice.Contains(e.Key) || d.IndexOf("/Mask", StringComparison.Ordinal) >= 0) { notUsable.Add(mask); continue; }
                    List<int> at;
                    if (!uses.TryGetValue(mask, out at)) uses.Add(mask, at = new List<int>());
                    at.Add(e.Value[0] + m.Index);
                }
            }
            foreach (KeyValuePair<int, List<int>> e in uses)
            {
                int[] range;
                if (notUsable.Contains(e.Key) || !images.TryGetValue(e.Key, out range)) continue;
                string d = Latin1.GetString(pdf, range[0], range[1] - range[0]);
                MatchCollection gray = Gray.Matches(d), bits = Bits.Matches(d);
                if (gray.Count != 1 || bits.Count != 1 || Other.IsMatch(d)) continue;
                if (result == null) result = (byte[])pdf.Clone();
                Put(result, range[0] + gray[0].Index, Stencil.PadRight(gray[0].Length));
                Put(result, range[0] + bits[0].Index, Reverse.PadRight(bits[0].Length));
                foreach (int at in e.Value)
                {
                    Put(result, at, "/Mask"); // 「/SMask 13 0 R」→「/Mask 13 0 R 」
                    int k = at + 5;
                    for (; pdf[k + 1] != 'R'; k++) result[k] = pdf[k + 1];
                    result[k] = (byte)'R';
                    result[k + 1] = (byte)' ';
                    count++;
                }
            }
            return result ?? pdf;
        }

        internal static void Put(byte[] b, int at, string s) { for (int i = 0; i < s.Length; i++) b[at + i] = (byte)s[i]; }

        internal static int Find(byte[] b, string s, int from) { return Find(b, s, from, b.Length); }
        internal static int Find(byte[] b, string s, int from, int limit)
        {
            for (int i = from; i <= limit - s.Length; i++)
            {
                i = Array.IndexOf(b, (byte)s[0], i, limit - s.Length - i + 1);
                if (i < 0) return -1;
                int k = 1;
                while (k < s.Length && b[i + k] == s[k]) k++;
                if (k == s.Length) return i;
            }
            return -1;
        }
    }
}
