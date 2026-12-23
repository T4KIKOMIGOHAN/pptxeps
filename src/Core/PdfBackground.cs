using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace PptxEps.Core
{
    /// <summary>PDF から背景などを取り除いた結果。使えないときは Pdf が null で、Reason に理由が入る。</summary>
    public sealed class PdfBackgroundResult
    {
        public byte[] Pdf;
        public string Reason = "";
        public bool Ok { get { return Pdf != null; } }
    }

    /// <summary>
    /// PowerPoint が直接書き出した 1 ページの PDF から、背景と、スライド番号・フッター・日付の絵を取り除く。
    ///
    /// なぜ見分けられるか：PowerPoint は、読み上げ用の印（タグ）を付けた PDF では、描くもの全部を印で囲む。
    /// 背景はいつも最初の「/Artifact BMC … EMC」に入り（背景がなくても空の印が出る）、番号などには
    /// 「/Artifact &lt;&lt;…/Type/Pagination…&gt;&gt; BDC … EMC」が付く。利用者の図形は、背景と同じ色・大きさでも 2 番目以降になる。
    /// マスターの図形は利用者の図形と同じ印なので、ここでは見分けられない（呼ぶ側が先に確かめる）。
    ///
    /// 印の付き方は PowerPoint の版で変わりうるので、知っている形と少しでも違えば「使えない」と返す。例外は外に出さない。
    /// </summary>
    public static class PdfBackground
    {
        // 止まったりメモリを使い切ったりしないための上限。超えたら「使えない」と返す
        const int MaxPdfBytes = 256 * 1024 * 1024;
        const int MaxContentBytes = 64 * 1024 * 1024;
        const int MaxDepth = 64;
        const int MaxValueTokens = 16; // 辞書の値 1 つの字句の数。参照（12 0 R）の 3 つがふつうの最大

        static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

        sealed class NotUsable : Exception
        {
            public NotUsable(string message) : base(message) { }
        }

        /// <summary>footers は、スライドにある番号・フッター・日付の数。PDF の印の数と違えば「使えない」と返す。</summary>
        public static PdfBackgroundResult Remove(byte[] pdf, int footers)
        {
            PdfBackgroundResult r = new PdfBackgroundResult();
            try { r.Pdf = RemoveCore(pdf, footers); }
            catch (NotUsable ex) { r.Reason = ex.Message; }
            catch (InvalidDataException ex) { r.Reason = "圧縮された中身を読めない: " + ex.Message; }
            catch (Exception ex) { r.Reason = "PDF を読めない: " + ex.GetType().Name + ": " + ex.Message; }
            return r;
        }

        static byte[] RemoveCore(byte[] pdf, int footers)
        {
            if (pdf == null || pdf.Length == 0) throw new NotUsable("PDF が空");
            if (pdf.Length > MaxPdfBytes) throw new NotUsable("PDF が大きすぎる");

            Dictionary<int, PdfObject> objects = ReadObjects(pdf);
            Trailer trailer = ReadTrailer(pdf);
            int pageNo;
            PdfObject page = FindOnlyPage(objects, trailer, out pageNo);

            int contentNo;
            if (!TryParseRef(page.Get("/Contents"), out contentNo)) throw new NotUsable("ページの中身が 1 つでない");
            byte[] content = Inflate(pdf, Lookup(objects, contentNo));
            string resources = page.Get("/Resources");
            if (resources == null) throw new NotUsable("ページの資源がない");
            List<KeyValuePair<string, string>> res = ParseDict(resources);

            HashSet<string> used = new HashSet<string>();
            BBox media;
            string mb = page.Get("/MediaBox");
            if (mb == null || mb[0] != '[' || !BBox.TryParse(mb.Substring(1, mb.Length - 2), out media)) throw new NotUsable("ページの大きさがわからない");
            byte[] newContent = RemoveArtifacts(content, footers, media, MaskedImages(objects, res), used);
            string newPage = BuildPage(page.Entries, res, used);
            return Append(pdf, trailer, pageNo, newPage, contentNo, newContent);
        }

        // ===== PDF の外側 =====

        sealed class PdfObject
        {
            public List<KeyValuePair<string, string>> Entries; // 辞書でなければ null
            public int DataStart = -1, DataLength;             // ストリームでなければ DataStart は -1

            public string Get(string key) { return Entries == null ? null : Find(Entries, key); }
        }

        sealed class Trailer
        {
            public int StartXref, Size;
            public string Root;
        }

        static string Find(List<KeyValuePair<string, string>> dict, string key)
        {
            foreach (KeyValuePair<string, string> e in dict) if (e.Key == key) return e.Value;
            return null;
        }

        static PdfObject Lookup(Dictionary<int, PdfObject> objects, int no)
        {
            PdfObject o;
            if (!objects.TryGetValue(no, out o)) throw new NotUsable("オブジェクト " + no + " がない");
            return o;
        }

        /// <summary>
        /// 先頭から順にオブジェクトを読む。PowerPoint の PDF は、間に何もはさまずに並び、ストリームの長さも直接書いてある。
        /// 圧縮されたもの（ObjStm）は展開しない。ページがその中にあれば、見つからないので「使えない」になる。
        /// </summary>
        static Dictionary<int, PdfObject> ReadObjects(byte[] b)
        {
            Lexer x = new Lexer(b, 0);
            if (!x.StartsWith("%PDF-")) throw new NotUsable("PDF でない");
            Dictionary<int, PdfObject> objects = new Dictionary<int, PdfObject>();
            for (;;)
            {
                string t = x.NextString();
                if (t == "xref")
                {
                    // 表のあとにオブジェクトが足されていたら、ここまでに読んだものは古いかもしれない
                    for (int i = x.Pos; i < b.Length; i++)
                        if (b[i] == 'e' && new Lexer(b, i).StartsWith("endobj")) throw new NotUsable("あとから書き足された PDF");
                    return objects;
                }
                int no;
                if (t == null || !TryParseInt(t, out no) || x.NextString() != "0" || x.NextString() != "obj") throw new NotUsable("オブジェクトの並びが想定と違う");
                if (objects.ContainsKey(no)) throw new NotUsable("同じ番号のオブジェクトがある");

                PdfObject o = new PdfObject();
                if (!x.Next()) throw new NotUsable("オブジェクトが途中で切れている");
                if (x.Is('<', '<')) o.Entries = ParseDict(x.Text);
                t = x.NextString();
                if (t == "stream")
                {
                    int len;
                    if (o.Entries == null || !TryParseInt(o.Get("/Length") ?? "", out len)) throw new NotUsable("ストリームの長さがわからない");
                    x.SkipLineEnd();
                    o.DataStart = x.Pos;
                    o.DataLength = len;
                    if (len > b.Length - x.Pos) throw new NotUsable("ストリームが途中で切れている");
                    x.Pos += len;
                    if (x.NextString() != "endstream") throw new NotUsable("ストリームの長さが違う");
                    t = x.NextString();
                }
                if (t != "endobj") throw new NotUsable("オブジェクトの終わりがない");
                objects.Add(no, o);
            }
        }

        static Trailer ReadTrailer(byte[] b)
        {
            int from = Math.Max(0, b.Length - 1024);
            string tail = Latin1.GetString(b, from, b.Length - from);
            int sx = tail.LastIndexOf("startxref", StringComparison.Ordinal);
            int tr = sx < 0 ? -1 : tail.LastIndexOf("trailer", sx, StringComparison.Ordinal);
            if (tr < 0 || tail.IndexOf("%%EOF", sx, StringComparison.Ordinal) < 0) throw new NotUsable("PDF の終わりが想定と違う");

            Trailer r = new Trailer();
            Lexer x = new Lexer(b, from + sx + "startxref".Length);
            if (!TryParseInt(x.NextString() ?? "", out r.StartXref) || !new Lexer(b, Math.Min(r.StartXref, b.Length)).StartsWith("xref")) throw new NotUsable("相互参照表の場所が違う");
            x = new Lexer(b, from + tr + "trailer".Length);
            if (!x.Next() || !x.Is('<', '<')) throw new NotUsable("PDF の終わりが想定と違う");
            List<KeyValuePair<string, string>> d = ParseDict(x.Text);
            if (Find(d, "/Encrypt") != null) throw new NotUsable("PDF が暗号化されている");
            r.Root = Find(d, "/Root");
            if (r.Root == null || !TryParseInt(Find(d, "/Size") ?? "", out r.Size)) throw new NotUsable("PDF の終わりが想定と違う");
            return r;
        }

        static PdfObject FindOnlyPage(Dictionary<int, PdfObject> objects, Trailer trailer, out int pageNo)
        {
            int root, pages;
            if (!TryParseRef(trailer.Root, out root) || !TryParseRef(Lookup(objects, root).Get("/Pages"), out pages)) throw new NotUsable("ページの一覧がない");
            PdfObject list = Lookup(objects, pages);
            string kids = list.Get("/Kids");
            if (list.Get("/Count") != "1" || kids == null || kids[0] != '[' || !TryParseRef(kids.Substring(1, kids.Length - 2), out pageNo)) throw new NotUsable("ページが 1 枚でない");
            PdfObject page = Lookup(objects, pageNo);
            if (page.Get("/Type") != "/Page") throw new NotUsable("ページが見つからない");
            return page;
        }

        static byte[] Inflate(byte[] pdf, PdfObject o)
        {
            if (o.DataStart < 0 || o.Get("/Filter") != "/FlateDecode" || o.Get("/DecodeParms") != null) throw new NotUsable("中身の圧縮のしかたが想定と違う");
            if (o.DataLength < 6) throw new NotUsable("中身が短すぎる");
            using (MemoryStream result = new MemoryStream())
            {
                // zlib の見出し 2 バイトと検査の 4 バイトは、DeflateStream では読めないので自分で扱う
                using (MemoryStream ms = new MemoryStream(pdf, o.DataStart + 2, o.DataLength - 6))
                using (DeflateStream ds = new DeflateStream(ms, CompressionMode.Decompress))
                {
                    byte[] buf = new byte[65536];
                    int n;
                    while ((n = ds.Read(buf, 0, buf.Length)) > 0)
                    {
                        if (result.Length + n > MaxContentBytes) throw new NotUsable("中身が大きすぎる");
                        result.Write(buf, 0, n);
                    }
                }
                byte[] data = result.ToArray();
                // DeflateStream は途中で切れていても黙って終わるので、検査の値で確かめる
                uint a = 1, s = 0;
                foreach (byte v in data) { a = (a + v) % 65521; s = (s + a) % 65521; }
                int e = o.DataStart + o.DataLength - 4;
                if (((s << 16) | a) != (((uint)pdf[e] << 24) | ((uint)pdf[e + 1] << 16) | ((uint)pdf[e + 2] << 8) | pdf[e + 3])) throw new NotUsable("中身が壊れている");
                return data;
            }
        }

        /// <summary>資源の中の画像の名前 → 透明な部分を持つか。</summary>
        static Dictionary<string, bool> MaskedImages(Dictionary<int, PdfObject> objects, List<KeyValuePair<string, string>> resources)
        {
            Dictionary<string, bool> r = new Dictionary<string, bool>();
            string xo = Find(resources, "/XObject");
            if (xo == null) return r;
            foreach (KeyValuePair<string, string> e in ParseDict(xo))
            {
                int no;
                if (!TryParseRef(e.Value, out no)) throw new NotUsable("画像の参照が想定と違う");
                PdfObject o = Lookup(objects, no);
                if (o.Get("/Subtype") != "/Image") continue; // 使われていれば、名前がないので「使えない」になる
                r[e.Key] = o.Get("/SMask") != null || o.Get("/Mask") != null;
            }
            return r;
        }

        /// <summary>
        /// 使わなくなった資源を外したページの辞書。背景の透明な画像などが残っていると、描かれなくても Ghostscript が
        /// 「透明度のあるページ」と見て、全体を画像にするおそれがある。
        /// </summary>
        static string BuildPage(List<KeyValuePair<string, string>> page, List<KeyValuePair<string, string>> resources, HashSet<string> used)
        {
            StringBuilder sb = new StringBuilder("<<");
            foreach (KeyValuePair<string, string> e in page)
            {
                if (e.Key != "/Resources") { sb.Append(e.Key).Append(' ').Append(e.Value).Append('\n'); continue; }
                sb.Append("/Resources<<");
                foreach (KeyValuePair<string, string> k in resources)
                {
                    if (k.Key != "/ExtGState" && k.Key != "/XObject" && k.Key != "/Pattern" && k.Key != "/Shading")
                    {
                        sb.Append(k.Key).Append(' ').Append(k.Value).Append('\n');
                        continue;
                    }
                    StringBuilder keep = new StringBuilder();
                    foreach (KeyValuePair<string, string> v in ParseDict(k.Value))
                        if (used.Contains(v.Key)) keep.Append(v.Key).Append(' ').Append(v.Value).Append('\n');
                    if (keep.Length > 0) sb.Append(k.Key).Append("<<").Append(keep).Append(">>");
                }
                sb.Append(">>\n");
            }
            return sb.Append(">>").ToString();
        }

        /// <summary>元の PDF はそのままにして、変えたページと中身を末尾に足す（PDF の決まった更新のしかた）。</summary>
        static byte[] Append(byte[] pdf, Trailer trailer, int pageNo, string page, int contentNo, byte[] content)
        {
            using (MemoryStream ms = new MemoryStream(pdf.Length + content.Length + 4096))
            {
                ms.Write(pdf, 0, pdf.Length);
                Put(ms, "\n");
                long p1 = ms.Position;
                Put(ms, pageNo + " 0 obj\n" + page + "\nendobj\n");
                long p2 = ms.Position;
                Put(ms, contentNo + " 0 obj\n<</Length " + content.Length + ">>\nstream\n");
                ms.Write(content, 0, content.Length);
                Put(ms, "\nendstream\nendobj\n");
                long x = ms.Position;
                Put(ms, "xref\n" + pageNo + " 1\n" + p1.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n\r\n"
                    + contentNo + " 1\n" + p2.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n\r\n"
                    + "trailer\n<</Size " + trailer.Size + "/Root " + trailer.Root + "/Prev " + trailer.StartXref + ">>\nstartxref\n" + x + "\n%%EOF\n");
                return ms.ToArray();
            }
        }

        static void Put(Stream s, string text)
        {
            byte[] b = Latin1.GetBytes(text);
            s.Write(b, 0, b.Length);
        }

        // ===== ページの中身（描く命令の列） =====

        static HashSet<string> Words(string s) { return new HashSet<string>(s.Split(' ')); }

        // あとの命令にも効く設定（取り除く印の中でも残す。PowerPoint は、変わらない設定を次の図形で書き直さないため）
        static readonly HashSet<string> StateOps = Words("gs rg RG g G k K w J j M d i ri cs CS sc SC scn SCN Tc Tw Tz TL Tf Tr Ts");
        // 塗る・線を引く・文字を描く
        static readonly HashSet<string> PaintOps = Words("f F f* S s B B* b b* Tj TJ");
        // そのほかの知っている命令
        static readonly HashSet<string> OtherOps = Words("m l c v y h re n W W* sh BT ET Td TD Tm T* ' \"");
        // 引数に資源の名前を取る命令
        static readonly HashSet<string> NameOps = Words("gs Do sh cs CS scn SCN");

        // 道すじを作る命令
        static readonly HashSet<string> PathOps = Words("m l c v y h re");

        /// <summary>
        /// PowerPoint が出す背景の形（命令の並び）。ページ全体に切り抜いてから、単色・グラデーション・模様で塗るか、画像を 1 枚置く。
        /// 背景なしなら空。手もとの PDF 642 個は、全部このどれかだった（2026-12-22 に確かめた）。
        /// </summary>
        static readonly Regex BackgroundOps = new Regex(@"^(q re W\* n gs (g|rg|cs scn) re f\* Q |gs q re W\* n cm Do Q )?$", RegexOptions.CultureInvariant);

        static byte[] RemoveArtifacts(byte[] c, int footers, BBox media, Dictionary<string, bool> images, HashSet<string> used)
        {
            Lexer x = new Lexer(c, 0);
            MemoryStream result = new MemoryStream(c.Length);
            // 引数は場所だけ覚える（座標の数は多く、使わないものまで文字列にすると遅い）
            List<int> args = new List<int>();
            int marks = 0, depth = 0, q = 0, found = 0;
            int opStart = -1;  // 今の命令の、最初の引数の場所
            int copied = 0;    // ここまでは写した（または捨てた）
            bool removing = false, painted = false;
            bool text = false, path = false;                 // BT … ET の中か、塗っていない道すじが残っているか
            StringBuilder background = new StringBuilder();   // 最初の印の中の命令の並び

            while (x.Next())
            {
                if (opStart < 0) opStart = x.Start;
                if (x.IsOperand) { args.Add(x.Start); args.Add(x.Pos); continue; }
                string op = x.Text;
                if (op == "BMC" || op == "BDC")
                {
                    if (depth++ == 0)
                    {
                        if (q != 0 || text || path) throw new NotUsable("印の始まりが想定と違う");
                        string[] a = Texts(c, args);
                        bool footer = IsFooter(op, a);
                        if (marks == 0 && (op != "BMC" || a.Length != 1 || a[0] != "/Artifact")) throw new NotUsable("最初の印が背景でない");
                        if (footer) found++;
                        removing = marks++ == 0 || footer;
                        if (removing) { result.Write(c, copied, opStart - copied); copied = x.Pos; }
                    }
                    else if (removing) throw new NotUsable("取り除く印が入れ子になっている");
                }
                else if (op == "EMC")
                {
                    if (--depth < 0 || (depth == 0 && (q != 0 || text || path))) throw new NotUsable("印の終わりが想定と違う");
                    if (depth == 0)
                    {
                        // 最初の印が背景でないと、利用者の図形を黙って消してしまう
                        if (marks == 1 && !BackgroundOps.IsMatch(background.ToString())) throw new NotUsable("最初の印の中身が、背景の形でない");
                        if (removing) { copied = x.Pos; Put(result, "\n"); }
                        removing = false;
                    }
                }
                else
                {
                    if (depth == 0) throw new NotUsable("印の外に命令がある: " + Short(op));
                    bool state = StateOps.Contains(op);
                    if (marks == 1)
                    {
                        if (background.Length > 100) throw new NotUsable("最初の印の中身が、背景の形でない");
                        background.Append(op).Append(' ');
                        if (op == "re" && !CoversPage(Texts(c, args), media)) throw new NotUsable("最初の印の中身が、背景の形でない（ページ全体を覆っていない）");
                    }
                    if (op == "BT" || op == "ET")
                    {
                        if (text == (op == "BT")) throw new NotUsable("BT と ET が合わない");
                        text = !text;
                    }
                    if (PathOps.Contains(op)) path = true;
                    else if (op == "n" || PaintOps.Contains(op)) path = false;
                    // この 2 つは、文字の設定（字の間隔、行の送り）もいっしょに変える。設定だけを取り出して残すことができない
                    if (removing && q == 0 && (op == "\"" || op == "TD")) throw new NotUsable("取り除く印が、あとの文字の設定を変えている");
                    if (op == "q") q++;
                    else if (op == "Q") { if (--q < 0) throw new NotUsable("q と Q が合わない"); }
                    else if (op == "cm" || op == "W" || op == "W*")
                    {
                        // 取り除く印の中で、座標や切り抜きをあとまで変えていたら、消すと後ろの図形がずれる
                        if (removing && q == 0) throw new NotUsable("取り除く印が、あとの図形の座標を変えている");
                    }
                    else if (op == "Do")
                    {
                        bool masked;
                        string[] a = Texts(c, args);
                        if (a.Length != 1 || !images.TryGetValue(a[0], out masked)) throw new NotUsable("画像でないものを描いている");
                        // 影・ぼかしなどの画像は、その前に何も描かれていないと、PowerPoint が置く大きさを少し（約 0.36 pt）変える。
                        // 直接出した PDF では背景が先に描かれているので、背景のないコピーから出したときと合わない
                        if (!removing && masked && !painted) throw new NotUsable("影などの画像が最初に描かれている");
                    }
                    else if (PaintOps.Contains(op)) { if (!removing) painted = true; }
                    else if (!state && !OtherOps.Contains(op)) throw new NotUsable("知らない命令がある: " + Short(op));

                    if (removing && state && q == 0)
                    {
                        result.Write(c, opStart, x.Pos - opStart);
                        Put(result, "\n");
                    }
                    if ((!removing || (state && q == 0)) && NameOps.Contains(op))
                        foreach (string a in Texts(c, args)) if (a[0] == '/') used.Add(a);
                }
                args.Clear();
                opStart = -1;
            }
            if (args.Count != 0 || depth != 0 || q != 0) throw new NotUsable("中身が途中で終わっている");
            if (marks == 0) throw new NotUsable("印がない");
            if (found != footers) throw new NotUsable("番号・フッター・日付の数が合わない（PDF " + found + "、スライド " + footers + "）");
            result.Write(c, copied, c.Length - copied);
            return result.ToArray();
        }

        static bool CoversPage(string[] a, BBox media)
        {
            double[] v = new double[4];
            if (a.Length != 4) return false;
            for (int i = 0; i < 4; i++) if (!double.TryParse(a[i], NumberStyles.Float, CultureInfo.InvariantCulture, out v[i]) || double.IsNaN(v[i]) || double.IsInfinity(v[i])) return false;
            return new BBox(v[0], v[1], v[0] + v[2], v[1] + v[3]).Contains(media, 0.5);
        }

        static string[] Texts(byte[] c, List<int> ranges)
        {
            string[] r = new string[ranges.Count / 2];
            for (int i = 0; i < r.Length; i++) r[i] = Latin1.GetString(c, ranges[2 * i], ranges[2 * i + 1] - ranges[2 * i]);
            return r;
        }

        /// <summary>スライド番号・フッター・日付の印か。</summary>
        static bool IsFooter(string op, string[] args)
        {
            if (args.Length == 0 || args[0] != "/Artifact" || op == "BMC") return false;
            // 説明の付いた /Artifact は、番号などのほかに見たことがない
            if (args.Length != 2 || !args[1].StartsWith("<<", StringComparison.Ordinal) || Find(ParseDict(args[1]), "/Type") != "/Pagination") throw new NotUsable("知らない種類の印がある");
            return true;
        }

        static string Short(string s) { return s.Length <= 20 ? s : s.Substring(0, 20) + "…"; }

        // ===== 字句 =====

        static bool TryParseInt(string s, out int v) { return int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out v); }

        /// <summary>「12 0 R」の形。</summary>
        static bool TryParseRef(string s, out int no)
        {
            no = 0;
            if (s == null) return false;
            string[] p = s.Trim().Split(' ');
            return p.Length == 3 && p[1] == "0" && p[2] == "R" && TryParseInt(p[0], out no);
        }

        /// <summary>辞書を、名前と値（書いてあるまま。参照は「12 0 R」）の並びにする。入れ子の中は分けない。</summary>
        static List<KeyValuePair<string, string>> ParseDict(string dict)
        {
            if (dict.Length < 4 || !dict.StartsWith("<<", StringComparison.Ordinal)) throw new NotUsable("辞書の形が想定と違う");
            List<KeyValuePair<string, string>> r = new List<KeyValuePair<string, string>>();
            HashSet<string> keys = new HashSet<string>();
            Lexer x = new Lexer(Latin1.GetBytes(dict.Substring(2, dict.Length - 4)), 0);
            string key = null, value = null;
            int tokens = 0;
            while (x.Next())
            {
                string t = x.Text;
                if (key != null && (value == null || t[0] != '/'))
                {
                    // つなぐたびに写すので、字句が多いと時間が 2 乗で延びる
                    if (++tokens > MaxValueTokens) throw new NotUsable("辞書の形が想定と違う");
                    value = value == null ? t : value + " " + t;
                    continue;
                }
                if (key != null) r.Add(new KeyValuePair<string, string>(key, value));
                if (t[0] != '/' || !keys.Add(t)) throw new NotUsable("辞書の形が想定と違う");
                key = t;
                value = null;
                tokens = 0;
            }
            if (key != null)
            {
                if (value == null) throw new NotUsable("辞書の形が想定と違う");
                r.Add(new KeyValuePair<string, string>(key, value));
            }
            return r;
        }

        /// <summary>PDF の字句を 1 つずつ読む。文字列・配列・辞書は、中身ごと 1 つにまとめる。</summary>
        sealed class Lexer
        {
            readonly byte[] b;
            public int Pos;
            public int Start; // 今の字句の始まり

            public Lexer(byte[] data, int pos) { b = data; Pos = pos; }

            public string Text { get { return Latin1.GetString(b, Start, Pos - Start); } }
            public bool Is(char c1, char c2) { return Pos - Start >= 2 && b[Start] == c1 && b[Start + 1] == c2; }

            /// <summary>命令の名前ではなく、引数（数、名前、文字列など）か。</summary>
            public bool IsOperand
            {
                get
                {
                    byte c = b[Start];
                    if ((c >= '0' && c <= '9') || c == '+' || c == '-' || c == '.' || c == '/' || c == '(' || c == '<' || c == '[') return true;
                    if (c != 't' && c != 'f' && c != 'n') return false;
                    string t = Text;
                    return t == "true" || t == "false" || t == "null";
                }
            }

            public bool StartsWith(string s)
            {
                if (s.Length > b.Length - Pos) return false;
                for (int i = 0; i < s.Length; i++) if (b[Pos + i] != s[i]) return false;
                return true;
            }

            public string NextString() { return Next() ? Text : null; }

            public void SkipLineEnd()
            {
                if (Pos < b.Length && b[Pos] == '\r') Pos++;
                if (Pos < b.Length && b[Pos] == '\n') Pos++;
            }

            static bool IsSpace(byte c) { return c == ' ' || c == '\n' || c == '\r' || c == '\t' || c == 0 || c == '\f'; }
            static bool IsDelimiter(byte c) { return c == '(' || c == ')' || c == '<' || c == '>' || c == '[' || c == ']' || c == '{' || c == '}' || c == '/' || c == '%'; }

            public bool Next()
            {
                SkipSpace();
                if (Pos >= b.Length) return false;
                int start = Pos;
                // 入れ子は、再帰ではなく積み上げで数える（深すぎる PDF でスタックを使い切ると、PowerPoint ごと落ちるため）
                bool[] isDict = null;
                int depth = 0;
                for (;;)
                {
                    SkipSpace();
                    if (Pos >= b.Length) throw new NotUsable("字句が途中で切れている");
                    byte c = b[Pos];
                    bool two = Pos + 1 < b.Length && b[Pos + 1] == c;
                    if (c == '[' || (c == '<' && two))
                    {
                        if (isDict == null) isDict = new bool[MaxDepth];
                        if (depth >= MaxDepth) throw new NotUsable("入れ子が深すぎる");
                        isDict[depth++] = c == '<';
                        Pos += c == '<' ? 2 : 1;
                    }
                    else if (c == ']' || (c == '>' && two))
                    {
                        if (depth == 0 || isDict[--depth] != (c == '>')) throw new NotUsable("かっこが合わない");
                        Pos += c == '>' ? 2 : 1;
                    }
                    else ReadSimple(c);
                    if (depth == 0) break;
                }
                Start = start;
                return true;
            }

            void SkipSpace()
            {
                while (Pos < b.Length)
                {
                    if (IsSpace(b[Pos])) Pos++;
                    else if (b[Pos] == '%') { while (Pos < b.Length && b[Pos] != '\n' && b[Pos] != '\r') Pos++; }
                    else return;
                }
            }

            void ReadSimple(byte c)
            {
                if (c == '(')
                {
                    int level = 0;
                    for (; Pos < b.Length; Pos++)
                    {
                        if (b[Pos] == '\\') Pos++;
                        else if (b[Pos] == '(') level++;
                        else if (b[Pos] == ')' && --level == 0) { Pos++; return; }
                    }
                    throw new NotUsable("文字列が閉じていない");
                }
                if (c == '<')
                {
                    while (Pos < b.Length && b[Pos] != '>') Pos++;
                    if (Pos >= b.Length) throw new NotUsable("文字列が閉じていない");
                    Pos++;
                    return;
                }
                if (c == '/') Pos++;
                else if (IsDelimiter(c)) throw new NotUsable("想定しない記号がある");
                while (Pos < b.Length && !IsSpace(b[Pos]) && !IsDelimiter(b[Pos])) Pos++;
            }
        }
    }
}
