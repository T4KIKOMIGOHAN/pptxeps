using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using PptxEps.Core;

namespace PptxEps.Tests
{
    /// <summary>日本語の文字にかかわる試験（外字の画像、PC にない書体、名前の切り方）。</summary>
    static class JapaneseTextTests
    {
        static readonly Encoding L1 = Encoding.GetEncoding(28591);
        static Action<bool, string> check;

        public static void Run(Action<bool, string> c)
        {
            check = c;
            TestStencil();
            TestStencilUntouched();
            TestStencilConvert();
            TestInstalled();
            TestEmbeddedList();
            TestMissingWarning();
            TestScanStopped();
            TestNames();
            TestFontNames();
        }

        // PowerPoint（16.0.14326）が外字を描くときと同じ並び（1 色の画像と、字の形の SMask）。型紙は 8×2 で、左半分だけが字
        const string Color = "/Type/XObject/Subtype/Image/Width 2/Height 2/ColorSpace[/Indexed/DeviceRGB 1 <FF0000FFFFFF>] /BitsPerComponent 1/Interpolate false/SMask 6 0 R/Length 2";
        const string Mask = "/Type/XObject/Subtype/Image/Width 8/Height 2/ColorSpace/DeviceGray/BitsPerComponent 1/Length 2";
        // 並びが違っても同じ意味
        const string MaskSorted = "/BitsPerComponent 1/ColorSpace /DeviceGray/Height 2/Length 2/Subtype/Image/Type/XObject/Width 8";

        static byte[] Pdf(string color, string mask, string maskData, string more)
        {
            StringBuilder sb = new StringBuilder("%PDF-1.7\n");
            string content = "q 80 0 0 20 10 10 cm /I Do Q 0 0 1 rg 10 50 5 5 re f";
            string[] objects =
            {
                "<</Type/Catalog/Pages 2 0 R>>", "<</Type/Pages/Count 1/Kids[3 0 R]>>",
                "<</Type/Page/Parent 2 0 R/MediaBox[0 0 100 60]/Contents 4 0 R/Group<</Type/Group/S/Transparency/CS/DeviceRGB>>/Resources<</XObject<</I 5 0 R>>>>>>",
                "<</Length " + content.Length + ">>\nstream\n" + content + "\nendstream",
                "<<" + color + ">>\nstream\n\0\0\nendstream", "<<" + mask + ">>\nstream\n" + maskData + "\nendstream"
            };
            int[] at = new int[objects.Length];
            for (int i = 0; i < objects.Length; i++) { at[i] = sb.Length; sb.Append(i + 1).Append(" 0 obj\n").Append(objects[i]).Append("\nendobj\n"); }
            sb.Append(more);
            int x = sb.Length;
            sb.Append("xref\n0 7\n0000000000 65535 f\r\n");
            foreach (int a in at) sb.Append(a.ToString("D10")).Append(" 00000 n\r\n");
            sb.Append("trailer\n<</Size 7/Root 1 0 R>>\nstartxref\n").Append(x).Append("\n%%EOF\n");
            return L1.GetBytes(sb.ToString());
        }

        const string LeftHalf = "\u00F0\u00F0";

        static void TestStencil()
        {
            byte[] pdf = Pdf(Color, Mask, LeftHalf, "");
            string before = L1.GetString(pdf);
            int n;
            byte[] r = PdfStencil.Rewrite(pdf, out n);
            string s = L1.GetString(r);
            check(n == 1 && r.Length == pdf.Length, "型抜き: 1 個、長さは同じ");
            check(s.Contains("/Mask 6 0 R /Length 2>>") && !s.Contains("/SMask"), "型抜き: 画像の側");
            check(s.Contains("/Height 2/ImageMask true       /Decode[1 0]       /Length 2>>") && !s.Contains("/DeviceGray"), "型抜き: 型紙の側");
            string sorted = L1.GetString(PdfStencil.Rewrite(Pdf(Color, MaskSorted, LeftHalf, ""), out n));
            check(n == 1 && sorted.Contains("<</Decode[1 0]       /ImageMask true        /Height 2"), "型抜き: 並びが違っても同じ");
            check(L1.GetString(pdf) == before, "型抜き: 渡した PDF は変えない");
            check(s.Substring(s.IndexOf("xref")) == before.Substring(before.IndexOf("xref")), "型抜き: 相互参照表はそのまま");
            byte[] again = PdfStencil.Rewrite(r, out n);
            check(n == 0 && ReferenceEquals(again, r), "型抜き: 2 回目は何もしない");
        }

        static void Same(string name, byte[] pdf)
        {
            int n;
            byte[] r = PdfStencil.Rewrite(pdf, out n);
            check(n == 0 && ReferenceEquals(r, pdf), "型抜きにしない: " + name);
        }

        static void TestStencilUntouched()
        {
            Same("透明度が 8 ビット", Pdf(Color, Mask.Replace("/BitsPerComponent 1/", "/BitsPerComponent 8/"), new string('\u0080', 16), ""));
            Same("透明度が 16 ビット", Pdf(Color, Mask.Replace("/BitsPerComponent 1/", "/BitsPerComponent 16/"), new string('\u0080', 32), ""));
            Same("白黒が逆の印がある", Pdf(Color, Mask.Replace("/Height", "/Decode[1 0]/Height"), LeftHalf, ""));
            Same("名前の続きがある", Pdf(Color, Mask.Replace("/DeviceGray", "/DeviceGrayX"), LeftHalf, ""));
            Same("Matte がある", Pdf(Color, Mask + "/Matte[0]", LeftHalf, ""));
            Same("色の決め方が違う", Pdf(Color, Mask.Replace("/DeviceGray", " 9 0 R"), LeftHalf, ""));
            Same("型紙がない", Pdf(Color.Replace("6 0 R", "9 0 R"), Mask, LeftHalf, ""));
            Same("型紙の番号が 2 つある", Pdf(Color, Mask, LeftHalf, "6 0 obj\n<<" + Mask + ">>\nstream\nab\nendstream\nendobj\n"));
            Same("もう Mask がある", Pdf(Color + "/Mask 9 0 R", Mask, LeftHalf, ""));
            Same("透明度がない", Pdf(Color.Replace("/SMask 6 0 R", ""), Mask, LeftHalf, ""));
            Same("途中で切れている", L1.GetBytes("5 0 obj\n<</Subtype/Image/SMask 6 0 R"));
            Same("番号だけ", L1.GetBytes("\n5 0 obj"));
            Same("空", new byte[0]);
            // 同じ型紙を、書き換えられない画像も使っているときは、どちらも変えない
            Same("ほかの画像と共有", Pdf(Color, Mask, LeftHalf, "7 0 obj\n<<" + Color + "/Mask 9 0 R>>\nstream\nab\nendstream\nendobj\n"));
        }

        static void TestStencilConvert()
        {
            using (TempDir t = new TempDir("stencil"))
            {
                string pdf = t.File("g.pdf");
                File.WriteAllBytes(pdf, Pdf(Color, Mask, LeftHalf, ""));
                ConvertResult r = PdfToEps.Convert(pdf, new ConvertOptions(), CancellationToken.None);
                check(!r.PageRasterized, "外字の画像があっても、ページ全体は画像にならない");
                // 型紙の左半分（x = 10〜50）だけが描かれる。白黒が逆なら右半分（50〜90）になる
                byte[] eps = r.Eps;
                string probe = t.File("p.eps");
                File.WriteAllBytes(probe, eps);
                GsResult g = Ghostscript.Run(Ghostscript.Find(), new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bbox", "-dEPSCrop", "p.eps" }, t.Path, 60000, CancellationToken.None);
                BBox b;
                check(g.Ok && Ghostscript.TryParseBBoxOutput(g.StdOut + "\n" + g.StdErr, out b) && Math.Abs(b.Llx - 10) < 0.6 && Math.Abs(b.Urx - 50) < 0.6
                    && Math.Abs(b.Lly - 10) < 0.6 && Math.Abs(b.Ury - 55) < 0.6, "型抜きの向きが合っている: " + g.StdErr);

                // 本物の半透明（8 ビット）は、今までどおり全体が画像になり、注意が出る
                File.WriteAllBytes(pdf, Pdf(Color, Mask.Replace("/BitsPerComponent 1/", "/BitsPerComponent 8/").Replace("/Length 2", "/Length 16"), new string('\u0080', 16), ""));
                r = PdfToEps.Convert(pdf, new ConvertOptions(), CancellationToken.None);
                check(r.PageRasterized && r.Warnings.Count > 0, "本物の半透明は、今までどおり画像になる");
            }
        }

        static void TestInstalled()
        {
            foreach (string f in new[] { "Arial", "arial", "Times New Roman", "@Arial", "+mn-ea", "+mj-lt", "", null })
                check(FontCheck.IsInstalled(f), "ある書体: " + f);
            foreach (string f in new[] { "pptXeps no such font", "そんな書体はない", "@そんな書体はない", new string('あ', 40), "a\\b:*?", "..", "." })
                check(!FontCheck.IsInstalled(f), "ない書体: " + f);
            // 試験をする Windows に、この書体が入っていないこともある
            foreach (string f in new[] { "N", "NP", "NK" })
                check(FontCheck.IsInstalled("UD デジタル 教科書体 " + f + "-R") == FontCheck.IsInstalled("UD デジタル 教科書体 " + f), "前の Windows での名前: " + f);
        }

        static void TestMissingWarning()
        {
            using (TempDir t = new TempDir("missing"))
            {
                string pdf = t.File("m.pdf");
                File.WriteAllBytes(pdf, Pdf(Color, Mask, LeftHalf, ""));
                ConvertOptions o = new ConvertOptions();
                o.MissingShapes.Add(PdfToEps.ShapeLabel("題", "ヒラギノ角ゴ ProN W3"));
                string w = string.Join("\n", PdfToEps.Convert(pdf, o, CancellationToken.None).Warnings.ToArray());
                check(w.Contains("この PC に見つからない書体") && w.Contains("「題」（ヒラギノ角ゴ ProN W3）"), "ない書体の注意: " + w);
            }
        }

        /// <summary>図形を調べるのを途中でやめたら、注意が 1 つ増えるだけで、EPS は同じ。</summary>
        static void TestScanStopped()
        {
            using (TempDir t = new TempDir("stopped"))
            {
                string pdf = t.File("s.pdf");
                File.WriteAllBytes(pdf, Pdf(Color, Mask, LeftHalf, ""));
                ConvertOptions o = new ConvertOptions();
                ConvertResult a = PdfToEps.Convert(pdf, o, CancellationToken.None);
                o.ScanStopped = true;
                ConvertResult b = PdfToEps.Convert(pdf, o, CancellationToken.None);
                check(!string.Join("", a.Warnings.ToArray()).Contains("途中でやめました"), "調べ終えたら、途中でやめた注意は出ない");
                check(b.Warnings.Count == a.Warnings.Count + 1 && string.Join("", b.Warnings.ToArray()).Contains("途中でやめました"), "途中でやめた注意が 1 つ増える");
                check(Undated(a.Eps) == Undated(b.Eps), "途中でやめても EPS は同じ（作成日時などを除く）");
            }
        }

        static string Undated(byte[] eps)
        {
            return System.Text.RegularExpressions.Regex.Replace(System.Text.Encoding.GetEncoding(28591).GetString(eps), @"(?m)^%%(CreationDate|Invocation).*$", "");
        }

        static void TestEmbeddedList()
        {
            string xml = "<p:presentation><p:embeddedFontLst><p:embeddedFont><p:font typeface=\"源ノ角ゴシック\" charset=\"-128\"/><p:regular r:id=\"rId1\"/></p:embeddedFont>"
                + "<p:embeddedFont><p:font pitchFamily=\"2\" typeface=\"A &amp; B\"/></p:embeddedFont></p:embeddedFontLst><p:defaultTextStyle><a:latin typeface=\"Osaka\"/></p:defaultTextStyle></p:presentation>";
            List<string> l = FontCheck.EmbeddedFonts(xml);
            check(l.Count == 2 && l[0] == "源ノ角ゴシック" && l[1] == "A & B", "埋め込まれた書体の名前: " + string.Join("|", l.ToArray()));
            check(FontCheck.EmbeddedFonts("").Count == 0 && FontCheck.EmbeddedFonts("<p:presentation/>").Count == 0, "埋め込まれた書体がない");
        }

        static void TestNames()
        {
            string yoshi = char.ConvertFromUtf32(0x20BB7), kids = "葛" + char.ConvertFromUtf32(0xE0100), ga = "か\u3099";
            check(Names.Cut("短い", 40) == "短い" && Names.Cut(null, 5) == "" && Names.Cut("", 5) == "", "短い名前はそのまま");
            check(Names.Cut("あいう", 2) == "あい", "ふつうの字で切る");
            check(Names.Cut("あ" + yoshi + "野", 2) == "あ" && Names.Cut("あ" + yoshi + "野", 3) == "あ" + yoshi, "2 つで 1 字の文字の途中で切らない");
            check(Names.Cut("あ" + kids + "城", 2) == "あ" && Names.Cut("あ" + kids + "城", 3) == "あ" && Names.Cut("あ" + kids + "城", 4) == "あ" + kids, "異体字の印の手前で切らない");
            check(Names.Cut("あ" + ga + "い", 2) == "あ" && Names.Cut("あ" + ga + "い", 3) == "あ" + ga, "分けた濁点の手前で切らない");
            check(Names.Cut(yoshi, 1).Length == 1, "切れる場所がなくても止まらない");
            string label = PdfToEps.ShapeLabel(new string('あ', 39) + yoshi + "後ろ", "");
            check(label == "「" + new string('あ', 39) + "…」", "図形の名前: " + label);

            check(FileUtil.DefaultEpsName("図 圧縮機", 3, null) == "図 圧縮機_3.eps", "既定のファイル名");
            check(FileUtil.DefaultEpsName("a/b:c*d", 1, null) == "a_b_c_d_1.eps" && FileUtil.DefaultEpsName("  ", 1, null) == "figure_1.eps" && FileUtil.DefaultEpsName(null, 2, null) == "figure_2.eps", "使えない字・空の名前");
            string longName = FileUtil.DefaultEpsName(string.Concat(System.Linq.Enumerable.Repeat(yoshi + "あ", 100)), 12, null);
            check(longName.Length <= 110 && longName.EndsWith("_12.eps") && !char.IsHighSurrogate(longName[longName.Length - 8]), "長い名前: " + longName.Length);
        }

        /// <summary>Helvetica と Times は、Windows では Arial と Times New Roman で描かれ、PDF には名前だけが入る。</summary>
        static void TestFontNames()
        {
            Func<string, string> f = x => L1.GetString(FontMap.RenameHelvetica(L1.GetBytes(x)));
            check(f("<</BaseFont/Helvetica/Encoding/X>>") == "<</BaseFont/ArialMT  /Encoding/X>>", "Helvetica");
            check(f("<</FontName/Helvetica>>") == "<</FontName/ArialMT  >>", "Helvetica（書体の説明）");
            check(f("/BaseFont/Helvetica,Bold/") == "/BaseFont/Arial-BoldMT  /" && f("/BaseFont/Helvetica,Italic/") == "/BaseFont/Arial-ItalicMT  /"
                && f("/BaseFont/Helvetica,BoldItalic/") == "/BaseFont/Arial-BoldItalicMT  /", "Helvetica の太字・斜体");
            foreach (string same in new[] { "/BaseFont/BCDEEE+Helvetica/", "/BaseFont/Helvetica-Light/", "/BaseFont/HelveticaNeue/", "/BaseFont/Helvetica,", "/BaseFont/Helvetica", "/ActualText(Helvetica)/", "" })
                check(f(same) == same, "変えない名前: " + same);
        }
    }
}
