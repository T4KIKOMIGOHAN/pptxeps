using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using PptxEps.Core;

namespace PptxEps.Tests
{
    /// <summary>共通部品の試験。使い方: CoreTests.exe [PDF のあるフォルダ]</summary>
    static partial class Program
    {
        static int failed, passed;
        static readonly Encoding L1 = Encoding.GetEncoding(28591);

        static void Check(bool cond, string name)
        {
            if (cond) { passed++; }
            else { failed++; Console.WriteLine("NG: " + name); }
        }

        static void Near(double a, double b, double tol, string name)
        {
            Check(Math.Abs(a - b) <= tol, name + " (" + a + " vs " + b + ")");
        }

        static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;
            Log.Component = "tests";
            try
            {
                TestBBox();
                TestImages();
                TestQuote();
                TestEpsParse();
                TestEpsRewrite();
                TestDosEps();
                TestBBoxOutput();
                TestBundledGhostscript();
                TestUpdateInfo();
                TestSetupParts();
                TestVcRedist();
                TestLatexName();
                TestAtomicWrite();
                TestViewMath();
                TestMarginParse();
                TestWaitingGhostscript();
                TestPreparedConvert();
                TestTempDir();
                TestLimits();
                TestSlowStart();
                TestHostileEps();
                TestPdfBackground();
                TestPdfBackgroundReal();
                TestFonts();
                TestJapanese();
                TestEnvironments(); // EnvTests.cs
                JapaneseTextTests.Run(Check);
                if (args.Length > 0) TestConvert(args[0]);
            }
            catch (Exception ex)
            {
                failed++;
                Console.WriteLine("例外: " + ex);
            }
            Console.WriteLine("passed=" + passed + " failed=" + failed);
            return failed == 0 ? 0 : 1;
        }

        static void TestBBox()
        {
            BBox b = new BBox(48.1, 68.14, 179.08, 132.14).RoundOutward();
            Check(b.Llx == 48 && b.Lly == 68 && b.Urx == 180 && b.Ury == 133, "RoundOutward");
            BBox c = new BBox(0, 0, 283.0000001, 170.9999999).RoundOutward();
            Check(c.Urx == 283 && c.Ury == 171, "RoundOutward の誤差の吸収");
            BBox n = new BBox(-0.5, -1.2, 10, 10).RoundOutward();
            Check(n.Llx == -1 && n.Lly == -2, "負の値の切り下げ");
            BBox s = new BBox(10, 20, 5, 1);
            Check(s.Llx == 5 && s.Lly == 1 && s.Urx == 10 && s.Ury == 20, "逆向きの正規化");
            Check(new BBox(0, 0, 0, 5).IsEmpty, "幅 0 は空");
            Check(new BBox(0, 0, 283.46, 170.08).ToIntegerString() == "0 0 284 171", "整数の文字列");
            Check(new BBox(-0.00001, 0, 1.5, 2.25).ToHiResString() == "0 0 1.5 2.25", "小数の文字列");
            Near(BBox.MmToPt(25.4), 72, 1e-9, "mm→pt");
            BBox p;
            Check(BBox.TryParse(" 1 2.5 3e1 4 ", out p) && p.Urx == 30, "TryParse");
            Check(!BBox.TryParse("1 2 3", out p), "TryParse 3 個は不可");
            Check(!BBox.TryParse("(atend)", out p), "TryParse atend は不可");
            Check(new BBox(0, 0, 10, 10).Contains(new BBox(-0.5, 0, 10.5, 10), 0.6), "Contains の許容差");
            Check(!new BBox(0, 0, 10, 10).Contains(new BBox(-1, 0, 10, 10), 0.6), "Contains のはみ出し");
            BBox i1 = new BBox(0, 0, 10, 10).Intersect(new BBox(5, 5, 20, 20));
            Check(i1.Llx == 5 && i1.Lly == 5 && i1.Urx == 10 && i1.Ury == 10, "Intersect");
            Check(new BBox(0, 0, 10, 10).Intersect(new BBox(20, 20, 30, 30)).IsEmpty, "Intersect 重ならない");
        }

        static void TestImages()
        {
            string prolog = "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 10 10\n%%EndComments\n/x { /ImageType 1 /Width 5 } def\n%%EndProlog\n";
            string inline = "q 1280.4 0 0 960 600 441.6 cm\nBI\n/CS/RGB\n/W 64\n/H 48\n/BPC 8\n/F[/A85\n/LZW]\nID\nJ,fQT!$hsb\nBI\nEI\n2s~>\nEI\nQ\n";
            List<ImageInfo> a = EpsFile.FindImages(L1.GetBytes(prolog + "q 0.1 0 0 0.1 0 0 cm\n" + inline + "Q\n%%EOF\n"));
            Check(a.Count == 1 && a[0].Width == 64 && a[0].Height == 48, "インライン画像（データの中の BI は数えない）: " + a.Count);
            List<ImageInfo> b = EpsFile.FindImages(L1.GetBytes(prolog + "0 0 2835.6 1701.6 re\nf*\n/BIG 1 def\n%%EOF\n"));
            Check(b.Count == 0, "画像なし（プロローグの /ImageType と BIG は数えない）: " + b.Count);
            List<ImageInfo> c = EpsFile.FindImages(L1.GetBytes(prolog + "<</Type/XObject/Subtype/Image/Width 10/Height 20>>\n" + inline + inline));
            Check(c.Count == 3 && c[0].Width == 10 && c[0].Height == 20 && c[2].Width == 64, "XObject とインライン 2 つ: " + c.Count);
            Check(EpsFile.ContainsRasterImage(L1.GetBytes(prolog + inline)) && !EpsFile.ContainsRasterImage(L1.GetBytes(prolog + "S\n")), "ContainsRasterImage");

            // ページ全体が 1 枚の画像になったかの見分け（書き出しとビューアで共通）
            BBox page = new BBox(0, 0, 960, 540);
            int dpi;
            Check(EpsFile.IsPageRasterized(new List<ImageInfo> { new ImageInfo { Width = 640, Height = 480 }, new ImageInfo { Width = 9600, Height = 5400 } }, page, out dpi) && dpi == 720, "ページ全体が画像: " + dpi);
            Check(!EpsFile.IsPageRasterized(new List<ImageInfo> { new ImageInfo { Width = 640, Height = 480 } }, page, out dpi), "縦横の比が違う写真はページ全体ではない");
            Check(!EpsFile.IsPageRasterized(new List<ImageInfo> { new ImageInfo { Width = 1280, Height = 720 } }, page, out dpi), "解像度の低い（96 dpi）写真は数えない");
            Check(!EpsFile.IsPageRasterized(new List<ImageInfo> { new ImageInfo() }, page, out dpi), "大きさの読めない画像は数えない");
            Check(!EpsFile.IsPageRasterized(null, page, out dpi) && !EpsFile.IsPageRasterized(new List<ImageInfo>(), new BBox(), out dpi), "画像なし・ページなし");
            Check(PdfToEps.ShapeLabel("Oval 2", "透明度・影") == "「Oval 2」（透明度・影）", "ShapeLabel");
            Check(PdfToEps.ShapeLabel("", null) == "「名前のない図形」", "ShapeLabel 名前なし");
            Check(PdfToEps.FormatNames(new List<string> { "「a」", "「b」（影）" }) == "「a」、「b」（影）", "FormatNames");
            Check(PdfToEps.FormatNames(new List<string> { "1", "2", "3", "4", "5", "6" }) == "1、2、3、4 ほか 2 個", "FormatNames 多いとき");
            Check(PdfToEps.FormatNames(null) == "", "FormatNames 空");
        }

        static void TestQuote()
        {
            Check(Ghostscript.QuoteArg("-sDEVICE=bbox") == "-sDEVICE=bbox", "そのまま");
            Check(Ghostscript.QuoteArg("a b") == "\"a b\"", "空白");
            Check(Ghostscript.QuoteArg("") == "\"\"", "空");
            Check(Ghostscript.QuoteArg("a\"b") == "\"a\\\"b\"", "引用符");
            Check(Ghostscript.QuoteArg("C:\\a b\\") == "\"C:\\a b\\\\\"", "末尾の \\");
            Check(Ghostscript.QuoteArg("-c <</BeginPage {pop}>>") == "\"-c <</BeginPage {pop}>>\"", "記号");
        }

        static byte[] B(string s) { return L1.GetBytes(s); }
        static string S(byte[] b) { return L1.GetString(b); }

        static void TestEpsParse()
        {
            string eps = "%!PS-Adobe-3.0 EPSF-3.0\r\n%%BoundingBox: 1 2 30 40\r\n%%HiResBoundingBox: 1.5 2.5 29.5 39.5\r\n%%Title: (t)\r\n%%EndComments\r\nnewpath\r\n";
            EpsInfo i = EpsFile.Parse(B(eps));
            Check(i.HasEpsfMarker, "EPSF の印");
            Check(i.HasBoundingBox && i.BoundingBox.Urx == 30, "BoundingBox");
            Check(i.HasHiResBoundingBox && i.HiResBoundingBox.Llx == 1.5, "HiRes");
            Check(i.FrameBox.Ury == 40, "FrameBox は整数を優先");

            string atend = "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: (atend)\n%%EndComments\nnewpath\n%%Trailer\n%%BoundingBox: 5 6 70 80\n%%EOF\n";
            EpsInfo a = EpsFile.Parse(B(atend));
            Check(a.BoundingBoxAtEnd && a.HasBoundingBox && a.BoundingBox.Ury == 80, "atend");

            string cr = "%!PS-Adobe-3.0 EPSF-3.0\r%%BoundingBox: 0 0 10 10\r%%EndComments\rnewpath\r";
            Check(EpsFile.Parse(B(cr)).BoundingBox.Urx == 10, "CR だけの改行");

            string noComments = "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 10 10\nnewpath\n%%BoundingBox: 0 0 99 99\n";
            Check(EpsFile.Parse(B(noComments)).BoundingBox.Urx == 10, "見出しのあとの %%BoundingBox は読まない");

            bool threw = false;
            try { EpsFile.Parse(B("GIF89a....")); } catch (EpsFormatException) { threw = true; }
            Check(threw, "PostScript でないものは拒否");

            string none = "%!PS-Adobe-3.0\nnewpath\n";
            EpsInfo nn = EpsFile.Parse(B(none));
            Check(!nn.HasBoundingBox && !nn.HasEpsfMarker, "外枠なし");
        }

        static void TestEpsRewrite()
        {
            string eps = "%!PS-Adobe-3.0 EPSF-3.0\r\n%%BoundingBox: 1 2 30 40\r\n%%HiResBoundingBox: 1.5 2.5 29.5 39.5\r\n%%EndComments\r\nbody \u00ff\u0080 data\r\n%%BoundingBox: 9 9 9 9\r\n";
            byte[] r = EpsFile.WithBoundingBox(B(eps), new BBox(0, 0, 284, 171), new BBox(0, 0, 283.46, 170.08));
            string s = S(r);
            Check(s.StartsWith("%!PS-Adobe-3.0 EPSF-3.0\r\n%%BoundingBox: 0 0 284 171\r\n%%HiResBoundingBox: 0 0 283.46 170.08\r\n%%EndComments\r\n"), "書き換え: " + s.Substring(0, 120));
            Check(s.EndsWith("body \u00ff\u0080 data\r\n%%BoundingBox: 9 9 9 9\r\n"), "本体と見出しの外は変えない");

            string missing = "%!PS-Adobe-3.0 EPSF-3.0\n%%Creator: x\n%%EndComments\nbody\n";
            string m2 = S(EpsFile.WithBoundingBox(B(missing), new BBox(0, 0, 10, 10), new BBox(0, 0, 9.5, 9.5)));
            Check(m2 == "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 10 10\n%%HiResBoundingBox: 0 0 9.5 9.5\n%%Creator: x\n%%EndComments\nbody\n", "ない行は足す: " + m2);

            string dup = "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: (atend)\n%%BoundingBox: 1 1 2 2\n%%EndComments\nbody\n";
            string d2 = S(EpsFile.WithBoundingBox(B(dup), new BBox(0, 0, 10, 10), new BBox(0, 0, 10, 10)));
            Check(d2 == "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 10 10\n%%HiResBoundingBox: 0 0 10 10\n%%EndComments\nbody\n", "重複は 1 行に: " + d2);
            EpsInfo i2 = EpsFile.Parse(B(d2));
            Check(i2.BoundingBox.Urx == 10 && !i2.BoundingBoxAtEnd, "書き換え後に読める");
        }

        static void TestDosEps()
        {
            Check(EpsFile.EndsWithEof(System.Text.Encoding.ASCII.GetBytes("%!PS\nshowpage\n%%EOF\n")), "EOF あり");
            Check(!EpsFile.EndsWithEof(System.Text.Encoding.ASCII.GetBytes("%!PS\nshowpage\n")), "途中で切れている");
            Check(!EpsFile.EndsWithEof(new byte[0]), "空");
            byte[] ps = B("%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 10 20\n%%EndComments\n");
            byte[] all = new byte[30 + ps.Length + 7];
            all[0] = 0xC5; all[1] = 0xD0; all[2] = 0xD3; all[3] = 0xC6;
            BitConverter.GetBytes((uint)30).CopyTo(all, 4);
            BitConverter.GetBytes((uint)ps.Length).CopyTo(all, 8);
            Buffer.BlockCopy(ps, 0, all, 30, ps.Length);
            bool dos;
            byte[] got = EpsFile.ExtractPostScript(all, out dos);
            Check(dos && got.Length == ps.Length && EpsFile.Parse(got).BoundingBox.Ury == 20, "DOS EPS");
            BitConverter.GetBytes((uint)99999).CopyTo(all, 8);
            bool threw = false;
            try { EpsFile.ExtractPostScript(all, out dos); } catch (EpsFormatException) { threw = true; }
            Check(threw, "壊れた DOS EPS は拒否");
        }

        static void TestBBoxOutput()
        {
            BBox b;
            Check(Ghostscript.TryParseBBoxOutput("%%BoundingBox: 48 68 180 133\n%%HiResBoundingBox: 48.100006 68.140053 179.099995 132.139965\n", out b)
                && Math.Abs(b.Urx - 179.099995) < 1e-9, "bbox の出力");
            Check(!Ghostscript.TryParseBBoxOutput("%%BoundingBox: 0 0 0 0\n%%HiResBoundingBox: 0.000000 0.000000 0.000000 0.000000\n", out b), "空のページ");
            Check(Ghostscript.TryParseBBoxOutput("%%BoundingBox: -3 -4 5 6\n", out b) && b.Llx == -3, "整数だけ");
            Check(Ghostscript.TryParseBBoxOutput("%%HiResBoundingBox: 1 1 2 2\n%%BoundingBox: 48 68 180 133\n%%HiResBoundingBox: 48.5 68.5 179.5 132.5\n", out b) && b.Llx == 48.5, "最後の行を使う");
            Check(!Ghostscript.TryParseBBoxOutput("%%HiResBoundingBox: 1 1 2 2\n%%BoundingBox: 0 0 0 0\n%%HiResBoundingBox: 0 0 0 0\n", out b), "最後が空のページなら、前の行は使わない");
        }

        static string Ps(GhostscriptInfo gs, string dir, string code)
        {
            GsResult r = Ghostscript.Run(gs, new[] { "-q", "-dNOSAFER", "-dNODISPLAY", "-dBATCH", "-c", code, "-f" }, dir, 60000, CancellationToken.None);
            return r.Ok ? r.StdOut.Replace("\r\n", "\n").Trim() : r.Describe();
        }

        /// <summary>同梱の Ghostscript だけを使い、外の設定に左右されないこと。</summary>
        static void TestBundledGhostscript()
        {
            GhostscriptInfo gs = Ghostscript.Find();
            Check(gs.ExePath == Path.Combine(AppInfo.InstallDir, @"gs\bin\gswin64c.exe"), "同梱のものを使う: " + gs.ExePath);
            Check(string.Join(",", Array.ConvertAll(Directory.GetFiles(gs.BinDir), Path.GetFileName)) == "gsdll64.dll,gswin64c.exe", "bin は 2 ファイルだけ");
            using (TempDir t = new TempDir("test"))
            {
                Check(Ps(gs, t.Path, "revision =only") == gs.VersionText.Replace(".", ""), "動く版が、書いてある版と同じ: " + Ps(gs, t.Path, "revision =only"));

                // 片方でも欠けたら使わない（dll がないと、別の Ghostscript の dll を使おうとするため）
                string bin = Path.Combine(t.Path, @"gs\bin");
                Directory.CreateDirectory(bin);
                foreach (string only in new[] { null, "gswin64c.exe", "gsdll64.dll" })
                {
                    foreach (string f in Directory.GetFiles(bin)) File.Delete(f);
                    if (only != null) File.WriteAllText(Path.Combine(bin, only), "x");
                    string why = null;
                    try { Ghostscript.FindIn(t.Path); } catch (GhostscriptNotFoundException ex) { why = ex.Message; }
                    Check(why != null && why.Contains("pptXeps を入れ直してください"), "欠けていれば見つからない: " + (only ?? "両方なし") + ": " + why);
                }

                // 外の設定を細工しても、読む場所と結果が変わらない
                string evil = Path.Combine(t.Path, "evil");
                Directory.CreateDirectory(evil);
                File.WriteAllText(Path.Combine(evil, "gs_init.ps"), "(EVIL) = quit\n");
                File.WriteAllText(Path.Combine(evil, "Fontmap"), "/Arial (nothing.ttf) ;\n");
                File.WriteAllText(t.File("a.eps"), "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 200 50\n%%EndComments\n/Arial findfont 30 scalefont setfont 10 10 moveto (Abg) show\n/Helvetica findfont 20 scalefont setfont 90 10 moveto (Abg) show showpage\n");
                string[] draw = { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-dEPSCrop", "-r144", "-sDEVICE=bmp16m", "-sOutputFile=out.bmp", "a.eps" };
                Func<string> look = () =>
                {
                    GsResult r = Ghostscript.Run(gs, draw, t.Path, 60000, CancellationToken.None);
                    string bmp = r.Ok ? Convert.ToBase64String(System.Security.Cryptography.SHA256.Create().ComputeHash(File.ReadAllBytes(t.File("out.bmp")))) : r.Describe();
                    return bmp + "|" + Ps(gs, t.Path, "LIBPATH == systemdict /EVIL known = (GS_DEVICE) getenv {=} {(none) =} ifelse");
                };
                string before = look();
                Check(before.Contains(@"\\gs\\bin) (%rom%") && before.IndexOf("Program Files", StringComparison.OrdinalIgnoreCase) < 0, "同梱のフォルダだけを探す: " + before);
                string[] vars = { "GS_LIB", "GS_OPTIONS", "GS_FONTPATH", "GS_DEVICE", "GS_DLL" };
                string[] values = { evil, "-dEVIL=1 -sDEVICE=nullpage -dNOSAFER", evil, "nullpage", Path.Combine(evil, "none.dll") };
                try
                {
                    for (int i = 0; i < vars.Length; i++) Environment.SetEnvironmentVariable(vars[i], values[i]);
                    string after = look();
                    Check(before == after, "環境変数を細工しても同じ結果: " + after);
                    BBox b;
                    GsResult r = Ghostscript.Run(gs, new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bbox", "-dEPSCrop", "a.eps" }, t.Path, 60000, CancellationToken.None);
                    Check(r.Ok && Ghostscript.TryParseBBoxOutput(r.StdErr, out b) && b.Llx > 9, "細工しても bbox が測れる: " + r.Describe());
                }
                finally { foreach (string v in vars) Environment.SetEnvironmentVariable(v, null); }

                // 何も手を加えずに動かした Ghostscript と、同じ絵になる
                string mine = look();
                System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo(gs.ExePath, string.Join(" ", draw));
                psi.UseShellExecute = false; psi.CreateNoWindow = true; psi.WorkingDirectory = t.Path;
                File.Delete(t.File("out.bmp"));
                using (System.Diagnostics.Process p = System.Diagnostics.Process.Start(psi)) p.WaitForExit();
                Check(mine.StartsWith(Convert.ToBase64String(System.Security.Cryptography.SHA256.Create().ComputeHash(File.ReadAllBytes(t.File("out.bmp"))))), "そのまま動かしたときと同じ絵");

                // 同梱の dll が壊れていたら、動かない（別に入れてある Ghostscript の dll を、黙って使わない）
                string broken = Path.Combine(t.Path, "broken");
                Directory.CreateDirectory(Path.Combine(broken, @"gs\bin"));
                File.Copy(gs.ExePath, Path.Combine(broken, @"gs\bin\gswin64c.exe"));
                byte[] dll = File.ReadAllBytes(Path.Combine(gs.BinDir, "gsdll64.dll"));
                for (int i = 4096; i < 12000000; i += 7) dll[i] = 0xCC;
                File.WriteAllBytes(Path.Combine(broken, @"gs\bin\gsdll64.dll"), dll);
                Check(!Ghostscript.Run(Ghostscript.FindIn(broken), new[] { "-q", "-dSAFER", "-dBATCH", "-dNODISPLAY" }, t.Path, 60000, CancellationToken.None).Ok, "壊れた dll では動かない");

                // Microsoft の部品の検査
                Check(VcRuntime.Missing().Count == 0, "この PC には Visual C++ の部品がある");
                Check(VcRuntime.MissingIn(evil).Count == 3, "ない場所では 3 つとも足りない");
            }
        }

        // 更新の情報：署名は合っているが中身がおかしいもの、を受け付けない（通信と入れる処理は tests\test_update.ps1）
        static void TestUpdateInfo()
        {
            using (var rsa = new System.Security.Cryptography.RSACryptoServiceProvider(3072))
            using (var small = new System.Security.Cryptography.RSACryptoServiceProvider(2048))
            {
                rsa.PersistKeyInCsp = small.PersistKeyInCsp = false;
                string pub = rsa.ToXmlString(false), id = PptxEps.Update.UpdateInfo.KeyId(pub);
                string good = "product=pptxeps\nversion=1.2.3\nzip=pptxeps-1.2.3.zip\nsize=1000\nsha256=" + new string('a', 64) + "\nkeyId=" + id + "\n";
                PptxEps.Update.UpdateInfo u = PptxEps.Update.UpdateInfo.Read(Sign(rsa, good), new[] { pub });
                Check(u.Version == "1.2.3" && u.Size == 1000 && u.Sha256 == new string('a', 64), "更新の情報を読む");
                foreach (string[] r in new[] {
                    new[] { "product=pptxeps", "product=other" }, new[] { "version=1.2.3", "version=1.2" }, new[] { "version=1.2.3", "version=1.2.3-beta" },
                    new[] { "version=1.2.3", "version=../1" }, new[] { "zip=pptxeps-1.2.3.zip", "zip=http://example.com/a.zip" }, new[] { "size=1000", "size=-1" },
                    new[] { "size=1000", "size=9999999999" }, new[] { "size=1000", "size=99999999999999999999" }, new[] { "sha256=a", "sha256=A" },
                    new[] { "keyId=", "keyId=0" }, new[] { "size=1000\n", "" }, new[] { "size=1000\n", "size=1000\nsize=2000\n" }, new[] { "size=1000\n", "size\n" } })
                    CheckBadUpdate(Sign(rsa, good.Replace(r[0], r[1])), pub, r[1]);
                CheckBadUpdate(Sign(small, good), small.ToXmlString(false), "短い鍵");
                CheckBadUpdate(new byte[0], pub, "空");
                byte[] b = Sign(rsa, good);
                b[b.Length - 2] ^= 1;
                CheckBadUpdate(b, pub, "1 ビット違う");
            }
        }

        // インストーラの部品（入れる・外すの全体は tests\test_setup.ps1）
        static void TestSetupParts()
        {
            // ソースの場所は、更新の取り先と同じ持ち主の名前から作る。決まっていなければ空で、画面にも出さない
            string owner = PptxEps.Update.UpdateConfig.Owner, url = BuildInfo.SourceUrl;
            Check(url == (owner.Length == 0 ? "" : "https://github.com/" + owner + "/pptxeps/tree/v" + AppInfo.Version), "ソースの場所: " + url);
            Check(AppInfo.LicenseText.Contains("ソース") == (url.Length > 0) && AppInfo.LicenseText.Contains(url), "画面に出すソースの場所: " + AppInfo.LicenseText);

            // 起動のときの守り：相対パスは、作業フォルダを変える前に絶対パスにする
            string cwd = Environment.CurrentDirectory;
            Check(string.Join("|", SafeStart.FullPaths(new[] { "図 a.eps" })) == Path.Combine(cwd, "図 a.eps"), "相対パス");
            Check(string.Join("|", SafeStart.FullPaths(new[] { "--x", @"C:\a b\c.eps" })) == @"--x|C:\a b\c.eps", "絶対パスはそのまま");
            Check(string.Join("|", SafeStart.FullPaths(new[] { "--snapshot", "a.eps", "b.png", "fit", "500" })) == "--snapshot|" + Path.Combine(cwd, "a.eps") + "|" + Path.Combine(cwd, "b.png") + "|fit|500", "--snapshot はファイルの 2 つだけ");
            Check(SafeStart.FullPaths(new string[0]).Length == 0 && SafeStart.FullPaths(new[] { "a<|>.eps" })[0] == "a<|>.eps" && SafeStart.FullPaths(new[] { "" })[0] == "", "引数なし、直せない形");

            // 元に戻せなかったときは、画面の文を変える
            PptxEps.Setup.Undo undo = new PptxEps.Setup.Undo();
            int done = 0;
            undo.Add("1", () => done++);
            Check(undo.Rollback() && done == 1, "全部戻せた");
            undo.Add("1", () => done++);
            undo.Add("2", () => { throw new IOException("試験"); });
            Check(!undo.Rollback() && done == 2, "戻せないものがあれば false。残りは戻す");
            Exception ex = new IOException("x");
            Check(PptxEps.Setup.InstallCore.StateAfterFailure(ex).Contains("状態のまま"), "戻せたときの文");
            ex.Data["pptxeps.NotRestored"] = true;
            Check(PptxEps.Setup.InstallCore.StateAfterFailure(ex).Contains("戻しきれません"), "戻せなかったときの文");

            using (TempDir t = new TempDir("test"))
            {
                // 動いている exe のあるフォルダは、1 つも欠けさせずに残す
                string dir = Path.Combine(t.Path, "1.0.0"), sub = Path.Combine(dir, "gs");
                Directory.CreateDirectory(sub);
                File.WriteAllText(Path.Combine(dir, "a.txt"), "x");
                File.WriteAllText(Path.Combine(sub, "b.txt"), "x");
                string exe = Path.Combine(dir, "run.exe");
                File.Copy(Environment.GetEnvironmentVariable("ComSpec"), exe);
                System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo(exe, "/d /k");
                psi.UseShellExecute = false; psi.CreateNoWindow = true; psi.RedirectStandardInput = true; psi.RedirectStandardOutput = true;
                psi.WorkingDirectory = Environment.SystemDirectory;
                using (System.Diagnostics.Process p = System.Diagnostics.Process.Start(psi))
                {
                    p.StandardOutput.Read(); // 動き出すまで待つ
                    bool discarded = PptxEps.Setup.Files.TryDiscard(dir);
                    Check(!p.HasExited && !discarded && File.Exists(exe) && File.Exists(Path.Combine(dir, "a.txt")) && File.Exists(Path.Combine(sub, "b.txt")), "動いている exe のフォルダは残す");
                    p.Kill();
                    p.WaitForExit();
                }
                File.SetAttributes(Path.Combine(dir, "a.txt"), FileAttributes.ReadOnly);
                bool gone = false;
                for (int i = 0; i < 20 && !gone; i++) { gone = PptxEps.Setup.Files.TryDiscard(dir); if (!gone) Thread.Sleep(100); }
                Check(gone && Directory.GetFileSystemEntries(t.Path).Length == 0, "終わったあとなら消す");

                // keep だけを残して消す
                string root = Path.Combine(t.Path, "root"), keep = Path.Combine(root, "keep.exe");
                Directory.CreateDirectory(Path.Combine(root, "versions"));
                foreach (string f in new[] { keep, Path.Combine(root, "a.exe"), Path.Combine(root, @"versions\keep.exe") }) File.WriteAllText(f, "x");
                PptxEps.Setup.Files.DeleteTree(root, keep);
                Check(string.Join("|", Directory.GetFileSystemEntries(root)) == keep, "keep だけが残る");
                PptxEps.Setup.Files.DeleteTree(root);
                Check(!Directory.Exists(root), "keep なしなら全部消える");
            }
        }

        /// <summary>ファイルの中に署名が入っている exe を、フォルダから max 個まで探す（カタログで署名されたものは数えない）。</summary>
        static List<string> SignedFiles(string dir, bool microsoft, int max)
        {
            List<string> found = new List<string>();
            string[] files;
            try { files = Directory.GetFiles(dir, "*.exe"); } catch (Exception) { return found; }
            foreach (string f in files)
            {
                if (found.Count == max) break;
                try
                {
                    if (new FileInfo(f).Length > 20000000) continue;
                    string who = System.Security.Cryptography.X509Certificates.X509Certificate.CreateFromSignedFile(f).Subject;
                    if (who.Contains("O=Microsoft Corporation") == microsoft) found.Add(f);
                }
                catch (Exception) { }
            }
            return found;
        }

        static PptxEps.Setup.Authenticode Signature(string path)
        {
            // 失効の情報は取りに行かない（試験では、外へ通信しない）
            using (FileStream f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)) return PptxEps.Setup.Authenticode.Read(f, false);
        }

        // Microsoft の部品：取りに行く場所と、署名の検査（取って実行するまでの流れは tests\test_update.ps1）
        static void TestVcRedist()
        {
            Check(PptxEps.Setup.VcRedistSource.Start == "https://aka.ms/vs/17/release/vc_redist.x64.exe" && PptxEps.Setup.VcRedistSource.OnlineRevocation, "取りに行く場所は決まっている");
            foreach (string s in new[] { VcRuntime.Url, "https://download.visualstudio.microsoft.com/download/pr/x/VC_redist.x64.exe" })
                Check(PptxEps.Setup.VcRedistSource.Allowed(new Uri(s)), "Microsoft の場所: " + s);
            foreach (string s in new[] { "http://aka.ms/a", "http://127.0.0.1:8080/a", "https://127.0.0.1/a", "https://aka.ms:444/a", "https://evilmicrosoft.com/a", "https://microsoft.com.evil.example/a", "https://aka.ms@evil.example/a", "file:///C:/a.exe", "ftp://download.microsoft.com/a" })
                Check(!PptxEps.Setup.VcRedistSource.Allowed(new Uri(s)), "Microsoft の場所ではない: " + s);

            List<string> ms = SignedFiles(Environment.SystemDirectory, true, 12);
            Check(ms.Count > 0, "Microsoft の署名がある exe が見つかる");
            foreach (string f in ms)
            {
                PptxEps.Setup.Authenticode a = Signature(f);
                Check(a.WhyNotMicrosoft == null && a.MicrosoftRoot, "Microsoft の署名: " + f + ": " + a.WhyNotMicrosoft);
            }
            // 前に入れた本物の vc_redist の控えがあれば、それも調べる（読むだけ）
            string cache = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "Package Cache");
            int real = 0;
            if (Directory.Exists(cache))
                foreach (string d in Directory.GetDirectories(cache))
                {
                    string f = Path.Combine(d, "VC_redist.x64.exe");
                    if (!File.Exists(f)) continue;
                    real++;
                    string why = Signature(f).WhyNotMicrosoft;
                    Check(why == null, "本物の vc_redist: " + why);
                }
            if (real == 0) Console.WriteLine("注意: この PC に vc_redist の控えがないので、本物の署名は試していない");

            // 署名は有効だが、Microsoft ではないもの
            List<string> others = new List<string>();
            foreach (string d in Directory.GetDirectories(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)))
            {
                if (others.Count >= 3) break;
                foreach (string f in SignedFiles(d, false, 1)) if (Signature(f).Error == 0) others.Add(f);
            }
            if (others.Count == 0) Console.WriteLine("注意: Microsoft 以外の署名がある exe が見つからないので、試していない");
            foreach (string f in others)
            {
                PptxEps.Setup.Authenticode a = Signature(f);
                Check(a.Organization.Length > 0 && !a.MicrosoftRoot && a.WhyNotMicrosoft.Contains("組織が違う"), "Microsoft 以外の署名: " + f + ": " + a.WhyNotMicrosoft);
                a.Organization = "Microsoft Corporation"; // 組織の名前だけをまねたとき
                Check(a.WhyNotMicrosoft != null && a.WhyNotMicrosoft.Contains("根"), "名前だけでは通らない: " + f);
            }

            using (TempDir t = new TempDir("test"))
            {
                Check(Signature(System.Reflection.Assembly.GetExecutingAssembly().Location).WhyNotMicrosoft != null, "署名なし");
                byte[] b = File.ReadAllBytes(ms[0]);
                File.WriteAllBytes(t.File("same.exe"), b);
                Check(Signature(t.File("same.exe")).WhyNotMicrosoft == null, "写しも、中身が同じなら通る");
                foreach (int at in new[] { 0x50, b.Length / 3, b.Length / 2 })
                {
                    byte[] c = (byte[])b.Clone();
                    c[at] ^= 1;
                    File.WriteAllBytes(t.File("bad.exe"), c);
                    Check(Signature(t.File("bad.exe")).WhyNotMicrosoft != null, "1 バイトの改ざん: " + at);
                }
                File.WriteAllBytes(t.File("cut.exe"), new ArraySegment<byte>(b, 0, b.Length - 100).ToArray());
                Check(Signature(t.File("cut.exe")).WhyNotMicrosoft != null, "途中で切れたもの");
                File.WriteAllBytes(t.File("empty.exe"), new byte[0]);
                Check(Signature(t.File("empty.exe")).WhyNotMicrosoft != null, "空");
            }
        }

        static byte[] Sign(System.Security.Cryptography.RSACryptoServiceProvider rsa, string body)
        {
            byte[] b = Encoding.ASCII.GetBytes(body);
            string sig = Convert.ToBase64String(rsa.SignData(b, System.Security.Cryptography.CryptoConfig.MapNameToOID("SHA256")));
            return Encoding.ASCII.GetBytes(sig + "\n" + body);
        }

        static void CheckBadUpdate(byte[] file, string key, string name)
        {
            bool refused = false;
            try { PptxEps.Update.UpdateInfo.Read(file, new[] { key }); }
            catch (PptxEps.Update.BadUpdateException) { refused = true; }
            Check(refused, "更新の情報を断る: " + name.Trim());
        }

        static void TestLatexName()
        {
            Check(FileUtil.LatexNameWarning(@"C:\a b\fig_1-a.eps") == null, "安全な名前（フォルダの空白は見ない）");
            Check(FileUtil.LatexNameWarning(@"C:\x\図 1.eps") != null, "日本語と空白");
            Check(FileUtil.LatexNameWarning(@"C:\x\fig.v2.eps") != null, "2 つの .");
            Check(FileUtil.LatexNameWarning(@"C:\x\fig#1.eps") != null, "#");
        }

        static void TestAtomicWrite()
        {
            string dir = Path.Combine(Path.GetTempPath(), "pptxepsTest-" + Guid.NewGuid().ToString("N").Substring(0, 6));
            Directory.CreateDirectory(dir);
            try
            {
                string f = Path.Combine(dir, "テスト 図.eps");
                FileUtil.WriteAtomically(f, B("one"));
                FileUtil.WriteAtomically(f, B("two!"));
                Check(S(File.ReadAllBytes(f)) == "two!", "置き換え");
                Check(Directory.GetFiles(dir).Length == 1, "一時ファイルが残らない");
                using (new FileStream(f, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    bool threw = false;
                    try { FileUtil.WriteAtomically(f, B("three")); } catch (IOException) { threw = true; } catch (UnauthorizedAccessException) { threw = true; }
                    Check(threw, "ほかで開かれていると失敗する");
                }
                Check(S(File.ReadAllBytes(f)) == "two!", "失敗しても前の中身が残る");
                Check(Directory.GetFiles(dir).Length == 1, "失敗しても一時ファイルが残らない");
            }
            finally { Directory.Delete(dir, true); }
        }

        static void TestViewMath()
        {
            PptxEps.Viewer.ViewState v = new PptxEps.Viewer.ViewState();
            BBox r = new BBox(0, 0, 200, 100);
            v.Fit(r, 800, 600, 16);
            // 横が決め手：(800-32)/200 = 3.84
            Near(v.Scale, 3.84, 1e-9, "Fit の倍率");
            Near(v.ToScreenX(100), 400, 1e-9, "Fit で真ん中 X");
            Near(v.ToScreenY(50), 300, 1e-9, "Fit で真ん中 Y");
            Near(v.ToScreenY(100), 300 - 50 * 3.84, 1e-9, "y は上向き");

            // マウスの下の点が動かない
            double dx = v.ToDocX(123), dy = v.ToDocY(77);
            v.ZoomAt(2.5, 123, 77);
            Near(v.ToDocX(123), dx, 1e-9, "ZoomAt で点が動かない X");
            Near(v.ToDocY(77), dy, 1e-9, "ZoomAt で点が動かない Y");
            Near(v.Scale, 3.84 * 2.5, 1e-9, "ZoomAt の倍率");

            // 限界
            v.ZoomAt(1e9, 0, 0);
            Near(v.Zoom, PptxEps.Viewer.ViewState.MaxZoom, 1e-9, "最大倍率");
            v.ZoomAt(1e-12, 0, 0);
            Near(v.Zoom, PptxEps.Viewer.ViewState.MinZoom, 1e-9, "最小倍率");
            v.ZoomAt(double.NaN, 0, 0);
            Check(!double.IsNaN(v.Scale), "NaN を無視");

            // 画面の外へ飛ばしても戻る
            v.Fit(r, 800, 600, 16);
            v.Pan(100000, 100000);
            v.Clamp(r, 800, 600, 48);
            Check(v.ToScreenX(r.Llx) <= 800 - 48 + 1e-9 && v.ToScreenY(r.Ury) <= 600 - 48 + 1e-9, "Clamp（右下へ飛ばした）");
            v.Pan(-300000, -300000);
            v.Clamp(r, 800, 600, 48);
            Check(v.ToScreenX(r.Urx) >= 48 - 1e-9 && v.ToScreenY(r.Lly) >= 48 - 1e-9, "Clamp（左上へ飛ばした）");

            BBox vis = v.Visible(800, 600);
            Near(vis.Width, 800 / v.Scale, 1e-9, "見えている幅");
            BBox ir;
            Check(PptxEps.Viewer.ViewState.Intersect(new BBox(0, 0, 10, 10), new BBox(5, 5, 20, 20), out ir) && ir.Llx == 5 && ir.Urx == 10, "重なり");
            Check(!PptxEps.Viewer.ViewState.Intersect(new BBox(0, 0, 10, 10), new BBox(11, 0, 20, 10), out ir), "重ならない");
            Near(PptxEps.Viewer.ViewState.NextZoomStep(1, true), 1.5, 1e-9, "次の段");
            Near(PptxEps.Viewer.ViewState.NextZoomStep(1, false), 0.75, 1e-9, "前の段");
            Near(PptxEps.Viewer.ViewState.NextZoomStep(1.2, false), 1, 1e-9, "前の段（間から）");
            Near(PptxEps.Viewer.ViewState.NextZoomStep(64, true), 64, 1e-9, "最大の段");
        }

        static void TestMarginParse()
        {
            // アドインの余白の入力の読み取り（アドインの dll を参照しないよう、同じ決まりをここで確かめる）
            Check(Settings.MaxMarginMm == 50, "余白の上限");
        }

        // ===== 先に起動しておく Ghostscript =====

        static readonly string[] BoxOpts = { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bbox" };

        static string[] BoxArgs(params string[] more)
        {
            List<string> a = new List<string>(BoxOpts);
            a.AddRange(more);
            return a.ToArray();
        }

        /// <summary>ページごとに 1 つずつ四角を描いた PDF（xref は書かず、Ghostscript に作り直させる）。</summary>
        static byte[] SamplePdf(int pages)
        {
            StringBuilder sb = new StringBuilder("%PDF-1.4\n1 0 obj\n<</Type/Catalog/Pages 2 0 R>>\nendobj\n2 0 obj\n<</Type/Pages/Count " + pages + "/Kids[");
            for (int i = 0; i < pages; i++) sb.Append((3 + 2 * i) + " 0 R ");
            sb.Append("]>>\nendobj\n");
            for (int i = 0; i < pages; i++)
            {
                string c = (10 + 100 * i) + " 20 30 40 re f";
                sb.Append((3 + 2 * i) + " 0 obj\n<</Type/Page/Parent 2 0 R/MediaBox[0 0 400 300]/Contents " + (4 + 2 * i) + " 0 R>>\nendobj\n");
                sb.Append((4 + 2 * i) + " 0 obj\n<</Length " + c.Length + ">>\nstream\n" + c + "\nendstream\nendobj\n");
            }
            sb.Append("trailer\n<</Root 1 0 R>>\n%%EOF\n");
            return B(sb.ToString());
        }

        static bool Alive(int pid)
        {
            try { using (System.Diagnostics.Process p = System.Diagnostics.Process.GetProcessById(pid)) return !p.HasExited; }
            catch (ArgumentException) { return false; }
        }

        static void KillPid(int pid)
        {
            using (System.Diagnostics.Process p = System.Diagnostics.Process.GetProcessById(pid)) { p.Kill(); p.WaitForExit(5000); }
        }

        /// <summary>同じことを、ふつうの起動と、待たせておいた起動でして、結果が同じかを見る。</summary>
        static GsResult SameAsNormal(GhostscriptInfo gs, string dir, string name, params string[] more)
        {
            string[] args = BoxArgs(more);
            GsResult a = Ghostscript.Run(gs, args, dir, 60000, CancellationToken.None);
            GsResult b;
            int pid;
            using (WaitingGhostscript w = new WaitingGhostscript(gs, args, dir))
            {
                pid = w.WaitForProcessId();
                Thread.Sleep(300); // 起動が終わって、待っているところまで進める
                Check(pid != 0 && Alive(pid), name + ": 合図まで待っている");
                b = w.Run(60000, CancellationToken.None);
            }
            Check(a.ExitCode == b.ExitCode && a.Ok == b.Ok, name + ": 終了コードが同じ " + a.ExitCode + " / " + b.ExitCode);
            Check(a.StdOut == b.StdOut && a.StdErr == b.StdErr, name + ": 出力が同じ\n" + a.Describe() + "\n" + b.Describe());
            Check(!Alive(pid), name + ": 残らない");
            return b;
        }

        static void TestWaitingGhostscript()
        {
            GhostscriptInfo gs = Ghostscript.Find();
            string dir;
            using (TempDir t = new TempDir("test"))
            {
                dir = t.Path;
                File.WriteAllBytes(t.File("two.pdf"), SamplePdf(2));
                File.WriteAllBytes(t.File("bad.pdf"), B("%PDF-1.7\nbroken\n"));
                string head = "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 50 50\n%%EndComments\n";
                File.WriteAllBytes(t.File("ok.eps"), B(head + "5 6 10 12 rectfill\nshowpage\n%%EOF\n"));
                File.WriteAllBytes(t.File("bad.eps"), B(head + "5 6 10 12 rectfill\nfoobar\nshowpage\n%%EOF\n"));
                File.WriteAllBytes(t.File("loop.eps"), B(head + "{} loop\n%%EOF\n"));
                // 許していないファイルを読もうとする EPS（-dSAFER が効いていれば失敗する）
                string secret = Path.Combine(Path.GetTempPath(), "pptxepsTest-" + Guid.NewGuid().ToString("N").Substring(0, 6) + ".txt");
                File.WriteAllText(secret, "x");
                File.WriteAllBytes(t.File("read.eps"), B(head + "(" + secret.Replace('\\', '/') + ") (r) file pop\nshowpage\n%%EOF\n"));

                BBox b;
                GsResult r = SameAsNormal(gs, dir, "2 ページの PDF の 1 ページ目", "-dFirstPage=1", "-dLastPage=1", "two.pdf");
                Check(r.Ok && Ghostscript.TryParseBBoxOutput(r.StdErr, out b) && Math.Abs(b.Llx - 10) < 0.1 && r.StdErr.IndexOf("110") < 0, "1 ページ目だけ: " + r.StdErr);
                r = SameAsNormal(gs, dir, "2 ページ目", "-dFirstPage=2", "-dLastPage=2", "two.pdf");
                Check(r.Ok && Ghostscript.TryParseBBoxOutput(r.StdErr, out b) && Math.Abs(b.Llx - 110) < 0.1, "2 ページ目だけ: " + r.StdErr);
                r = SameAsNormal(gs, dir, "EPS", "-dEPSCrop", "ok.eps");
                Check(r.Ok, "EPS は成功");
                SameAsNormal(gs, dir, "壊れた PDF", "bad.pdf");
                r = SameAsNormal(gs, dir, "壊れた EPS", "-dEPSCrop", "bad.eps");
                Check(!r.Ok && r.ExitCode != 0 && r.Describe().IndexOf("foobar") >= 0, "壊れた EPS は失敗して、理由がわかる");
                r = SameAsNormal(gs, dir, "ないファイル", "none.pdf");
                Check(!r.Ok && r.ExitCode != 0 && r.Describe().IndexOf("none.pdf") >= 0, "ないファイルは失敗して、理由がわかる");
                r = SameAsNormal(gs, dir, "-dSAFER", "-dEPSCrop", "read.eps");
                Check(!r.Ok && r.StdOut.IndexOf("invalidfileaccess") >= 0, "-dSAFER が効いている: " + r.Describe());
                File.Delete(secret);

                // 標準入力の文字コードが UTF-8 だと、.NET は起動した直後に BOM を書く。それを合図と間違えない
                Encoding oldIn = null;
                try { oldIn = Console.InputEncoding; Console.InputEncoding = Encoding.UTF8; } catch (IOException) { }
                try { SameAsNormal(gs, dir, "BOM", "-dEPSCrop", "ok.eps"); }
                finally { try { if (oldIn != null) Console.InputEncoding = oldIn; } catch (IOException) { } }

                int pid;
                // 時間切れ（待っていた時間は数えない）
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "loop.eps"), dir))
                {
                    pid = w.WaitForProcessId();
                    r = w.Run(400, CancellationToken.None);
                    Check(r.TimedOut && !r.Ok && !Alive(pid), "時間切れで止まる");
                }
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "ok.eps"), dir))
                {
                    w.WaitForProcessId();
                    Thread.Sleep(1200);
                    Check(w.Run(1000, CancellationToken.None).Ok, "待っていた時間は、時間切れに数えない");
                }
                // 取り消し（動いている途中、始める前）
                using (CancellationTokenSource cts = new CancellationTokenSource())
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "loop.eps"), dir))
                {
                    pid = w.WaitForProcessId();
                    cts.CancelAfter(300);
                    r = w.Run(60000, cts.Token);
                    Check(r.Cancelled && !r.TimedOut && !Alive(pid), "途中の取り消しで止まる");
                }
                using (CancellationTokenSource cts = new CancellationTokenSource())
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "ok.eps"), dir))
                {
                    pid = w.WaitForProcessId();
                    cts.Cancel();
                    Check(w.Run(60000, cts.Token).Cancelled && !Alive(pid), "始める前の取り消しで止まる");
                }
                // 使わずに片付ける（起動の途中でも）
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("ok.eps"), dir)) pid = w.WaitForProcessId();
                Check(pid != 0 && !Alive(pid), "使わずに片付けると残らない");
                WaitingGhostscript early = new WaitingGhostscript(gs, BoxArgs("ok.eps"), dir);
                early.Dispose();
                early.Dispose();
                pid = early.WaitForProcessId();
                Check(pid == 0 || !Alive(pid), "起動の途中で片付けても残らない");
                bool threw = false;
                try { early.Run(1000, CancellationToken.None); } catch (ObjectDisposedException) { threw = true; }
                Check(threw, "片付けたものは使えない");

                // 使えないときは、ふつうに起動し直す
                long log0 = LogLength();
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "ok.eps"), dir))
                {
                    KillPid(w.WaitForProcessId());
                    r = w.Run(60000, CancellationToken.None);
                    Check(r.Ok && Ghostscript.TryParseBBoxOutput(r.StdErr, out b), "先に終わっていたら起動し直す: " + r.Describe());
                    Check(LogFrom(log0).IndexOf("起動し直す（先に終わっていた") >= 0, "起動し直したことが記録に残る");
                }
                // 起動のときだけフォルダがない（起動に失敗する）→ あとからできたので、起動し直すと動く
                log0 = LogLength();
                string later = t.File("later");
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "ok.eps"), later))
                {
                    Check(w.WaitForProcessId() == 0, "起動に失敗する");
                    Directory.CreateDirectory(later);
                    File.Copy(t.File("ok.eps"), Path.Combine(later, "ok.eps"));
                    Check(w.Run(60000, CancellationToken.None).Ok, "起動に失敗していたら起動し直す");
                    Check(LogFrom(log0).IndexOf("起動し直す（起動できなかった") >= 0, "起動に失敗したことが記録に残る");
                }

                // KillRunning は待っているものも止める。止めたものは起動し直さない
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "ok.eps"), dir))
                {
                    pid = w.WaitForProcessId();
                    Ghostscript.KillRunning();
                    Thread.Sleep(200);
                    Check(!Alive(pid), "KillRunning で待っているものも止まる");
                    log0 = LogLength();
                    Check(!w.Run(60000, CancellationToken.None).Ok && LogFrom(log0).IndexOf("起動し直す") < 0, "KillRunning で止めたものは起動し直さない");
                }
                using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("-dEPSCrop", "ok.eps"), dir))
                {
                    Ghostscript.KillRunning(); // 起動の途中
                    pid = w.WaitForProcessId();
                    Thread.Sleep(200);
                    Check(pid == 0 || !Alive(pid), "KillRunning で起動の途中のものも止まる");
                }
                Check(Ghostscript.Run(gs, BoxArgs("-dEPSCrop", "ok.eps"), dir, 60000, CancellationToken.None).Ok, "KillRunning のあとも、新しく動かせる");
            }
            Check(!Directory.Exists(dir), "一時フォルダを消せる");
        }

        static long LogLength()
        {
            try { return new FileInfo(Log.FilePath).Length; } catch (IOException) { return 0; }
        }

        static string LogFrom(long pos)
        {
            using (FileStream fs = new FileStream(Log.FilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (StreamReader r = new StreamReader(fs, Encoding.UTF8))
            {
                if (pos <= fs.Length) fs.Position = pos; // 途中で記録が新しいファイルに変わったら、はじめから
                return r.ReadToEnd();
            }
        }

        /// <summary>
        /// 日付・題名と、Ghostscript のコマンドラインを書き残したコメント（%%Invocation と、その続きの %%+）を除いた EPS。
        /// 先に起動すると、コマンドラインに合図を待つ部分が増えるので、このコメントだけは変わる。
        /// </summary>
        static string WithoutDates(byte[] eps)
        {
            StringBuilder sb = new StringBuilder();
            bool invocation = false;
            foreach (string line in S(eps).Split('\n'))
            {
                invocation = line.StartsWith("%%Invocation") || (invocation && line.StartsWith("%%+"));
                if (!invocation && !line.StartsWith("%%CreationDate") && !line.StartsWith("%%Title")) sb.Append(line).Append('\n');
            }
            return sb.ToString();
        }

        static void CheckGone(PreparedConvert p, int[] pids, string name)
        {
            bool alive = false;
            foreach (int id in pids) if (Alive(id)) alive = true;
            Check(pids.Length == 3 && !alive && !Directory.Exists(p.WorkDir), name + ": Ghostscript と一時フォルダが残らない");
        }

        static void TestPreparedConvert()
        {
            using (TempDir t = new TempDir("test"))
            {
                string two = t.File("two.pdf"), bad = t.File("bad.pdf");
                File.WriteAllBytes(two, SamplePdf(2));
                File.WriteAllBytes(bad, B("%PDF-1.7\nbroken\n"));
                ConvertOptions o = new ConvertOptions();
                o.Mode = FrameMode.Figure;

                ConvertResult a = PdfToEps.Convert(two, o, CancellationToken.None);
                PreparedConvert p = PdfToEps.Prepare();
                int[] ids = p.WaitForProcessIds();
                ConvertResult b = PdfToEps.Convert(two, o, CancellationToken.None, p);
                Check(WithoutDates(a.Eps) == WithoutDates(b.Eps) && a.Frame.Contains(new BBox(10, 20, 40, 60), 0.1) && a.Frame.Urx < 42, "先に起動しても同じ EPS: " + a.Frame);
                Check(string.Join("", a.Warnings.ToArray()) == string.Join("", b.Warnings.ToArray()), "先に起動しても同じ注意");
                CheckGone(p, ids, "成功のあと");
                p.Dispose(); // 何回呼んでもよい

                // 使わない（保存先を選ぶのをやめた、PowerPoint が PDF を作れなかった）
                p = PdfToEps.Prepare();
                ids = p.WaitForProcessIds();
                p.Dispose();
                CheckGone(p, ids, "使わなかったとき");

                // 失敗の文が、先に起動しないときと同じ
                string m1 = null, m2 = null;
                try { PdfToEps.Convert(bad, o, CancellationToken.None); } catch (ExportException ex) { m1 = ex.Message; }
                p = PdfToEps.Prepare();
                ids = p.WaitForProcessIds();
                try { PdfToEps.Convert(bad, o, CancellationToken.None, p); } catch (ExportException ex) { m2 = ex.Message; }
                Check(m1 != null && m1 == m2, "壊れた PDF の失敗の文が同じ: " + m1 + " / " + m2);
                CheckGone(p, ids, "壊れた PDF のあと");

                // PDF がない、設定がおかしい（変換を始める前の失敗）
                p = PdfToEps.Prepare();
                ids = p.WaitForProcessIds();
                bool threw = false;
                try { PdfToEps.Convert(t.File("none.pdf"), o, CancellationToken.None, p); } catch (FileNotFoundException) { threw = true; }
                Check(threw, "PDF がないと失敗する");
                CheckGone(p, ids, "PDF がないとき");
                ConvertOptions wrong = new ConvertOptions();
                wrong.MarginMm = -1;
                p = PdfToEps.Prepare();
                ids = p.WaitForProcessIds();
                threw = false;
                try { PdfToEps.Convert(two, wrong, CancellationToken.None, p); } catch (ExportException) { threw = true; }
                Check(threw, "余白がおかしいと失敗する");
                CheckGone(p, ids, "余白がおかしいとき");

                // 取り消し
                using (CancellationTokenSource cts = new CancellationTokenSource())
                {
                    cts.Cancel();
                    p = PdfToEps.Prepare();
                    ids = p.WaitForProcessIds();
                    threw = false;
                    try { PdfToEps.Convert(two, o, cts.Token, p); } catch (OperationCanceledException) { threw = true; }
                    Check(threw, "取り消しは OperationCanceledException");
                    CheckGone(p, ids, "取り消したとき");
                }

                // 待っている間に外から止められても、書き出しは成功する
                p = PdfToEps.Prepare();
                ids = p.WaitForProcessIds();
                foreach (int id in ids) KillPid(id);
                b = PdfToEps.Convert(two, o, CancellationToken.None, p);
                Check(WithoutDates(a.Eps) == WithoutDates(b.Eps), "全部止められていても、起動し直して同じ EPS");
                CheckGone(p, ids, "起動し直したあと");
            }
        }

        // ===== 一時フォルダ、上限、起動の遅れ、細工された EPS =====

        static string OldDir(string root, string name, double days)
        {
            string d = Path.Combine(root, name);
            Directory.CreateDirectory(d);
            File.WriteAllText(Path.Combine(d, "a.txt"), "x");
            Directory.SetLastWriteTimeUtc(d, DateTime.UtcNow.AddDays(-days));
            return d;
        }

        static void Junction(string link, string target)
        {
            System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo(Environment.GetEnvironmentVariable("ComSpec"), "/c mklink /J \"" + link + "\" \"" + target + "\"");
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            using (System.Diagnostics.Process p = System.Diagnostics.Process.Start(psi)) { p.StandardOutput.ReadToEnd(); p.WaitForExit(); }
            Check(Directory.Exists(link) && (File.GetAttributes(link) & FileAttributes.ReparsePoint) != 0, "ジャンクションを作れる");
        }

        static void TestTempDir()
        {
            // 置き場所
            string made;
            using (TempDir t = new TempDir("conv"))
            {
                made = t.Path;
                Check(made.StartsWith(Path.Combine(AppInfo.DataDir, "tmp") + "\\conv-", StringComparison.OrdinalIgnoreCase) && Directory.Exists(made), "%LOCALAPPDATA% の下に作る: " + made);
            }
            Check(!Directory.Exists(made), "使い終わると消える");

            using (TempDir t = new TempDir("test"))
            {
                // 片付けるのは、自分が作る名前の、本物の、1 日以上前のフォルダだけ
                string root = Path.Combine(t.Path, "root"), outside = OldDir(t.Path, "outside", 3);
                string[] gone = { OldDir(root, "conv-0123456789ab", 2), OldDir(root, "ppt-0123456789ab", 2), OldDir(root, "view-abcdefabcdef", 2) };
                string[] kept = { OldDir(root, "conv-1123456789ab", 0.9), OldDir(root, "conv-0123456789a", 2), OldDir(root, "conv-0123456789abc", 2),
                    OldDir(root, "conv-2123456789AB", 2), OldDir(root, "test-0123456789ab", 2), OldDir(root, "docs", 2) };
                string link = Path.Combine(root, "view-0123456789ab");
                Junction(link, outside);
                Directory.SetLastWriteTimeUtc(outside, DateTime.UtcNow.AddDays(-3));
                TempDir.CleanupOld(root);
                foreach (string d in gone) Check(!Directory.Exists(d), "古い残りを消す: " + d);
                foreach (string d in kept) Check(File.Exists(Path.Combine(d, "a.txt")), "消さない: " + d);
                Check(Directory.Exists(link) && File.Exists(Path.Combine(outside, "a.txt")), "ジャンクションは消さず、先もたどらない");

                // 置き場所そのものがジャンクションなら、使わない・片付けない
                string elsewhere = Path.Combine(t.Path, "elsewhere"), rootLink = Path.Combine(t.Path, "rootlink");
                string victim = OldDir(elsewhere, "conv-0123456789ab", 2);
                Junction(rootLink, elsewhere);
                TempDir.CleanupOld(rootLink);
                Check(Directory.Exists(victim), "ジャンクションの置き場所は片付けない");
                string second = Path.Combine(t.Path, "second");
                using (TempDir u = new TempDir("conv", rootLink, second))
                    Check(u.Path.StartsWith(second + "\\") && Directory.GetDirectories(elsewhere).Length == 1, "ジャンクションの置き場所は使わず、次へ進む");
                Directory.Delete(rootLink);
                Directory.Delete(link);

                // 作れないとき（同じ名前のファイルがある）は、次の場所。どこにも作れなければ誤り
                string file = t.File("file");
                File.WriteAllText(file, "x");
                using (TempDir u = new TempDir("conv", null, file, second)) Check(u.Path.StartsWith(second + "\\"), "作れないときは次の場所");
                bool threw = false;
                try { new TempDir("conv", file); } catch (IOException) { threw = true; }
                Check(threw, "どこにも作れないと IOException");

                // 利用者名が ASCII でない PC：フォルダのパスに日本語と空白があっても、Ghostscript が動く
                GhostscriptInfo gs = Ghostscript.Find();
                using (TempDir u = new TempDir("conv", Path.Combine(t.Path, "利用者 名前é")))
                {
                    File.WriteAllBytes(u.File("in.pdf"), SamplePdf(1));
                    GsResult r = Ghostscript.Run(gs, new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=eps2write", "-sOutputFile=out.eps", "in.pdf" }, u.Path, 60000, CancellationToken.None);
                    Check(r.Ok && File.Exists(u.File("out.eps")), "日本語のフォルダで変換できる: " + r.Describe());
                    using (WaitingGhostscript w = new WaitingGhostscript(gs, BoxArgs("in.pdf"), u.Path)) { w.WaitForProcessId(); r = w.Run(60000, CancellationToken.None); }
                    BBox b;
                    Check(r.Ok && Ghostscript.TryParseBBoxOutput(r.StdErr, out b) && Math.Abs(b.Llx - 10) < 0.1, "日本語のフォルダで、先に起動したものも動く: " + r.Describe());
                }
            }
        }

        static string ReadEnds(string s) { return Ghostscript.ReadEndsAsync(new StringReader(s)).Result; }

        static void TestLimits()
        {
            // 出力は、先頭と末尾だけを残す
            foreach (int len in new[] { 0, 1, 4096, Ghostscript.KeepChars, 2 * Ghostscript.KeepChars, 3 * Ghostscript.KeepChars })
            {
                string s = new string('a', len);
                Check(ReadEnds(s) == s, "長くない出力はそのまま: " + len);
            }
            string big = "FIRST\n" + new string('x', 20 * 1000 * 1000) + "\n%%HiResBoundingBox: 1 2 3 4\n";
            string kept = ReadEnds(big);
            BBox b;
            Check(kept.Length < 4 * Ghostscript.KeepChars && kept.StartsWith("FIRST\n") && kept.IndexOf("省略") > 0, "長い出力は短くする: " + kept.Length);
            Check(Ghostscript.TryParseBBoxOutput(kept, out b) && b.Urx == 3, "末尾の bbox の行は残る");

            // 記録の 1 件は 1 行
            long log0 = LogLength();
            Log.Write("試験 one\r\n2026-01-01 00:00:00 にせの行\nend\rx");
            Check(LogFrom(log0).IndexOf("試験 one 2026-01-01 00:00:00 にせの行 end x") >= 0, "記録の改行は空白にする");

            // 長いものから文字を探す（読む区切りをまたぐときも）
            for (int at = 32 * 1024 - 20; at <= 32 * 1024 + 2; at++)
                if (!FileUtil.Contains(new StringReader(new string('a', at) + "<p:modifyVerifier" + new string('b', 9)), "<p:modifyVerifier")) Check(false, "区切りをまたぐ文字: " + at);
            Check(!FileUtil.Contains(new StringReader(new string('<', 100000)), "<p:modifyVerifier") && !FileUtil.Contains(new StringReader(""), "x"), "ないとき");

            // /MediaBox
            Check(EpsFile.TryReadMediaBox(B("%!PS\n<</Type/Page/MediaBox [0 0 960 540]\n>>"), out b) && b.Urx == 960, "/MediaBox を読む");
            Check(!EpsFile.TryReadMediaBox(B("%!PS\n/MediaBox"), out b) && !EpsFile.TryReadMediaBox(B("%!PS\n/MediaBox ["), out b), "切れた /MediaBox");
            StringBuilder many = new StringBuilder("%!PS\n");
            for (int i = 0; i < 1000000; i++) many.Append("/MediaBox[");
            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            EpsFile.TryReadMediaBox(B(many.ToString()), out b);
            Check(sw.ElapsedMilliseconds < 5000, "/MediaBox が 100 万個でも止まらない: " + sw.ElapsedMilliseconds + " ms");

            // ファイルの大きさ
            using (TempDir t = new TempDir("test"))
            {
                using (FileStream fs = new FileStream(t.File("big.eps"), FileMode.Create)) fs.SetLength(EpsFile.MaxFileMB * 1024L * 1024 + 1);
                string why = "";
                bool dos;
                try { EpsFile.ReadPostScript(t.File("big.eps"), out dos); } catch (EpsFormatException ex) { why = ex.Message; }
                Check(why.IndexOf("大きすぎます") >= 0, "大きすぎるファイル: " + why);
            }
        }

        /// <summary>動いている Ghostscript の数（片付けたあとは番号がわからないので、数で見る）。</summary>
        static int GsCount() { return System.Diagnostics.Process.GetProcessesByName("gswin64c").Length; }

        /// <summary>Ghostscript の起動がなかなか終わらないとき（ウイルス対策ソフトが止めているなど）。</summary>
        static void TestSlowStart()
        {
            GhostscriptInfo gs = Ghostscript.Find();
            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            int before = GsCount();
            using (TempDir t = new TempDir("test"))
            using (ManualResetEvent gate = new ManualResetEvent(false))
            {
                File.WriteAllBytes(t.File("two.pdf"), SamplePdf(2));
                Ghostscript.BeforeStart = () => gate.WaitOne(30000);
                try
                {
                    WaitingGhostscript a = new WaitingGhostscript(gs, BoxArgs("two.pdf"), t.Path);
                    sw.Restart();
                    a.Dispose();
                    Check(sw.ElapsedMilliseconds < WaitingGhostscript.CloseWaitMs + 1000, "起動が終わらなくても、片付けは戻る: " + sw.ElapsedMilliseconds + " ms");

                    WaitingGhostscript c = new WaitingGhostscript(gs, BoxArgs("two.pdf"), t.Path);
                    using (CancellationTokenSource cts = new CancellationTokenSource(200))
                    {
                        sw.Restart();
                        GsResult r = c.Run(60000, cts.Token);
                        Check(r.Cancelled && !r.TimedOut && !r.Ok && sw.ElapsedMilliseconds < 1500, "起動の途中でも取り消せる: " + sw.ElapsedMilliseconds + " ms");
                    }
                    WaitingGhostscript d = new WaitingGhostscript(gs, BoxArgs("two.pdf"), t.Path);
                    sw.Restart();
                    GsResult late = d.Run(300, CancellationToken.None);
                    Check(late.TimedOut && !late.Cancelled && !late.Ok && sw.ElapsedMilliseconds < 1500, "起動の途中でも時間切れになる: " + sw.ElapsedMilliseconds + " ms");

                    PreparedConvert p = PdfToEps.Prepare();
                    sw.Restart();
                    p.Dispose();
                    Check(sw.ElapsedMilliseconds < WaitingGhostscript.CloseWaitMs + 1500, "3 つとも起動が終わらなくても、片付けは戻る: " + sw.ElapsedMilliseconds + " ms");

                    // 起動が終わったら、裏で片付く
                    gate.Set();
                    foreach (WaitingGhostscript w in new[] { a, c, d })
                    {
                        int pid = w.WaitForProcessId();
                        Check(w.Close(0).Wait(10000) && (pid == 0 || !Alive(pid)), "あとから起動したものも残らない");
                    }
                    for (int i = 0; i < 100 && (Directory.Exists(p.WorkDir) || GsCount() > before); i++) Thread.Sleep(100);
                    Check(!Directory.Exists(p.WorkDir) && GsCount() <= before, "起動が終わらなかったとき: Ghostscript と一時フォルダが残らない");
                }
                finally { gate.Set(); Ghostscript.BeforeStart = null; }
            }
        }

        static void LoadFails(GhostscriptInfo gs, TempDir t, string eps, string reason, string name)
        {
            File.WriteAllBytes(t.File("h.eps"), B(eps));
            string why = "開けた";
            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            try { PptxEps.Viewer.EpsDocument.Load(t.File("h.eps"), gs, t.File("w"), CancellationToken.None); } catch (EpsFormatException ex) { why = ex.Message; }
            Check(why.IndexOf(reason) >= 0 && sw.ElapsedMilliseconds < 60000, name + ": " + why + " " + sw.ElapsedMilliseconds + " ms");
        }

        static PptxEps.Viewer.EpsDocument LoadOk(GhostscriptInfo gs, TempDir t, string eps, BBox expected, string name)
        {
            File.WriteAllBytes(t.File("h.eps"), B(eps));
            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            PptxEps.Viewer.EpsDocument d = PptxEps.Viewer.EpsDocument.Load(t.File("h.eps"), gs, t.File("w"), CancellationToken.None);
            Check(d.HasContent && d.Content.Contains(expected, 1) && expected.Contains(d.Content, 1) && d.Prerendered != null, name + ": " + d.Content);
            Check(sw.ElapsedMilliseconds < 60000, name + ": " + sw.ElapsedMilliseconds + " ms");
            return d;
        }

        /// <summary>ビューアで、細工された EPS を開いても、固まらず、メモリを使い切らない。</summary>
        static void TestHostileEps()
        {
            GhostscriptInfo gs = Ghostscript.Find();
            const string Head = "%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 50 50\n%%EndComments\n";
            const string Draw = "5 6 10 12 rectfill\nshowpage\n%%EOF\n";
            const string Fake = "(%%BoundingBox: 1 1 900 900\\n%%HiResBoundingBox: 1.0 1.0 900.0 900.0\\n) ";
            BBox box = new BBox(5, 6, 15, 18);
            using (TempDir t = new TempDir("test"))
            {
                LoadOk(gs, t, Head + Draw, box, "ふつうの EPS");
                LoadOk(gs, t, Head + Fake + "print flush\n" + Draw, box, "にせの bbox の行（標準出力）");
                LoadOk(gs, t, Head + "(%stderr) (w) file dup " + Fake + "writestring flushfile\n" + Draw, box, "にせの bbox の行（標準エラー）");
                LoadOk(gs, t, Head + "/s 1000 string def 1 1 50000 { pop s print } for flush\n" + Draw, box, "50 MB の文字を出す EPS");

                // 図全体が画像に見えるようにして、とても大きい /MediaBox を付ける
                string image = "<</Subtype/Image/Width 40000/Height 40000>> pop\n";
                LoadOk(gs, t, Head + image + "<</MediaBox [0 0 1000000000 1000000000]>> pop\n" + Draw, box, "とても大きい /MediaBox");
                LoadOk(gs, t, Head + image + "<</MediaBox [0 0 2000 2000]>> pop\n" + Draw, box, "大きい /MediaBox（画像にして測る）");

                LoadFails(gs, t, Head.Replace("50 50", "50 1000000") + Draw, "大きすぎます", "とても大きい外枠");
                LoadFails(gs, t, Head.Replace("0 0 50 50", "90000 90000 99000 99000") + "-1e6 -1e6 2e6 2e6 rectfill\nshowpage\n%%EOF\n", "大きすぎます", "とても大きい範囲を塗る");

                // 描いている途中で、紙を大きくする
                byte[] ps = B(Head + "<</PageSize [9000 9000]>> setpagedevice\n" + Draw);
                string why = "描けた";
                try { PptxEps.Viewer.EpsRenderer.Render(gs, ps, new BBox(0, 0, 50, 50), 72, t.File("w"), CancellationToken.None); } catch (EpsFormatException ex) { why = ex.Message; }
                Check(why.IndexOf("大きすぎます") >= 0, "途中で紙を大きくする EPS: " + why);
                why = "描けた";
                try { PptxEps.Viewer.EpsRenderer.Render(gs, B(Head + Draw), new BBox(0, 0, 90000, 90000), 600, t.File("w"), CancellationToken.None); } catch (EpsFormatException ex) { why = ex.Message; }
                Check(why.IndexOf("大きすぎて") >= 0, "描く画素の上限: " + why);
                Check(Directory.GetFiles(t.File("w")).Length == 0, "描いた画像が残らない");
            }
        }

        // ===== PDF から背景を取り除く =====

        static byte[] Deflate(byte[] data)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                ms.WriteByte(0x78); ms.WriteByte(0x9C);
                using (System.IO.Compression.DeflateStream ds = new System.IO.Compression.DeflateStream(ms, System.IO.Compression.CompressionMode.Compress, true)) ds.Write(data, 0, data.Length);
                uint a = 1, s = 0;
                foreach (byte v in data) { a = (a + v) % 65521; s = (s + a) % 65521; }
                ms.WriteByte((byte)(s >> 8)); ms.WriteByte((byte)s); ms.WriteByte((byte)(a >> 8)); ms.WriteByte((byte)a);
                return ms.ToArray();
            }
        }

        const string Resources = "<</ExtGState<</G1 5 0 R/G2 5 0 R>>/XObject<</Im1 6 0 R/Im2 7 0 R/Fm1 8 0 R>>/ProcSet[/PDF/Text] >>";

        /// <summary>PowerPoint と同じ並びの PDF。Im1 はふつうの画像、Im2 は透明な部分のある画像、Fm1 は画像でないもの。</summary>
        static byte[] MarkedPdf(string content) { return MarkedPdf(Deflate(B(content)), "/Filter/FlateDecode", Resources, "", "1/Kids[ 3 0 R]"); }

        static byte[] MarkedPdf(byte[] stream, string filter, string resources, string trailer, string pages)
        {
            string image = "<</Type/XObject/Subtype/Image/Width 1/Height 1/ColorSpace/DeviceGray/BitsPerComponent 8";
            string[] body =
            {
                "<</Type/Catalog/Pages 2 0 R>>",
                "<</Type/Pages/Count " + pages + ">>",
                "<</Type/Page/Parent 2 0 R/Resources" + resources + "/MediaBox[ 0 0 400 300] /Contents 4 0 R>>",
                "<<" + filter + "/Length " + stream.Length + ">>\r\nstream\r\n" + S(stream) + "\r\nendstream",
                "<</Type/ExtGState/ca 1>>",
                image + "/Length 1>>\nstream\nA\nendstream",
                image + "/SMask 6 0 R/Length 1>>\nstream\nA\nendstream",
                "<</Type/XObject/Subtype/Form/BBox[ 0 0 9 9] /Length 0>>\nstream\n\nendstream"
            };
            StringBuilder sb = new StringBuilder("%PDF-1.7\r\n%\u00b5\u00b5\r\n");
            StringBuilder xref = new StringBuilder("xref\r\n0 " + (body.Length + 1) + "\r\n0000000000 65535 f\r\n");
            for (int i = 0; i < body.Length; i++)
            {
                xref.Append(sb.Length.ToString("D10")).Append(" 00000 n\r\n");
                sb.Append(i + 1).Append(" 0 obj\r\n").Append(body[i]).Append("\r\nendobj\r\n");
            }
            int x = sb.Length;
            sb.Append(xref).Append("trailer\r\n<</Size " + (body.Length + 1) + "/Root 1 0 R" + trailer + ">>\r\nstartxref\r\n" + x + "\r\n%%EOF");
            return B(sb.ToString());
        }

        /// <summary>取り除いたあとの、ページの中身（末尾に圧縮せずに足される）。</summary>
        static string NewContent(byte[] pdf)
        {
            string s = S(pdf);
            int a = s.LastIndexOf("\nstream\n") + 8;
            return string.Join(" ", s.Substring(a, s.LastIndexOf("\nendstream") - a).Split(new[] { " ", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries));
        }

        static void Removed(string content, int footers, string expected, string name)
        {
            byte[] pdf = MarkedPdf(content);
            PdfBackgroundResult r = PdfBackground.Remove(pdf, footers);
            Check(r.Ok, name + ": " + r.Reason);
            if (!r.Ok) return;
            Check(NewContent(r.Pdf) == expected, name + ": " + NewContent(r.Pdf));
            Check(S(r.Pdf).StartsWith(S(pdf)), name + ": 元の部分は変えない");
        }

        static void Refused(byte[] pdf, int footers, string reason, string name)
        {
            PdfBackgroundResult r = PdfBackground.Remove(pdf, footers);
            Check(!r.Ok && r.Pdf == null && r.Reason.IndexOf(reason) >= 0, name + ": " + (r.Ok ? "使えると返した" : r.Reason));
        }

        static void Refused(string content, int footers, string reason, string name) { Refused(MarkedPdf(content), footers, reason, name); }

        static void TestPdfBackground()
        {
            const string Back = "/Artifact BMC q 0 0 400 300 re W* n /G1 gs 1 g 0 0 400 300 re f* Q EMC ";
            const string Box = "/P <</MCID 0>> BDC 1 0 0 rg 10 20 30 40 re f* EMC";
            const string Footer = "/Artifact <</Attached [/Bottom]/Type/Pagination/Subtype/Footer>> BDC ";

            // 取り除ける
            Removed(Back + Box, 0, Box, "背景");
            Removed("/Artifact BMC EMC " + Box, 0, Box, "背景なし（空の印）");
            Removed("/Artifact BMC /G1 gs q 0 0.0001 400 300 re W* n 400 0 0 300 0 0 cm /Im1 Do Q EMC " + Box, 0, "/G1 gs " + Box, "画像の背景（あとに効く設定は残す）");
            Removed("/Artifact BMC q 0 0 400 300 re W* n /G1 gs 0.1 0.2 0.3 rg 0 0 400 300 re f* Q EMC " + Box, 0, Box, "色の背景");
            Removed("/Artifact BMC q 0 0 400 300 re W* n /G1 gs /Pattern cs /P1 scn 0 0 400 300 re f* Q EMC " + Box, 0, Box, "グラデーション・模様の背景");
            Removed(Back + Footer + "/G1 gs 0.5 w q 1 g /G2 gs 0 0 9 9 re f Q 0 0 1 RG 0 0 9 9 re S EMC " + Box, 1, "/G1 gs 0.5 w 0 0 1 RG " + Box, "番号の、あとに効く設定は残す");
            Removed(Back + Footer + "BT 3 Tr 2 Ts 1 Tw (8) Tj T* (9) ' ET EMC " + Box, 1, "3 Tr 2 Ts 1 Tw " + Box, "番号の文字の設定は残す");
            Removed(Back + "/Artifact BMC 1 g 0 0 400 300 re f* EMC " + Box, 0, "/Artifact BMC 1 g 0 0 400 300 re f* EMC " + Box, "背景と同じ大きさの、装飾用の図形は消さない");
            Removed(Back + Box + " " + Footer + "q BT /F1 12 Tf 1 0 0 1 5 5 Tm [(8)] TJ ET Q EMC", 1, Box, "スライド番号");
            Removed(Back + Footer + "BT /F1 12 Tf 0.5 Tc (8) Tj ET EMC " + Footer + "EMC " + Box, 2, "/F1 12 Tf 0.5 Tc " + Box, "番号とフッター（文字の設定は残す）");
            Removed(Back + "/Span <</ActualText(EMC \\) BDC \\( ( ) /Artifact)>> BDC BT (EMC ) Tj <454D43> Tj ET EMC", 0,
                "/Span <</ActualText(EMC \\) BDC \\( ( ) /Artifact)>> BDC BT (EMC ) Tj <454D43> Tj ET EMC", "文字の中の EMC を命令と間違えない");
            Removed("/Artifact BMC /G1 gs q 0 0 400 300 re W* n 400 0 0 300 0 0 cm /Im2 Do Q EMC " + Box, 0, "/G1 gs " + Box, "背景の透明な画像");
            Removed(Back + Box + " /P BMC q /Im2 Do Q EMC", 0, Box + " /P BMC q /Im2 Do Q EMC", "図形のあとの、透明な部分のある画像");
            Removed(Back + "/P BMC /Im1 Do EMC", 0, "/P BMC /Im1 Do EMC", "最初の、ふつうの画像");

            // 使わなくなった資源は、新しいページから外す
            string page = S(PdfBackground.Remove(MarkedPdf(Back + Footer + "q /G1 gs /Im2 Do Q EMC /P BMC /G2 gs /Im1 Do EMC"), 1).Pdf);
            page = page.Substring(page.LastIndexOf("3 0 obj"));
            page = page.Substring(0, page.IndexOf("endobj"));
            Check(page.IndexOf("/G1") < 0 && page.IndexOf("/Im2") < 0 && page.IndexOf("/Fm1") < 0 && page.IndexOf("/G2 5 0 R") > 0 && page.IndexOf("/Im1 6 0 R") > 0
                && page.IndexOf("/ProcSet [/PDF/Text]") > 0 && page.IndexOf("/MediaBox [ 0 0 400 300]") > 0, "資源の整理: " + page);

            // 使えないと返す：印
            Refused(Box, 0, "最初の印が背景でない", "背景の印がない");
            Refused(Footer + "EMC " + Box, 1, "最初の印が背景でない", "最初が番号の印");
            Refused("1 g 0 0 9 9 re f", 0, "印の外", "タグのない PDF");
            Refused("", 0, "印がない", "空の中身");
            Refused(" % 何もない ", 0, "印がない", "注釈だけの中身");
            Refused(Back + "0 g " + Box, 0, "印の外", "印の間の命令");
            Refused(Back + Box, 1, "数が合わない", "番号があるはずなのにない");
            Refused(Back + Footer + "EMC " + Box, 0, "数が合わない", "番号がないはずなのにある");
            Refused(Back + "/Artifact <</Type/Layout>> BDC EMC " + Box, 0, "知らない種類", "知らない Artifact");
            Refused(Back + "/Artifact /MC0 BDC EMC " + Box, 0, "知らない種類", "名前で指す Artifact");
            Refused("/Artifact BMC /P BMC EMC EMC " + Box, 0, "入れ子", "背景の中の印");
            Refused(Back + "EMC", 0, "印の終わり", "余った EMC");
            Refused(Back + "/P BMC", 0, "途中で終わっている", "閉じない印");
            Refused(Back + Box + " 1 2", 0, "途中で終わっている", "余った引数");
            // 使えないと返す：背景が、あとの図形に響く・命令がわからない
            Refused("/Artifact BMC 2 0 0 2 0 0 cm EMC " + Box, 0, "座標を変えている", "背景が座標を変える");
            Refused("/Artifact BMC 0 0 400 300 re W n EMC " + Box, 0, "座標を変えている", "背景が切り抜きを変える");
            // 使えないと返す：最初の印が、背景の形でない（消すと、利用者の図形がなくなる）
            const string NotBack = "背景の形でない";
            Refused("/Artifact BMC q 0 0 400 300 re W* n /G1 gs 1 g 10 10 50 50 re f* Q EMC " + Box, 0, NotBack, "小さい四角");
            Refused("/Artifact BMC 1 0 0 rg 0 0 400 300 re f* 2 w /G1 gs 0 g 0 0 400 300 re S EMC " + Box, 0, NotBack, "塗って線を引いた四角");
            Refused("/Artifact BMC q 0 0 400 300 re W* n BT /F1 12 Tf (abc) Tj ET Q EMC " + Box, 0, NotBack, "文字");
            Refused("/Artifact BMC q 0 0 400 300 re W* n 1 g 0 0 400 300 re f* Q EMC " + Box, 0, NotBack, "全面の装飾用の四角（gs がない）");
            Refused("/Artifact BMC /G1 gs q 0 0 400 300 re W* n 9 0 0 9 0 0 cm /Im1 Do Q q 0 0 400 300 re W* n 9 0 0 9 0 0 cm /Im1 Do Q EMC " + Box, 0, NotBack, "画像 2 枚");
            Refused("/Artifact BMC " + "q " + new StringBuilder().Insert(0, "n ", 200) + " Q EMC " + Box, 0, NotBack, "長い中身");
            Refused("/Artifact BMC q 0 0 400 300 re W* n /G1 gs 1 g 0 0 4e999 300 re f* Q EMC " + Box, 0, NotBack, "数の範囲を超える四角");
            // 使えないと返す：取り除く印が、残せない設定を変えている・途中で切れている
            Refused(Back + Footer + "BT 1 2 (8) \" ET EMC " + Box, 1, "文字の設定を変えている", "字の間隔も変える文字の命令");
            Refused(Back + Footer + "BT 1 2 TD (8) Tj ET EMC " + Box, 1, "文字の設定を変えている", "行の送りも変える命令");
            Refused(Back + Footer + "BT (8) Tj EMC /P BMC ET EMC", 1, "印の終わり", "文字の途中で終わる印");
            Refused(Back + Footer + "0 0 9 9 re EMC /P BMC f EMC", 1, "印の終わり", "道すじの途中で終わる印");
            Refused(Back + "/P BMC BT BT ET EMC", 0, "BT と ET", "合わない BT");
            Refused("/Artifact BMC q EMC /P BMC Q EMC", 0, "印の終わり", "印をまたぐ q");
            Refused(Back + "/P BMC Q EMC", 0, "q と Q", "余った Q");
            Refused(Back + "/P BMC BI /W 1 /H 1 ID x EI EMC", 0, "知らない命令", "埋め込みの画像");
            Refused(Back + "/P BMC 1 xyz EMC", 0, "知らない命令", "知らない命令");
            Refused(Back + "/P BMC /Fm1 Do EMC", 0, "画像でない", "画像でないもの");
            Refused(Back + "/P BMC /Im9 Do EMC", 0, "画像でない", "資源にない画像");
            // 使えないと返す：影などの画像が最初
            Refused(Back + "/P BMC q /Im2 Do Q EMC " + Box, 0, "影などの画像", "最初の、透明な部分のある画像");
            Refused(Back + Footer + "(8) Tj EMC /P BMC /Im2 Do EMC", 1, "影などの画像", "取り除いた番号は「先に描いたもの」に数えない");
            // 使えないと返す：字句
            Refused(Back + "/P BMC (abc EMC", 0, "閉じていない", "閉じない文字列");
            Refused(Back + "/P BMC <41 EMC", 0, "閉じていない", "閉じない 16 進");
            Refused(Back + "/P BMC [1 2 EMC", 0, "切れている", "閉じない配列");
            Refused(Back + "/P BMC [1 >> TJ EMC", 0, "かっこが合わない", "合わないかっこ");
            Refused(Back + "/P BMC } EMC", 0, "想定しない記号", "想定しない記号");

            // 使えないと返す：PDF の外側
            byte[] ok = MarkedPdf(Back + Box);
            byte[] stream = Deflate(B(Back + Box));
            Refused((byte[])null, 0, "空", "null");
            Refused(new byte[0], 0, "空", "0 バイト");
            Refused(B("GIF89a"), 0, "PDF でない", "PDF でない");
            Refused(SamplePdf(1), 0, "", "xref のない PDF");
            Refused(MarkedPdf(stream, "/Filter/FlateDecode", Resources, "", "2/Kids[ 3 0 R 3 0 R]"), 0, "1 枚でない", "2 ページ");
            Refused(MarkedPdf(stream, "/Filter/FlateDecode", Resources, "/Encrypt 5 0 R", "1/Kids[ 3 0 R]"), 0, "暗号化", "暗号化");
            Refused(MarkedPdf(stream, "/Filter/LZWDecode", Resources, "", "1/Kids[ 3 0 R]"), 0, "圧縮のしかた", "別の圧縮");
            Refused(MarkedPdf(stream, "/Filter/FlateDecode/DecodeParms<</Predictor 12>>", Resources, "", "1/Kids[ 3 0 R]"), 0, "圧縮のしかた", "予測付きの圧縮");
            Refused(MarkedPdf(stream, "/Filter/FlateDecode", "<</XObject 5 0 R>>", "", "1/Kids[ 3 0 R]"), 0, "辞書の形", "間接の資源");
            Refused(PdfBackground.Remove(ok, 0).Pdf, 0, "書き足された", "あとから書き足された PDF");
            byte[] bad = (byte[])stream.Clone();
            bad[bad.Length - 1] ^= 1;
            Refused(MarkedPdf(bad, "/Filter/FlateDecode", Resources, "", "1/Kids[ 3 0 R]"), 0, "壊れている", "検査の値が違う");

            // 止まらない：深い入れ子、とても大きくなる圧縮、長い中身
            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            string deep = new string('[', 1000000);
            Refused(Back + "/P BMC " + deep + " EMC", 0, "入れ子が深すぎる", "中身の深い入れ子");
            Refused(MarkedPdf(stream, "/Filter/FlateDecode/X " + deep, Resources, "", "1/Kids[ 3 0 R]"), 0, "入れ子が深すぎる", "辞書の深い入れ子");
            StringBuilder dicts = new StringBuilder();
            for (int i = 0; i < 300000; i++) dicts.Append("<</A ");
            Refused(MarkedPdf(stream, "/Filter/FlateDecode/X " + dicts, Resources, "", "1/Kids[ 3 0 R]"), 0, "入れ子が深すぎる", "辞書の中の辞書");
            StringBuilder values = new StringBuilder();
            for (int i = 0; i < 1000000; i++) values.Append("1 ");
            Refused(MarkedPdf(stream, "/Filter/FlateDecode/X " + values, Resources, "", "1/Kids[ 3 0 R]"), 0, "辞書の形", "辞書の値の字句が 100 万個");
            byte[] spaces = new byte[70 * 1024 * 1024];
            for (int i = 0; i < spaces.Length; i++) spaces[i] = (byte)' ';
            Refused(MarkedPdf(Deflate(spaces), "/Filter/FlateDecode", Resources, "", "1/Kids[ 3 0 R]"), 0, "大きすぎる", "展開すると 70 MB");
            StringBuilder many = new StringBuilder(Back + "/P BMC ");
            for (int i = 0; i < 1000000; i++) many.Append("10.5 20.25 m 30 40 l S\n");
            Check(PdfBackground.Remove(MarkedPdf(many.Append("EMC").ToString()), 0).Ok, "命令 300 万個");
            Check(sw.ElapsedMilliseconds < 30000, "大きな PDF でも止まらない: " + sw.ElapsedMilliseconds + " ms");

            // 途中で切れた・1 バイト違う PDF で、例外を出さない。切れたものは必ず「使えない」
            int accepted = 0, noReason = 0;
            for (int n = 0; n < ok.Length; n++)
            {
                byte[] cut = new byte[n];
                Buffer.BlockCopy(ok, 0, cut, 0, n);
                PdfBackgroundResult r = PdfBackground.Remove(cut, 0);
                if (r.Ok) accepted++; else if (r.Reason.Length == 0) noReason++;
            }
            Check(accepted == 0 && noReason == 0, "途中で切れた PDF は全部使えない: " + accepted + " / " + noReason);
            bool threw = false;
            Random random = new Random(1);
            for (int n = 0; n < 20000 && !threw; n++)
            {
                byte[] b = (byte[])ok.Clone();
                b[random.Next(b.Length)] = (byte)random.Next(256);
                b[random.Next(b.Length)] = (byte)random.Next(256);
                try
                {
                    PdfBackgroundResult r = PdfBackground.Remove(b, 0);
                    if (r.Ok == (r.Reason.Length > 0)) threw = true;
                }
                catch (Exception ex) { threw = true; Console.WriteLine(ex); }
            }
            Check(!threw, "壊した PDF 2 万通りで例外を出さない");
        }

        static byte[] Material(string name)
        {
            using (Stream s = typeof(Program).Assembly.GetManifestResourceStream(name))
            using (MemoryStream ms = new MemoryStream()) { s.CopyTo(ms); return ms.ToArray(); }
        }

        /// <summary>PowerPoint が実際に出した PDF（tests\CoreTests\pdf。作者の名前は書き換えてある）で試し、Ghostscript で読めるかも見る。</summary>
        static void TestPdfBackgroundReal()
        {
            GhostscriptInfo gs = Ghostscript.Find();
            using (TempDir t = new TempDir("test"))
            {
                RealPdf(gs, t, "background.pdf", 0, new BBox(99, 259, 401, 441));  // 半透明の赤い背景と、青い四角
                RealPdf(gs, t, "footer.pdf", 1, new BBox(99, 359, 221, 441));      // フッターの印（文字は空）と、青い四角
                RealPdf(gs, t, "decorative.pdf", 0, new BBox(99, 259, 401, 441));  // 背景なし、装飾用にした全面の白い四角、青い四角
                RealPdf(gs, t, "shadow_later.pdf", 0, new BBox(96, 352, 521, 444)); // 四角のあとに、影のある四角
            }
            Refused(Material("shadow_first.pdf"), 0, "影などの画像", "影のある四角だけ");
            Refused(Material("footer.pdf"), 0, "数が合わない", "フッターの数が違う");
            Check(S(PdfBackground.Remove(Material("decorative.pdf"), 0).Pdf).LastIndexOf("/Artifact BMC") > Material("decorative.pdf").Length, "装飾用の四角は残る");
        }

        static void RealPdf(GhostscriptInfo gs, TempDir t, string name, int footers, BBox expected)
        {
            PdfBackgroundResult r = PdfBackground.Remove(Material(name), footers);
            Check(r.Ok, name + ": " + r.Reason);
            if (!r.Ok) return;
            File.WriteAllBytes(t.File(name), r.Pdf);
            GsResult g = Ghostscript.Run(gs, BoxArgs(name), t.Path, 60000, CancellationToken.None);
            BBox b;
            Check(g.Ok && g.StdOut.Trim().Length == 0 && Ghostscript.TryParseBBoxOutput(g.StdErr, out b) && expected.Contains(b, 0.5) && b.Contains(expected, 3), name + ": 図だけが残る " + g.Describe());
        }

        /// <summary>書体を埋め込まずに、名前だけを書いた PDF（PowerPoint は Times New Roman と Arial をこう書く）。</summary>
        static byte[] NamedFontPdf(string font)
        {
            const string c = "BT /F1 200 Tf 50 100 Td (Qg) Tj ET";
            return B("%PDF-1.4\n1 0 obj\n<</Type/Catalog/Pages 2 0 R>>\nendobj\n2 0 obj\n<</Type/Pages/Count 1/Kids[3 0 R]>>\nendobj\n"
                + "3 0 obj\n<</Type/Page/Parent 2 0 R/MediaBox[0 0 400 300]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>\nendobj\n"
                + "4 0 obj\n<</Length " + c.Length + ">>\nstream\n" + c + "\nendstream\nendobj\n"
                + "5 0 obj\n<</Type/Font/Subtype/TrueType/BaseFont/" + font + "/Encoding/WinAnsiEncoding>>\nendobj\ntrailer\n<</Root 1 0 R>>\n%%EOF\n");
        }

        static void TestFonts()
        {
            // 対応表
            string none = FontMap.Text("C:/no such folder/");
            Check(none == "% pptXeps\n", "書体のファイルがなければ、何も書かない: " + none);
            Check(FontMap.Text("C:/a)b/") == none && FontMap.Text("C:/日本/") == none, "PostScript に書けない場所は使わない");
            string fonts = Environment.GetFolderPath(Environment.SpecialFolder.Fonts).Replace('\\', '/') + "/";
            string text = FontMap.Text(fonts);
            Check(text.StartsWith(none, StringComparison.Ordinal) && text.Contains("/TimesNewRomanPS-ItalicMT (" + fonts + "timesi.ttf) ;\n") && text.Contains("/ArialMT ("), "対応表: " + text);

            // Ghostscript が、この PC の書体で描くか。ほかの名前は、今までどおり Ghostscript の書体になるか
            GhostscriptInfo gs = Ghostscript.Find();
            using (TempDir t = new TempDir("test"))
            {
                FontMap.Write(t.Path);
                foreach (string[] c in new[] { new[] { "TimesNewRomanPSMT", "/times.ttf" }, new[] { "Arial-BoldItalicMT", "/arialbi.ttf" }, new[] { "Helvetica", "/NimbusSans" }, new[] { "NoSuchFont", "%rom%" } })
                {
                    File.WriteAllBytes(t.File("f.pdf"), NamedFontPdf(c[0]));
                    GsResult g = Ghostscript.Run(gs, new[] { "-dSAFER", "-dBATCH", "-dNOPAUSE", FontMap.Include, FontMap.Use, FontMap.Permit, "-sDEVICE=bbox", "f.pdf" }, t.Path, 60000, CancellationToken.None);
                    string said = g.StdOut + g.StdErr;
                    BBox b;
                    Check(g.Ok && said.Contains(c[1]) && !said.Contains("error executing") && Ghostscript.TryParseBBoxOutput(said, out b), c[0] + " → " + c[1] + ": " + g.Describe());
                }
                File.WriteAllBytes(t.File("times.pdf"), NamedFontPdf("TimesNewRomanPSMT"));
                ConvertOptions o = new ConvertOptions();
                o.WeightShapes.Add("「図」（Noto Sans JP）");
                ConvertResult r = PdfToEps.Convert(t.File("times.pdf"), o, CancellationToken.None);
                Check(r.HasContent && r.ImageCount == 0 && !EpsFile.ContainsFont(r.Eps), "埋め込みのない書体も輪郭になる");
                Check(r.Warnings.Count == 1 && r.Warnings[0].Contains("太さ") && r.Warnings[0].Contains("Noto Sans JP"), "太さの注意: " + string.Join(" / ", r.Warnings.ToArray()));
            }

            // 太さを変えられる書体
            byte[] fvar = new byte[56];
            fvar[1] = 1; fvar[5] = 16; fvar[7] = 2; fvar[9] = 2; fvar[11] = 20;
            Buffer.BlockCopy(B("wdth"), 0, fvar, 16, 4); fvar[25] = 100;
            Buffer.BlockCopy(B("wght"), 0, fvar, 36, 4); fvar[44] = 1; fvar[45] = 0x90;
            double w;
            Check(FontCheck.TryDefaultWeight(fvar, out w) && w == 400, "fvar の太さのもとの値: " + w);
            byte[] cut = new byte[50];
            Buffer.BlockCopy(fvar, 0, cut, 0, 50);
            Check(!FontCheck.TryDefaultWeight(cut, out w) && !FontCheck.TryDefaultWeight(new byte[3], out w) && !FontCheck.TryDefaultWeight(null, out w), "途中で切れた fvar");
            Check(!FontCheck.WeightIsLost("Bahnschrift", false) && FontCheck.WeightIsLost("Bahnschrift", true), "Bahnschrift は、太字だけ太さが変わる");
            Check(!FontCheck.WeightIsLost("Arial", true) && !FontCheck.WeightIsLost("", true) && !FontCheck.WeightIsLost(new string('あ', 40), true), "ふつうの書体・おかしな名前");
            Check(FontCheck.IsRestrictedType(2) && FontCheck.IsRestrictedType(0x102) && !FontCheck.IsRestrictedType(0) && !FontCheck.IsRestrictedType(4) && !FontCheck.IsRestrictedType(8) && !FontCheck.IsRestrictedType(6), "埋め込みの許可の印");
            Check(!FontCheck.IsRestricted("Arial") && !FontCheck.IsRestricted(""), "Arial は埋め込める");
        }

        /// <summary>PowerPoint が日本語の文字（横書き・縦書き）と Times New Roman を入れて出した PDF を、最後まで変換する。</summary>
        static void TestJapanese()
        {
            using (TempDir t = new TempDir("test"))
            {
                PdfBackgroundResult p = PdfBackground.Remove(Material("japanese.pdf"), 0);
                Check(p.Ok, "japanese.pdf: " + p.Reason);
                if (!p.Ok) return;
                File.WriteAllBytes(t.File("j.pdf"), p.Pdf);
                ConvertOptions o = new ConvertOptions();
                o.Mode = FrameMode.Figure;
                ConvertResult r = PdfToEps.Convert(t.File("j.pdf"), o, CancellationToken.None);
                Check(r.HasContent && r.ImageCount == 0 && !r.PageRasterized && !EpsFile.ContainsFont(r.Eps) && r.Warnings.Count == 0,
                    "日本語の文字が、画像にも書体にもならずに輪郭で入る: 画像 " + r.ImageCount + " " + string.Join(" / ", r.Warnings.ToArray()));
                // 日本語のフォルダと名前に保存して、読み直す
                string dir = t.File("図 フォルダ①");
                Directory.CreateDirectory(dir);
                string dest = Path.Combine(dir, "圧縮機\uD842\uDFB7.eps");
                FileUtil.WriteAtomically(dest, r.Eps);
                using (TempDir view = new TempDir("view"))
                {
                    PptxEps.Viewer.EpsDocument d = PptxEps.Viewer.EpsDocument.Load(dest, Ghostscript.Find(), view.Path, CancellationToken.None);
                    Check(d.HasContent && d.Warnings.Count == 0 && d.Prerendered != null && !d.HasRaster, "ビューアで開ける: " + string.Join(" / ", d.Warnings.ToArray()));
                    Check(d.Content.Contains(r.Content, 0.5) && r.Content.Contains(d.Content, 0.5), "描かれている範囲が PDF と同じ: " + d.Content + " / " + r.Content);
                }
            }
        }
        static void TestConvert(string dir)
        {
            GhostscriptInfo gs = Ghostscript.Find();
            Console.WriteLine("Ghostscript: " + gs);
            foreach (string pdf in Directory.GetFiles(dir, "*.pdf"))
            {
                foreach (FrameMode mode in new[] { FrameMode.Slide, FrameMode.Figure })
                {
                    ConvertOptions o = new ConvertOptions();
                    o.Mode = mode;
                    o.MarginMm = mode == FrameMode.Figure ? 1 : 0;
                    string name = Path.GetFileNameWithoutExtension(pdf) + "_" + mode;
                    try
                    {
                        ConvertResult r = PdfToEps.Convert(pdf, o, CancellationToken.None);
                        string outp = Path.Combine(dir, name + ".eps");
                        FileUtil.WriteAtomically(outp, r.Eps);
                        Console.WriteLine(name + ": frame " + r.FrameInt.ToIntegerString() + " hires " + r.Frame + " content " + (r.HasContent ? r.Content.ToString() : "-") + " warnings " + string.Join(" / ", r.Warnings.ToArray()));
                        Check(r.FrameInt.Contains(r.HasContent ? r.Content : r.Frame, 0.01), name + " 外枠が中身を含む");
                    }
                    catch (ExportException ex)
                    {
                        Console.WriteLine(name + ": ExportException: " + ex.Message);
                        Check(mode == FrameMode.Figure && pdf.IndexOf("empty", StringComparison.OrdinalIgnoreCase) >= 0, name + " 想定外の失敗");
                    }
                }
            }
        }
    }
}
