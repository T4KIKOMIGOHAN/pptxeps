using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using PptxEps.Core;
using PptxEps.Viewer;

namespace PptxEps.Tests
{
    // 使う人の環境（利用者名、%TEMP%、保存先、ほかのソフトの EPS）の違いで落ちない・黙って失敗しないかの試験
    static partial class Program
    {
        const string Odd = "é 한글 \uD842\uDFB7 #1 %41 (x) [y];z,w'q&^!@="; // 日本語の PC の文字コード（CP932）にない字と、記号

        static void TestEnvironments()
        {
            TestOddTemp();
            TestSaveNames();
            TestSaveTrouble();
            TestSwap();
            TestSaveTogether();
            TestDefaultName();
            TestLatexNameMore();
            TestStrangePdf();
            TestForeignEps();
            TestPrefixPath();
        }

        static ConvertResult ConvertBytes(byte[] pdf, string dir)
        {
            string p = Path.Combine(dir, "x" + Guid.NewGuid().ToString("N").Substring(0, 6) + ".pdf");
            File.WriteAllBytes(p, pdf);
            return PdfToEps.Convert(p, new ConvertOptions(), CancellationToken.None);
        }

        /// <summary>%TEMP% が、CP932 にない字の入った所・ない所でも変換できるか（Ghostscript は、自分の一時ファイルをそこに作ろうとする）。</summary>
        static void TestOddTemp()
        {
            string temp = Environment.GetEnvironmentVariable("TEMP"), tmp = Environment.GetEnvironmentVariable("TMP");
            using (TempDir t = new TempDir("test"))
            {
                string odd = t.File(Odd);
                Directory.CreateDirectory(odd);
                try
                {
                    foreach (string d in new[] { odd, t.File("ない"), "relative", new string('a', 300) })
                    {
                        Environment.SetEnvironmentVariable("TEMP", d);
                        Environment.SetEnvironmentVariable("TMP", d);
                        string error = "";
                        try { if (ConvertBytes(SamplePdf(1), t.Path).Eps.Length == 0) error = "空"; } catch (Exception ex) { error = ex.Message; }
                        Check(error == "", "TEMP が " + d + " でも変換できる: " + error);
                    }
                    Check(Directory.GetFileSystemEntries(odd).Length == 0, "Ghostscript の一時ファイルを %TEMP% に残さない");
                }
                finally { Environment.SetEnvironmentVariable("TEMP", temp); Environment.SetEnvironmentVariable("TMP", tmp); }

                // 作業フォルダのほうが、そういう所にあるとき
                using (TempDir u = new TempDir("conv", odd))
                {
                    File.WriteAllBytes(u.File("in.pdf"), SamplePdf(1));
                    GsResult r = Ghostscript.Run(Ghostscript.Find(), new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=eps2write", "-sOutputFile=out.eps", "in.pdf" }, u.Path, 60000, CancellationToken.None);
                    Check(r.Ok && Directory.GetFiles(u.Path).Length == 2, "作業フォルダが特別な字の所でも動き、残りもない: " + r.Describe());
                }
            }
        }

        static void TestSaveNames()
        {
            using (TempDir t = new TempDir("test"))
            {
                foreach (string n in new[] { Odd + ".eps", "全角　空白 表ソ能.eps", "か\u3099.eps", "-dNOSAFER.eps", "@a.eps", "a..eps", "図.EPS", "\uD83D\uDE00.eps" })
                {
                    string error = "";
                    try { FileUtil.SaveEps(t.File(n), B("x")); FileUtil.SaveEps(t.File(n), B("yy")); if (S(File.ReadAllBytes(t.File(n))) != "yy") error = "中身が違う"; }
                    catch (Exception ex) { error = ex.Message; }
                    Check(error == "", "保存できる: " + n + ": " + error);
                }
                // 上限ちょうどの長さまで保存できる（一時ファイルの名前のほうが長くて、はみ出していた）
                string dir = t.Path;
                while (dir.Length < 225) dir = Path.Combine(dir, "フォルダ0123456789".Substring(0, Math.Min(14, 232 - dir.Length)));
                Directory.CreateDirectory(dir);
                foreach (int len in new[] { 246, 255, 259 })
                {
                    string p = Path.Combine(dir, new string('あ', len - dir.Length - 5) + ".eps"), error = "";
                    try { FileUtil.SaveEps(p, B("x")); FileUtil.SaveEps(p, B("yy")); FileUtil.Swap(Side(dir, "s"), p); } catch (Exception ex) { error = ex.Message; }
                    Check(p.Length == len && error == "" && File.Exists(p), "パスが " + len + " 文字でも保存できる: " + error);
                }
                Check(Trouble(Path.Combine(dir, new string('あ', 60) + ".eps")).Contains("長すぎます"), "上限を超えると、長すぎると知らせる");
                Check(Directory.GetFiles(t.Path, "*.tmp", SearchOption.AllDirectories).Length == 0, "一時ファイルが残らない");
                // フォルダが長く、名前が短い（一時ファイルの名前を縮める道）
                while (dir.Length < 245) dir = Path.Combine(dir, new string('b', 245 - dir.Length < 3 ? 1 : 245 - dir.Length - 1));
                if (dir.Length <= 247)
                {
                    Directory.CreateDirectory(dir);
                    string p = Path.Combine(dir, "f.eps");
                    Check(Trouble(p) == "" && Trouble(p) == "" && Directory.GetFiles(dir).Length == 1, "フォルダが " + dir.Length + " 文字でも保存できる: " + Trouble(p));
                }
            }
        }

        static string Side(string dir, string content) { string p = Path.Combine(dir, "t.tmp"); File.WriteAllBytes(p, B(content)); return p; }

        /// <summary>保存して、失敗の文を返す（できたら空）。</summary>
        static string Trouble(string dest)
        {
            try { FileUtil.SaveEps(dest, B("new")); return ""; } catch (ExportException ex) { return ex.Message; }
        }

        static void TestSaveTrouble()
        {
            using (TempDir t = new TempDir("test"))
            {
                Directory.CreateDirectory(t.File("d.eps"));
                Check(Trouble(t.File("d.eps")).Contains("同じ名前のフォルダ"), "同じ名前のフォルダ: " + Trouble(t.File("d.eps")));
                string ro = t.File("ro.eps");
                File.WriteAllText(ro, "old");
                File.SetAttributes(ro, FileAttributes.ReadOnly);
                Check(Trouble(ro).Contains("読み取り専用") && File.ReadAllText(ro) == "old", "読み取り専用: " + Trouble(ro));
                File.SetAttributes(ro, FileAttributes.Normal);
                string open = t.File("open.eps");
                File.WriteAllText(open, "old");
                using (new FileStream(open, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)) Check(Trouble(open).Contains("ほかのソフトが開いて"), "開かれている: " + Trouble(open));
                Check(File.ReadAllText(open) == "old", "開かれていて失敗しても、前の中身が残る");
                Check(Trouble(t.File(@"ない\a.eps")).Contains("見つかりません"), "フォルダがない");
                Check(Trouble(t.Path + "\\a|b.eps").Contains("使えない文字"), "使えない字: " + Trouble(t.Path + "\\a|b.eps"));
                Check(FileUtil.SaveTrouble(@"C:\a\b.eps", new Full()).Contains("いっぱい"), "ディスクがいっぱい");
                Check(FileUtil.SaveTrouble(@"C:\a\b.eps", new UnauthorizedAccessException("x")).Contains("権限がありません"), "権限がない");
                Check(Trouble(ro).Length == 0 && Directory.GetFiles(t.Path).Length == 2, "一時ファイルが残らない");
            }
        }

        sealed class Full : IOException { public Full() : base("full", unchecked((int)0x80070070)) { } }

        static void TestSwap()
        {
            using (TempDir t = new TempDir("test"))
            {
                string dest = t.File("図.eps");
                FileUtil.Swap(Side(t.Path, "1"), dest);
                FileUtil.Swap(Side(t.Path, "2"), dest);
                Check(File.ReadAllText(dest) == "2" && Directory.GetFiles(t.Path).Length == 1, "入れ替える");
                bool threw = false;
                try { FileUtil.Swap(t.File("none.tmp"), dest); } catch (IOException) { threw = true; }
                Check(threw && File.ReadAllText(dest) == "2" && Directory.GetFiles(t.Path).Length == 1, "移せなければ、前のファイルを元に戻す");
            }
        }

        static void TestSaveTogether()
        {
            using (TempDir t = new TempDir("test"))
            {
                string dest = t.File("同時.eps");
                int bad = 0;
                byte[][] data = { new byte[200000], new byte[300000] };
                for (int i = 0; i < data[1].Length; i++) data[1][i] = 1;
                Task[] all = new Task[2];
                for (int k = 0; k < 2; k++)
                {
                    byte[] mine = data[k];
                    all[k] = Task.Factory.StartNew(() => { for (int i = 0; i < 10; i++) try { FileUtil.WriteAtomically(dest, mine); } catch (IOException) { Interlocked.Increment(ref bad); } catch (UnauthorizedAccessException) { Interlocked.Increment(ref bad); } }, TaskCreationOptions.LongRunning);
                }
                Task.WaitAll(all);
                byte[] got = File.ReadAllBytes(dest);
                bool whole = got.Length == data[got[0]].Length && Array.TrueForAll(got, b => b == got[0]);
                // Windows の置き換えの処理が、ごくまれに自分の「～RF….TMP」を残す（3000 回に 1 回ほど）。それは数えない
                string[] left = Array.FindAll(Directory.GetFiles(t.Path), x => x != dest && !x.Contains("~RF"));
                Check(whole && left.Length == 0 && bad < 20, "同じ所に同時に書いても、混ざらず、残りもない（失敗 " + bad + " 回）");
            }
        }

        static void TestDefaultName()
        {
            Check(FileUtil.WithoutPresentationExt("図 ver1.2") == "図 ver1.2" && FileUtil.WithoutPresentationExt("図.PPTX") == "図" && FileUtil.WithoutPresentationExt("a.b.ppt") == "a.b" && FileUtil.WithoutPresentationExt(null) == "", "拡張子だけを取る");
            Check(FileUtil.DefaultEpsName("a/b:c", 3, @"C:\") == "a_b_c_3.eps" && FileUtil.DefaultEpsName("", 1, "") == "figure_1.eps" && FileUtil.DefaultEpsName("　 ", 1, null) == "figure_1.eps", "はじめの名前");
            StringBuilder sb = new StringBuilder("a");
            for (int i = 0; i < 150; i++) sb.Append("\uD842\uDFB7");
            foreach (int len in new[] { 3, 200, 201, 240 })
            {
                string n = FileUtil.DefaultEpsName(sb.ToString(), 12, new string('d', len));
                Check(n.Length <= 127 && (len > 235 || len + 1 + n.Length <= 259) && n.EndsWith("\uDFB7_12.eps", StringComparison.Ordinal), "長い名前は、字を割らずに縮める: " + len + " " + n.Length);
            }
        }

        static void TestLatexNameMore()
        {
            Check((FileUtil.LatexNameWarning(@"C:\a\it's.eps") ?? "").Contains("記号"), "'（dvipdfmx で止まる）");
            string upper = FileUtil.LatexNameWarning(@"C:\a\fig.EPS") ?? "";
            Check(upper.Contains("大文字") && !upper.Contains("ファイル名に"), "大文字の .EPS（pdflatex と lualatex で読めない）: " + upper);
            Check((FileUtil.LatexNameWarning(@"C:\a\é.eps") ?? "").Contains("英数字でない"), "é");
        }

        static string ConvertTrouble(byte[] pdf, string dir) { try { ConvertBytes(pdf, dir); return ""; } catch (ExportException ex) { return ex.Message; } }

        /// <summary>Ghostscript が「成功」で終わってしまう、おかしな PDF。</summary>
        static void TestStrangePdf()
        {
            using (TempDir t = new TempDir("test"))
            {
                Check(ConvertTrouble(new byte[0], t.Path).Contains("空です"), "0 バイトの PDF: " + ConvertTrouble(new byte[0], t.Path));
                Check(ConvertTrouble(B("hello"), t.Path).Contains("PDF ではありません"), "PDF でない");
                byte[] whole = Material("japanese.pdf"), cut = new byte[whole.Length / 2];
                Buffer.BlockCopy(whole, 0, cut, 0, cut.Length);
                Check(ConvertTrouble(cut, t.Path).Contains("途中で切れて"), "途中で切れた PDF");

                // パスワード付き（Ghostscript で作る）
                File.WriteAllBytes(t.File("a.pdf"), SamplePdf(1));
                GsResult g = Ghostscript.Run(Ghostscript.Find(), new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=pdfwrite", "-sOwnerPassword=o", "-sUserPassword=u", "-dEncryptionR=3", "-dKeyLength=128", "-sOutputFile=b.pdf", "a.pdf" }, t.Path, 60000, CancellationToken.None);
                Check(g.Ok, "パスワード付きの PDF を作る: " + g.Describe());
                Check(ConvertTrouble(File.ReadAllBytes(t.File("b.pdf")), t.Path).Contains("パスワード"), "パスワード付きの PDF を、白紙にしない");

                // 書体が入っていない
                ConvertResult r = ConvertBytes(NamedFontPdf("NoSuchFont"), t.Path);
                Check(r.Warnings.Count == 1 && r.Warnings[0].Contains("NoSuchFont") && r.Warnings[0].Contains("別の書体"), "代わりの書体で描いたと知らせる: " + string.Join(" / ", r.Warnings.ToArray()));
                r = ConvertBytes(NamedFontPdf("ArialMT"), t.Path);
                Check(r.Warnings.Count == 0, "この PC にある Arial では、何も言わない: " + string.Join(" / ", r.Warnings.ToArray()));

                // 中身に読めない命令がある
                r = ConvertBytes(B(S(SamplePdf(1)).Replace("10 20 30 40 re f", "10 20 30 40 xx f")), t.Path);
                Check(r.Warnings.Exists(x => x.Contains("読めない所")), "読めない所があると知らせる: " + string.Join(" / ", r.Warnings.ToArray()));
            }
            GsResult d = new GsResult();
            d.ExitCode = 1;
            d.StdOut = "GPL Ghostscript 10.08.1 (2026-12-09)\r\nCopyright (C) 2026 Artifex Software, Inc.  All rights reserved.\r\nThis software is supplied under the GNU AGPLv3 and comes with NO WARRANTY:\r\nsee the file COPYING for details.\r\nError: /x\r\n";
            Check(d.Describe().EndsWith("）。\nError: /x"), "誤りの文に、名乗りの行を入れない: " + d.Describe());
        }

        static byte[] Join(byte[] a, byte[] b) { byte[] r = new byte[a.Length + b.Length]; a.CopyTo(r, 0); b.CopyTo(r, a.Length); return r; }

        /// <summary>ほかのソフトが作った EPS をビューアで開く。</summary>
        static void TestForeignEps()
        {
            Encoding sjis = Encoding.GetEncoding(932), utf8 = new UTF8Encoding(false);
            const string h = "%!PS-Adobe-3.0 EPSF-3.0\n", bb = "%%BoundingBox: 0 0 100 60\n", body = "%%EndComments\n10 10 50 30 rectfill\nshowpage\n%%EOF\n";
            byte[] plain = B(h + bb + body);
            Dictionary<string, byte[]> all = new Dictionary<string, byte[]>();
            all["Shift_JIS の題"] = sjis.GetBytes(h + "%%Title: 表ソ能.eps\n%%For: 山田\n" + bb + body);
            all["UTF-8 の題、CR だけの改行"] = utf8.GetBytes((h + "%%Title: 図\n" + bb + body).Replace('\n', '\r'));
            all["外枠の前に注釈（Shift_JIS）"] = sjis.GetBytes(h + "% 作成者 表\n%図\n" + bb + body);
            all["先頭に Ctrl+D"] = Join(new byte[] { 4 }, plain);
            all["先頭に空行"] = Join(B("\r\n \n"), plain);
            all["先頭に PJL"] = Join(B("\x1B%-12345X@PJL JOB\r\n@PJL ENTER LANGUAGE=POSTSCRIPT\r\n"), plain);
            all["Ryumin-Light の文字"] = sjis.GetBytes(h + bb + "%%EndComments\n/Ryumin-Light-90ms-RKSJ-H findfont 20 scalefont setfont 10 20 moveto (日本) show showpage\n%%EOF\n");
            all["BOM"] = Join(new byte[] { 0xEF, 0xBB, 0xBF }, plain);
            GhostscriptInfo gs = Ghostscript.Find();
            using (TempDir t = new TempDir("test"))
            {
                foreach (KeyValuePair<string, byte[]> e in all)
                {
                    string p = t.File(Odd + ".eps"), error = "";
                    File.WriteAllBytes(p, e.Value);
                    try
                    {
                        EpsDocument d = EpsDocument.Load(p, gs, t.File("w"), CancellationToken.None);
                        bool bom = e.Key == "BOM";
                        if (!d.HasFrame || !d.HasContent || d.Frame.Urx != 100 || d.Prerendered == null) error = "外枠か中身がない";
                        else if (d.Warnings.Count != (bom ? 1 : 0) || bom && !d.Warnings[0].Contains("BOM")) error = "注意: " + string.Join(" / ", d.Warnings.ToArray());
                    }
                    catch (Exception ex) { error = ex.Message; }
                    Check(error == "", "ほかのソフトの EPS（" + e.Key + "）: " + error);
                }
            }
            bool has;
            Check(ReferenceEquals(EpsFile.SkipLead(plain, out has), plain) && !has, "余分なものがなければ、そのまま");
            byte[] other = B("\n\nhello");
            Check(ReferenceEquals(EpsFile.SkipLead(other, out has), other) && EpsFile.SkipLead(new byte[0], out has).Length == 0, "PostScript でなければ、触らない");
        }

        static void TestPrefixPath()
        {
            Check(SafeStart.FullPaths(new[] { @"\\?\C:\図\a.eps" })[0] == @"C:\図\a.eps", @"\\?\ の付いたパス");
            Check(SafeStart.FullPaths(new[] { @"\\?\UNC\srv\共有\a.eps" })[0] == @"\\srv\共有\a.eps", @"\\?\UNC\ の付いたパス");
        }
    }
}