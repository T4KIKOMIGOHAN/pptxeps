using System;
using System.Collections.Generic;
using System.IO;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

namespace PptxEps.Core
{
    /// <summary>EPS の外枠の決め方。</summary>
    public enum FrameMode
    {
        /// <summary>外枠＝スライドの四辺。</summary>
        Slide,
        /// <summary>外枠＝描いてある図のいちばん外側（＋余白）。</summary>
        Figure
    }

    /// <summary>利用者に見せる、原因がわかっている失敗。</summary>
    public sealed class ExportException : Exception
    {
        public ExportException(string message) : base(message) { }
        public ExportException(string message, Exception inner) : base(message, inner) { }
    }

    public sealed class ConvertOptions
    {
        public FrameMode Mode = FrameMode.Slide;
        public double MarginMm = 0;
        /// <summary>PowerPoint のスライドの大きさ（pt）。PDF から読めなかったときに使う。</summary>
        public double SlideWidthPt;
        public double SlideHeightPt;
        /// <summary>透明度・影などの効果のある図形（「名前」（理由）。警告に出す。PowerPoint 側で調べる）。</summary>
        public readonly List<string> EffectShapes = new List<string>();
        /// <summary>写真・グラデーションなど、その部分が画像になる図形（同じ形）。</summary>
        public readonly List<string> ImageShapes = new List<string>();
        /// <summary>太さを変えられる書体を使っていて、画面と違う太さになる図形（同じ形。理由は書体の名前）。</summary>
        public readonly List<string> WeightShapes = new List<string>();
        /// <summary>この PC に見つからない書体を使っている図形（同じ形。理由は書体の名前）。</summary>
        public readonly List<string> MissingShapes = new List<string>();
        /// <summary>図形が多くて、上の 4 つを調べるのを途中でやめたか（注意に書く。できる EPS は変わらない）。</summary>
        public bool ScanStopped;
    }

    public sealed class ConvertResult
    {
        public BBox Frame;        // 外枠（小数。%%HiResBoundingBox）
        public BBox FrameInt;     // 外枠（整数。%%BoundingBox。LaTeX が使う）
        public BBox Page;         // スライド（PDF のページ）の範囲
        public bool HasContent;
        public BBox Content;      // 描かれている範囲
        public byte[] Eps;
        public GhostscriptInfo Gs;
        public int ImageCount;        // EPS に入った画像の数
        public bool PageRasterized;   // ページ全体が 1 枚の画像になった（透明度などのため）
        public int RasterDpi;         // そのときの解像度
        public readonly List<string> Warnings = new List<string>();
    }

    /// <summary>
    /// 変換 1 回分の支度：作業用の一時フォルダと、使う 3 つの Ghostscript（EPS にする、範囲を測る、できた EPS を確かめる）。
    /// start が true なら、3 つとも先に起動して待たせておく（作業フォルダは起動のときに決まるので、フォルダもここで作る）。
    /// 1 回だけ使える。必ず Dispose すること（待たせてある Ghostscript と一時フォルダが残る）。何回呼んでもよい。
    /// </summary>
    public sealed class PreparedConvert : IDisposable
    {
        const int TimeoutMs = 180000;

        static readonly string[] Common = { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE" };

        // -q は付けない：書体の代わりを使ったこと、PDF の壊れた所を飛ばしたことを、-q だと何も言わずに「成功」で終わるため（PdfReport が読む）
        static readonly string[] EpsArgs = {
            "-dSAFER", "-dBATCH", "-dNOPAUSE",
            FontMap.Include, FontMap.Use, FontMap.Permit, // Times New Roman と Arial を、似た書体に替えずに描く
            "-sDEVICE=eps2write",
            "-dNoOutputFonts",            // 文字を図形（アウトライン）にする
            "-dAutoRotatePages=/None",    // 縦書きの文字が多くてもページを回さない
            "-dFirstPage=1", "-dLastPage=1",
            // 画像が入っても解像度を落とさない（圧縮のしかたは Ghostscript が画像ごとに選ぶ。
            // eps2write では圧縮のしかたを指定できない：9.52 で rangecheck になる）
            "-dDownsampleColorImages=false", "-dDownsampleGrayImages=false", "-dDownsampleMonoImages=false",
            "-sOutputFile=out.eps", "in.pdf" };
        static readonly string[] BoxArgs = Args(FontMap.Include, FontMap.Use, FontMap.Permit, "-sDEVICE=bbox", "-dFirstPage=1", "-dLastPage=1", "in.pdf");
        static readonly string[] ProbeArgs = Args("-sDEVICE=bbox", "-dEPSCrop", "probe.eps");

        public readonly GhostscriptInfo Gs;
        internal readonly TempDir Dir;
        readonly WaitingGhostscript eps, box, probe; // 先に起動しないときは null

        static string[] Args(params string[] more)
        {
            List<string> a = new List<string>(Common);
            a.AddRange(more);
            return a.ToArray();
        }

        internal PreparedConvert(GhostscriptInfo gs, bool start)
        {
            Gs = gs;
            Dir = new TempDir("conv");
            FontMap.Write(Dir.Path); // Ghostscript は起動のときに読むので、先に書く
            if (!start) return;
            eps = new WaitingGhostscript(gs, EpsArgs, Dir.Path);
            box = new WaitingGhostscript(gs, BoxArgs, Dir.Path);
            probe = new WaitingGhostscript(gs, ProbeArgs, Dir.Path);
        }

        /// <summary>in.pdf を out.eps にする。</summary>
        internal GsResult RunEps(CancellationToken ct) { return Run(eps, EpsArgs, ct); }
        /// <summary>in.pdf の描かれている範囲を測る。</summary>
        internal GsResult RunBox(CancellationToken ct) { return Run(box, BoxArgs, ct); }
        /// <summary>probe.eps を描いて、範囲を測る。</summary>
        internal GsResult RunProbe(CancellationToken ct) { return Run(probe, ProbeArgs, ct); }

        GsResult Run(WaitingGhostscript waiting, string[] args, CancellationToken ct)
        {
            return waiting != null ? waiting.Run(TimeoutMs, ct) : Ghostscript.Run(Gs, args, Dir.Path, TimeoutMs, ct);
        }

        /// <summary>待っている Ghostscript のプロセス番号（試験用）。</summary>
        public int[] WaitForProcessIds()
        {
            return eps == null ? new int[0] : new[] { eps.WaitForProcessId(), box.WaitForProcessId(), probe.WaitForProcessId() };
        }

        public string WorkDir { get { return Dir.Path; } }

        public void Dispose()
        {
            if (eps != null)
            {
                // 3 つ合わせて CloseWaitMs までしか待たない
                Stopwatch sw = Stopwatch.StartNew();
                Task[] closing = new Task[3];
                WaitingGhostscript[] all = { eps, box, probe };
                for (int i = 0; i < 3; i++) closing[i] = all[i].Close((int)Math.Max(0, WaitingGhostscript.CloseWaitMs - sw.ElapsedMilliseconds));
                Task rest = Task.WhenAll(closing);
                if (!rest.IsCompleted)
                {
                    // 起動の途中のものが使うフォルダなので、それが片付いてから消す
                    Log.Write("Ghostscript の起動が終わらないので、後始末は裏で続ける");
                    rest.ContinueWith(x => Dir.Dispose(), TaskScheduler.Default);
                    return;
                }
            }
            Dir.Dispose();
        }
    }

    /// <summary>PowerPoint が書き出した 1 ページの PDF を EPS にする。</summary>
    public static class PdfToEps
    {
        /// <summary>
        /// 変換で使う Ghostscript を、裏で先に起動しておく。PDF ができる前に呼んで、結果を Convert に渡すと、起動の時間を待たずに済む。
        /// できなければ null（null のまま Convert に渡せば、その場で起動する）。
        /// </summary>
        public static PreparedConvert Prepare()
        {
            try { return new PreparedConvert(Ghostscript.Find(), true); }
            catch (Exception ex) { Log.Write("Ghostscript を先に起動できませんでした: " + ex.Message); return null; }
        }

        public static ConvertResult Convert(string pdfPath, ConvertOptions opt, CancellationToken ct)
        {
            return Convert(pdfPath, opt, ct, null);
        }

        /// <summary>prepared は Prepare の結果（null なら、その場で起動する）。終わったら、成功でも失敗でもここで片付ける。</summary>
        public static ConvertResult Convert(string pdfPath, ConvertOptions opt, CancellationToken ct, PreparedConvert prepared)
        {
            using (prepared) return ConvertCore(pdfPath, opt, ct, prepared);
        }

        static ConvertResult ConvertCore(string pdfPath, ConvertOptions opt, CancellationToken ct, PreparedConvert prepared)
        {
            if (opt == null) throw new ArgumentNullException("opt");
            if (double.IsNaN(opt.MarginMm) || opt.MarginMm < 0 || opt.MarginMm > Settings.MaxMarginMm)
                throw new ExportException("余白は 0〜" + Settings.MaxMarginMm + " mm で指定してください。");

            ConvertResult res = new ConvertResult();
            using (PreparedConvert work = prepared ?? new PreparedConvert(Ghostscript.Find(), false))
            {
                res.Gs = work.Gs;
                TempDir t = work.Dir;
                PdfReport.CheckFile(pdfPath); // 空・PDF でない・途中で切れたものは、書き換える前に止める
                int stencils;
                File.WriteAllBytes(t.File("in.pdf"), FontMap.RenameHelvetica(PdfStencil.Rewrite(File.ReadAllBytes(pdfPath), out stencils)));
                if (stencils > 0) Log.Write("透明度の代わりに、型抜きで描くようにした画像: " + stencils + " 個");

                // 1) 描かれている範囲を測る（白で塗っただけの部分は数えない）
                // 2) EPS にする（文字はアウトライン化）
                // どちらも同じ PDF を読むだけなので、同時に動かす（順番に動かすと、時間が足し算になる）
                Stopwatch sw = Stopwatch.StartNew();
                Task<GsResult> boxTask = Task.Factory.StartNew(() => work.RunBox(ct),
                    CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
                GsResult re, rb;
                try
                {
                    re = work.RunEps(ct);
                }
                finally
                {
                    // 失敗しても、測るほうが終わるまで待つ（使っている一時フォルダを先に消さないため）
                    try { boxTask.Wait(); } catch (AggregateException) { }
                }
                rb = boxTask.GetAwaiter().GetResult();
                long convertMs = sw.ElapsedMilliseconds;
                ct.ThrowIfCancellationRequested();
                if (!rb.Ok) throw new ExportException("図の範囲を測れませんでした。\n" + rb.Describe());
                PdfReport report = PdfReport.Read(re);
                if (re.Ok && report.NoPages) throw new ExportException("PowerPoint が作った PDF を読めませんでした（" + (report.Password ? "パスワードが付いています" : "ページがありません") + "）。\n"
                    + "プレゼンテーションにパスワードやアクセス制限が付いているときは、外してから書き出してください。");
                BBox content;
                res.HasContent = Ghostscript.TryParseBBoxOutput(rb.StdOut + "\n" + rb.StdErr, out content);
                res.Content = content;
                Log.Write("PDF の描画範囲: " + (res.HasContent ? content.ToString() : "なし"));

                if (opt.Mode == FrameMode.Figure && !res.HasContent)
                    throw new ExportException("スライドに何も描かれていないので、図基準の外枠を決められません。\n（白で塗っただけの図形は「描かれていない」と数えます）");

                if (!re.Ok) throw new ExportException("EPS に変換できませんでした。\n" + re.Describe());
                string outPath = t.File("out.eps");
                if (!File.Exists(outPath) || new FileInfo(outPath).Length == 0)
                    throw new ExportException("EPS に変換できませんでした（出力が空です）。\n" + re.Describe());
                byte[] ps = File.ReadAllBytes(outPath);
                EpsInfo info0 = EpsFile.Parse(ps); // 形式が正しいかの確認も兼ねる
                if (!info0.HasEpsfMarker) Log.Write("注意: eps2write の 1 行目に EPSF がありません: " + info0.FirstLine);

                // 3) スライドの範囲
                BBox page;
                if (!EpsFile.TryReadMediaBox(ps, out page))
                {
                    if (opt.SlideWidthPt > 0 && opt.SlideHeightPt > 0)
                        page = new BBox(0, 0, opt.SlideWidthPt, opt.SlideHeightPt);
                    else
                        throw new ExportException("スライドの大きさを読めませんでした。");
                }
                res.Page = page;

                // 4) 外枠を決める
                BBox frame;
                if (opt.Mode == FrameMode.Slide)
                {
                    frame = page;
                }
                else
                {
                    frame = content.Expand(BBox.MmToPt(opt.MarginMm));
                }
                res.Frame = frame;
                res.FrameInt = frame.RoundOutward();
                byte[] final = EpsFile.WithBoundingBox(ps, res.FrameInt, frame);

                // 5) 確かめる：書いた外枠が読めるか、Ghostscript で最後まで描けるか、図が外枠からはみ出していないか
                EpsInfo info = EpsFile.Parse(final);
                if (!info.HasBoundingBox || !SameBox(info.BoundingBox, res.FrameInt, 1e-9))
                    throw new ExportException("外枠を書き込めませんでした（内部の誤り）。");

                // 画像が入ったか。ページ全体が 1 枚の画像になったか（Ghostscript は、透明度のあるページを
                // PostScript で表せないので、ページごと画像にする）
                List<ImageInfo> images = EpsFile.FindImages(final);
                res.ImageCount = images.Count;
                res.PageRasterized = EpsFile.IsPageRasterized(images, page, out res.RasterDpi);
                if (images.Count > 0) Log.Write("画像: " + images.Count + " 個" + (res.PageRasterized ? "（ページ全体が画像、" + res.RasterDpi + " dpi）" : ""));

                // 途中で切れていないか（ディスクがいっぱいのときなど）
                if (!EpsFile.EndsWithEof(final)) throw new ExportException("できた EPS が途中で切れています。ディスクの空きを確かめてから、もう一度書き出してください。");

                sw.Restart();
                if (res.PageRasterized)
                {
                    // ページ全体が画像になったときは、画像の白い部分も「描いた範囲」に数えられるので、範囲を比べても何もわからない。
                    // しかも画像が大きく、描くだけで 1 秒以上かかる。だから描かない（最後まで書かれているかは、上で見た）
                    Log.Write("外枠: " + res.FrameInt);
                }
                else
                {
                    BBox region = res.FrameInt.Expand(500).RoundOutward();
                    byte[] probe = EpsFile.WithBoundingBox(final, region, region);
                    File.WriteAllBytes(t.File("probe.eps"), probe);
                    GsResult rv = work.RunProbe(ct);
                    ct.ThrowIfCancellationRequested();
                    if (!rv.Ok) throw new ExportException("できた EPS を Ghostscript で確かめたところ、描けませんでした。\n" + rv.Describe());
                    BBox drawn;
                    if (Ghostscript.TryParseBBoxOutput(rv.StdOut + "\n" + rv.StdErr, out drawn))
                    {
                        drawn = drawn.Offset(region.Llx, region.Lly);
                        Log.Write("EPS の描画範囲: " + drawn + " 外枠: " + res.FrameInt);
                        if (!res.FrameInt.Contains(drawn, 0.6))
                        {
                            if (!page.Contains(drawn, 0.6))
                                res.Warnings.Add("図の一部がスライドの外にはみ出しています。はみ出した部分は、LaTeX では切れます（PowerPoint のスライドショーと同じです）。");
                            else
                                res.Warnings.Add("図の一部が外枠の外にあります。LaTeX では外枠の外が切れます。");
                        }
                        // PDF の描画範囲はスライドで切れているので、スライドの中だけで比べる
                        BBox inPage = drawn.Intersect(page);
                        if (res.HasContent && (Math.Abs(inPage.Llx - content.Llx) > 2 || Math.Abs(inPage.Lly - content.Lly) > 2
                            || Math.Abs(inPage.Urx - content.Urx) > 2 || Math.Abs(inPage.Ury - content.Ury) > 2))
                        {
                            Log.Write("注意: 変換の前後で描画範囲が違う: PDF " + content + " EPS " + drawn);
                            res.Warnings.Add("変換の前と後で、図の範囲が少し違います。ビューアで見た目を確かめてください。");
                        }
                    }
                    else if (res.HasContent)
                    {
                        res.Warnings.Add("できた EPS に何も描かれていないようです。ビューアで確かめてください。");
                    }
                }
                Log.Write("時間（Ghostscript）: 変換 " + convertMs + " ms、確認 " + sw.ElapsedMilliseconds + " ms");

                if (res.PageRasterized)
                {
                    string names = FormatNames(opt.EffectShapes);
                    res.Warnings.Add("図全体（線や文字も）が 1 枚の画像（約 " + res.RasterDpi + " dpi）になりました。"
                        + "EPS（PostScript）は透明度を表せないため、透明度・影・ぼかしなどの効果や、透明な部分のある画像があると、こうなります。"
                        + "大きく拡大すると荒く見え、背景も透明ではなく白になります。"
                        + (names.Length > 0 ? "効果のある図形: " + names + "。" : "")
                        + "効果を外すと、線画のまま書き出せます。");
                }
                else if (images.Count > 0)
                {
                    List<string> all = new List<string>(opt.ImageShapes);
                    all.AddRange(opt.EffectShapes);
                    string names = FormatNames(all);
                    res.Warnings.Add(names.Length > 0
                        ? "図の一部が画像として入りました: " + names + "。画像の部分は、大きく拡大すると荒く見えることがあります。"
                        : "写真やグラデーションなどが、画像として入りました。画像の部分は、大きく拡大すると荒く見えることがあります。");
                }
                if (opt.WeightShapes.Count > 0)
                    res.Warnings.Add("文字の太さが、画面と違っています: " + FormatNames(opt.WeightShapes) + "。"
                        + "太さを変えられる書体（可変フォント）は、PowerPoint が、選んだ太さではなく、もとの太さで書き出すためです。"
                        + "游ゴシックやメイリオなど、ほかの書体に替えると、画面どおりの太さになります。");
                res.Warnings.AddRange(report.Warnings);
                if (opt.MissingShapes.Count > 0)
                    res.Warnings.Add("この PC に見つからない書体が使われています: " + FormatNames(opt.MissingShapes) + "。"
                        + "PowerPoint が選んだ代わりの書体で入るので、作ったときと、字の形や幅が違うことがあります。"
                        + "気になるときは、この PC にある書体に替えてください。");
                if (opt.ScanStopped)
                    res.Warnings.Add("図形が多いので、書体と効果の確認を途中でやめました（できた EPS には影響しません）。"
                        + "太さの変わる書体や、この PC にない書体の注意が、出ていないことがあります。ビューアで見た目を確かめてください。");
                if (EpsFile.ContainsFont(final))
                    res.Warnings.Add("一部の文字が、図形にならずに書体のまま入りました。");

                res.Eps = final;
                return res;
            }
        }

        /// <summary>図形を「名前」（理由）の形にする。</summary>
        public static string ShapeLabel(string name, string reason)
        {
            string n = string.IsNullOrEmpty(name) ? "名前のない図形" : name.Replace("\r", " ").Replace("\n", " ");
            if (n.Length > 40) n = Names.Cut(n, 40) + "…";
            return "「" + n + "」" + (string.IsNullOrEmpty(reason) ? "" : "（" + reason + "）");
        }

        /// <summary>図形の一覧を「、」でつなぐ（多すぎるときは残りを数だけ）。</summary>
        public static string FormatNames(List<string> items)
        {
            if (items == null || items.Count == 0) return "";
            const int Max = 4;
            List<string> head = new List<string>();
            for (int i = 0; i < items.Count && i < Max; i++) head.Add(items[i]);
            string s = string.Join("、", head.ToArray());
            if (items.Count > Max) s += " ほか " + (items.Count - Max) + " 個";
            return s;
        }

        static bool SameBox(BBox a, BBox b, double tol)
        {
            return Math.Abs(a.Llx - b.Llx) <= tol && Math.Abs(a.Lly - b.Lly) <= tol
                && Math.Abs(a.Urx - b.Urx) <= tol && Math.Abs(a.Ury - b.Ury) <= tol;
        }
    }
}
