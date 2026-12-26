using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using PptxEps.Core;

namespace PptxEps.Viewer
{
    /// <summary>開いた EPS の中身と、Ghostscript で調べたこと。</summary>
    public sealed class EpsDocument
    {
        public string Path;
        public DateTime LastWriteUtc;
        public long Length;
        public byte[] Ps;
        public EpsInfo Info;
        public bool HasFrame;
        public BBox Frame;          // 外枠（%%BoundingBox）
        public bool HasContent;
        public BBox Content;        // 実際に描かれている範囲
        public BBox Region;         // 表示する範囲（外枠と中身を合わせ、少し広げたもの）
        public bool HasRaster;
        public bool PageRasterized;  // 図全体が 1 枚の画像（透明度などのため）
        public int RasterDpi;
        /// <summary>読み込みと同時に描いておいた表示用の画像（なければ null）。EpsView が受け取ったら null にする。</summary>
        public RenderedImage Prerendered;
        public readonly List<string> Warnings = new List<string>();

        /// <summary>
        /// これより大きい座標の外枠は壊れているとみなす（pt。約 35 m）。
        /// 大きすぎる外枠のまま描くと、Ghostscript が長く固まる。
        /// </summary>
        const double MaxCoordPt = 100000;

        static bool TooLarge(BBox b)
        {
            return !(Math.Abs(b.Llx) <= MaxCoordPt && Math.Abs(b.Lly) <= MaxCoordPt && Math.Abs(b.Urx) <= MaxCoordPt && Math.Abs(b.Ury) <= MaxCoordPt);
        }

        static int probeSeq;

        public static EpsDocument Load(string path, GhostscriptInfo gs, string workDir, CancellationToken ct)
        {
            Stopwatch sw = Stopwatch.StartNew();
            EpsDocument d = new EpsDocument();
            d.Path = path;
            FileInfo fi = new FileInfo(path);
            if (!fi.Exists) throw new FileNotFoundException("ファイルが見つかりません。", path);
            d.LastWriteUtc = fi.LastWriteTimeUtc;
            d.Length = fi.Length;

            bool dos, bom;
            d.Ps = EpsFile.ReadPostScript(path, out dos, out bom);
            d.Info = EpsFile.Parse(d.Ps);
            d.HasFrame = d.Info.HasBoundingBox || d.Info.HasHiResBoundingBox;
            if (d.HasFrame) d.Frame = d.Info.FrameBox;
            if (d.HasFrame && d.Frame.IsEmpty) d.HasFrame = false;
            if (d.HasFrame && TooLarge(d.Frame))
                throw new EpsFormatException("外枠（%%BoundingBox）が大きすぎます（" + d.Frame.ToHiResString() + " pt）。壊れているかもしれません。");

            // ほかのビューアが、古くなった一時フォルダとして消していることがある（開いたまま 1 日たったとき）
            Directory.CreateDirectory(workDir);

            // 図全体が 1 枚の画像になった EPS（透明度・影などのため）では、Ghostscript の bbox は
            // 画像の四角全体（白い部分も）を「描いた」と数える。そのままでは、外枠の外に図があるように見えてしまう。
            // そこで、bbox は使わず、画像にして、白でない画素の範囲を測る。
            List<ImageInfo> images = EpsFile.FindImages(d.Ps);
            d.HasRaster = images.Count > 0;
            BBox page = new BBox();
            d.PageRasterized = d.HasRaster && EpsFile.TryReadMediaBox(d.Ps, out page) && !TooLarge(page) && EpsFile.IsPageRasterized(images, page, out d.RasterDpi);
            long parseMs = sw.ElapsedMilliseconds;

            // 範囲を測るのと同時に、表示用の画像も描き始める。図はふつう外枠の中に収まっているので、
            // 表示する範囲は外枠だけで決まる。測った結果が違えば、この画像は捨てて描き直す（EpsView が描く）
            CancellationTokenSource guessCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            Task<RenderedImage> guessTask = null;
            BBox guess = new BBox();
            double tol = 0.5;
            try
            {
                if (d.HasFrame)
                {
                    guess = Padded(d.Frame).RoundOutward();
                    guessTask = Task.Factory.StartNew(() => EpsRenderer.Render(gs, d.Ps, guess, EpsRenderer.BaseDpi(guess), workDir, guessCts.Token),
                        CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
                }
                if (d.PageRasterized) MeasureByPixels(d, page, gs, workDir, ct, ref tol);
                else MeasureByBBox(d, gs, workDir, ct);
                if (d.HasContent && TooLarge(d.Content))
                    throw new EpsFormatException("描かれている範囲が大きすぎます（" + d.Content.ToHiResString() + " pt）。壊れているかもしれません。");
                long measureMs = sw.ElapsedMilliseconds;

                if (guessTask != null && RegionOf(d).RoundOutward().Equals(guess))
                {
                    // 描けなかったときは、EpsView がもう一度描いて、誤りを表示する
                    try { d.Prerendered = guessTask.GetAwaiter().GetResult(); }
                    catch (OperationCanceledException) { }
                    catch (Exception ex) { Log.Write("先に描いておけなかった: " + ex.Message); }
                }
                ct.ThrowIfCancellationRequested();
                Log.Write("時間（読み込み）: 解析 " + parseMs + " ms、範囲まで " + measureMs + " ms、画像まで " + sw.ElapsedMilliseconds + " ms"
                    + (d.PageRasterized ? "（図全体が画像）" : "") + (d.Prerendered == null ? "（描き直し）" : ""));
            }
            finally
            {
                if (guessTask != null && !guessTask.IsCompleted) guessCts.Cancel();
                // 使わない画像の誤りは、見なかったことにする
                if (guessTask != null) guessTask.ContinueWith(x => { Exception ignored = x.Exception; guessCts.Dispose(); }, TaskScheduler.Default);
                else guessCts.Dispose();
            }
            if (!d.HasFrame && !d.HasContent) throw new EpsFormatException("外枠（%%BoundingBox）がなく、何も描かれていません。");

            d.Region = RegionOf(d);

            if (bom) d.Warnings.Add("先頭に BOM（UTF-8 の印）が付いています。このままでは LaTeX（dvipdfmx など）で貼れません。文字コードを「BOM なし」にして保存し直してください。");
            if (!d.HasFrame)
                d.Warnings.Add("外枠（%%BoundingBox）がありません。EPS として正しくないため、LaTeX で貼れません。");
            else if (!d.Info.HasEpsfMarker)
                d.Warnings.Add("1 行目に EPSF の印がありません（EPS ではなく、ふつうの PostScript かもしれません）。");
            if (d.HasFrame && d.HasContent && !d.Frame.Contains(d.Content, tol))
                d.Warnings.Add("図の一部が外枠の外にあります（灰色の部分）。LaTeX では外枠の外が切れます。");
            if (d.HasFrame && !d.HasContent)
                d.Warnings.Add("何も描かれていません（白で塗っただけの図形は数えません）。");
            return d;
        }

        /// <summary>表示する範囲（外枠と中身を合わせ、少し広げたもの）。</summary>
        static BBox RegionOf(EpsDocument d)
        {
            BBox region = d.HasFrame ? d.Frame : d.Content;
            if (d.HasFrame && d.HasContent) region = region.Union(d.Content);
            return Padded(region);
        }

        static BBox Padded(BBox region)
        {
            return region.Expand(Math.Max(6, 0.04 * Math.Max(region.Width, region.Height)));
        }

        /// <summary>描かれている範囲を、Ghostscript の bbox で測る。外枠の外も測れるように、外枠を大きく広げた写しで測る。</summary>
        static void MeasureByBBox(EpsDocument d, GhostscriptInfo gs, string workDir, CancellationToken ct)
        {
            BBox probe;
            if (d.HasFrame)
            {
                double m = Math.Max(1000, 2 * Math.Max(d.Frame.Width, d.Frame.Height));
                probe = d.Frame.Expand(m).RoundOutward();
            }
            else
            {
                probe = new BBox(-1000, -1000, 3000, 3000);
            }
            // 名前は読み込みごとに変える（続けて開いたとき、取り消した前の読み込みが同じファイルを消さないように）
            string probeFile = "probe" + Interlocked.Increment(ref probeSeq) + ".eps";
            File.WriteAllBytes(System.IO.Path.Combine(workDir, probeFile), EpsFile.WithBoundingBox(d.Ps, probe, probe));
            try
            {
                GsResult r = Ghostscript.Run(gs, new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bbox", "-dEPSCrop", probeFile },
                    workDir, 120000, ct);
                ct.ThrowIfCancellationRequested();
                if (!r.Ok) throw new EpsFormatException("Ghostscript でこの EPS を描けませんでした。\n" + r.Describe());
                BBox c;
                if (Ghostscript.TryParseBBoxOutput(r.StdOut + "\n" + r.StdErr, out c))
                {
                    d.HasContent = true;
                    d.Content = c.Offset(probe.Llx, probe.Lly);
                }
            }
            finally
            {
                try { File.Delete(System.IO.Path.Combine(workDir, probeFile)); } catch (Exception) { }
            }
        }

        /// <summary>描かれている範囲を、画像にして白でない画素から測る（図全体が 1 枚の画像のとき）。</summary>
        static void MeasureByPixels(EpsDocument d, BBox page, GhostscriptInfo gs, string workDir, CancellationToken ct, ref double tol)
        {
            BBox area = d.HasFrame ? page.Union(d.Frame) : page;
            BBox ink;
            double pixelPt;
            d.HasContent = EpsRenderer.MeasureInk(gs, d.Ps, area, workDir, ct, out ink, out pixelPt);
            if (!d.HasContent) return;
            d.Content = ink;
            tol = 0.5 + pixelPt; // 画素の大きさの分は誤差
        }

        /// <summary>外枠と図のすき間（mm）。上・下・左・右。</summary>
        public bool TryGetGaps(out double top, out double bottom, out double left, out double right)
        {
            top = bottom = left = right = 0;
            if (!HasFrame || !HasContent) return false;
            top = BBox.PtToMm(Frame.Ury - Content.Ury);
            bottom = BBox.PtToMm(Content.Lly - Frame.Lly);
            left = BBox.PtToMm(Content.Llx - Frame.Llx);
            right = BBox.PtToMm(Frame.Urx - Content.Urx);
            return true;
        }
    }

    /// <summary>Ghostscript で描いた画像と、その範囲。</summary>
    public sealed class RenderedImage
    {
        public BitmapSource Bitmap;
        public BBox Region;
        public double Dpi;
    }

    public static class EpsRenderer
    {
        static int seq;

        /// <summary>1 回に描く画素の数の上限（BMP で 192 MB）。ふつうの表示は 1600 万、拡大したときの細部は 4000 万まで。</summary>
        const double MaxPixels = 64e6;

        /// <summary>全体の画像の解像度。長い辺がおよそ 2400 ピクセル。小さすぎる図は 600 dpi まで。</summary>
        public static int BaseDpi(BBox region)
        {
            double maxDim = Math.Max(region.Width, region.Height);
            double dpi = Math.Max(12, Math.Min(600, 2400.0 * 72.0 / maxDim));
            double px = (region.Width * dpi / 72) * (region.Height * dpi / 72);
            if (px > 16e6) dpi *= Math.Sqrt(16e6 / px);
            return Math.Max(1, (int)Math.Floor(dpi));
        }

        /// <summary>EPS の region（pt、整数）の部分を、dpi の解像度で描く。</summary>
        public static RenderedImage Render(GhostscriptInfo gs, byte[] ps, BBox region, int dpi, string workDir, CancellationToken ct)
        {
            return Render(gs, ps, region, dpi, workDir, ct, true);
        }

        /// <summary>smooth なら、線と文字の縁をなめらかにする（画素の範囲を測るときは、縁をぼかさないよう false）。</summary>
        static RenderedImage Render(GhostscriptInfo gs, byte[] ps, BBox region, int dpi, string workDir, CancellationToken ct, bool smooth)
        {
            region = region.RoundOutward();
            if (region.IsEmpty) throw new ArgumentException("描く範囲が空です。");
            if (dpi < 1) dpi = 1;
            if ((region.Width * dpi / 72) * (region.Height * dpi / 72) > MaxPixels)
                throw new EpsFormatException("図が大きすぎて描けません（" + region.ToIntegerString() + " pt、" + dpi + " dpi）。");
            int n = Interlocked.Increment(ref seq);
            string eps = "r" + n + ".eps";
            // PNG は圧縮と展開に時間がかかる（1 枚 40 ms ほど）。すぐ読んで消すので、圧縮しない BMP で受け取る
            string png = "r" + n + ".bmp";
            Directory.CreateDirectory(workDir);
            string epsPath = System.IO.Path.Combine(workDir, eps);
            string pngPath = System.IO.Path.Combine(workDir, png);
            try
            {
                File.WriteAllBytes(epsPath, EpsFile.WithBoundingBox(ps, region, region));
                List<string> args = new List<string> { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bmp16m", "-r" + dpi, "-dEPSCrop" };
                if (smooth) { args.Add("-dTextAlphaBits=4"); args.Add("-dGraphicsAlphaBits=4"); }
                args.Add("-sOutputFile=" + png);
                args.Add(eps);
                GsResult r = Ghostscript.Run(gs, args, workDir, 120000, ct);
                ct.ThrowIfCancellationRequested();
                if (!r.Ok) throw new EpsFormatException("Ghostscript で描けませんでした。\n" + r.Describe());
                if (!File.Exists(pngPath)) throw new EpsFormatException("Ghostscript が画像を作りませんでした。\n" + r.Describe());
                // EPS は、描いている途中で紙の大きさを変えられる。頼んだより大きな画像は読み込まない
                if (new FileInfo(pngPath).Length > MaxPixels * 3 + 1024 * 1024) throw new EpsFormatException("Ghostscript の作った画像が大きすぎます。");
                byte[] bytes = File.ReadAllBytes(pngPath);
                BitmapSource bmp;
                using (MemoryStream ms = new MemoryStream(bytes))
                {
                    BitmapDecoder dec = BitmapDecoder.Create(ms, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
                    bmp = dec.Frames[0];
                    bmp.Freeze();
                }
                RenderedImage img = new RenderedImage();
                img.Bitmap = bmp;
                img.Region = region;
                img.Dpi = dpi;
                return img;
            }
            finally
            {
                try { File.Delete(epsPath); } catch (Exception) { }
                try { File.Delete(pngPath); } catch (Exception) { }
            }
        }

        /// <summary>これより暗い画素（R・G・B のどれか）を「描いた」と数える。画像の圧縮でできる白のむらは数えない。</summary>
        const int InkThreshold = 250;

        /// <summary>
        /// area（pt）を画像にして、白でない画素の範囲（pt）を測る。すべて白なら false。
        /// pixelPt は 1 画素の大きさ（pt。測った範囲の誤差の目安）。
        /// </summary>
        public static bool MeasureInk(GhostscriptInfo gs, byte[] ps, BBox area, string workDir, CancellationToken ct, out BBox ink, out double pixelPt)
        {
            ink = new BBox();
            area = area.RoundOutward();
            // 300 dpi（1 画素 0.24 pt）。大きい図は、画素の数が 1200 万を超えないように下げる
            double dpi = 300;
            double px = (area.Width * dpi / 72) * (area.Height * dpi / 72);
            if (px > 12e6) dpi *= Math.Sqrt(12e6 / px);
            RenderedImage img = Render(gs, ps, area, Math.Max(1, (int)Math.Floor(dpi)), workDir, ct, false);
            ct.ThrowIfCancellationRequested();

            BitmapSource src = img.Bitmap;
            if (src.Format != PixelFormats.Bgr24) src = new FormatConvertedBitmap(src, PixelFormats.Bgr24, null, 0);
            int w = src.PixelWidth, h = src.PixelHeight;
            pixelPt = Math.Max(area.Width / w, area.Height / h);
            int stride = (w * 3 + 3) / 4 * 4;
            byte[] row = new byte[stride];
            int minX = int.MaxValue, maxX = -1, minY = -1, maxY = -1;
            for (int y = 0; y < h; y++)
            {
                src.CopyPixels(new System.Windows.Int32Rect(0, y, w, 1), row, stride, 0);
                int first = -1, last = -1;
                for (int x = 0; x < w; x++) if (IsInk(row, x)) { first = x; break; }
                if (first < 0) continue;
                for (int x = w - 1; x >= first; x--) if (IsInk(row, x)) { last = x; break; }
                if (minY < 0) minY = y;
                maxY = y;
                if (first < minX) minX = first;
                if (last > maxX) maxX = last;
            }
            if (maxY < 0) return false;
            double sx = area.Width / w, sy = area.Height / h;
            // 画素の (0,0) は左上。pt の y は上向き
            ink = new BBox(area.Llx + minX * sx, area.Ury - (maxY + 1) * sy, area.Llx + (maxX + 1) * sx, area.Ury - minY * sy);
            return true;
        }

        static bool IsInk(byte[] row, int x)
        {
            int i = x * 3; // B, G, R
            return row[i] < InkThreshold || row[i + 1] < InkThreshold || row[i + 2] < InkThreshold;
        }
    }
}
