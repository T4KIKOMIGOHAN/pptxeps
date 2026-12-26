using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Threading;
using PptxEps.Core;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptxEps.AddIn
{
    /// <summary>書き出す対象のスライド。</summary>
    public sealed class SlideTarget
    {
        public PowerPoint.Presentation Presentation;
        public PowerPoint.Slide Slide;
        public int SlideIndex;
        public int SlideId;
        public string PresentationName = "";   // 拡張子なし
        public string PresentationDir = "";    // ローカルのフォルダ（なければ空）
        public string Key = "";                // 「前回と同じ保存先」を覚えるための鍵
        public float SlideWidth;
        public float SlideHeight;
    }

    /// <summary>PowerPoint の操作（UI のスレッドだけで呼ぶ）。</summary>
    public static class SlideExporter
    {
        /// <summary>今、画面で開いているスライドを探す。</summary>
        public static SlideTarget GetCurrentSlide(PowerPoint.Application app)
        {
            if (app == null) throw new ExportException("PowerPoint とつながっていません。");
            int windows = 0;
            try { windows = app.Windows.Count; } catch (Exception) { }
            if (windows == 0)
                throw new ExportException("編集できるプレゼンテーションが開かれていません。\n（保護ビューで開いているときは、「編集を有効にする」を押してください）");

            PowerPoint.DocumentWindow w;
            try { w = app.ActiveWindow; }
            catch (Exception) { throw new ExportException("編集中のウィンドウが見つかりません。書き出したいスライドを一度クリックしてから、もう一度押してください。"); }

            PowerPoint.PpViewType vt = PowerPoint.PpViewType.ppViewNormal;
            try { vt = w.ViewType; } catch (Exception) { }
            if (vt == PowerPoint.PpViewType.ppViewSlideMaster || vt == PowerPoint.PpViewType.ppViewTitleMaster
                || vt == PowerPoint.PpViewType.ppViewNotesMaster || vt == PowerPoint.PpViewType.ppViewHandoutMaster
                || vt == PowerPoint.PpViewType.ppViewMasterThumbnails)
                throw new ExportException("スライド マスターなどの表示では書き出せません。「表示」タブで「標準」に戻してください。");

            PowerPoint.Slide slide = null;
            try
            {
                object v = w.View.Slide;
                slide = v as PowerPoint.Slide;
            }
            catch (Exception) { }
            if (slide == null)
            {
                try
                {
                    PowerPoint.Selection sel = w.Selection;
                    if (sel.Type != PowerPoint.PpSelectionType.ppSelectionNone && sel.SlideRange.Count >= 1)
                        slide = sel.SlideRange[1];
                }
                catch (Exception) { }
            }
            if (slide == null)
                throw new ExportException("書き出すスライドがわかりません。スライドを 1 枚選んでから、もう一度押してください。");

            SlideTarget t = new SlideTarget();
            t.Presentation = w.Presentation;
            t.Slide = slide;
            t.SlideIndex = slide.SlideIndex;
            t.SlideId = slide.SlideID;
            string name = "";
            try { name = t.Presentation.Name ?? ""; } catch (Exception) { }
            t.PresentationName = FileUtil.WithoutPresentationExt(name);
            string dir = "";
            try { dir = t.Presentation.Path ?? ""; } catch (Exception) { }
            // クラウドに置いたファイルでは https:// になっている。そのときは使わない
            if (dir.Length > 0 && (dir.IndexOf("://", StringComparison.Ordinal) >= 0 || !Directory.Exists(dir))) dir = "";
            t.PresentationDir = dir;
            string full = "";
            try { full = t.Presentation.FullName ?? ""; } catch (Exception) { }
            t.Key = full + "|" + t.SlideId;
            try
            {
                t.SlideWidth = t.Presentation.PageSetup.SlideWidth;
                t.SlideHeight = t.Presentation.PageSetup.SlideHeight;
            }
            catch (Exception) { }
            return t;
        }

        /// <summary>
        /// 対象のスライド 1 枚だけを、背景なしの PDF にする。利用者のプレゼンテーションには一切手を加えない。
        /// まず、元のプレゼンテーションから直接 PDF を出し、背景を PDF の側で取り除く（コピーを作って開く時間が要らない）。
        /// 同じ絵になると確かめられないときは、コピーを作って、そちらの背景を消してから PDF にする。
        /// </summary>
        public static void ExportSlidePdf(PowerPoint.Application app, SlideTarget t, string pdfPath, string workDir, ShapeScan scan)
        {
            Stopwatch sw = Stopwatch.StartNew();
            string reason, hint = "";
            // 表示や選択のせいで使えないのか、スライドの中身のせいかを分ける。前のものは、利用者が表示を変えれば直る
            try { reason = WhyNotCurrentSlide(app, t); }
            catch (Exception ex) { reason = "今のスライドがわからない（" + ex.GetType().Name + ": " + ex.Message + "）"; }
            if (reason.Length > 0)
                hint = "\n\n標準表示で、書き出すスライドを 1 枚だけ選んでからやり直すと、コピーを作らずに、このまま書き出せることがあります（今コピーが必要な理由：" + reason + "）。";
            else
            {
                try { reason = TryExportDirect(app, t, pdfPath, Path.Combine(workDir, "direct.pdf"), scan); }
                catch (Exception ex) { reason = ex.GetType().Name + ": " + ex.Message; }
                if (reason.Length == 0) return;
            }
            Log.Write("直接の PDF は使わず、コピーから作る（ここまで " + sw.ElapsedMilliseconds + " ms）: " + reason);
            ExportFromCopy(app, t, pdfPath, workDir, scan, hint);
        }

        // ===== 直接の方法 =====

        /// <summary>元のプレゼンテーションから直接 PDF を出す（WhyNotCurrentSlide を確かめたあとで呼ぶ）。できたら空文字列、使えないときは理由を返す。</summary>
        static string TryExportDirect(PowerPoint.Application app, SlideTarget t, string pdfPath, string rawPath, ShapeScan scan)
        {
            Stopwatch sw = Stopwatch.StartNew();
            int footers;
            string reason = WhyNotDirect(t.Slide, out footers);
            if (reason.Length > 0) return reason;
            long tCheck = sw.ElapsedMilliseconds; sw.Restart();

            // 図形は、コピーから作るときと同じように PDF より先に調べる。PowerPoint の PDF は、スライドを表示した直後（1 秒ほど）は
            // 文字の位置が 0.1 pt ほど揺れることがある（長い文字のスライドでは、そのあとも、まれに揺れる）。先に調べると、その間に落ち着く。
            // 調べる呼び出しそのものは PDF を変えない（落ち着いたスライドでは、調べても調べなくても同じ。2026-12-26 に確かめた）
            ShapeScan found = new ShapeScan();
            found.Owner = t.Presentation;
            if (scan != null)
            {
                try { ScanShapes(t.Slide.Shapes, found, true); }
                catch (Exception ex) { Log.Write("画像になる図形を調べられませんでした: " + ex.Message); }
                scan.Earlier = found; // コピーから作る方法に戻ったときのため
            }
            long tScan = sw.ElapsedMilliseconds; sw.Restart();

            PowerPoint.PpAlertLevel oldAlerts = PowerPoint.PpAlertLevel.ppAlertsAll;
            bool alertsSaved = false;
            try
            {
                try { oldAlerts = app.DisplayAlerts; alertsSaved = true; app.DisplayAlerts = PowerPoint.PpAlertLevel.ppAlertsNone; } catch (Exception) { }
                // 範囲は「今のスライド」にする。番号で指定すると、プレゼンテーションに保存される印刷の範囲（PrintOptions.Ranges）が変わる。
                // DocStructureTags の印がないと、背景を見分けられない
                t.Presentation.ExportAsFixedFormat(rawPath, PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF, PowerPoint.PpFixedFormatIntent.ppFixedFormatIntentPrint,
                    Office.MsoTriState.msoFalse, PowerPoint.PpPrintHandoutOrder.ppPrintHandoutVerticalFirst, PowerPoint.PpPrintOutputType.ppPrintOutputSlides,
                    Office.MsoTriState.msoTrue /* 非表示のスライドも */, null, PowerPoint.PpPrintRangeType.ppPrintCurrent, "",
                    true, true, true /* DocStructureTags */, true, false, Type.Missing);
            }
            finally
            {
                if (alertsSaved) { try { app.DisplayAlerts = oldAlerts; } catch (Exception) { } }
            }
            long tPdf = sw.ElapsedMilliseconds; sw.Restart();

            PdfBackgroundResult r = PdfBackground.Remove(File.ReadAllBytes(rawPath), footers);
            if (!r.Ok) return r.Reason;
            File.WriteAllBytes(pdfPath, r.Pdf);
            // コピーから作る方法に戻るときは、そちらで調べ直すので、ここまで来たときだけ渡す
            if (scan != null) scan.Take(found);
            Log.Write("時間（PowerPoint）: 直接の PDF：確かめる " + tCheck + " ms、図形を調べる " + tScan + " ms、PDF " + tPdf + " ms、背景を取り除く " + sw.ElapsedMilliseconds + " ms");
            return "";
        }

        /// <summary>
        /// 直接の PDF は、前にある窓の「今のスライド」を出す。それが対象のスライドだと確かめられなければ、理由を返す。
        /// </summary>
        static string WhyNotCurrentSlide(PowerPoint.Application app, SlideTarget t)
        {
            if (app.SlideShowWindows.Count > 0) return "スライドショーの途中";
            PowerPoint.DocumentWindow w = app.ActiveWindow;
            PowerPoint.PpViewType vt = w.ViewType;
            if (vt != PowerPoint.PpViewType.ppViewNormal && vt != PowerPoint.PpViewType.ppViewSlideSorter) return "標準・スライド一覧でない表示（" + vt + "）";
            if (w.Presentation.FullName != t.Presentation.FullName) return "別のプレゼンテーションの窓が前にある";
            PowerPoint.Slide shown = w.View.Slide as PowerPoint.Slide;
            if (shown == null || shown.SlideID != t.SlideId || shown.SlideIndex != t.SlideIndex || t.Slide.SlideID != t.SlideId) return "今のスライドが対象と違う";
            // 何枚も選んでいるときは、どれが「今のスライド」になるかが決まっていない
            PowerPoint.Selection sel = w.Selection;
            if (sel.Type == PowerPoint.PpSelectionType.ppSelectionSlides && (sel.SlideRange.Count != 1 || sel.SlideRange[1].SlideID != t.SlideId)) return "スライドを何枚も選んでいる";
            return "";
        }

        /// <summary>
        /// 直接の PDF では正しく取り除けない・同じ絵にならないスライドなら、理由を返す（読むだけで、何も変えない）。
        /// footers は、取り除くスライド番号・フッター・日付の数。
        /// </summary>
        static string WhyNotDirect(PowerPoint.Slide s, out int footers)
        {
            footers = 0;
            // マスターの図形は、PDF の中では利用者の図形と見分けられない
            if (s.DisplayMasterShapes != Office.MsoTriState.msoFalse)
            {
                PowerPoint.CustomLayout layout = null;
                PowerPoint.Master master = null;
                try
                {
                    layout = s.CustomLayout;
                    string art = FirstVisibleArt(layout.Shapes);
                    if (art == null && layout.DisplayMasterShapes != Office.MsoTriState.msoFalse) { master = s.Master; art = FirstVisibleArt(master.Shapes); }
                    if (art != null) return "マスターに図形がある: " + PdfToEps.ShapeLabel(art, "");
                }
                finally { Release(master); Release(layout); }
            }

            int numbers = 0, texts = 0, dates = 0;
            PowerPoint.Shapes shapes = s.Shapes;
            try
            {
                int n = shapes.Count;
                for (int i = 1; i <= n; i++)
                {
                    PowerPoint.Shape sh = shapes[i];
                    try
                    {
                        switch (FooterType(sh))
                        {
                            case PowerPoint.PpPlaceholderType.ppPlaceholderSlideNumber: numbers++; break;
                            case PowerPoint.PpPlaceholderType.ppPlaceholderFooter: texts++; break;
                            case PowerPoint.PpPlaceholderType.ppPlaceholderDate: dates++; break;
                            default:
                                // 塗りが「スライドの背景」の図形は、背景を消すと塗りも消える。直接の PDF では背景の絵が残ってしまう
                                if (HasBackgroundFill(sh)) return "塗りが「スライドの背景」の図形がある: " + PdfToEps.ShapeLabel(sh.Name, "");
                                break;
                        }
                    }
                    finally { Release(sh); }
                }
            }
            finally { Release(shapes); }

            // コピーから作るときは HeadersFooters で消す。それで消えるものと、ここで数えたものが違うなら、任せない
            if (numbers + texts + dates > 0)
            {
                PowerPoint.HeadersFooters hf = s.HeadersFooters;
                try { if (numbers != Shown(hf, 0) || texts != Shown(hf, 1) || dates != Shown(hf, 2)) return "番号・フッター・日付の数がわからない"; }
                finally { Release(hf); }
            }
            footers = numbers + texts + dates;
            return "";
        }
        static int Shown(PowerPoint.HeadersFooters hf, int which)
        {
            PowerPoint.HeaderFooter f = null;
            try
            {
                f = which == 0 ? hf.SlideNumber : which == 1 ? hf.Footer : hf.DateAndTime;
                return f.Visible == Office.MsoTriState.msoTrue ? 1 : 0;
            }
            catch (COMException) { return 0; } // レイアウトにその場所がない
            finally { Release(f); }
        }

        /// <summary>
        /// マスターかレイアウトの、スライドに出る図形の名前（なければ null）。プレースホルダーは、スライドには出ない。
        /// 受け取った shapes は、ここで手放す。
        /// </summary>
        static string FirstVisibleArt(PowerPoint.Shapes shapes)
        {
            try
            {
                int n = shapes.Count;
                for (int i = 1; i <= n; i++)
                {
                    PowerPoint.Shape sh = shapes[i];
                    try
                    {
                        if (sh.Type != Office.MsoShapeType.msoPlaceholder && sh.Visible != Office.MsoTriState.msoFalse) return sh.Name ?? "";
                    }
                    finally { Release(sh); }
                }
                return null;
            }
            finally { Release(shapes); }
        }

        /// <summary>スライド番号・フッター・日付のプレースホルダーなら、その種類。違えば ppPlaceholderMixed。</summary>
        static PowerPoint.PpPlaceholderType FooterType(PowerPoint.Shape sh)
        {
            if (sh.Type != Office.MsoShapeType.msoPlaceholder) return PowerPoint.PpPlaceholderType.ppPlaceholderMixed;
            PowerPoint.PpPlaceholderType p = sh.PlaceholderFormat.Type;
            return p == PowerPoint.PpPlaceholderType.ppPlaceholderSlideNumber || p == PowerPoint.PpPlaceholderType.ppPlaceholderFooter || p == PowerPoint.PpPlaceholderType.ppPlaceholderDate
                ? p : PowerPoint.PpPlaceholderType.ppPlaceholderMixed;
        }

        static bool HasBackgroundFill(PowerPoint.Shape sh)
        {
            if (sh.Type != Office.MsoShapeType.msoGroup) return sh.Fill.Type == Office.MsoFillType.msoFillBackground;
            PowerPoint.GroupShapes items = sh.GroupItems; // 入れ子のグループの中身も、ここに並ぶ
            try
            {
                int c = items.Count;
                for (int i = 1; i <= c; i++)
                {
                    PowerPoint.Shape child = items[i];
                    try { if (child.Fill.Type == Office.MsoFillType.msoFillBackground) return true; }
                    finally { Release(child); }
                }
                return false;
            }
            finally { Release(items); }
        }

        // ===== コピーから作る方法 =====

        /// <summary>hint は、保護のせいでコピーを使えないときに、誤りの文に添える案内（なければ空）。</summary>
        static void ExportFromCopy(PowerPoint.Application app, SlideTarget t, string pdfPath, string workDir, ShapeScan scan, string hint)
        {
            string copyPath = Path.Combine(workDir, "copy.pptx");
            PowerPoint.PpAlertLevel oldAlerts = PowerPoint.PpAlertLevel.ppAlertsAll;
            Office.MsoAutomationSecurity oldSec = Office.MsoAutomationSecurity.msoAutomationSecurityByUI;
            bool alertsSaved = false, secSaved = false;
            PowerPoint.Presentation copy = null;
            Stopwatch sw = Stopwatch.StartNew();
            long tCopy = 0, tOpen = 0, tDelete = 0, tEdit = 0, tScan = 0, tPdf = 0;
            try
            {
                try { oldAlerts = app.DisplayAlerts; alertsSaved = true; app.DisplayAlerts = PowerPoint.PpAlertLevel.ppAlertsNone; } catch (Exception) { }
                try { oldSec = app.AutomationSecurity; secSaved = true; app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable; } catch (Exception) { }

                try
                {
                    t.Presentation.SaveCopyAs(copyPath, PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation,
                        Office.MsoTriState.msoTriStateMixed /* 書体の埋め込みは、もとのまま。msoFalse だと外れて、この PC にない書体が替わる */);
                }
                catch (COMException ex)
                {
                    throw new ExportException("スライドのコピーを作れませんでした。保護（パスワードやアクセス制限）がかかっていると、こうなります。\n" + ex.Message + hint, ex);
                }
                if (!File.Exists(copyPath)) throw new ExportException("スライドのコピーを作れませんでした。");
                // パスワードはコピーにも付く。そのまま開くと、PowerPoint がパスワードを聞く画面を出して、そこで止まる
                // （警告を出さない設定にしても、読み取り専用で開いても出る。2026-12-22 に確かめた）
                string password = PasswordOf(copyPath);
                if (password.Length > 0)
                    throw new ExportException("このスライドを書き出すには、プレゼンテーションのコピーを作って開く必要がありますが、" + password + "が付いているので、コピーを開けません。\n"
                        + "パスワードや制限を外してから、書き出してください（書き出したあとで付け直せます）。" + hint);

                tCopy = sw.ElapsedMilliseconds; sw.Restart();
                copy = app.Presentations.Open(copyPath, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse, Office.MsoTriState.msoFalse);
                tOpen = sw.ElapsedMilliseconds; sw.Restart();

                int number = t.Slide.SlideNumber;
                PowerPoint.Slide target = null;
                try { target = copy.Slides.FindBySlideID(t.SlideId); } catch (Exception) { }
                if (target == null && t.SlideIndex >= 1 && t.SlideIndex <= copy.Slides.Count) target = copy.Slides[t.SlideIndex];
                if (target == null) throw new ExportException("コピーの中でスライドが見つかりませんでした。");
                int keepId = target.SlideID;

                DeleteOthers(copy, keepId);
                tDelete = sw.ElapsedMilliseconds; sw.Restart();
                target = copy.Slides[1];
                // ほかのスライドを消すと番号が 1 になるので、図の中に入れたスライド番号の文字が、元と同じ番号になるようにする
                try { if (copy.PageSetup.FirstSlideNumber != number) copy.PageSetup.FirstSlideNumber = number; }
                catch (Exception ex) { Log.Write("スライド番号を合わせられませんでした: " + ex.Message); }

                // 非表示のスライドでも書き出す
                try { target.SlideShowTransition.Hidden = Office.MsoTriState.msoFalse; } catch (Exception) { }
                ClearBackground(target);
                // マスターに置いた図形（ロゴなど）と、スライド番号・フッター・日付は図に入れない
                try { target.DisplayMasterShapes = Office.MsoTriState.msoFalse; } catch (Exception ex) { Log.Write("マスターの図形を隠せませんでした: " + ex.Message); }
                HideHeadersFooters(target);
                tEdit = sw.ElapsedMilliseconds; sw.Restart();
                if (scan != null)
                {
                    // 直接の方法で使った時間も、上限に数える。時間が足りなければ、直接の方法で調べた結果を使う
                    ShapeScan now = new ShapeScan();
                    now.Owner = copy;
                    if (scan.Earlier != null) now.SpentMs = scan.Earlier.SpentMs;
                    try { if (scan.Earlier == null || !scan.Earlier.Stopped) ScanShapes(target.Shapes, now, false); }
                    catch (Exception ex) { Log.Write("画像になる図形を調べられませんでした: " + ex.Message); }
                    scan.Take(scan.Earlier != null && (scan.Earlier.Stopped || now.Stopped) ? scan.Earlier : now);
                }

                tScan = sw.ElapsedMilliseconds; sw.Restart();
                copy.SaveCopyAs(pdfPath, PowerPoint.PpSaveAsFileType.ppSaveAsPDF, Office.MsoTriState.msoFalse);
                tPdf = sw.ElapsedMilliseconds;
                Log.Write("時間（PowerPoint）: コピー " + tCopy + " ms、開く " + tOpen + " ms、ほかのスライドを消す " + tDelete + " ms、背景など " + tEdit + " ms、図形を調べる " + tScan + " ms、PDF " + tPdf + " ms");
                if (!File.Exists(pdfPath) || new FileInfo(pdfPath).Length == 0)
                    throw new ExportException("PowerPoint が PDF を書き出せませんでした。");
                Release(target);
            }
            finally
            {
                if (copy != null)
                {
                    try { copy.Saved = Office.MsoTriState.msoTrue; } catch (Exception) { }
                    try { copy.Close(); } catch (Exception ex) { Log.Write("コピーを閉じられませんでした: " + ex.Message); }
                    Release(copy);
                }
                if (alertsSaved) { try { app.DisplayAlerts = oldAlerts; } catch (Exception) { } }
                if (secSaved) { try { app.AutomationSecurity = oldSec; } catch (Exception) { } }
            }
        }

        /// <summary>
        /// 開くときに聞かれるパスワードの種類（なければ空）。プロパティの Password と WritePassword は、付いていなくても
        /// 伏せ字の並びを返すので見分けられない。だから、コピーのファイルの形で見る。
        /// </summary>
        static string PasswordOf(string path)
        {
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    // ふつうの .pptx は ZIP。開くときのパスワードやアクセス制限があると、別の入れ物（複合ファイル）になる
                    if (fs.ReadByte() == 0xD0 && fs.ReadByte() == 0xCF) return "開くときのパスワード（またはアクセス制限）";
                    fs.Position = 0;
                    using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
                    {
                        ZipArchiveEntry e = zip.GetEntry("ppt/presentation.xml");
                        if (e == null) return "";
                        using (StreamReader r = new StreamReader(e.Open()))
                            return FileUtil.Contains(r, "<p:modifyVerifier") ? "書き込みのパスワード" : "";
                    }
                }
            }
            catch (Exception ex) { Log.Write("パスワードの有無を調べられませんでした: " + ex.Message); return ""; }
        }

        /// <summary>keepId 以外のスライドを消す。まとめて消すほうが、1 枚ずつ消すより速い。</summary>
        static void DeleteOthers(PowerPoint.Presentation p, int keepId)
        {
            PowerPoint.Slides slides = p.Slides;
            int n = slides.Count;
            if (n > 1)
            {
                try
                {
                    int keep = slides.FindBySlideID(keepId).SlideIndex;
                    List<int> others = new List<int>();
                    for (int i = 1; i <= n; i++) if (i != keep) others.Add(i);
                    slides.Range(others.ToArray()).Delete();
                }
                catch (Exception ex) { Log.Write("まとめて消せなかったので、1 枚ずつ消す: " + ex.Message); }
            }
            // 残っていれば 1 枚ずつ（後ろから）
            for (int i = slides.Count; i >= 1 && slides.Count > 1; i--)
            {
                PowerPoint.Slide s = slides[i];
                if (s.SlideID != keepId) s.Delete();
                Release(s);
            }
            if (slides.Count != 1 || slides[1].SlideID != keepId) throw new ExportException("コピーの中で、書き出すスライドだけを残せませんでした。");
            Release(slides);
        }

        /// <summary>
        /// 背景を消す（透明にする）。白い背景が「描いたもの」として EPS に入るのを防ぐ。
        /// 「マスターに従わない」にしてから「背景を表示しない」にすると消える。ただし、もとから自分の背景を
        /// 持つスライドでは「表示しない」が効かないので、いったん「マスターに従う」に戻してから行う
        /// （単色・グラデーション・画像・マスターの色で確かめた。2026-12-07）。
        /// </summary>
        static void ClearBackground(PowerPoint.Slide s)
        {
            try { s.FollowMasterBackground = Office.MsoTriState.msoTrue; } catch (Exception ex) { Log.Write("背景（マスターに従う）: " + ex.Message); }
            s.FollowMasterBackground = Office.MsoTriState.msoFalse;
            s.Background.Fill.Visible = Office.MsoTriState.msoFalse;
        }

        static void HideHeadersFooters(PowerPoint.Slide s)
        {
            PowerPoint.HeadersFooters hf = null;
            try { hf = s.HeadersFooters; } catch (Exception) { return; }
            try { if (hf.SlideNumber.Visible == Office.MsoTriState.msoTrue) hf.SlideNumber.Visible = Office.MsoTriState.msoFalse; } catch (Exception) { }
            try { if (hf.Footer.Visible == Office.MsoTriState.msoTrue) hf.Footer.Visible = Office.MsoTriState.msoFalse; } catch (Exception) { }
            try { if (hf.DateAndTime.Visible == Office.MsoTriState.msoTrue) hf.DateAndTime.Visible = Office.MsoTriState.msoFalse; } catch (Exception) { }
        }

        /// <summary>
        /// EPS で画像になる図形を、利用者に伝えるために集める（PDF の中身からは、どの図形のせいかがわからないため）。
        /// Effects：透明度・影・光彩・ぼかし・反射。EPS（PostScript）は透明度を表せないので、
        ///          これがあると Ghostscript がページ全体を 1 枚の画像にする。
        /// Images ：写真、グラデーション、図やテクスチャの塗り。その部分だけが画像になる
        ///          （グラデーションは PowerPoint が PDF にするときに画像にする）。
        /// Weights：太さを変えられる書体を使っていて、PowerPoint が画面と違う太さで PDF に入れるもの（FontCheck.WeightIsLost）。
        /// Missing：この PC に見つからない書体を使っていて、PowerPoint が別の書体で描くもの（FontCheck.IsInstalled）。
        /// </summary>
        public sealed class ShapeScan
        {
            public readonly List<string> Effects = new List<string>();
            public readonly List<string> Images = new List<string>();
            public readonly List<string> Weights = new List<string>();
            public readonly List<string> Missing = new List<string>();
            internal readonly Dictionary<string, bool> WeightLost = new Dictionary<string, bool>(), Restricted = new Dictionary<string, bool>(), Absent = new Dictionary<string, bool>(); // 書体ごとの答え
            /// <summary>時間の上限（ScanLimitMs）で、途中でやめたか。</summary>
            public bool Stopped;
            internal long SpentMs; // 調べるのにかかった時間
            internal ShapeScan Earlier; // 直接の方法で調べた結果
            internal int Cells, TextRuns; // 調べた表の升目の数と、文字の並びの数
            internal PowerPoint.Presentation Owner; // 調べている図形のプレゼンテーション（埋め込まれた書体を見るため）
            internal List<string> Embedded; // その中に埋め込まれた書体の名前（まだ調べていなければ null）
            public int Count { get { return Effects.Count + Images.Count; } }
            internal void Take(ShapeScan o)
            {
                Effects.AddRange(o.Effects); Images.AddRange(o.Images); Weights.AddRange(o.Weights); Missing.AddRange(o.Missing);
                Stopped = o.Stopped;
            }
        }

        /// <summary>
        /// 図形を調べる時間の、1 回の書き出しでの上限（ms）。大きな表や、図形のとても多いスライドで、書き出しを待たせないため。
        /// 調べた結果は注意の文にしか使わないので、途中でやめても、できる EPS は変わらない。
        /// </summary>
        internal static int ScanLimitMs = 1500;

        /// <summary>1 つの図形（表なら 1 つの升目）で見つかったこと。</summary>
        sealed class Found
        {
            public readonly List<string> Effects = new List<string>(), Images = new List<string>(), Weights = new List<string>(), Restricted = new List<string>(), Missing = new List<string>();
            public void Merge(Found o)
            {
                foreach (string s in o.Effects) Add(Effects, s);
                foreach (string s in o.Images) Add(Images, s);
                foreach (string s in o.Weights) Add(Weights, s);
                foreach (string s in o.Restricted) Add(Restricted, s);
                foreach (string s in o.Missing) Add(Missing, s);
            }
        }

        static void Add(List<string> list, string s) { if (s.Length > 0 && !list.Contains(s)) list.Add(s); }

        /// <summary>調べる 1 つ分：図形、SmartArt の中の図形、表の升目。</summary>
        sealed class Part
        {
            public PowerPoint.Shape Sh;
            public readonly Found F = new Found();
            public bool HasText, HasChart;
        }

        /// <summary>名前を付けて伝える 1 つ分（表や SmartArt は、中身をまとめて 1 つ）。Top は、スライドの何番目の図形の中か。</summary>
        sealed class Unit
        {
            public string Name = "";
            public int Top;
            public readonly List<Part> Parts = new List<Part>();
        }

        /// <summary>1 回の走査の途中の状態。</summary>
        sealed class Walk
        {
            public ShapeScan Scan;
            public int Top;
            public readonly List<Unit> Units = new List<Unit>();
            public readonly Stopwatch Clock = Stopwatch.StartNew();
            public bool TimeUp()
            {
                if (!Scan.Stopped && Scan.SpentMs + Clock.ElapsedMilliseconds >= ScanLimitMs) Scan.Stopped = true;
                return Scan.Stopped;
            }
        }

        /// <summary>
        /// skipFooters は、消さずに残っているスライド番号・フッター・日付（図に入らない）を飛ばすか。
        /// PowerPoint への問い合わせは 1 回ずつに時間がかかるので、同じものを取り直さず、文字のない図形や升目では文字のことを聞かない。
        /// 時間の上限で途中でやめても大事な注意が残るように、図全体を画像にする効果を、すべての図形について先に調べ、書体はそのあとにする。
        /// </summary>
        static void ScanShapes(PowerPoint.Shapes shapes, ShapeScan scan, bool skipFooters)
        {
            Walk w = new Walk();
            w.Scan = scan;
            int n = shapes.Count, looked = 0, fonts = 0;
            try
            {
                try
                {
                    int hits = 0, counted = 0; // 伝えることのある図形が 100 個になったら、それより後ろは調べない
                    for (int i = 1; i <= n && hits < 100 && !w.TimeUp(); i++)
                    {
                        w.Top = i;
                        PowerPoint.Shape sh = shapes[i];
                        if (!skipFooters || FooterType(sh) == PowerPoint.PpPlaceholderType.ppPlaceholderMixed) LookShape(sh, w, 0);
                        else Release(sh);
                        if (!scan.Stopped) looked++;
                        for (; counted < w.Units.Count; counted++)
                        {
                            if (w.Units[counted].Parts.Exists(p => p.F.Effects.Count > 0)) hits++;
                            if (w.Units[counted].Parts.Exists(p => p.F.Images.Count > 0)) hits++;
                        }
                    }
                }
                catch (Exception ex) { Log.Write("画像になる図形を調べられませんでした: " + ex.Message); }

                foreach (Unit u in w.Units)
                {
                    foreach (Part p in u.Parts)
                    {
                        if (w.TimeUp()) break;
                        if (!p.HasText && !p.HasChart) continue;
                        try
                        {
                            if (p.HasText) ScanFonts(p.Sh, w, p.F);
                            if (p.HasChart) ScanChartFonts(p.Sh.Chart, w, p.F);
                        }
                        catch (Exception ex) { Log.Write("書体を調べられませんでした: " + ex.Message); }
                    }
                    if (scan.Stopped) break;
                    fonts++;
                }

                int top = 0;
                foreach (Unit u in w.Units)
                {
                    if (u.Top != top && scan.Count >= 100) break;
                    top = u.Top;
                    Found f = new Found();
                    foreach (Part p in u.Parts) f.Merge(p.F);
                    if (f.Restricted.Count > 0) f.Images.Add("埋め込みが許されていない書体 " + string.Join("・", f.Restricted.ToArray()));
                    Report(scan.Effects, u.Name, f.Effects);
                    Report(scan.Images, u.Name, f.Images);
                    Report(scan.Weights, u.Name, f.Weights);
                    Report(scan.Missing, u.Name, f.Missing);
                }
            }
            finally
            {
                foreach (Unit u in w.Units) foreach (Part p in u.Parts) Release(p.Sh);
                scan.SpentMs += w.Clock.ElapsedMilliseconds;
            }
            if (scan.Stopped)
                Log.Write("図形を調べるのを途中でやめた（" + scan.SpentMs + " ms、上限 " + ScanLimitMs + " ms）: 効果はスライドの図形 " + n + " 個中 " + looked
                    + " 個、書体は（グループの中も数えて）" + w.Units.Count + " 個中 " + fonts + " 個まで、表の升目は " + scan.Cells + " 個");
        }

        /// <summary>図形の効果と画像になるものを調べて、w に足す。sh は、w に入れたら ScanShapes の終わりに、入れなければここで手放す。</summary>
        static void LookShape(PowerPoint.Shape sh, Walk w, int depth)
        {
            // 隠した図形は、図に入らない
            try { if (sh.Visible == Office.MsoTriState.msoFalse) { Release(sh); return; } } catch (Exception) { }
            Office.MsoShapeType type = Office.MsoShapeType.msoShapeTypeMixed;
            try { type = sh.Type; } catch (Exception) { }
            if (type == Office.MsoShapeType.msoGroup && depth < 8)
            {
                try { ForEachItem(sh, w, child => LookShape(child, w, depth + 1)); }
                finally { Release(sh); }
                return;
            }
            Unit u = new Unit();
            u.Top = w.Top;
            Part whole = new Part();
            whole.Sh = sh;
            u.Parts.Add(whole);
            w.Units.Add(u);
            try { u.Name = sh.Name; } catch (Exception) { }

            // ふつうの図形は、表・グラフ・SmartArt ではない
            bool plain = type == Office.MsoShapeType.msoAutoShape || type == Office.MsoShapeType.msoTextBox || type == Office.MsoShapeType.msoFreeform
                || type == Office.MsoShapeType.msoLine || type == Office.MsoShapeType.msoPicture;
            if (!plain)
            {
                try { if (sh.HasTable == Office.MsoTriState.msoTrue) { LookTable(sh, u, w); return; } }
                catch (Exception ex) { Log.Write("表を調べられませんでした: " + ex.Message); }
            }
            LookOne(whole, type, true);
            if (plain) return;
            try { whole.HasChart = sh.HasChart == Office.MsoTriState.msoTrue; } catch (Exception) { }
            bool smartArt = false;
            try { smartArt = sh.HasSmartArt == Office.MsoTriState.msoTrue; } catch (Exception) { }
            // SmartArt の中の図形には名前がないので、SmartArt の名前で伝える
            if (smartArt)
                ForEachItem(sh, w, child =>
                {
                    Part p = new Part();
                    p.Sh = child;
                    u.Parts.Add(p);
                    LookOne(p, Office.MsoShapeType.msoShapeTypeMixed, true);
                });
        }

        static void LookTable(PowerPoint.Shape sh, Unit u, Walk w)
        {
            PowerPoint.Table table = sh.Table;
            try
            {
                int rows = table.Rows.Count, cols = table.Columns.Count;
                for (int r = 1; r <= rows; r++)
                    for (int c = 1; c <= cols && w.Scan.Cells < MaxTextRuns && !w.TimeUp(); c++, w.Scan.Cells++)
                    {
                        PowerPoint.Cell cell = table.Cell(r, c);
                        Part p = new Part();
                        try { p.Sh = cell.Shape; }
                        finally { Release(cell); }
                        LookOne(p, Office.MsoShapeType.msoShapeTypeMixed, false);
                        // 何もない升目は、覚えておかない
                        if (p.HasText || p.F.Effects.Count > 0 || p.F.Images.Count > 0) u.Parts.Add(p);
                        else Release(p.Sh);
                    }
            }
            finally { Release(table); }
        }

        static void Report(List<string> to, string name, List<string> reasons)
        {
            if (reasons.Count > 0) to.Add(PdfToEps.ShapeLabel(name, string.Join("・", reasons.ToArray())));
        }

        /// <summary>グループ（入れ子の中身も）と SmartArt の、中の図形を順に渡す。手放すのは、受け取った側。</summary>
        static void ForEachItem(PowerPoint.Shape sh, Walk w, Action<PowerPoint.Shape> f)
        {
            PowerPoint.GroupShapes items = null;
            try { items = sh.GroupItems; } catch (Exception) { }
            if (items == null) return;
            try
            {
                int c = items.Count;
                for (int i = 1; i <= c && !w.TimeUp(); i++) f(items[i]);
            }
            finally { Release(items); }
        }

        /// <summary>1 つの図形か升目の、効果と画像になるものを調べる。outside は、線や影など、升目にないものも見るか。</summary>
        static void LookOne(Part p, Office.MsoShapeType type, bool outside)
        {
            string image = type == Office.MsoShapeType.msoPicture || type == Office.MsoShapeType.msoLinkedPicture ? "写真・画像" : "";
            PowerPoint.FillFormat fill = null;
            try
            {
                fill = p.Sh.Fill;
                if (fill.Visible == Office.MsoTriState.msoTrue)
                {
                    try { if (fill.Transparency > 0.001f) Add(p.F.Effects, "透明度"); } catch (Exception) { }
                    if (image.Length == 0)
                    {
                        Office.MsoFillType ft = fill.Type;
                        if (ft == Office.MsoFillType.msoFillGradient) image = "グラデーション";
                        else if (ft == Office.MsoFillType.msoFillPicture || ft == Office.MsoFillType.msoFillTextured) image = "図の塗り";
                    }
                }
            }
            catch (Exception) { }
            finally { Release(fill); }
            if (outside) ShapeEffect(p.Sh, p.F);
            LookText(p, ref image);
            Add(p.F.Images, image);
        }

        /// <summary>1 枚で調べる文字の並びの数の上限（文字の飾りがとても細かいスライドで、書き出しを待たせないため）。</summary>
        const int MaxTextRuns = 500;

        static void ScanFonts(PowerPoint.Shape sh, Walk w, Found found)
        {
            PowerPoint.TextFrame frame = null;
            PowerPoint.TextRange all = null;
            PowerPoint.Font f = null;
            try
            {
                frame = sh.TextFrame;
                all = frame.TextRange;
                f = all.Font;
                // 書式がどこも同じなら、1 回で済む。違う書体が混ざっていると名前が空に、太字が混ざっていると msoTriStateMixed になる
                string text = all.Text, latin = f.Name, asian = f.NameFarEast;
                Office.MsoTriState bold = f.Bold;
                if (!string.IsNullOrEmpty(latin) && !string.IsNullOrEmpty(asian) && (bold == Office.MsoTriState.msoTrue || bold == Office.MsoTriState.msoFalse))
                {
                    CheckRun(text, latin, asian, bold, w.Scan, found);
                    w.Scan.TextRuns++;
                    return;
                }
                PowerPoint.TextRange runs = all.Runs(-1, -1);
                int n = runs.Count;
                Release(runs);
                for (int i = 1; i <= n && w.Scan.TextRuns < MaxTextRuns && !w.TimeUp(); i++, w.Scan.TextRuns++)
                {
                    PowerPoint.TextRange run = all.Runs(i, 1);
                    PowerPoint.Font rf = run.Font;
                    CheckRun(run.Text, rf.Name, rf.NameFarEast, rf.Bold, w.Scan, found);
                    Release(rf); Release(run);
                }
            }
            finally { Release(f); Release(all); Release(frame); }
        }

        static void CheckRun(string text, string latinFace, string asianFace, Office.MsoTriState bold, ShapeScan scan, Found found)
        {
            bool latin = false, asian = false;
            foreach (char c in text ?? "")
            {
                if (char.IsWhiteSpace(c)) continue;
                if (c >= 0x2E80) asian = true; else if (c > ' ') latin = true;
                // 自分で作った字などの領域（U+F000 からは記号の書体が使う）。ふつうは、小さな画像になって PDF に入る
                if (c >= 0xE000 && c < 0xF000) Add(found.Images, "外字");
            }
            if (latin) CheckFont(latinFace, bold == Office.MsoTriState.msoTrue, scan, found);
            if (asian) CheckFont(asianFace, bold == Office.MsoTriState.msoTrue, scan, found);
        }

        /// <summary>グラフの、題・凡例・軸・ラベルの書体。グラフにない部分は、聞くと例外になるので、1 つずつ受け止める。</summary>
        static void ScanChartFonts(PowerPoint.Chart chart, Walk w, Found found)
        {
            ShapeScan scan = w.Scan;
            ChartFont(() => chart.ChartArea.Format, scan, found);
            ChartFont(() => chart.HasTitle ? chart.ChartTitle.Format : null, scan, found);
            ChartFont(() => chart.HasLegend ? chart.Legend.Format : null, scan, found);
            foreach (PowerPoint.XlAxisType type in new[] { PowerPoint.XlAxisType.xlCategory, PowerPoint.XlAxisType.xlValue })
                foreach (PowerPoint.XlAxisGroup group in new[] { PowerPoint.XlAxisGroup.xlPrimary, PowerPoint.XlAxisGroup.xlSecondary })
                {
                    PowerPoint.Axis axis = null;
                    try { axis = chart.Axes(type, group) as PowerPoint.Axis; } catch (Exception) { }
                    if (axis == null) continue;
                    // 目盛りの文字は、書体の名前を 1 つしか教えてくれない
                    try { CheckFont(axis.TickLabels.Font.Name as string, axis.TickLabels.Font.Bold as bool? == true, scan, found); } catch (Exception) { }
                    ChartFont(() => axis.HasTitle ? axis.AxisTitle.Format : null, scan, found);
                    Release(axis);
                }
            int n = 0;
            try { n = ((PowerPoint.SeriesCollection)chart.SeriesCollection(Type.Missing)).Count; } catch (Exception) { }
            for (int i = 1; i <= n && scan.TextRuns < MaxTextRuns && !w.TimeUp(); i++, scan.TextRuns++)
            {
                PowerPoint.Series series = null;
                try { series = chart.SeriesCollection(i) as PowerPoint.Series; } catch (Exception) { }
                if (series == null) continue;
                ChartFont(() => series.HasDataLabels ? ((PowerPoint.DataLabels)series.DataLabels(Type.Missing)).Format : null, scan, found);
                Release(series);
            }
            Release(chart);
        }

        static void ChartFont(Func<PowerPoint.ChartFormat> get, ShapeScan scan, Found found)
        {
            try
            {
                PowerPoint.ChartFormat format = get();
                if (format == null) return;
                Office.Font2 f = format.TextFrame2.TextRange.Font; // 名前が空なら、グラフ全体の書体に従う
                bool bold = f.Bold == Office.MsoTriState.msoTrue;
                CheckFont(f.Name, bold, scan, found);
                CheckFont(f.NameFarEast, bold, scan, found);
            }
            catch (Exception) { }
        }

        static void CheckFont(string face, bool bold, ShapeScan scan, Found found)
        {
            if (string.IsNullOrEmpty(face)) return;
            bool yes;
            if (!scan.Absent.TryGetValue(face, out yes)) scan.Absent[face] = yes = !FontCheck.IsInstalled(face) && !IsEmbedded(scan, face);
            if (yes) { Add(found.Missing, face); return; }
            string key = face + (bold ? "|b" : "|");
            if (!scan.WeightLost.TryGetValue(key, out yes)) scan.WeightLost[key] = yes = FontCheck.WeightIsLost(face, bold);
            if (yes) Add(found.Weights, face);
            if (!scan.Restricted.TryGetValue(face, out yes)) scan.Restricted[face] = yes = FontCheck.IsRestricted(face);
            if (yes) Add(found.Restricted, face);
        }

        /// <summary>
        /// プレゼンテーションに埋め込まれた書体か（この PC になくても、PowerPoint はそれで描ける）。わからないときは「はい」にして、注意を出さない。
        /// PowerPoint の答え（Embedded）は、埋め込まれていても「いいえ」のことがあるので（2026-12-26 に確かめた）、ファイルの中も見る。
        /// </summary>
        static bool IsEmbedded(ShapeScan scan, string face)
        {
            if (scan.Owner == null) return false;
            try
            {
                if (scan.Embedded == null)
                {
                    scan.Embedded = new List<string>();
                    string path = scan.Owner.FullName;
                    if (File.Exists(path))
                        using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                            if (fs.ReadByte() == 'P') // ふつうの .pptx（ZIP）だけ
                            {
                                fs.Position = 0;
                                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
                                {
                                    ZipArchiveEntry e = zip.GetEntry("ppt/presentation.xml");
                                    if (e != null) using (StreamReader r = new StreamReader(e.Open())) scan.Embedded.AddRange(FontCheck.EmbeddedFonts(r.ReadToEnd()));
                                }
                            }
                }
                foreach (string s in scan.Embedded) if (string.Equals(s, face, StringComparison.OrdinalIgnoreCase)) return true;

                PowerPoint.Fonts fonts = scan.Owner.Fonts;
                int n = fonts.Count;
                for (int i = 1; i <= n; i++)
                {
                    PowerPoint.Font f = fonts[i];
                    try { if (string.Equals(f.Name, face, StringComparison.OrdinalIgnoreCase)) return f.Embedded == Office.MsoTriState.msoTrue; }
                    finally { Release(f); }
                }
                return false;
            }
            catch (Exception ex) { Log.Write("埋め込まれた書体を調べられませんでした: " + ex.Message); return true; }
        }

        static void ShapeEffect(PowerPoint.Shape sh, Found found)
        {
            List<string> r = found.Effects;
            PowerPoint.LineFormat line = null;
            try
            {
                line = sh.Line;
                if (line.Visible == Office.MsoTriState.msoTrue) { float t = line.Transparency; if (t > 0.001f && t <= 1f) Add(r, "透明度"); }
            }
            catch (Exception) { }
            finally { Release(line); }
            try { if (sh.Shadow.Visible == Office.MsoTriState.msoTrue) Add(r, "影"); } catch (Exception) { }
            try { if (sh.Glow.Radius > 0.001f) Add(r, "光彩"); } catch (Exception) { }
            try { if (sh.SoftEdge.Radius > 0.001f) Add(r, "ぼかし"); } catch (Exception) { }
            try { if ((int)sh.Reflection.Type > 0) Add(r, "反射"); } catch (Exception) { }
            try { if (sh.ThreeD.Visible == Office.MsoTriState.msoTrue) Add(r, "立体"); } catch (Exception) { }
        }

        /// <summary>
        /// 文字の効果と、画像になる塗り。文字があるかどうかは p.HasText に残す。image は、画像になる理由（もう決まっていれば、そのまま）。
        /// 文字の全体に 1 回で聞き、一部の文字だけ書式が違っていてわからないときだけ、書式の切れ目ごとに聞き直す。
        /// </summary>
        static void LookText(Part p, ref string image)
        {
            PowerPoint.TextFrame2 frame = null;
            Office.TextRange2 all = null;
            Office.Font2 font = null;
            try
            {
                if (p.Sh.HasTextFrame != Office.MsoTriState.msoTrue) return;
                frame = p.Sh.TextFrame2;
                if (frame.HasText != Office.MsoTriState.msoTrue) return;
                p.HasText = true;
                all = frame.TextRange;
                font = all.Font;
                bool fill = image.Length == 0;
                // どれも、当たれば 1、当たらなければ 0、わからなければ -1
                int effect = HasEffect(font), gradient = 0, picture = 0;
                if (fill) TextFill(font, ref gradient, ref picture);
                if (effect < 0 || gradient < 0 || picture < 0)
                {
                    Office.TextRange2 runs = all.get_Runs(-1, -1);
                    int n = Math.Min(runs.Count, MaxTextRuns);
                    Release(runs);
                    for (int i = 1; i <= n && (effect < 0 || gradient < 0); i++)
                    {
                        Office.TextRange2 run = all.get_Runs(i, 1);
                        Office.Font2 rf = null;
                        try
                        {
                            rf = run.Font;
                            if (effect < 0 && HasEffect(rf) > 0) effect = 1;
                            if (gradient < 0 || picture < 0)
                            {
                                int g = 0, t = 0;
                                TextFill(rf, ref g, ref t);
                                if (g > 0) gradient = 1;
                                if (t > 0) picture = 1;
                            }
                        }
                        finally { Release(rf); Release(run); }
                    }
                }
                if (effect > 0) Add(p.F.Effects, "文字の効果");
                if (gradient > 0) image = "文字のグラデーション";
                else if (picture > 0) image = "文字の図の塗り";
                if (frame.ThreeD.Visible == Office.MsoTriState.msoTrue) Add(p.F.Effects, "文字の立体");
            }
            catch (Exception) { }
            finally { Release(font); Release(all); Release(frame); }
        }

        static int HasEffect(Office.Font2 f)
        {
            bool mixed = false;
            // 塗りのない文字（輪郭だけの字）は、透明度が 1 になっている。効果ではない
            try { Office.FillFormat x = f.Fill; if (See(x.Visible, x.Transparency, ref mixed)) return 1; } catch (Exception) { }
            try { Office.LineFormat x = f.Line; if (See(x.Visible, x.Transparency, ref mixed)) return 1; } catch (Exception) { }
            try { if (See(Office.MsoTriState.msoTrue, f.Glow.Radius, ref mixed)) return 1; } catch (Exception) { }
            try { if (See(Office.MsoTriState.msoTrue, (int)f.Reflection.Type, ref mixed)) return 1; } catch (Exception) { }
            try { if (See(f.Shadow.Visible, 1, ref mixed)) return 1; } catch (Exception) { }
            return mixed ? -1 : 0;
        }

        // 一部の文字だけ違うときは、表示が msoTriStateMixed、値が負（-2 か、とても大きな負の数）になる
        static bool See(Office.MsoTriState visible, float value, ref bool mixed)
        {
            if (visible == Office.MsoTriState.msoFalse) return false;
            if (visible == Office.MsoTriState.msoTriStateMixed || value < 0) { mixed = true; return false; }
            return value > 0.001f;
        }

        /// <summary>文字の塗りが、グラデーションか、図・テクスチャか（わからなければ、両方 -1）。</summary>
        static void TextFill(Office.Font2 f, ref int gradient, ref int picture)
        {
            try
            {
                Office.FillFormat x = f.Fill;
                if (x.Visible == Office.MsoTriState.msoFalse) return;
                Office.MsoFillType t = x.Type;
                if (t == Office.MsoFillType.msoFillMixed) gradient = picture = -1;
                else if (t == Office.MsoFillType.msoFillGradient) gradient = 1;
                else if (t == Office.MsoFillType.msoFillPicture || t == Office.MsoFillType.msoFillTextured) picture = 1;
            }
            catch (Exception) { }
        }

        public static void Release(object o)
        {
            try { if (o != null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o); } catch (Exception) { }
        }

        /// <summary>
        /// スライドを EPS にして dest に保存する（ダイアログを出さない。本体と試験の共通部分）。
        /// runner は、Ghostscript の変換（時間がかかる部分）をどう動かすかを決める（null ならそのまま動かす）。
        /// prepared は、先に起動しておいた Ghostscript（PdfToEps.Prepare。null ならその場で起動する）。
        /// PDF を作れずに変換まで進まないことがあるので、片付けるのは呼んだ側。
        /// </summary>
        public static ConvertResult ExportToFile(PowerPoint.Application app, SlideTarget t, string dest, FrameMode mode, double marginMm,
            ConversionRunner runner, PreparedConvert prepared)
        {
            using (TempDir tmp = new TempDir("ppt"))
            {
                string pdf = tmp.File("slide.pdf");
                ShapeScan scan = new ShapeScan();
                ExportSlidePdf(app, t, pdf, tmp.Path, scan);
                if (scan.Effects.Count > 0) Log.Write("効果のある図形: " + string.Join(" ", scan.Effects.ToArray()));
                if (scan.Images.Count > 0) Log.Write("画像になる図形: " + string.Join(" ", scan.Images.ToArray()));
                if (scan.Weights.Count > 0) Log.Write("太さが変わる図形: " + string.Join(" ", scan.Weights.ToArray()));
                if (scan.Missing.Count > 0) Log.Write("この PC にない書体の図形: " + string.Join(" ", scan.Missing.ToArray()));

                ConvertOptions o = new ConvertOptions();
                o.Mode = mode;
                o.MarginMm = marginMm;
                o.SlideWidthPt = t.SlideWidth;
                o.SlideHeightPt = t.SlideHeight;
                o.EffectShapes.AddRange(scan.Effects);
                o.ImageShapes.AddRange(scan.Images);
                o.WeightShapes.AddRange(scan.Weights);
                o.MissingShapes.AddRange(scan.Missing);
                o.ScanStopped = scan.Stopped;
                Func<CancellationToken, ConvertResult> work = ct => PdfToEps.Convert(pdf, o, ct, prepared);
                ConvertResult r = runner != null ? runner(work) : work(CancellationToken.None);
                FileUtil.SaveEps(dest, r.Eps);
                Log.Write("書き出した: " + dest + " 外枠 " + r.FrameInt.ToIntegerString() + " (" + mode + ", 余白 " + marginMm + " mm)");
                return r;
            }
        }
    }

    public delegate ConvertResult ConversionRunner(Func<CancellationToken, ConvertResult> work);
}
