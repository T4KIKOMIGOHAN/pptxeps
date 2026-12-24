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
            string ext = Path.GetExtension(name);
            if (!string.IsNullOrEmpty(ext) && ext.Length <= 5) name = name.Substring(0, name.Length - ext.Length);
            t.PresentationName = name;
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

            // 図形は、コピーから作るときと同じように PDF より先に調べる。調べると文字の配置が計算し直されるらしく、
            // あとにすると、そのスライドの最初の書き出しだけ、文字が 0.1 pt ずれることがある（2026-12-22 に確かめた）
            ShapeScan found = new ShapeScan();
            if (scan != null)
            {
                try { ScanShapes(t.Slide.Shapes, found, true); }
                catch (Exception ex) { Log.Write("画像になる図形を調べられませんでした: " + ex.Message); }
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
            if (scan != null) { scan.Effects.AddRange(found.Effects); scan.Images.AddRange(found.Images); scan.Weights.AddRange(found.Weights); }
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
                    t.Presentation.SaveCopyAs(copyPath, PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, Office.MsoTriState.msoFalse);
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
                    try { ScanShapes(target.Shapes, scan, false); }
                    catch (Exception ex) { Log.Write("画像になる図形を調べられませんでした: " + ex.Message); }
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
        /// </summary>
        public sealed class ShapeScan
        {
            public readonly List<string> Effects = new List<string>();
            public readonly List<string> Images = new List<string>();
            public readonly List<string> Weights = new List<string>();
            internal readonly Dictionary<string, bool> WeightLost = new Dictionary<string, bool>(), Restricted = new Dictionary<string, bool>(); // 書体ごとの答え
            internal int TextRuns; // 調べた文字の並びの数
            public int Count { get { return Effects.Count + Images.Count; } }
        }

        /// <summary>skipFooters は、消さずに残っているスライド番号・フッター・日付（図に入らない）を飛ばすか。</summary>
        static void ScanShapes(PowerPoint.Shapes shapes, ShapeScan scan, bool skipFooters)
        {
            int n = shapes.Count;
            for (int i = 1; i <= n && scan.Count < 100; i++)
            {
                PowerPoint.Shape sh = shapes[i];
                try { if (!skipFooters || FooterType(sh) == PowerPoint.PpPlaceholderType.ppPlaceholderMixed) ScanShape(sh, scan, 0); }
                finally { Release(sh); }
            }
        }

        static void ScanShape(PowerPoint.Shape sh, ShapeScan scan, int depth)
        {
            Office.MsoShapeType type = Office.MsoShapeType.msoShapeTypeMixed;
            try { type = sh.Type; } catch (Exception) { }
            if (type == Office.MsoShapeType.msoGroup && depth < 8)
            {
                PowerPoint.GroupShapes items = null;
                try { items = sh.GroupItems; } catch (Exception) { }
                if (items != null)
                {
                    int c = items.Count;
                    for (int i = 1; i <= c; i++)
                    {
                        PowerPoint.Shape child = items[i];
                        try { ScanShape(child, scan, depth + 1); }
                        finally { Release(child); }
                    }
                    Release(items);
                }
                return;
            }
            string name = "";
            try { name = sh.Name; } catch (Exception) { }
            string effect = EffectReason(sh);
            if (effect.Length > 0) scan.Effects.Add(PdfToEps.ShapeLabel(name, effect));
            string image = ImageReason(sh, type);
            ScanFonts(sh, name, scan, ref image);
            if (image.Length > 0) scan.Images.Add(PdfToEps.ShapeLabel(name, image));
        }

        /// <summary>図形（表なら、すべての升目）の文字の書体を調べる。埋め込めない書体があれば、image に書き足す。</summary>
        static void ScanFonts(PowerPoint.Shape sh, string name, ShapeScan scan, ref string image)
        {
            List<string> weights = new List<string>(), restricted = new List<string>();
            try
            {
                if (sh.HasTable == Office.MsoTriState.msoTrue)
                {
                    PowerPoint.Table table = sh.Table;
                    int rows = table.Rows.Count, cols = table.Columns.Count;
                    for (int r = 1; r <= rows; r++)
                        for (int c = 1; c <= cols && scan.TextRuns < MaxTextRuns; c++) ScanFonts(table.Cell(r, c).Shape, scan, weights, restricted);
                    Release(table);
                }
                else ScanFonts(sh, scan, weights, restricted);
            }
            catch (Exception ex) { Log.Write("書体を調べられませんでした: " + ex.Message); }
            if (weights.Count > 0) scan.Weights.Add(PdfToEps.ShapeLabel(name, string.Join("・", weights.ToArray())));
            if (restricted.Count > 0) image += (image.Length > 0 ? "・" : "") + "埋め込みが許されていない書体 " + string.Join("・", restricted.ToArray());
        }

        /// <summary>1 枚で調べる文字の並びの数の上限（文字の飾りがとても細かいスライドで、書き出しを待たせないため）。</summary>
        const int MaxTextRuns = 500;

        static void ScanFonts(PowerPoint.Shape sh, ShapeScan scan, List<string> weights, List<string> restricted)
        {
            if (sh.HasTextFrame != Office.MsoTriState.msoTrue || sh.TextFrame.HasText != Office.MsoTriState.msoTrue) return;
            PowerPoint.TextRange all = sh.TextFrame.TextRange;
            int n = all.Runs(-1, -1).Count;
            for (int i = 1; i <= n && scan.TextRuns < MaxTextRuns; i++, scan.TextRuns++)
            {
                PowerPoint.TextRange run = all.Runs(i, 1);
                PowerPoint.Font f = run.Font;
                bool latin = false, asian = false;
                foreach (char c in run.Text ?? "") { if (c >= 0x2E80) asian = true; else if (c > ' ') latin = true; }
                bool bold = f.Bold == Office.MsoTriState.msoTrue;
                if (latin) CheckFont(f.Name, bold, scan, weights, restricted);
                if (asian) CheckFont(f.NameFarEast, bold, scan, weights, restricted);
                Release(f); Release(run);
            }
            Release(all);
        }

        static void CheckFont(string face, bool bold, ShapeScan scan, List<string> weights, List<string> restricted)
        {
            if (string.IsNullOrEmpty(face)) return;
            bool yes;
            string key = face + (bold ? "|b" : "|");
            if (!scan.WeightLost.TryGetValue(key, out yes)) scan.WeightLost[key] = yes = FontCheck.WeightIsLost(face, bold);
            if (yes && !weights.Contains(face)) weights.Add(face);
            if (!scan.Restricted.TryGetValue(face, out yes)) scan.Restricted[face] = yes = FontCheck.IsRestricted(face);
            if (yes && !restricted.Contains(face)) restricted.Add(face);
        }

        static string EffectReason(PowerPoint.Shape sh)
        {
            List<string> r = new List<string>();
            try
            {
                if ((sh.Fill.Visible == Office.MsoTriState.msoTrue && sh.Fill.Transparency > 0.001f)
                    || (sh.Line.Visible == Office.MsoTriState.msoTrue && sh.Line.Transparency > 0.001f && sh.Line.Transparency <= 1f))
                    r.Add("透明度");
            }
            catch (Exception) { }
            try { if (sh.Shadow.Visible == Office.MsoTriState.msoTrue) r.Add("影"); } catch (Exception) { }
            try { if (sh.Glow.Radius > 0.001f) r.Add("光彩"); } catch (Exception) { }
            try { if (sh.SoftEdge.Radius > 0.001f) r.Add("ぼかし"); } catch (Exception) { }
            try { if ((int)sh.Reflection.Type > 0) r.Add("反射"); } catch (Exception) { }
            try
            {
                if (sh.HasTextFrame == Office.MsoTriState.msoTrue && sh.TextFrame2.HasText == Office.MsoTriState.msoTrue)
                {
                    Office.Font2 f = sh.TextFrame2.TextRange.Font;
                    bool text = false;
                    try { if (f.Fill.Transparency > 0.001f && f.Fill.Transparency <= 1f) text = true; } catch (Exception) { }
                    try { if (f.Shadow.Visible == Office.MsoTriState.msoTrue) text = true; } catch (Exception) { }
                    try { if (f.Glow.Radius > 0.001f) text = true; } catch (Exception) { }
                    if (text) r.Add("文字の効果");
                }
            }
            catch (Exception) { }
            return string.Join("・", r.ToArray());
        }

        static string ImageReason(PowerPoint.Shape sh, Office.MsoShapeType type)
        {
            if (type == Office.MsoShapeType.msoPicture || type == Office.MsoShapeType.msoLinkedPicture) return "写真・画像";
            try
            {
                if (sh.Fill.Visible == Office.MsoTriState.msoTrue)
                {
                    Office.MsoFillType ft = sh.Fill.Type;
                    if (ft == Office.MsoFillType.msoFillGradient) return "グラデーション";
                    if (ft == Office.MsoFillType.msoFillPicture || ft == Office.MsoFillType.msoFillTextured) return "図の塗り";
                }
            }
            catch (Exception) { }
            try
            {
                if (sh.HasTextFrame == Office.MsoTriState.msoTrue && sh.TextFrame2.HasText == Office.MsoTriState.msoTrue)
                {
                    Office.MsoFillType ft = sh.TextFrame2.TextRange.Font.Fill.Type;
                    if (ft == Office.MsoFillType.msoFillGradient) return "文字のグラデーション";
                    if (ft == Office.MsoFillType.msoFillPicture || ft == Office.MsoFillType.msoFillTextured) return "文字の図の塗り";
                }
            }
            catch (Exception) { }
            return "";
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

                ConvertOptions o = new ConvertOptions();
                o.Mode = mode;
                o.MarginMm = marginMm;
                o.SlideWidthPt = t.SlideWidth;
                o.SlideHeightPt = t.SlideHeight;
                o.EffectShapes.AddRange(scan.Effects);
                o.ImageShapes.AddRange(scan.Images);
                o.WeightShapes.AddRange(scan.Weights);
                Func<CancellationToken, ConvertResult> work = ct => PdfToEps.Convert(pdf, o, ct, prepared);
                ConvertResult r = runner != null ? runner(work) : work(CancellationToken.None);
                FileUtil.WriteAtomically(dest, r.Eps);
                Log.Write("書き出した: " + dest + " 外枠 " + r.FrameInt.ToIntegerString() + " (" + mode + ", 余白 " + marginMm + " mm)");
                return r;
            }
        }
    }

    public delegate ConvertResult ConversionRunner(Func<CancellationToken, ConvertResult> work);
}
