using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using PptxEps.Core;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptxEps.AddIn
{
    /// <summary>
    /// PowerPoint の COM アドインの本体。リボンに「EPS」タブを足す。
    /// Office から呼ばれる入口はすべて try/catch で囲む（例外が漏れると Office がアドインを無効にすることがあるため）。
    /// </summary>
    [ComVisible(true)]
    [Guid(Registered.Clsid)]
    [ProgId(Registered.ProgId)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, Office.IRibbonExtensibility
    {
        PowerPoint.Application app;
        Office.IRibbonUI ribbon;
        bool busy;
        PreparedConvert prepared; // 書き出しのために先に起動してある Ghostscript（書き出していないときは null）
        bool ribbonLoaded;
        Control uiInvoker;
        readonly Dictionary<string, string> lastPathBySlide = new Dictionary<string, string>();
        readonly Dictionary<string, object> pictureCache = new Dictionary<string, object>();

        public Connect()
        {
            Log.Component = "addin";
        }

        // ===== IDTExtensibility2 =====

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                app = (PowerPoint.Application)Application;
                // 試験のときだけ：PowerShell などから COMAddIns("pptxeps.Connect").Object で呼べるようにする
                if (Testing) { try { ((Office.COMAddIn)AddInInst).Object = this; } catch (Exception ex) { Log.Write("Object を設定できませんでした: " + ex.Message); } }
                Log.Write("接続した（版 " + AppInfo.Version + "、方法 " + ConnectMode + "）");
                NoticeUpdate();
            }
            catch (Exception ex) { Log.Error("OnConnection", ex); }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            try
            {
                Log.Write("切断した（" + RemoveMode + "）");
                // 書き出しの途中で PowerPoint が閉じられても、Ghostscript と一時フォルダを残さない
                Ghostscript.KillRunning();
                EndPrepare();
                foreach (object o in pictureCache.Values) SlideExporter.Release(o);
                pictureCache.Clear();
                if (uiInvoker != null) { try { uiInvoker.Dispose(); } catch (Exception) { } uiInvoker = null; }
                app = null;
                ribbon = null;
            }
            catch (Exception) { }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom)
        {
            try { StartUpdater(); }
            catch (Exception ex) { Log.Error("OnStartupComplete", ex); }
        }
        public void OnBeginShutdown(ref Array custom) { }

        // ===== 自動更新 =====

        /// <summary>
        /// 更新の確認を、別のプロセス（窓なし）に任せる。確認するか（設定、1 日 1 回まで）は、そちらが決める。
        /// PowerPoint の中では通信しない。通信が遅くても、PowerPoint の動きには関わらない。
        /// </summary>
        static void StartUpdater()
        {
            if (Testing) return;
            string exe = Path.Combine(AppInfo.InstallDir, Registered.UpdateExe);
            if (!File.Exists(exe)) return;
            System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo(exe, "--auto");
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.WorkingDirectory = Environment.SystemDirectory;
            using (System.Diagnostics.Process.Start(psi)) { }
        }

        bool updated; // 前に使ったときより新しい版になっている（この起動の間だけ、リボンに出す）

        void NoticeUpdate()
        {
            const string name = "LastSeenVersion";
            string seen = Settings.GetRaw(name, "");
            if (seen == AppInfo.Version) return;
            Version old;
            updated = Version.TryParse(seen, out old) && old < new Version(AppInfo.Version);
            Settings.SetRaw(name, AppInfo.Version);
        }

        public bool GetUpdatedVisible(Office.IRibbonControl control) { return updated; }
        public string GetUpdatedLabel(Office.IRibbonControl control) { return AppInfo.Version + " に更新しました"; }
        public bool GetAutoUpdate(Office.IRibbonControl control)
        {
            try { return Settings.AutoUpdate; }
            catch (Exception ex) { Log.Error("GetAutoUpdate", ex); return true; }
        }

        public void OnAutoUpdate(Office.IRibbonControl control, bool pressed)
        {
            try { Settings.AutoUpdate = pressed; Log.Write("自動で更新: " + pressed); }
            catch (Exception ex) { Log.Error("OnAutoUpdate", ex); }
        }

        // ===== リボン =====

        public string GetCustomUI(string RibbonID)
        {
            try
            {
                if (RibbonID != null && RibbonID != "Microsoft.PowerPoint.Presentation") return null;
                return RibbonXml;
            }
            catch (Exception ex) { Log.Error("GetCustomUI", ex); return null; }
        }

        const string RibbonXml =
@"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""Ribbon_Load"">
  <ribbon>
    <tabs>
      <tab id=""pptxepsTab"" label=""EPS"">
        <group id=""pptxepsGroupExport"" label=""書き出し"">
          <button id=""pptxepsExport"" label=""EPS&#13;書き出し"" size=""large"" getImage=""GetImage"" onAction=""OnExport""
                  screentip=""EPS として書き出す""
                  supertip=""今開いているスライドを、EPS ファイルとして保存します。外枠は「外枠」で選んだ決め方になります。""/>
        </group>
        <group id=""pptxepsGroupFrame"" label=""外枠"">
          <toggleButton id=""pptxepsModeSlide"" label=""スライド基準"" getImage=""GetImage"" getPressed=""GetPressed"" onAction=""OnToggle""
                  screentip=""スライド基準""
                  supertip=""外枠＝スライドの四辺。スライドの空いている部分も、白い余白として EPS に入ります。スライドの大きさは「デザイン」→「スライドのサイズ」で変えられます。""/>
          <toggleButton id=""pptxepsModeFigure"" label=""図基準"" getImage=""GetImage"" getPressed=""GetPressed"" onAction=""OnToggle""
                  screentip=""図基準""
                  supertip=""外枠＝描いてある図のいちばん外側（線の太さを含む）。下の「余白」の分だけ広げます。白で塗っただけの図形は数えません。""/>
          <editBox id=""pptxepsMargin"" label=""余白 (mm)"" sizeString=""00.00"" maxLength=""6"" getText=""GetMarginText"" onChange=""OnMarginChange"" getEnabled=""GetMarginEnabled""
                  screentip=""図基準の余白""
                  supertip=""図基準のとき、図のまわりに付ける余白（mm）。0〜50。""/>
        </group>
        <group id=""pptxepsGroupView"" label=""確認"">
          <button id=""pptxepsViewer"" label=""EPS ビューア"" size=""large"" getImage=""GetImage"" onAction=""OnViewer""
                  screentip=""EPS ビューア""
                  supertip=""EPS ファイルを見るビューアを開きます。""/>
          <dropDown id=""pptxepsAfter"" label=""書き出し後"" sizeString=""ビューアで開く"" getSelectedItemIndex=""GetAfterIndex"" onAction=""OnAfterChange""
                  screentip=""書き出したあとにすること""
                  supertip=""EPS を書き出したあとにすること。「次回から表示しない」を選んだあとで元に戻すときは、「毎回聞く」を選びます。"">
            <item id=""pptxepsAfterAsk"" label=""毎回聞く""/>
            <item id=""pptxepsAfterOpen"" label=""ビューアで開く""/>
            <item id=""pptxepsAfterNothing"" label=""何もしない""/>
          </dropDown>
        </group>
        <group id=""pptxepsGroupInfo"" label=""情報"">
          <button id=""pptxepsAbout"" label=""使い方&#13;"" size=""large"" getImage=""GetImage"" onAction=""OnAbout""
                  screentip=""使い方と情報""
                  supertip=""使い方、版、Ghostscript の場所を表示します。""/>
          <checkBox id=""pptxepsAutoUpdate"" label=""自動で更新"" getPressed=""GetAutoUpdate"" onAction=""OnAutoUpdate""
                  screentip=""自動で更新""
                  supertip=""新しい版が出ていないかを 1 日 1 回まで GitHub に確かめ、あれば裏で入れます。新しい版になるのは、次に PowerPoint を開いたときです。""/>
          <labelControl id=""pptxepsUpdated"" getLabel=""GetUpdatedLabel"" getVisible=""GetUpdatedVisible""/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        public void Ribbon_Load(Office.IRibbonUI ui)
        {
            ribbon = ui;
            ribbonLoaded = true;
            // 試験用：画面のスレッドへ呼び出しを渡すための、見えないコントロール（ここは画面のスレッド）
            try { uiInvoker = new Control(); IntPtr h = uiInvoker.Handle; } catch (Exception ex) { Log.Error("uiInvoker", ex); uiInvoker = null; }
            Log.Write("リボンを読み込んだ（" + ThreadInfo() + "）");
        }

        static string IdOf(Office.IRibbonControl c)
        {
            try { return c.Id ?? ""; } catch (Exception) { return ""; }
        }

        public object GetImage(Office.IRibbonControl control)
        {
            try
            {
                string id = IdOf(control);
                string key;
                int size = 32;
                switch (id)
                {
                    case "pptxepsExport": key = "export"; break;
                    case "pptxepsModeSlide": key = "slide"; size = 16; break;
                    case "pptxepsModeFigure": key = "figure"; size = 16; break;
                    case "pptxepsViewer": key = "viewer"; break;
                    default: key = "info"; break;
                }
                // 画面の拡大率が大きいときは大きく描く
                float scale = 1f;
                try { using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) scale = g.DpiX / 96f; } catch (Exception) { }
                int px = (int)Math.Round(size * Math.Max(1f, scale));
                string ck = key + "@" + px;
                object pic;
                if (!pictureCache.TryGetValue(ck, out pic))
                {
                    using (Bitmap b = Icons.Create(key, px)) pic = PictureConverter.ToPictureDisp(b);
                    pictureCache[ck] = pic;
                }
                return pic;
            }
            catch (Exception ex) { Log.Error("GetImage", ex); return null; }
        }

        public bool GetPressed(Office.IRibbonControl control)
        {
            try
            {
                FrameMode m = Settings.Mode;
                return IdOf(control) == "pptxepsModeFigure" ? m == FrameMode.Figure : m == FrameMode.Slide;
            }
            catch (Exception ex) { Log.Error("GetPressed", ex); return false; }
        }

        public void OnToggle(Office.IRibbonControl control, bool pressed)
        {
            try
            {
                // 2 つのボタンは片方だけが押された状態になる（押されたボタンをもう一度押しても外れない）
                Settings.Mode = IdOf(control) == "pptxepsModeFigure" ? FrameMode.Figure : FrameMode.Slide;
                Invalidate();
            }
            catch (Exception ex) { Log.Error("OnToggle", ex); }
        }

        public string GetMarginText(Office.IRibbonControl control)
        {
            try { return Settings.MarginMm.ToString("0.##", CultureInfo.InvariantCulture); }
            catch (Exception ex) { Log.Error("GetMarginText", ex); return "0"; }
        }

        public bool GetMarginEnabled(Office.IRibbonControl control)
        {
            try { return Settings.Mode == FrameMode.Figure; }
            catch (Exception) { return true; }
        }

        public void OnMarginChange(Office.IRibbonControl control, string text)
        {
            try
            {
                double v;
                if (TryParseMargin(text, out v))
                {
                    Settings.MarginMm = v;
                }
                else
                {
                    MessageBox.Show(Owner(), "余白は 0〜" + Settings.MaxMarginMm + " の数（mm）で入れてください。\n入力：「" + text + "」",
                        "余白", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                Invalidate(); // 正しくない入力は前の値に戻して見せる
            }
            catch (Exception ex) { Log.Error("OnMarginChange", ex); }
        }

        /// <summary>余白の入力を読む。全角の数字や「mm」付きも受け付ける。</summary>
        public static bool TryParseMargin(string text, out double v)
        {
            v = 0;
            if (text == null) return false;
            string t = text.Normalize(NormalizationForm.FormKC).Trim();
            if (t.EndsWith("mm", StringComparison.OrdinalIgnoreCase)) t = t.Substring(0, t.Length - 2).Trim();
            t = t.Replace(',', '.');
            if (t.Length == 0) { v = 0; return true; }
            if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return false;
            if (double.IsNaN(v) || double.IsInfinity(v) || v < 0 || v > Settings.MaxMarginMm) return false;
            return true;
        }

        void Invalidate()
        {
            try { if (ribbon != null) ribbon.Invalidate(); } catch (Exception ex) { Log.Error("Invalidate", ex); }
        }

        IWin32Window Owner()
        {
            try { return new OwnerWindow(new IntPtr(app.HWND)); } catch (Exception) { return null; }
        }

        // ===== ボタン =====

        /// <summary>
        /// 書き出しに使う Ghostscript を、裏で起動しておく。保存先を選ぶ間と、PowerPoint が PDF を作る間に、起動が終わる。
        /// 書き出しが終わったら（失敗・取り消しでも）必ず EndPrepare を呼ぶ。起動したまま次の書き出しまで残すことはしない。
        /// </summary>
        void BeginPrepare()
        {
            EndPrepare();
            prepared = PdfToEps.Prepare();
        }

        void EndPrepare()
        {
            PreparedConvert p = prepared;
            prepared = null;
            if (p != null) p.Dispose();
        }

        public void OnExport(Office.IRibbonControl control)
        {
            if (busy) return; // 二重に押されたとき
            busy = true;
            IWin32Window owner = Owner();
            try
            {
                Log.Write("書き出しを始めた（" + ThreadInfo() + "）");
                SlideTarget t = SlideExporter.GetCurrentSlide(app);
                Ghostscript.Find(); // 先に確かめる（見つからなければ、保存先を聞く前に知らせる）
                BeginPrepare();

                string dest = AskSavePath(owner, t);
                if (dest == null) return;

                FrameMode mode = Settings.Mode;
                double margin = mode == FrameMode.Figure ? Settings.MarginMm : 0;
                ConvertResult r;
                Cursor old = Cursor.Current;
                Cursor.Current = Cursors.WaitCursor;
                try
                {
                    r = SlideExporter.ExportToFile(app, t, dest, mode, margin,
                        work => BusyForm.Run(owner, "EPS に変換しています…", work), prepared);
                }
                finally
                {
                    Cursor.Current = old;
                    EndPrepare(); // 失敗を知らせる画面を出している間、待たせたままにしない
                }

                lastPathBySlide[t.Key] = dest;
                Settings.LastFolder = Path.GetDirectoryName(dest);

                FinishExport(owner, dest, r);
            }
            catch (OperationCanceledException)
            {
                Log.Write("取り消した");
            }
            catch (ExportException ex)
            {
                Log.Write("書き出せなかった: " + ex.Message);
                Ui.Error(owner, ex.Message);
            }
            catch (GhostscriptNotFoundException ex)
            {
                Ui.Error(owner, ex.Message);
            }
            catch (EpsFormatException ex)
            {
                Log.Error("OnExport", ex);
                Ui.Error(owner, "できた EPS の形式がおかしいため、保存しませんでした。\n" + ex.Message);
            }
            catch (UnauthorizedAccessException ex)
            {
                Ui.Error(owner, "保存先に書き込めませんでした（書き込みの権限がありません）。\n" + ex.Message);
            }
            catch (IOException ex)
            {
                Log.Error("OnExport", ex);
                Ui.Error(owner, "保存できませんでした。同じ名前のファイルがほかのソフトで開かれていると、上書きできません。\n" + ex.Message);
            }
            catch (Exception ex)
            {
                Log.Error("OnExport", ex);
                Ui.Error(owner, "思わぬ誤りで書き出せませんでした。\n" + ex.Message + "\n\n詳しい記録: " + Log.FilePath);
            }
            finally
            {
                EndPrepare(); // 保存先を選ぶのをやめたとき
                busy = false;
            }
        }

        /// <summary>
        /// 書き出したあと、ビューアで確認するかを聞く。「次回から表示しない」なら、そのときの答えを次から使う。
        /// 聞かない設定でも、書き出しに注意（全体が画像になった、など）があれば、それだけは見せる。
        /// </summary>
        void FinishExport(IWin32Window owner, string dest, ConvertResult r)
        {
            List<string> notes = AfterExportForm.NotesOf(dest, r);
            AfterExport after = Settings.AfterExport;
            bool ask = after == AfterExport.Ask;
            bool open = after == AfterExport.Open;
            if (ask || notes.Count > 0)
            {
                using (AfterExportForm f = new AfterExportForm(notes, ask))
                {
                    testForm = f;
                    DialogResult d;
                    try { d = f.ShowDialog(owner); } finally { testForm = null; }
                    if (ask) open = d == DialogResult.Yes;
                    if (f.DontAskAgain)
                    {
                        Settings.AfterExport = open ? AfterExport.Open : AfterExport.Nothing;
                        Invalidate(); // リボンの「書き出し後」に反映する
                    }
                }
            }
            if (!open) return;
            try { Ui.OpenViewer(dest); }
            catch (Exception ex)
            {
                Log.Error("FinishExport", ex);
                Ui.Error(owner, "EPS は保存しましたが、ビューアを開けませんでした。\n" + ex.Message);
            }
        }

        // リボンの「書き出し後」（並びは RibbonXml の item と同じ）
        static readonly AfterExport[] AfterItems = { AfterExport.Ask, AfterExport.Open, AfterExport.Nothing };

        public int GetAfterIndex(Office.IRibbonControl control)
        {
            try { return Math.Max(0, Array.IndexOf(AfterItems, Settings.AfterExport)); }
            catch (Exception ex) { Log.Error("GetAfterIndex", ex); return 0; }
        }

        public void OnAfterChange(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            try { if (selectedIndex >= 0 && selectedIndex < AfterItems.Length) Settings.AfterExport = AfterItems[selectedIndex]; }
            catch (Exception ex) { Log.Error("OnAfterChange", ex); }
        }

        string AskSavePath(IWin32Window owner, SlideTarget t)
        {
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Title = "EPS として書き出す（スライド " + t.SlideIndex + "）";
                d.Filter = "EPS ファイル (*.eps)|*.eps";
                d.DefaultExt = "eps";
                d.AddExtension = true;
                d.OverwritePrompt = true;
                d.CheckPathExists = true;
                d.RestoreDirectory = true;

                string last;
                if (lastPathBySlide.TryGetValue(t.Key, out last) && Directory.Exists(Path.GetDirectoryName(last)))
                {
                    // 同じスライドを書き出し直すときは、前回と同じ場所・名前を出す
                    d.InitialDirectory = Path.GetDirectoryName(last);
                    d.FileName = Path.GetFileName(last);
                }
                else
                {
                    string dir = t.PresentationDir;
                    if (string.IsNullOrEmpty(dir)) dir = Settings.LastFolder;
                    if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir)) dir = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                    d.InitialDirectory = dir;
                    string baseName = SafeFileName(string.IsNullOrEmpty(t.PresentationName) ? "figure" : t.PresentationName);
                    d.FileName = baseName + "_" + t.SlideIndex + ".eps";
                }

                if (d.ShowDialog(owner) != DialogResult.OK) return null;
                string p = d.FileName;
                if (!p.EndsWith(".eps", StringComparison.OrdinalIgnoreCase))
                {
                    p += ".eps";
                    if (File.Exists(p) && MessageBox.Show(owner, Path.GetFileName(p) + " はすでにあります。上書きしますか？", "EPS として書き出す",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return null;
                }
                return p;
            }
        }

        static string SafeFileName(string s)
        {
            foreach (char c in Path.GetInvalidFileNameChars()) s = s.Replace(c, '_');
            return s.Trim();
        }

        public void OnViewer(Office.IRibbonControl control)
        {
            try { Ui.OpenViewer(null); }
            catch (Exception ex) { Log.Error("OnViewer", ex); Ui.Error(Owner(), "ビューアを開けませんでした。\n" + ex.Message); }
        }

        public void OnAbout(Office.IRibbonControl control)
        {
            try
            {
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("pptXeps " + AppInfo.Version);
                sb.AppendLine();
                sb.AppendLine("【使い方】");
                sb.AppendLine("1. 書き出したいスライドを開く（1 枚のスライドに図を 1 つ）。");
                sb.AppendLine("2. 「外枠」で決め方を選ぶ。");
                sb.AppendLine("　・スライド基準：外枠＝スライドの四辺");
                sb.AppendLine("　・図基準：外枠＝図のいちばん外側＋余白");
                sb.AppendLine("3. 「EPS 書き出し」を押し、保存先を決める。");
                sb.AppendLine("・文字は図形（アウトライン）にして入れます。");
                sb.AppendLine("・スライドの背景、マスターの図形、スライド番号は入れません（背景は透明）。");
                sb.AppendLine("・透明度・影・ぼかしなどの効果があると、スライド全体が画像になります（線画のまま出すには、効果を外す）。");
                sb.AppendLine();
                sb.AppendLine("【Ghostscript（変換に使う、同梱の部品）】");
                try
                {
                    GhostscriptInfo gs = Ghostscript.Find();
                    sb.AppendLine("版：" + gs.VersionText);
                    sb.AppendLine("場所：" + gs.ExePath);
                }
                catch (GhostscriptNotFoundException ex) { sb.AppendLine(ex.Message); }
                if (VcRuntime.Missing().Count > 0) sb.AppendLine("※ " + VcRuntime.Guide);
                sb.AppendLine();
                sb.AppendLine("記録：" + Log.FilePath);
                sb.AppendLine("プログラムの場所：" + AppInfo.InstallDir);
                sb.AppendLine(AppInfo.LicenseText);
                MessageBox.Show(Owner(), sb.ToString(), "pptXeps について", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex) { Log.Error("OnAbout", ex); }
        }

        // ===== 試験用（PowerShell から COMAddIns("pptxeps.Connect").Object で呼ぶ） =====

        // 好きな場所にファイルを書ける入口なので、ふだんは使えないようにしておく（プレゼンテーションのマクロからも呼べてしまう）。
        // 使うときは、環境変数 PPTXEPS_TEST=1 を付けて PowerPoint を起動する
        static readonly bool Testing = Places.Testing;
        const string NotTesting = "ERR|試験用の入口は、環境変数 PPTXEPS_TEST=1 を付けて起動した PowerPoint でだけ使えます";

        /// <summary>今のスライドをダイアログなしで書き出す。戻り値は "OK|外枠|警告" か "ERR|理由"。</summary>
        public string TestExport(string path, string mode, double marginMm)
        {
            if (!Testing) return NotTesting;
            // ボタンを押したときと同じ、画面のスレッドで動かす。COM（RPC）のスレッドのままだと、PowerPoint への
            // 問い合わせのたびにスレッドの受け渡しが入り、本番より何倍も遅くなって、時間を測れない
            if (uiInvoker != null && uiInvoker.IsHandleCreated && uiInvoker.InvokeRequired)
                return (string)uiInvoker.Invoke(new Func<string>(() => TestExportCore(path, mode, marginMm)));
            return TestExportCore(path, mode, marginMm);
        }

        string TestExportCore(string path, string mode, double marginMm)
        {
            try
            {
                SlideTarget t = SlideExporter.GetCurrentSlide(app);
                FrameMode m = string.Equals(mode, "Figure", StringComparison.OrdinalIgnoreCase) ? FrameMode.Figure : FrameMode.Slide;
                BeginPrepare();
                ConvertResult r = SlideExporter.ExportToFile(app, t, path, m, marginMm, null, prepared);
                return "OK|" + r.FrameInt.ToIntegerString() + "|" + r.Frame.ToHiResString() + "|" + string.Join(" / ", r.Warnings.ToArray());
            }
            catch (Exception ex)
            {
                return "ERR|" + ex.GetType().Name + ": " + ex.Message;
            }
            finally { EndPrepare(); }
        }

        Form testForm;

        /// <summary>「EPS」タブを開く（画面を撮って確かめるため）。</summary>
        public string TestActivateTab()
        {
            if (!Testing) return NotTesting;
            try { if (ribbon == null) return "ERR|no ribbon"; ribbon.ActivateTab("pptxepsTab"); return "OK"; }
            catch (Exception ex) { return "ERR|" + ex.Message; }
        }

        /// <summary>
        /// 本番の「EPS 書き出し」と同じ流れ（画面のスレッドで、変換中の画面と結果の画面をモーダルで出す）を、
        /// 保存先のダイアログだけ省いて動かす（画面を撮って確かめるため）。
        /// PowerShell からの呼び出しは COM（RPC）のスレッドで動き、そこでは画面が動かないので、
        /// リボンの読み込み時に作った uiInvoker で画面のスレッドに渡す。閉じるのは呼んだ側（WM_CLOSE）。
        /// </summary>
        public string TestShowResult(string path, string mode, double marginMm)
        {
            if (!Testing) return NotTesting;
            try
            {
                if (uiInvoker == null || !uiInvoker.IsHandleCreated) return "ERR|no ui thread";
                uiInvoker.BeginInvoke(new MethodInvoker(() =>
                {
                    try
                    {
                        Log.Write("trace: TestShowResult " + ThreadInfo());
                        IWin32Window owner = Owner();
                        SlideTarget t = SlideExporter.GetCurrentSlide(app);
                        FrameMode m = string.Equals(mode, "Figure", StringComparison.OrdinalIgnoreCase) ? FrameMode.Figure : FrameMode.Slide;
                        BeginPrepare();
                        ConvertResult r = SlideExporter.ExportToFile(app, t, path, m, marginMm,
                            work => BusyForm.Run(owner, "EPS に変換しています…", work), prepared);
                        FinishExport(owner, path, r);
                    }
                    catch (Exception ex) { Log.Error("TestShowResult", ex); }
                    finally { EndPrepare(); }
                }));
                return "OK";
            }
            catch (Exception ex) { return "ERR|" + ex.GetType().Name + ": " + ex.Message; }
        }

        static string ThreadInfo()
        {
            System.Threading.Thread th = System.Threading.Thread.CurrentThread;
            return "thread=" + th.ManagedThreadId + " " + th.GetApartmentState();
        }

        public string TestCloseForms()
        {
            if (!Testing) return NotTesting;
            try { if (testForm != null) { testForm.Close(); testForm.Dispose(); } } catch (Exception) { }
            testForm = null;
            return "OK";
        }

        public string TestStatus()
        {
            if (!Testing) return NotTesting;
            return "ribbon=" + ribbonLoaded + " version=" + AppInfo.Version + " dir=" + AppInfo.InstallDir + " call " + ThreadInfo();
        }

        public string TestImage(string id, string outPng)
        {
            if (!Testing) return NotTesting;
            try
            {
                using (Bitmap b = Icons.Create(id, 64)) b.Save(outPng, System.Drawing.Imaging.ImageFormat.Png);
                return "OK";
            }
            catch (Exception ex) { return "ERR|" + ex.Message; }
        }
    }
}
