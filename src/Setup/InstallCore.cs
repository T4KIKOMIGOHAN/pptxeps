using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>
    /// 入れる・切り替える・外す処理。Setup、更新、アンインストーラが同じものを使う。
    /// 版ごとに別のフォルダ（versions\1.0.0）に置き、COM の登録の CodeBase を書き換えて切り替える。
    /// 64 ビット用の CodeBase が「今の版」のただ 1 つの印で、起動役もこれを読む。
    /// 呼ぶ側は、先に Gate.SetupName を取っておくこと。
    /// </summary>
    public static class InstallCore
    {
        const string Classes = @"Software\Classes";
        const string ClsidKey = @"\CLSID\{" + Registered.Clsid + "}";
        const string Classes32 = Classes + @"\Wow6432Node";
        const string AddInKey = @"Software\Microsoft\Office\PowerPoint\Addins\" + Registered.ProgId;
        const string UninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\" + AppInfo.Id;
        const string Completed = "CompletedVersion";
        const string AppKey = Classes + @"\Applications\" + Registered.ViewerExe;
        public static readonly string[] Extensions = { ".eps", ".epsf", ".epsi" };

        // ===== 調べる =====

        /// <summary>今の版のフォルダ。入っていない・登録がおかしいときは null。</summary>
        public static string CurrentDir() { return RegisteredDir(Classes); }

        static string RegisteredDir(string classes)
        {
            try
            {
                string cb = RegWriter.Get(classes + ClsidKey + @"\InprocServer32", "CodeBase") as string;
                string dll = CodeBase.ToPath(cb);
                if (dll == null) return null;
                string dir = Path.GetDirectoryName(dll);
                // 自分が作るフォルダの形のときだけ信じる
                if (!string.Equals(Path.GetDirectoryName(dir), Path.GetFullPath(Layout.Versions), StringComparison.OrdinalIgnoreCase)
                    || VersionText.Parse(Path.GetFileName(dir)) == null) return null;
                return dir;
            }
            catch (Exception ex) { Log.Write("今の版を読めない: " + ex.Message); return null; }
        }

        static bool SameDir(string a, string b) { return string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }

        /// <summary>
        /// dir が、64 ビット用か 32 ビット用の登録で使われているか。32 ビット版の Office は 32 ビット用の登録を読むので、
        /// 切り替えの途中（32 ビット用だけを書いたところ）で止まると、「今の版」の印とは違う版が動いている。
        /// </summary>
        public static bool IsRegistered(string dir)
        {
            dir = Path.GetFullPath(dir);
            return SameDir(CurrentDir(), dir) || SameDir(RegisteredDir(Classes32), dir);
        }

        /// <summary>今の版。入っていなければ null。</summary>
        public static Version CurrentVersion()
        {
            string d = CurrentDir();
            return d == null ? null : VersionText.Parse(Path.GetFileName(d));
        }

        /// <summary>開いていると入れ替えられないソフトの名前（なければ空）。</summary>
        public static List<string> BusyApps()
        {
            Dictionary<string, string> names = new Dictionary<string, string> {
                { "POWERPNT", "PowerPoint" }, { "pptXepsViewer", AppInfo.DisplayName + " ビューア" }, { SlideEpsMigration.ViewerProcess, SlideEpsMigration.ViewerTitle } };
            if (Places.Redirected)
            {
                // 試験では、使っている人の PowerPoint を見ない
                names.Clear();
                string t = Environment.GetEnvironmentVariable("PPTXEPS_TEST_BUSY");
                if (!string.IsNullOrEmpty(t)) names[t] = t;
            }
            List<string> open = new List<string>();
            int session = Process.GetCurrentProcess().SessionId;
            foreach (KeyValuePair<string, string> n in names)
                foreach (Process p in Process.GetProcessesByName(n.Key))
                    using (p)
                    {
                        try { if (p.SessionId == session && !open.Contains(n.Value)) open.Add(n.Value); } catch (Exception) { }
                    }
            return open;
        }

        /// <summary>この PC で動くかを確かめる。だめなら SetupException。</summary>
        public static void CheckRequirements(long payloadSize)
        {
            if (!Environment.Is64BitOperatingSystem) throw new SetupException(ExitCodes.Requirement, "64 ビット版の Windows が必要です。この PC の Windows は 32 ビット版です。");
            object release = null;
            using (RegistryKey h = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            using (RegistryKey k = h.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full")) if (k != null) release = k.GetValue("Release");
            if (!(release is int) || (int)release < 461808) throw new SetupException(ExitCodes.Requirement, ".NET Framework 4.7.2 以上が必要です。Windows Update で Windows を新しくしてから、もう一度試してください。");
            CheckVcRuntime();
            long need = NeededSpace(payloadSize);
            long free = long.MaxValue;
            try { free = new DriveInfo(Path.GetPathRoot(Layout.Root)).AvailableFreeSpace; } catch (Exception) { }
            if (free < need) throw new SetupException(ExitCodes.Requirement, "ディスクの空きが足りません。あと " + (need - free) / (1024 * 1024) + " MB 以上空けてから、もう一度試してください。");
        }

        /// <summary>入れるのに要る空き容量（入れたあとの大きさ＋余裕）。</summary>
        public static long NeededSpace(long payloadSize) { return payloadSize + 50L * 1024 * 1024; }

        /// <summary>
        /// Visual C++ の部品がなければ、案内の文で止まる。ここでは取りに行かない（自動更新と /quiet も、ここを通る）。
        /// 画面のある Setup だけが、このあとで聞いて、取って入れる（src\SetupApp\VcRedist.cs）。
        /// </summary>
        public static void CheckVcRuntime()
        {
            List<string> m = VcRuntime.Missing();
            if (m.Count > 0) throw new SetupException(ExitCodes.NoVcRuntime, VcRuntime.Guide + "\n（足りないもの：" + string.Join("、", m.ToArray()) + "）");
        }

        // ===== 入れる =====

        /// <summary>
        /// payload を入れて、今の版にする。失敗したら元に戻して、誤りを投げる。
        /// update が true のときは、PowerPoint の側の設定（アドインの読み込み）に触らない（使う人が外していれば、外したままにする）。
        /// progress は、進み具合（0〜1）と、今していることの 1 行（変わらなければ null）を知らせる口。画面のある Setup だけが使う。
        /// </summary>
        public static void Install(Payload payload, bool update, Action<double, string> progress = null)
        {
            if (progress == null) progress = (v, s) => { };
            string version = payload.Manifest.Version;
            string dest = Layout.VersionDir(version);
            Undo undo = new Undo();
            string staging;
            bool failed = false;
            try
            {
                Directory.CreateDirectory(Layout.Versions);
                RemoveLeftovers();
                if (!IsIntact(dest, payload.Manifest))
                {
                    staging = Path.Combine(Layout.Versions, ".staging-" + Files.RandomName());
                    progress(0, "ファイルをコピーしています…");
                    payload.Extract(staging, n => progress(CopyShare * n / Math.Max(1, payload.TotalSize), null));
                    Fault.Point("extracted");
                    progress(CopyShare, "コピーしたファイルを確かめています…");
                    string bad = payload.Manifest.FindMismatch(staging);
                    if (bad != null) throw new IOException("書き込んだファイルが、元と違う: " + bad);
                    progress(TestFrom, "この PC で動くかを確かめています…");
                    SelfTest(staging);
                    Fault.Point("selftest");
                    if (Directory.Exists(dest))
                    {
                        // 同じ版が壊れて残っている。使われていて動かせなければ、ここで失敗する
                        string aside = Path.Combine(Layout.Versions, ".trash-" + Files.RandomName());
                        Files.MoveDirectory(dest, aside);
                        undo.Add("フォルダ " + dest, () => Files.MoveDirectory(aside, dest));
                    }
                    Files.MoveDirectory(staging, dest);
                    undo.Add("フォルダ " + dest, () => { if (!Files.TryDiscard(dest)) throw new IOException("使用中"); });
                }
                else
                {
                    progress(TestFrom, "この PC で動くかを確かめています…");
                    SelfTest(dest);
                }
                Fault.Point("renamed");

                progress(RegisterFrom, "Windows と PowerPoint に登録しています…");
                Activate(dest, version, payload.TotalSize, update, undo);
                undo.Commit();
            }
            catch (Exception ex)
            {
                Log.Error("Install " + version, ex);
                if (!undo.Rollback()) ex.Data[NotRestored] = true;
                failed = true;
                throw;
            }
            finally
            {
                if (failed) RemoveEmptyDirs();
            }
            Log.Write((update ? "更新した: " : "入れた: ") + version);
            AfterInstall(version);
        }

        // 進み具合の棒の割り振り（かかる時間のおおよその割合）。残りは、登録と片付け
        const double CopyShare = 0.6, TestFrom = 0.7, RegisterFrom = 0.9;

        const string NotRestored = "pptxeps.NotRestored";

        /// <summary>入れるのに失敗したあと、この PC がどうなっているかの説明（画面に出す）。</summary>
        public static string StateAfterFailure(Exception ex)
        {
            return ex.Data.Contains(NotRestored)
                ? "インストールする前の状態に戻しきれませんでした。Windows を再起動してから、もう一度この Setup を動かすと、直せます。"
                : "この PC は、インストールする前の状態のままです。";
        }

        static void AfterInstall(string version)
        {
            Settings.SetRaw("HighestVersion", version);
            RemoveOldVersions(2);
            RemoveLeftovers();
            NotifyShell();
        }

        /// <summary>
        /// 切り替えの途中（CodeBase を書き始めたあと）で、電源が切れるなどして止まっているか。
        /// 32 ビット用と 64 ビット用の登録が別の版を指しているか、アプリの一覧の版などが前のままになっている。
        /// </summary>
        public static bool NeedsFinish()
        {
            string dir = CurrentDir(), dir32 = RegisteredDir(Classes32);
            if (dir == null && dir32 == null) return false;
            return !SameDir(dir, dir32) || RegWriter.Get(UninstallKey, Completed) as string != Path.GetFileName(dir);
        }

        /// <summary>
        /// 途中で止まった切り替えの、続きをする（NeedsFinish のとき）。32 ビット用だけが新しい版なら、そちらにそろえる
        /// （登録を書き始めるのは、展開と自己試験が済んだあとなので、新しい版は使える。念のため、欠けていないかは確かめる）。
        /// </summary>
        public static void Finish()
        {
            string dir = CurrentDir(), dir32 = RegisteredDir(Classes32);
            if (dir == null || (dir32 != null && VersionText.Parse(Path.GetFileName(dir32)) > VersionText.Parse(Path.GetFileName(dir)) && IsIntact(dir32))) dir = dir32;
            string version = Path.GetFileName(dir);
            Undo undo = new Undo();
            try
            {
                long size = 0;
                foreach (string f in Directory.GetFiles(dir, "*", SearchOption.AllDirectories)) size += new FileInfo(f).Length;
                Activate(dir, version, size, true, undo);
                undo.Commit();
            }
            catch (Exception) { undo.Rollback(); throw; }
            Log.Write("途中で止まっていた切り替えを終えた: " + version);
            AfterInstall(version);
        }

        static void Activate(string dir, string version, long size, bool update, Undo undo)
        {
            foreach (string exe in new[] { Registered.ViewerExe, Registered.UninstallExe })
                Files.ReplaceFile(Path.Combine(dir, Layout.LauncherDir, exe), Path.Combine(Layout.Root, exe), undo);
            Fault.Point("launcher");
            Register(dir, version, size, update, undo);
        }

        /// <summary>失敗したあとの片付け。途中のものを消し、初めて入れるときに作ったフォルダも残さない（空のときだけ消える）。</summary>
        static void RemoveEmptyDirs()
        {
            RemoveLeftovers();
            foreach (string d in new[] { Layout.Versions, Layout.Root })
                try { if (Directory.Exists(d) && Directory.GetFileSystemEntries(d).Length == 0) Directory.Delete(d); } catch (Exception) { }
        }

        static bool IsIntact(string dir, Manifest want)
        {
            try { return Directory.Exists(dir) && Manifest.FromDirectory(dir).Text == want.Text && want.FindMismatch(dir) == null; }
            catch (Exception) { return false; }
        }

        /// <summary>版のフォルダの中身が、その中の一覧のとおりにそろっているか。</summary>
        static bool IsIntact(string dir)
        {
            try { return Manifest.FromDirectory(dir).FindMismatch(dir) == null; }
            catch (Exception) { return false; }
        }

        /// <summary>入れたものが、この PC で動くかを確かめる（新しい版の pptXepsUpdate.exe 自身に確かめさせる）。</summary>
        static void SelfTest(string dir)
        {
            Fault.Point("beforeselftest");
            ProcessStartInfo psi = new ProcessStartInfo(Path.Combine(dir, Registered.UpdateExe), "--selftest");
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.WorkingDirectory = dir;
            using (Process p = Process.Start(psi))
            {
                if (!p.WaitForExit(120000)) { try { p.Kill(); p.WaitForExit(5000); } catch (Exception) { } throw new SetupException(ExitCodes.Failed, "入れたものの動作の確認が終わりませんでした。"); }
                if (p.ExitCode != 0) throw new SetupException(ExitCodes.Failed, "入れたものがこの PC で動きませんでした。");
            }
        }

        static void Register(string dir, string version, long size, bool update, Undo undo)
        {
            RegWriter r = new RegWriter(undo);
            string dll = Path.Combine(dir, Registered.AddInDll);
            string asm = AssemblyName.GetAssemblyName(dll).FullName;
            string launcher = Layout.Launcher, open = "\"" + launcher + "\" \"%1\"";

            r.Set(Classes + "\\" + Registered.ProgId, "", Registered.ClassName);
            r.Set(Classes + "\\" + Registered.ProgId + @"\CLSID", "", "{" + Registered.Clsid + "}");

            // 32 ビット用 → 64 ビット用の順に書く。間で止まっても、「今の版」の印（64 ビット用）は前の版のままになる
            foreach (string classes in new[] { Classes32, Classes })
            {
                string k = classes + ClsidKey, inproc = k + @"\InprocServer32";
                r.Set(k, "", Registered.ProgId);
                r.Set(k + @"\ProgId", "", Registered.ProgId);
                r.EnsureKey(k + @"\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}"); // .NET のクラスの印
                r.Set(inproc, "", "mscoree.dll");
                r.Set(inproc, "ThreadingModel", "Both");
                r.Set(inproc, "Class", Registered.ClassName);
                r.Set(inproc, "Assembly", asm);
                r.Set(inproc, "RuntimeVersion", "v4.0.30319");
                r.Set(inproc, "CodeBase", CodeBase.FromPath(dll));
                Fault.Point(classes == Classes32 ? "com32" : "com64");
            }

            // .eps を開くソフトの候補に加える。「既定のアプリ」は変えない（選ぶのは使う人）
            string prog = Classes + "\\" + Registered.EpsFile, title = AppInfo.DisplayName + " ビューア";
            r.Set(prog, "", "EPS 画像");
            r.Set(prog, "FriendlyTypeName", "EPS 画像");
            r.Set(prog + @"\DefaultIcon", "", "\"" + launcher + "\",0");
            r.Set(prog + @"\shell\open", "", title + "で開く");
            r.Set(prog + @"\shell\open\command", "", open);
            r.Set(AppKey, "FriendlyAppName", title);
            r.Set(AppKey + @"\shell\open\command", "", open);
            foreach (string ext in Extensions)
            {
                r.Set(AppKey + @"\SupportedTypes", ext, "");
                r.Set(Classes + "\\" + ext + @"\OpenWithProgids", Registered.EpsFile, "");
            }
            Fault.Point("assoc");

            // 「設定」→「アプリ」に出す
            r.Set(UninstallKey, "DisplayName", AppInfo.DisplayName);
            r.Set(UninstallKey, "DisplayVersion", version);
            r.Set(UninstallKey, "Publisher", BuildInfo.Author);
            r.Set(UninstallKey, "DisplayIcon", "\"" + launcher + "\",0");
            r.Set(UninstallKey, "InstallLocation", Layout.Root);
            r.Set(UninstallKey, "UninstallString", "\"" + Layout.Uninstaller + "\"");
            r.Set(UninstallKey, "QuietUninstallString", "\"" + Layout.Uninstaller + "\" /quiet");
            r.Set(UninstallKey, "EstimatedSize", (int)(size / 1024));
            r.Set(UninstallKey, "NoModify", 1);
            r.Set(UninstallKey, "NoRepair", 1);
            Fault.Point("uninstallkey");

            if (!File.Exists(Layout.Shortcut))
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Layout.Shortcut));
                undo.Add("ショートカット", () => File.Delete(Layout.Shortcut));
                ShellLink.Create(Layout.Shortcut, launcher, "EPS ファイルを見る");
            }
            Fault.Point("shortcut");

            // PowerPoint の側は最後（ここまでが済んでから、初めて PowerPoint が読みに来る）
            if (!update || !RegWriter.Exists(AddInKey))
            {
                r.Set(AddInKey, "FriendlyName", AppInfo.DisplayName + "（EPS 書き出し）");
                r.Set(AddInKey, "Description", "スライドを EPS で書き出す。リボンの「EPS」タブ。");
                r.Set(AddInKey, "LoadBehavior", 3);
            }
            Fault.Point("addin");
            r.Set(UninstallKey, Completed, version); // 最後まで済んだ印
        }

        // ===== 片付け =====

        /// <summary>前に途中で止まったときの残り（.staging- など、自分が付ける名前だけ）を消す。</summary>
        static void RemoveLeftovers()
        {
            try
            {
                if (Directory.Exists(Layout.Versions))
                    foreach (string d in Directory.GetDirectories(Layout.Versions, ".*"))
                    {
                        string n = Path.GetFileName(d);
                        if (n.StartsWith(".staging-", StringComparison.Ordinal) || n.StartsWith(".trash-", StringComparison.Ordinal))
                            try { Files.DeleteTree(d); } catch (Exception ex) { Log.Write("残りを消せない: " + ex.Message); }
                    }
                foreach (string f in Directory.GetFiles(Layout.Root, ".*"))
                {
                    string n = Path.GetFileName(f);
                    if (n.StartsWith(".old-", StringComparison.Ordinal) || n.StartsWith(".new-", StringComparison.Ordinal))
                        try { File.Delete(f); } catch (Exception) { } // まだ動いている古い exe
                }
            }
            catch (Exception ex) { Log.Write("残りの片付けに失敗: " + ex.Message); }
        }

        /// <summary>今の版と、その次に新しいものを合わせて keep 個だけ残し、ほかの版のフォルダを消す。使用中のものは残す。</summary>
        static void RemoveOldVersions(int keep)
        {
            try
            {
                List<string> kept = new List<string>();
                foreach (string classes in new[] { Classes, Classes32 })
                {
                    string d = RegisteredDir(classes);
                    if (d != null && !kept.Exists(x => string.Equals(x, d, StringComparison.OrdinalIgnoreCase))) kept.Add(d);
                }
                if (kept.Count == 0) return;
                List<string> others = new List<string>();
                foreach (string d in Directory.GetDirectories(Layout.Versions))
                    if (VersionText.Parse(Path.GetFileName(d)) != null && !kept.Exists(x => string.Equals(x, d, StringComparison.OrdinalIgnoreCase))) others.Add(d);
                others.Sort((a, b) => VersionText.Parse(Path.GetFileName(b)).CompareTo(VersionText.Parse(Path.GetFileName(a))));
                for (int i = Math.Max(0, keep - kept.Count); i < others.Count; i++)
                    if (!Files.TryDiscard(others[i])) Log.Write("使用中なので残す: " + others[i]);
            }
            catch (Exception ex) { Log.Write("古い版の片付けに失敗: " + ex.Message); }
        }

        // ===== 外す =====

        /// <summary>
        /// 外す。1 つの失敗で止まらず最後まで進み、消せなかったものを返す。
        /// アンインストーラと「アプリ」の一覧は、ほかが全部消えたときだけ、最後に消す（残りがあるときに、もう一度外せるように）。
        /// aside は、アンインストーラがまだ動いていて消せないときに、移しておくフォルダ（あとで呼び出し元が消す）。
        /// </summary>
        public static List<string> Uninstall(bool removeData, string aside)
        {
            List<string> left = new List<string>();
            RegWriter r = new RegWriter(new Undo());
            Action<string, Action> step = (what, a) =>
            {
                try { a(); } catch (Exception ex) { Log.Error("外す: " + what, ex); left.Add(what); }
            };
            // PowerPoint が読みに来るキーから先に消す
            foreach (string k in new[] { AddInKey, Classes + ClsidKey, Classes32 + ClsidKey, Classes + "\\" + Registered.ProgId, Classes + "\\" + Registered.EpsFile, AppKey })
                step("登録 " + k, () => r.DeleteTree(k));
            step("関連付け", () =>
            {
                Fault.Point("un-assoc");
                foreach (string ext in Extensions)
                {
                    string k = Classes + "\\" + ext;
                    r.DeleteValue(k + @"\OpenWithProgids", Registered.EpsFile);
                    if (RegWriter.Get(k, "") as string == Registered.EpsFile) r.DeleteValue(k, "");
                    r.DeleteKeyIfEmpty(k + @"\OpenWithProgids");
                    r.DeleteKeyIfEmpty(k);
                }
            });
            step("ショートカット", () => File.Delete(Layout.Shortcut));
            if (removeData) step("設定", () => r.DeleteTree(@"Software\" + AppInfo.Id));
            Action<Action> retry = a =>
            {
                for (int i = 0; ; i++)
                {
                    try { a(); return; }
                    catch (Exception) { if (i >= 20) throw; }
                    System.Threading.Thread.Sleep(250); // 呼び出し元の exe などが終わるのを待つ
                }
            };
            step("フォルダ " + Layout.Root, () => retry(() => Files.DeleteTree(Layout.Root, Layout.Uninstaller)));
            if (left.Count == 0) step("ファイル " + Layout.Uninstaller, () => retry(() => RemoveUninstaller(aside)));
            if (left.Count == 0)
            {
                step("登録 " + UninstallKey, () => r.DeleteTree(UninstallKey));
                // 空のフォルダは、エクスプローラーなどが開いていると消せないことがある。残っても害はないので、失敗には数えない
                try { Files.DeleteTree(Layout.Root); } catch (Exception ex) { Log.Write("空のフォルダが残った: " + ex.Message); }
            }
            NotifyShell();
            Log.Write("外した" + (left.Count == 0 ? "" : "（残り: " + string.Join("、", left.ToArray()) + "）"));
            if (removeData) step("記録", () =>
            {
                string data = Path.Combine(Places.LocalAppData, AppInfo.Id);
                string self = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                try { Files.DeleteTree(data); }
                catch (IOException) { if (!self.StartsWith(data + "\\", StringComparison.OrdinalIgnoreCase)) throw; } // 自分のいるフォルダだけは、終わってから消える
            });
            return left;
        }

        static void RemoveUninstaller(string aside)
        {
            string u = Layout.Uninstaller;
            if (!File.Exists(u)) return;
            File.SetAttributes(u, FileAttributes.Normal);
            try { File.Delete(u); }
            catch (UnauthorizedAccessException)
            {
                // 動いている exe は消せないが、同じドライブの中でなら移せる
                if (aside == null) throw;
                File.Move(u, Path.Combine(aside, ".old-" + Files.RandomName()));
            }
            if (File.Exists(u)) throw new IOException("アンインストーラが残っている");
        }

        // ===== 補助 =====

        [DllImport("shell32.dll")]
        static extern void SHChangeNotify(int e, uint f, IntPtr a, IntPtr b);

        /// <summary>関連付けが変わったことを、エクスプローラーに知らせる。</summary>
        public static void NotifyShell()
        {
            if (Places.Redirected) return;
            try { SHChangeNotify(0x08000000, 0, IntPtr.Zero, IntPtr.Zero); } catch (Exception) { }
        }
    }

    /// <summary>ショートカット（.lnk）を作る。</summary>
    static class ShellLink
    {
        [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
        class CShellLink { }

        [ComImport, Guid("000214F9-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IShellLinkW
        {
            void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder f, int n, IntPtr d, uint flags);
            void GetIDList(out IntPtr p);
            void SetIDList(IntPtr p);
            void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int n);
            void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string s);
            void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int n);
            void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string s);
            void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int n);
            void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string s);
            void GetHotkey(out short k);
            void SetHotkey(short k);
            void GetShowCmd(out int c);
            void SetShowCmd(int c);
            void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int n, out int i);
            void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string s, int i);
            void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string s, uint r);
            void Resolve(IntPtr h, uint flags);
            void SetPath([MarshalAs(UnmanagedType.LPWStr)] string s);
        }

        public static void Create(string lnk, string target, string description)
        {
            object o = new CShellLink();
            try
            {
                IShellLinkW l = (IShellLinkW)o;
                l.SetPath(target);
                l.SetDescription(description);
                l.SetIconLocation(target, 0);
                ((System.Runtime.InteropServices.ComTypes.IPersistFile)o).Save(lnk, true);
            }
            finally { Marshal.FinalReleaseComObject(o); }
        }
    }
}
