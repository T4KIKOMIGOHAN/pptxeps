using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Win32;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>入れられない理由が決まっているときの誤り（文はそのまま画面に出す）。</summary>
    public sealed class SetupException : Exception
    {
        public readonly int Code;
        public SetupException(int code, string message) : base(message) { Code = code; }
        public SetupException(int code, string message, Exception inner) : base(message, inner) { Code = code; }
    }

    /// <summary>終了コード（/quiet で動かしたときに見る）。</summary>
    public static class ExitCodes
    {
        public const int Ok = 0, Failed = 1, Busy = 2, Requirement = 3, NoVcRuntime = 4, NewerInstalled = 5, Cancelled = 6;
    }

    /// <summary>試験用：決まった所でわざと失敗する・強制終了する。環境変数 PPTXEPS_TEST=1 のときだけ働く。</summary>
    public static class Fault
    {
        public static void Point(string name)
        {
            if (!Places.Testing) return;
            if (Environment.GetEnvironmentVariable("PPTXEPS_TEST_KILL") == name) Process.GetCurrentProcess().Kill();
            if (Environment.GetEnvironmentVariable("PPTXEPS_TEST_FAIL") == name) throw new IOException("試験用の失敗: " + name);
        }
    }

    /// <summary>置き場所。</summary>
    public static class Layout
    {
        public static string Root { get { return Path.Combine(Places.LocalAppData, @"Programs\" + AppInfo.Id); } }
        public static string Versions { get { return Path.Combine(Root, "versions"); } }
        public static string VersionDir(string version) { return Path.Combine(Versions, version); }
        /// <summary>関連付けとスタートメニューが指す、小さな起動役。更新しても場所が変わらない。</summary>
        public static string Launcher { get { return Path.Combine(Root, Registered.ViewerExe); } }
        public static string Uninstaller { get { return Path.Combine(Root, Registered.UninstallExe); } }
        /// <summary>版のフォルダの中の、起動役とアンインストーラの控え。入れるときに Root へ写す。</summary>
        public const string LauncherDir = "launcher";

        public static string Shortcut
        {
            get
            {
                string menu = Places.Redirected ? Path.Combine(Places.LocalAppData, "StartMenu") : Environment.GetFolderPath(Environment.SpecialFolder.Programs);
                return Path.Combine(menu, AppInfo.DisplayName + " ビューア.lnk");
            }
        }
    }

    /// <summary>
    /// COM の登録の CodeBase（file:///C:/… の形）と、ふつうのパスの行き来。
    /// 空白や日本語を %20 の形に直してはいけない。読む側（mscoree.dll）は元に戻してくれず、DLL が見つからなくなる
    /// （利用者名に空白や日本語が入っている PC で、アドインが出なくなる）。tests\setup_lib.ps1 が、そういう名前のフォルダで確かめている。
    /// </summary>
    public static class CodeBase
    {
        const string Head = "file:///";
        public static string FromPath(string path) { return Head + Path.GetFullPath(path).Replace('\\', '/'); }

        /// <summary>形が違えば null。</summary>
        public static string ToPath(string codeBase)
        {
            if (codeBase == null || !codeBase.StartsWith(Head, StringComparison.OrdinalIgnoreCase)) return null;
            return Path.GetFullPath(codeBase.Substring(Head.Length).Replace('/', '\\'));
        }
    }
    /// <summary>版の番号（1.0.0 の形だけ）。</summary>
    public static class VersionText
    {
        static readonly Regex Form = new Regex(@"^(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})\.(0|[1-9][0-9]{0,5})\z", RegexOptions.CultureInvariant);

        /// <summary>形がおかしければ null。</summary>
        public static Version Parse(string s) { return s != null && Form.IsMatch(s) ? new Version(s) : null; }
    }

    /// <summary>Setup・更新・アンインストールの入口で共通の準備。</summary>
    public static class Cli
    {
        /// <summary>
        /// 試験用の引数 /testroot:フォルダ と /testreg:レジストリの根 を読む（PPTXEPS_TEST=1 のときだけ）。
        /// 試験なのに場所を替えていなければ、本物の環境を変えないように止まる。残りの引数を返す。
        /// </summary>
        public static List<string> Init(string[] args)
        {
            List<string> rest = new List<string>();
            string root = null, reg = null;
            foreach (string a in args)
            {
                if (a.StartsWith("/testroot:", StringComparison.Ordinal)) root = a.Substring(10);
                else if (a.StartsWith("/testreg:", StringComparison.Ordinal)) reg = a.Substring(9);
                else rest.Add(a);
            }
            if (root != null || reg != null) Places.Redirect(root ?? "", reg ?? "");
            if (Places.Testing && !Places.Redirected)
            {
                // 例外にすると、呼び出し元がふだんの場所に記録を書いてしまうので、ここで終わる
                Console.Error.WriteLine(Places.TestVar + "=1 のときは、/testroot: と /testreg: で場所を替えてください");
                Environment.Exit(ExitCodes.Failed);
            }
            return rest;
        }
    }

    /// <summary>
    /// 入れる・外す・更新するの順番待ち。同じ利用者の中で 1 つだけが動く。
    /// 更新はダウンロードに時間がかかるので、別に UpdateName を持ち続け、入れる所だけ SetupName を取る。
    /// </summary>
    public sealed class Gate : IDisposable
    {
        public const string SetupName = "setup", UpdateName = "update";
        readonly Mutex m;
        Gate(Mutex m) { this.m = m; }

        static string FullName(string name)
        {
            string s = @"Local\" + AppInfo.Id + "-" + name;
            if (Places.Redirected) s += "-" + Hash.Hex(Encoding.UTF8.GetBytes(Places.LocalAppData.ToLowerInvariant())).Substring(0, 12);
            return s;
        }

        /// <summary>取れなければ null。取ったスレッドで Dispose すること。</summary>
        public static Gate TryEnter(string name, int waitMs)
        {
            Mutex m = new Mutex(false, FullName(name));
            bool got;
            try { got = m.WaitOne(waitMs); }
            catch (AbandonedMutexException) { got = true; } // 前の持ち主が強制終了された。途中のものは、あとの手順が片付ける
            if (got) return new Gate(m);
            m.Dispose();
            return null;
        }

        /// <summary>裏で動いている更新に「やめて」と伝える合図。</summary>
        public static EventWaitHandle StopSignal() { return new EventWaitHandle(false, EventResetMode.ManualReset, FullName("update-stop")); }

        /// <summary>
        /// 裏で動いている更新を止めて、終わるまで待つ（外す・入れ直すときに、更新がファイルをつかんでいるのを防ぐ）。
        /// 返すものを Dispose するまでは、新しい更新も始まらない。待てなければ、何も変えずに Busy で止まる。
        /// そのとき合図は下ろさない（更新が次に合図を見たときにやめる。合図は、更新のプロセスが終わると消える）。
        /// </summary>
        public static Gate StopUpdater()
        {
            using (EventWaitHandle stop = StopSignal())
            {
                stop.Set();
                Gate g = TryEnter(UpdateName, 30000);
                if (g == null) throw new SetupException(ExitCodes.Busy, "自動更新か、別の " + AppInfo.DisplayName + " のインストールが動いています。\n少し待ってから、もう一度試してください。");
                stop.Reset();
                return g;
            }
        }

        public void Dispose()
        {
            try { m.ReleaseMutex(); } catch (Exception) { }
            m.Dispose();
        }
    }

    public static class Hash
    {
        static string ToHex(byte[] b)
        {
            StringBuilder sb = new StringBuilder(b.Length * 2);
            foreach (byte x in b) sb.Append(x.ToString("x2"));
            return sb.ToString();
        }

        public static string Hex(byte[] data) { using (SHA256 h = SHA256.Create()) return ToHex(h.ComputeHash(data)); }
        public static string Hex(Stream s) { using (SHA256 h = SHA256.Create()) return ToHex(h.ComputeHash(s)); }
        public static string OfFile(string path)
        {
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)) return Hex(fs);
        }
        internal static string Finish(HashAlgorithm h) { h.TransformFinalBlock(new byte[0], 0, 0); return ToHex(h.Hash); }
    }

    /// <summary>元に戻す手順をためておく。失敗したら、したことと逆の順に戻す。</summary>
    public sealed class Undo
    {
        readonly List<KeyValuePair<string, Action>> steps = new List<KeyValuePair<string, Action>>();

        public void Add(string what, Action back) { steps.Add(new KeyValuePair<string, Action>(what, back)); }

        public void Commit() { steps.Clear(); }

        /// <summary>全部戻せたら true。戻せないものがあっても、残りは続ける。</summary>
        public bool Rollback()
        {
            bool all = true;
            for (int i = steps.Count - 1; i >= 0; i--)
            {
                try { steps[i].Value(); }
                catch (Exception ex) { all = false; Log.Write("元に戻せなかった（" + steps[i].Key + "）: " + ex.Message); }
            }
            steps.Clear();
            return all;
        }
    }

    /// <summary>HKCU を書き換える。変える前の値を Undo に入れておく。path は Software\… の形で、試験のときは根が替わる。</summary>
    public sealed class RegWriter
    {
        readonly Undo undo;
        public RegWriter(Undo undo) { this.undo = undo; }

        // 32 ビットのプロセスから呼ばれても、同じ場所を見る
        public static RegistryKey Hkcu() { return RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64); }

        public static object Get(string path, string name)
        {
            using (RegistryKey h = Hkcu())
            using (RegistryKey k = h.OpenSubKey(Places.Reg(path)))
                return k == null ? null : k.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
        }

        public static bool Exists(string path)
        {
            using (RegistryKey h = Hkcu())
            using (RegistryKey k = h.OpenSubKey(Places.Reg(path))) return k != null;
        }

        public void EnsureKey(string path)
        {
            string full = Places.Reg(path);
            using (RegistryKey h = Hkcu())
            {
                string[] parts = full.Split('\\');
                string p = "";
                foreach (string part in parts)
                {
                    p = p.Length == 0 ? part : p + "\\" + part;
                    using (RegistryKey k = h.OpenSubKey(p)) if (k != null) continue;
                    string made = p;
                    using (h.CreateSubKey(made)) { }
                    undo.Add("キー " + made, () => DeleteIfEmpty(made));
                }
            }
        }

        static void DeleteIfEmpty(string full)
        {
            using (RegistryKey h = Hkcu())
            {
                using (RegistryKey k = h.OpenSubKey(full)) if (k == null || k.SubKeyCount > 0 || k.ValueCount > 0) return;
                h.DeleteSubKey(full, false);
            }
        }

        public void Set(string path, string name, object value) { Set(path, name, value, value is int ? RegistryValueKind.DWord : RegistryValueKind.String); }

        void Set(string path, string name, object value, RegistryValueKind kind)
        {
            EnsureKey(path);
            string full = Places.Reg(path);
            RememberValue(full, name);
            using (RegistryKey h = Hkcu())
            using (RegistryKey k = h.OpenSubKey(full, true)) k.SetValue(name, value, kind);
        }

        void RememberValue(string full, string name)
        {
            using (RegistryKey h = Hkcu())
            using (RegistryKey k = h.OpenSubKey(full))
            {
                object old = k == null ? null : k.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                RegistryValueKind kind = old == null ? RegistryValueKind.None : k.GetValueKind(name);
                undo.Add("値 " + full + " : " + name, () =>
                {
                    using (RegistryKey h2 = Hkcu())
                    using (RegistryKey k2 = old == null ? h2.OpenSubKey(full, true) : h2.CreateSubKey(full))
                    {
                        if (old != null) k2.SetValue(name, old, kind);
                        else if (k2 != null) k2.DeleteValue(name, false);
                    }
                });
            }
        }

        public void DeleteValue(string path, string name)
        {
            if (Get(path, name) == null) return;
            string full = Places.Reg(path);
            RememberValue(full, name);
            using (RegistryKey h = Hkcu())
            using (RegistryKey k = h.OpenSubKey(full, true)) k.DeleteValue(name, false);
        }

        /// <summary>キーを中身ごと消す。なければ何もしない。</summary>
        public void DeleteTree(string path)
        {
            string full = Places.Reg(path);
            using (RegistryKey h = Hkcu())
            {
                Action<RegistryKey> copy;
                using (RegistryKey k = h.OpenSubKey(full))
                {
                    if (k == null) return;
                    copy = Snapshot(k);
                }
                undo.Add("キー " + full, () => { using (RegistryKey h2 = Hkcu()) using (RegistryKey k2 = h2.CreateSubKey(full)) copy(k2); });
                h.DeleteSubKeyTree(full, false);
            }
        }

        /// <summary>中身が空なら消す（ほかのソフトも使うキーに使う）。</summary>
        public void DeleteKeyIfEmpty(string path) { DeleteIfEmpty(Places.Reg(path)); }

        static Action<RegistryKey> Snapshot(RegistryKey k)
        {
            List<Action<RegistryKey>> a = new List<Action<RegistryKey>>();
            foreach (string n in k.GetValueNames())
            {
                string name = n;
                object v = k.GetValue(n, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                RegistryValueKind kind = k.GetValueKind(n);
                a.Add(to => to.SetValue(name, v, kind));
            }
            foreach (string n in k.GetSubKeyNames())
            {
                string name = n;
                using (RegistryKey s = k.OpenSubKey(n))
                {
                    if (s == null) continue;
                    Action<RegistryKey> sub = Snapshot(s);
                    a.Add(to => { using (RegistryKey t = to.CreateSubKey(name)) sub(t); });
                }
            }
            return to => { foreach (Action<RegistryKey> x in a) x(to); };
        }
    }

    public static class Files
    {
        static bool IsLink(string p) { return (File.GetAttributes(p) & FileAttributes.ReparsePoint) != 0; }

        /// <summary>
        /// フォルダを中身ごと消す。ジャンクションなど、ほかの場所を指すものは、たどらずにそれ自身だけを消す。
        /// 消せないものがあっても残りを続け、最後に誤りを投げる。
        /// keep（dir のすぐ下のファイル）があれば、それと dir だけは残す。
        /// </summary>
        public static void DeleteTree(string dir, string keep = null)
        {
            if (!Directory.Exists(dir)) return;
            Exception first = null;
            bool kept = false;
            if (!IsLink(dir))
            {
                foreach (string d in Directory.GetDirectories(dir))
                {
                    try { DeleteTree(d); } catch (Exception ex) { first = first ?? ex; }
                }
                foreach (string f in Directory.GetFiles(dir))
                {
                    if (string.Equals(f, keep, StringComparison.OrdinalIgnoreCase)) { kept = true; continue; }
                    try { File.SetAttributes(f, FileAttributes.Normal); File.Delete(f); }
                    catch (Exception ex) { first = first ?? ex; }
                }
            }
            if (first != null) throw new IOException("消せないものがあった: " + first.Message, first);
            if (!kept) Directory.Delete(dir, false);
        }

        /// <summary>
        /// 使われていなければ消す。先に調べ、名前も変えてみて、できなければ使用中とみなして何もしない
        /// （いきなり消し始めると、使っている途中のものを半分だけ消してしまう）。
        /// 名前を変えるだけでは足りない。動いている exe は、ファイルとしては開かれていないことがあり、
        /// そのときはフォルダの名前を変えられてしまう。書き込み用に開いてみれば、動いていることがわかる。
        /// </summary>
        public static bool TryDiscard(string dir)
        {
            if (!IsLink(dir) && InUse(dir)) return false;
            string trash = Path.Combine(Path.GetDirectoryName(dir), ".trash-" + RandomName());
            try { Directory.Move(dir, trash); } catch (Exception) { return false; }
            try { DeleteTree(trash); } catch (Exception ex) { Log.Write("片付けが残った: " + ex.Message); }
            return true;
        }

        static bool InUse(string dir)
        {
            try
            {
                foreach (string f in Directory.GetFiles(dir, "*", SearchOption.AllDirectories))
                {
                    if ((File.GetAttributes(f) & FileAttributes.ReadOnly) != 0) File.SetAttributes(f, FileAttributes.Normal);
                    using (new FileStream(f, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
                }
                return false;
            }
            catch (Exception) { return true; }
        }

        /// <summary>ウイルス対策ソフトが調べている間は失敗するので、少し待って繰り返す。</summary>
        public static void MoveDirectory(string from, string to)
        {
            for (int i = 0; ; i++)
            {
                try { Directory.Move(from, to); return; }
                catch (IOException) { if (i >= 20) throw; }
                catch (UnauthorizedAccessException) { if (i >= 20) throw; }
                Thread.Sleep(250);
            }
        }

        public static string RandomName() { return Guid.NewGuid().ToString("N").Substring(0, 12); }

        /// <summary>ファイルを置き換える。動いている exe でも置き換えられるように、古いほうは名前を変えて残す（あとで片付ける）。</summary>
        public static void ReplaceFile(string from, string to, Undo undo)
        {
            if (File.Exists(to) && Hash.OfFile(from) == Hash.OfFile(to)) return;
            string dir = Path.GetDirectoryName(to);
            string fresh = Path.Combine(dir, ".new-" + RandomName()), old = Path.Combine(dir, ".old-" + RandomName());
            try
            {
                using (FileStream i = new FileStream(from, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (FileStream o = new FileStream(fresh, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { i.CopyTo(o); o.Flush(true); }
                if (File.Exists(to))
                {
                    File.Replace(fresh, to, old, true);
                    undo.Add("ファイル " + to, () => { string bad = Path.Combine(dir, ".old-" + RandomName()); File.Replace(old, to, bad, true); });
                }
                else
                {
                    File.Move(fresh, to);
                    undo.Add("ファイル " + to, () => File.Delete(to));
                }
            }
            finally { try { File.Delete(fresh); } catch (Exception) { } }
        }
    }
}
