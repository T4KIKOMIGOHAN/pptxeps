using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace PptxEps.Core
{
    public sealed class GhostscriptInfo
    {
        public string ExePath;
        public string VersionText;

        /// <summary>実行ファイルのあるフォルダ。</summary>
        public string BinDir { get { return Path.GetDirectoryName(ExePath); } }

        public override string ToString()
        {
            return "Ghostscript " + VersionText + "（" + ExePath + "）";
        }
    }

    public sealed class GhostscriptNotFoundException : Exception
    {
        public GhostscriptNotFoundException()
            : base("変換に使う部品（Ghostscript）が見つかりません。" + AppInfo.DisplayName + " を入れ直してください。") { }
    }
    public sealed class GsResult
    {
        public int ExitCode;
        public string StdOut = "";
        public string StdErr = "";
        public bool TimedOut;
        public bool Cancelled;
        public bool Ok { get { return !TimedOut && !Cancelled && ExitCode == 0; } }

        /// <summary>-q を付けないときに、いつも出る名乗りの行（誤りの文を読みにくくするので除く）。</summary>
        static readonly Regex Banner = new Regex(@"^(GPL Ghostscript [\d.]+ \(\d{4}-\d\d-\d\d\)|Copyright \(C\) .* Artifex .*|This software is supplied under .*|see the file COPYING .*)\n", RegexOptions.Multiline | RegexOptions.CultureInvariant);

        public string Describe()
        {
            if (TimedOut) return "Ghostscript が時間内に終わりませんでした。";
            if (Cancelled) return "取り消しました。";
            string msg = Banner.Replace((StdErr + "\n" + StdOut).Replace("\r\n", "\n"), "").Trim();
            // 長いエラーは最後のほうだけ
            if (msg.Length > 1500) msg = "…" + msg.Substring(msg.Length - 1500);
            string why = VcRuntime.Missing().Count > 0 ? VcRuntime.Guide + "\n\n" : "";
            return why + "Ghostscript が失敗しました（終了コード " + ExitCode + "）。\n" + msg;
        }
    }

    public static class Ghostscript
    {
        /// <summary>
        /// 同梱の Ghostscript の場所。見つからなければ GhostscriptNotFoundException。
        /// このプログラムと同じフォルダの中のものだけを使う。PC に別の Ghostscript が入っていても使わない
        /// （版によって結果が変わるのと、ほかの人が置いた偽物を動かすのを防ぐため）。
        /// </summary>
        public static GhostscriptInfo Find() { return FindIn(AppInfo.InstallDir); }

        internal static GhostscriptInfo FindIn(string installDir)
        {
            GhostscriptInfo gi = new GhostscriptInfo();
            gi.ExePath = Path.Combine(installDir, @"gs\bin\gswin64c.exe");
            gi.VersionText = BuildInfo.GhostscriptVersion;
            // dll がないと、gswin64c.exe はレジストリに書いてある別の Ghostscript の dll を使おうとするので、両方を確かめる
            if (!File.Exists(gi.ExePath) || !File.Exists(Path.Combine(gi.BinDir, "gsdll64.dll"))) throw new GhostscriptNotFoundException();
            return gi;
        }

        /// <summary>
        /// 外の設定で動きが変わらないようにする。Ghostscript は、下の名前の設定を環境変数から読み、なければレジストリ
        /// （ふつうにインストールした Ghostscript が書いたものなど）からも読む。だから消すだけでなく、決まった値を入れておく。
        /// </summary>
        internal static void FixEnvironment(System.Collections.Specialized.StringDictionary env, string binDir)
        {
            env["GS_LIB"] = binDir;          // 初期化のファイルは dll の中にある。ほかの場所のものを読ませない
            env["GS_OPTIONS"] = "-dSAFER";   // いつも付けている引数と同じもの（空にはできない）
            env["GS_FONTPATH"] = binDir;     // 書体を探す場所。ここには書体がないので、何も指定しないときと同じ結果になる
            env.Remove("GS_DEVICE");         // 引数の -sDEVICE でいつも決めている
            // 実行ファイルと同じフォルダの dll を使う。決めておかないと、それが壊れているときに、レジストリに書いてある別の Ghostscript の
            // dll を黙って使う（壊れていることに、自己試験でも気づけない）
            env["GS_DLL"] = Path.Combine(binDir, "gsdll64.dll");
            // Ghostscript が自分で作る一時ファイルも、作業フォルダ（いつも ASCII の「.」で表せる）に置かせる。
            // Ghostscript は %TEMP% を Windows の文字コード（日本語の PC なら CP932）で読むので、利用者名にそこにない字
            // （日本語の PC の é や 𠮷、英語の PC の日本語など）があると、一時ファイルを開けず、変換がすべて失敗した（2026-12-26 に確かめた）。
            // 途中で止めたときに、%TEMP% に残りがたまるのも防げる
            env["TEMP"] = env["TMP"] = env["TMPDIR"] = ".";
        }
        /// <summary>
        /// Windows のコマンドラインの決まり（CommandLineToArgvW）どおりに 1 つの引数を囲む。
        /// </summary>
        public static string QuoteArg(string a)
        {
            if (a == null) a = "";
            if (a.Length > 0 && a.IndexOfAny(new[] { ' ', '\t', '"', '\n', '\v' }) < 0) return a;
            StringBuilder sb = new StringBuilder();
            sb.Append('"');
            int bs = 0;
            foreach (char ch in a)
            {
                if (ch == '\\') { bs++; continue; }
                if (ch == '"') { sb.Append('\\', bs * 2 + 1); sb.Append('"'); bs = 0; continue; }
                if (bs > 0) { sb.Append('\\', bs); bs = 0; }
                sb.Append(ch);
            }
            if (bs > 0) sb.Append('\\', bs * 2);
            sb.Append('"');
            return sb.ToString();
        }

        /// <summary>
        /// Ghostscript を動かす。引数のファイル名は workDir からの相対の ASCII 名にすること
        /// （日本語のパスを Ghostscript に渡さないため）。
        /// </summary>
        public static GsResult Run(GhostscriptInfo gs, IList<string> args, string workDir, int timeoutMs, CancellationToken ct)
        {
            return RunExe(gs.ExePath, args, workDir, timeoutMs, ct);
        }

        /// <summary>動かしている（または合図を待たせている）Ghostscript 1 つ。</summary>
        internal sealed class GsProcess
        {
            public Process P;
            public Task<string> Out, Err;
            public volatile bool Killed; // KillRunning で止めた（勝手に終わったのとは区別する）
        }

        static readonly HashSet<GsProcess> running = new HashSet<GsProcess>();
        static int killCount; // KillRunning を呼んだ回数（起動の途中だったものも、起動した直後に止めるため）

        /// <summary>
        /// 動いている Ghostscript をすべて止める（ビューアを閉じるとき。残すと、裏で動き続けて一時ファイルも消せない）。
        /// 起動だけして待たせてあるものも止める。
        /// </summary>
        public static void KillRunning()
        {
            lock (running)
            {
                killCount++;
                foreach (GsProcess g in running) { g.Killed = true; try { g.P.Kill(); } catch (Exception) { } }
            }
        }

        internal static int KillCount { get { lock (running) return killCount; } }

        static GsResult RunExe(string exe, IList<string> args, string workDir, int timeoutMs, CancellationToken ct)
        {
            if (ct.IsCancellationRequested) return CancelledResult();
            GsProcess g = StartExe(exe, args, workDir, KillCount);
            try { g.P.StandardInput.Close(); } catch (Exception) { }
            return Finish(g, timeoutMs, ct);
        }

        internal static GsResult CancelledResult()
        {
            GsResult res = new GsResult();
            res.Cancelled = true;
            res.ExitCode = -1;
            return res;
        }

        /// <summary>試験用：起動の直前に呼ぶ（Process.Start がなかなか戻らない様子を作る）。</summary>
        internal static volatile Action BeforeStart = null;

        /// <summary>
        /// 起動して、出力を読み始める（標準入力は開いたまま）。killsBefore は、起動を決めたときの KillCount。
        /// 返したものは、必ず Finish か Release に渡すこと。
        /// </summary>
        internal static GsProcess StartExe(string exe, IList<string> args, string workDir, int killsBefore)
        {
            StringBuilder cmd = new StringBuilder();
            foreach (string a in args)
            {
                if (cmd.Length > 0) cmd.Append(' ');
                cmd.Append(QuoteArg(a));
            }
            ProcessStartInfo psi = new ProcessStartInfo(exe, cmd.ToString());
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.WindowStyle = ProcessWindowStyle.Hidden;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.RedirectStandardInput = true;
            psi.WorkingDirectory = workDir;
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;
            FixEnvironment(psi.EnvironmentVariables, Path.GetDirectoryName(exe));

            GsProcess g = new GsProcess();
            g.P = new Process();
            g.P.StartInfo = psi;
            Action hook = BeforeStart;
            if (hook != null) hook();
            try { g.P.Start(); }
            catch (Exception) { g.P.Dispose(); throw; }
            lock (running)
            {
                running.Add(g);
                if (killCount != killsBefore) { g.Killed = true; try { g.P.Kill(); } catch (Exception) { } }
            }
            g.Out = ReadEndsAsync(g.P.StandardOutput);
            g.Err = ReadEndsAsync(g.P.StandardError);
            return g;
        }

        /// <summary>出力の、先頭と末尾に残す文字の数。</summary>
        internal const int KeepChars = 32 * 1024;

        /// <summary>
        /// 最後まで読むが、長いときは先頭と末尾だけを残す。文字を延々と出す EPS で、メモリを使い切らないようにするため。
        /// 読むのをやめると Ghostscript が書き込みで止まるので、残さない分も読む。
        /// 誤りの最初の文は先頭に、bbox の結果は末尾にある。
        /// </summary>
        internal static async Task<string> ReadEndsAsync(TextReader r)
        {
            StringBuilder head = new StringBuilder(), tail = new StringBuilder();
            long dropped = 0;
            char[] buf = new char[4096];
            int n;
            while ((n = await r.ReadAsync(buf, 0, buf.Length).ConfigureAwait(false)) > 0)
            {
                int h = Math.Min(n, KeepChars - head.Length);
                head.Append(buf, 0, h);
                tail.Append(buf, h, n - h);
                if (tail.Length > 2 * KeepChars)
                {
                    int cut = tail.Length - KeepChars;
                    tail.Remove(0, cut);
                    dropped += cut;
                }
            }
            if (dropped > 0) head.Append("\n…（途中の " + dropped + " 文字を省略）…\n");
            return head.Append(tail).ToString();
        }

        /// <summary>終わるまで待って、結果を集める。時間切れ・取り消しなら止める。</summary>
        internal static GsResult Finish(GsProcess g, int timeoutMs, CancellationToken ct)
        {
            GsResult res = new GsResult();
            Process p = g.P;
            try
            {
                Stopwatch sw = Stopwatch.StartNew();
                while (!p.WaitForExit(50))
                {
                    if (ct.IsCancellationRequested) { res.Cancelled = true; break; }
                    if (sw.ElapsedMilliseconds > timeoutMs) { res.TimedOut = true; break; }
                }
                if (res.Cancelled || res.TimedOut)
                {
                    try { p.Kill(); } catch (Exception) { }
                    try { p.WaitForExit(5000); } catch (Exception) { }
                }
                else
                {
                    p.WaitForExit(); // 出力の読み取りを最後まで待つ
                }
                try { if (g.Out.Wait(5000)) res.StdOut = g.Out.Result ?? ""; } catch (Exception) { }
                try { if (g.Err.Wait(5000)) res.StdErr = g.Err.Result ?? ""; } catch (Exception) { }
                try { res.ExitCode = p.HasExited ? p.ExitCode : -1; } catch (Exception) { res.ExitCode = -1; }
            }
            finally { Release(g); }
            return res;
        }

        /// <summary>後始末。まだ動いていれば止めて、終わるまで待つ（作業フォルダを消せるようにするため）。</summary>
        internal static void Release(GsProcess g)
        {
            try { if (!g.P.HasExited) { g.P.Kill(); g.P.WaitForExit(5000); } } catch (Exception) { }
            lock (running) running.Remove(g);
            g.P.Dispose();
        }

        static readonly Regex HiResRe = new Regex(@"%%HiResBoundingBox:\s*([-\d.eE+]+)\s+([-\d.eE+]+)\s+([-\d.eE+]+)\s+([-\d.eE+]+)");
        static readonly Regex IntRe = new Regex(@"%%BoundingBox:\s*(-?\d+)\s+(-?\d+)\s+(-?\d+)\s+(-?\d+)");

        /// <summary>
        /// bbox デバイスの出力から、描かれている範囲を読む。何も描かれていなければ false。
        /// 結果は最後に出るので、最後の行を使う（EPS は、自分で同じ形の行を出力できる）。
        /// </summary>
        public static bool TryParseBBoxOutput(string text, out BBox box)
        {
            return TryLast(HiResRe, text ?? "", out box) || TryLast(IntRe, text ?? "", out box);
        }

        static bool TryLast(Regex re, string text, out BBox box)
        {
            box = new BBox();
            Match last = null;
            for (Match m = re.Match(text); m.Success; m = m.NextMatch()) last = m;
            if (last == null) return false;
            string s = last.Groups[1].Value + " " + last.Groups[2].Value + " " + last.Groups[3].Value + " " + last.Groups[4].Value;
            return BBox.TryParse(s, out box) && !box.IsEmpty;
        }
    }
    /// <summary>
    /// 起動だけ済ませて、合図を待たせてある Ghostscript 1 つ（1 回だけ使える）。
    /// Ghostscript は起動（自分の PostScript のプログラムを読み込む）だけで 0.15 秒ほどかかり、線だけの図なら変換そのものより長い。
    /// 変換するファイルができる前に起動しておけば、その時間を待たずに済む。
    /// 使っても使わなくても、最後に必ず Dispose すること（待たせたままのものを止める）。
    /// </summary>
    public sealed class WaitingGhostscript : IDisposable
    {
        // 標準入力から改行が来るまで待つ PostScript。改行のあとは、コマンドラインの残り（変換するファイル）へ進む。
        // ファイルを「-」（標準入力）から run させる方法もあるが、それだとエラーの扱い（終了コード）やファイルを読む許可が
        // ふつうの起動と変わる。この形なら、合図のあとは -dSAFER の働きも含めて、ふつうの起動とまったく同じ道を通る。
        // ・改行以外は読み捨てる：.NET は、文字コードの設定によっては、起動した直後に標準入力へ BOM を書くため
        // ・標準入力が閉じたら終わる：PowerPoint が異常終了したときに、待ったまま残らないようにするため
        const string WaitForNewline = "(%stdin) (r) file {dup read {10 eq {exit} if} {quit} ifelse} loop pop";

        readonly GhostscriptInfo gs;
        readonly string[] args;
        readonly string workDir;
        readonly Task<Ghostscript.GsProcess> start;
        int taken; // 1 なら、プロセスの後始末は、Run か Dispose のどちらかが受け持った
        volatile Task closing = Task.FromResult(0); // 裏に任せた後始末（なければ、終わったものを入れておく）

        /// <summary>裏で起動を始める（起動が終わるのは待たない）。args は Ghostscript.Run と同じで、最後の 1 つが読むファイル。</summary>
        public WaitingGhostscript(GhostscriptInfo gs, IList<string> args, string workDir)
        {
            this.gs = gs;
            this.args = new List<string>(args).ToArray();
            this.workDir = workDir;
            List<string> a = new List<string>(args);
            a.InsertRange(a.Count - 1, new[] { "-c", WaitForNewline, "-f" });
            int kills = Ghostscript.KillCount;
            start = Task.Factory.StartNew(
                () => Thread.VolatileRead(ref taken) != 0 ? null : Ghostscript.StartExe(gs.ExePath, a, workDir, kills),
                CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
        }

        /// <summary>待っているプロセスの番号（試験用。起動が終わるまで待つ。起動できていなければ 0）。</summary>
        public int WaitForProcessId()
        {
            try { return start.Result.P.Id; } catch (Exception) { return 0; }
        }

        /// <summary>
        /// 合図を送って、終わるまで待つ。起動してあったものが使えなければ、ふつうに起動し直す（結果は Ghostscript.Run と同じ）。
        /// </summary>
        public GsResult Run(int timeoutMs, CancellationToken ct)
        {
            if (ct.IsCancellationRequested) { Dispose(); return Ghostscript.CancelledResult(); }
            Ghostscript.GsProcess g = null;
            string why = null;
            try
            {
                // 起動がいつまでも終わらないことがあっても（ウイルス対策ソフトが止めているなど）、取り消しと時間切れは効くようにする
                Stopwatch sw = Stopwatch.StartNew();
                while (!start.Wait(50))
                {
                    bool late = sw.ElapsedMilliseconds > timeoutMs;
                    if (!late && !ct.IsCancellationRequested) continue;
                    Close(0);
                    GsResult res = Ghostscript.CancelledResult();
                    if (!ct.IsCancellationRequested) { res.Cancelled = false; res.TimedOut = true; }
                    return res;
                }
                g = start.Result;
            }
            catch (AggregateException ex) { why = "起動できなかった: " + ex.GetBaseException().Message; }
            if (Interlocked.Exchange(ref taken, 1) != 0) throw new ObjectDisposedException("WaitingGhostscript");

            if (g != null)
            {
                // KillRunning で止めたものは、起動し直さない（止めたいから止めた）
                if (g.Killed) return Ghostscript.Finish(g, timeoutMs, ct);
                try
                {
                    if (g.P.HasExited) why = "先に終わっていた（終了コード " + g.P.ExitCode + "）";
                    else
                    {
                        Stream s = g.P.StandardInput.BaseStream;
                        s.WriteByte((byte)'\n');
                        s.Flush();
                        g.P.StandardInput.Close();
                    }
                }
                catch (Exception ex) { why = "合図を送れなかった: " + ex.Message; }
                if (why == null || g.Killed) return Ghostscript.Finish(g, timeoutMs, ct);
                Ghostscript.Release(g);
            }
            Log.Write("起動しておいた Ghostscript が使えないので、起動し直す（" + why + "）");
            return Ghostscript.Run(gs, args, workDir, timeoutMs, ct);
        }

        /// <summary>後始末で、起動の途中のものを待つ長さ（ms）。画面のスレッドから呼ばれるので、短くする。</summary>
        internal const int CloseWaitMs = 2000;

        /// <summary>まだ待たせたままなら止める。</summary>
        public void Dispose() { Close(CloseWaitMs); }

        /// <summary>
        /// まだ待たせたままなら止める。起動が waitMs で終わらなければ、残りは裏に任せて戻る（起動が終わりしだい止める）。
        /// 戻り値は、後始末がすべて終わると完了する。
        /// </summary>
        internal Task Close(int waitMs)
        {
            if (Interlocked.Exchange(ref taken, 1) == 0)
            {
                try { start.Wait(waitMs); } catch (AggregateException) { }
                if (start.IsCompleted) ReleaseStarted(start);
                else closing = start.ContinueWith(ReleaseStarted, CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
            }
            return closing;
        }

        static void ReleaseStarted(Task<Ghostscript.GsProcess> t)
        {
            if (t.IsFaulted) { Exception ignored = t.Exception; return; }
            if (t.Result != null) Ghostscript.Release(t.Result);
        }
    }
}
