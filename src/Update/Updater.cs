using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Cache;
using System.Threading;
using PptxEps.Core;
using PptxEps.Setup;

namespace PptxEps.Update
{
    /// <summary>
    /// 自動更新（pptXepsUpdate.exe --auto）。PowerPoint の起動のたびにアドインが起動し、窓を出さずに動いて終わる。
    /// 新しい版を別のフォルダに入れて、登録の向きだけを変えるので、開いている PowerPoint とビューアはそのまま使える。
    /// 新しい版になるのは、次に開いたとき。失敗しても画面には何も出さず、記録だけに書く。
    /// </summary>
    static class Updater
    {
        const string LastCheck = "LastUpdateCheck", Failures = "UpdateFailures";
        const int MaxFailures = 3;

        sealed class StoppedException : Exception { }

        public static int Run()
        {
            using (Gate g = Gate.TryEnter(Gate.UpdateName, 0))
            {
                if (g == null) return 0; // もう 1 つ動いている
                using (EventWaitHandle stop = Gate.StopSignal())
                {
                    try { Run(stop); return 0; }
                    catch (StoppedException) { Log.Write("更新をやめた（ほかのインストールか、外す作業のため）"); return 0; }
                }
            }
        }

        static void ThrowIfStopped(WaitHandle stop, int waitMs) { if (stop.WaitOne(waitMs)) throw new StoppedException(); }

        /// <summary>動いているこの exe が、登録されている版のものか（ほかで切り替わっていたら、何もしない）。</summary>
        static bool IsCurrent() { return InstallCore.IsRegistered(AppInfo.InstallDir); }

        static void Run(WaitHandle stop)
        {
            if (!IsCurrent()) return;
            // 前の切り替えが途中で止まっていたら、続きをする（自動更新を切っていても）
            if (InstallCore.NeedsFinish())
                using (Gate s = Gate.TryEnter(Gate.SetupName, 0))
                    if (s != null && IsCurrent())
                        try { InstallCore.Finish(); }
                        catch (Exception ex) { Log.Error("切り替えの続き", ex); }
            if (!IsCurrent()) return; // 続きをしたら、もう 1 つの版にそろった。次の起動からは、そちらが確かめる
            // 前の名前（SlideEps）からの移行が途中で終わっていたら、続きをする
            if (SlideEpsMigration.NeedsWork())
                using (Gate s = Gate.TryEnter(Gate.SetupName, 0)) if (s != null) SlideEpsMigration.Run();

            if (!Settings.AutoUpdate || !UpdateConfig.Ready || CheckedRecently(DateTime.UtcNow, Settings.GetRaw(LastCheck, ""))) return;
            ThrowIfStopped(stop, UpdateConfig.DelayMs);

            // OS の既定（SystemDefault）に任せる。そうなっていない古い環境でだけ、TLS 1.2 を足す
            if (ServicePointManager.SecurityProtocol != 0) ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;

            bool done = true;
            try { CheckAndInstall(stop); }
            catch (WebException ex)
            {
                // つながらない・途中で切れたときは、確認したことにせず、次の起動でもう一度試す
                done = ex.Status == WebExceptionStatus.ProtocolError;
                Log.Write("更新を確認できなかった: " + ex.Status + ": " + ex.Message);
            }
            catch (IOException ex) { done = false; Log.Write("更新が途中で止まった: " + ex.Message); }
            catch (StoppedException) { throw; }
            catch (BadUpdateException ex) { Log.Write("更新の情報を受け付けない: " + ex.Message); }
            catch (SetupException ex) { Log.Write("更新を入れられなかった: " + ex.Message); }
            catch (Exception ex) { Log.Error("更新", ex); }
            if (done) Settings.SetRaw(LastCheck, DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture));
        }

        /// <summary>前の確認から 24 時間以内か。未来の時刻（時計が狂っていたとき）は数えない。</summary>
        internal static bool CheckedRecently(DateTime now, string last)
        {
            DateTime t;
            if (!DateTime.TryParseExact(last, "o", CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out t)) return false;
            TimeSpan d = now - t.ToUniversalTime();
            return d >= TimeSpan.Zero && d < TimeSpan.FromHours(24);
        }

        static void CheckAndInstall(WaitHandle stop)
        {
            UpdateInfo u;
            using (MemoryStream m = new MemoryStream())
            {
                Download(UpdateConfig.InfoUrl, m, UpdateInfo.MaxBytes, -1, 60, stop);
                u = UpdateInfo.Read(m.ToArray(), UpdateConfig.Keys());
            }
            Version v = VersionText.Parse(u.Version), highest = VersionText.Parse(Settings.GetRaw("HighestVersion", ""));
            // 署名が正しくても、古い版には戻さない（直した不具合のある版に戻されるのを防ぐ）
            if (v <= VersionText.Parse(AppInfo.Version) || (highest != null && v <= highest)) { Log.Write("更新はない（配られている版 " + v + "）"); return; }
            int failed = FailureCount(u.Version);
            if (failed >= MaxFailures) { Log.Write(v + " は、この PC に " + failed + " 回入れられなかったので、次の版を待つ"); return; }

            Log.Write("新しい版がある: " + v);
            // ここから Install の手前までの失敗（空き容量が足りない、通信が切れたなど）は、あとで直ることがあるので、回数に数えない
            InstallCore.CheckRequirements(u.Size * 4);
            // ふだんの一時フォルダは、作れないと %TEMP% に逃げる。更新は中身を実行するので、逃げずに失敗させる
            using (TempDir t = new TempDir("upd", Path.Combine(AppInfo.DataDir, "tmp")))
            using (FileStream f = new FileStream(t.File(UpdateConfig.ZipName(u.Version) + ".partial"), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                Download(UpdateConfig.ZipUrl(u.Version), f, u.Size, u.Size, 1800, stop);
                f.Flush(true);
                f.Position = 0;
                if (Hash.Hex(f) != u.Sha256) throw new BadUpdateException("zip の sha256 が違う");
                f.Position = 0;
                try { InstallZip(u, f, stop); }
                catch (StoppedException) { throw; }
                catch (Exception ex)
                {
                    if (!IsDiskFull(ex)) Settings.SetRaw(Failures, u.Version + " " + (failed + 1));
                    throw;
                }
            }
        }

        /// <summary>作者が署名したとおりの zip を入れる。ここでの失敗（展開、自己試験、切り替え）は、同じ版ならまた起きるとみなして数える。</summary>
        static void InstallZip(UpdateInfo u, FileStream f, WaitHandle stop)
        {
            // ファイルを開いたまま（ほかから書き換えられないまま）展開する
            using (Payload p = new Payload(f))
            {
                if (p.Manifest.Version != u.Version) throw new BadUpdateException("zip の中の版が違う");
                using (Gate s = Gate.TryEnter(Gate.SetupName, 60000))
                {
                    if (s == null) throw new StoppedException(); // Setup などが動いている。次の起動で試す
                    ThrowIfStopped(stop, 0);
                    // 待っている間に、外された・入れ直された・自動更新を切られたかもしれない
                    if (!IsCurrent() || !Settings.AutoUpdate) { Log.Write("待っている間に変わったので、更新しない"); return; }
                    InstallCore.Install(p, true);
                }
            }
            Settings.SetRaw(Failures, null);
        }

        /// <summary>空き容量が足りなくなった誤りか（先に確かめても、展開の途中で足りなくなることがある）。</summary>
        static bool IsDiskFull(Exception ex)
        {
            int code = ex.HResult & 0xFFFF;
            return ex is IOException && (code == 39 || code == 112); // ERROR_HANDLE_DISK_FULL、ERROR_DISK_FULL
        }

        static int FailureCount(string version)
        {
            string[] s = Settings.GetRaw(Failures, "").Split(' ');
            int n;
            return s.Length == 2 && s[0] == version && int.TryParse(s[1], out n) ? n : 0;
        }

        /// <summary>
        /// url を読んで to に書く。max を超えたら、または exact（0 以上のとき）とちょうど同じ大きさでなければ失敗。
        /// 送るのは、このソフトの名前と版（User-Agent）だけ。プロキシは Windows の設定に従う。
        /// </summary>
        static void Download(string url, Stream to, long max, long exact, int totalSec, WaitHandle stop)
        {
            HttpWebRequest r = (HttpWebRequest)WebRequest.Create(url);
            r.UserAgent = AppInfo.DisplayName + "/" + AppInfo.Version;
            r.Timeout = 15000;
            r.ReadWriteTimeout = 15000;
            r.MaximumAutomaticRedirections = 5;
            r.KeepAlive = false;
            r.CachePolicy = new RequestCachePolicy(RequestCacheLevel.NoCacheNoStore);
            DateTime limit = DateTime.UtcNow.AddSeconds(totalSec);
            using (HttpWebResponse res = (HttpWebResponse)r.GetResponse())
            {
                if (res.ResponseUri.Scheme != UpdateConfig.Scheme || res.StatusCode != HttpStatusCode.OK) throw new BadUpdateException("取りに行った先がおかしい");
                if (exact >= 0 && res.ContentLength >= 0 && res.ContentLength != exact) throw new BadUpdateException("大きさが違う: " + res.ContentLength);
                using (Stream s = res.GetResponseStream())
                {
                    byte[] buf = new byte[65536];
                    long total = 0;
                    int n;
                    while ((n = ReadNet(s, buf)) > 0)
                    {
                        total += n;
                        if (total > max) throw new BadUpdateException("大きすぎる");
                        to.Write(buf, 0, n);
                        ThrowIfStopped(stop, 0);
                        if (DateTime.UtcNow > limit) throw new EndOfStreamException("時間がかかりすぎる");
                    }
                    long want = exact >= 0 ? exact : res.ContentLength;
                    if (want >= 0 && total != want) throw new EndOfStreamException("途中で切れた（" + total + " / " + want + "）");
                }
            }
        }

        /// <summary>読んでいる途中の切断は、IOException で来ることがある。ディスクの誤りと混ざらないように、通信の誤りにそろえる。</summary>
        static int ReadNet(Stream s, byte[] buf)
        {
            try { return s.Read(buf, 0, buf.Length); }
            catch (IOException ex) { throw new WebException("途中で切れた: " + ex.Message, ex, WebExceptionStatus.ConnectionClosed, null); }
        }
    }
}
