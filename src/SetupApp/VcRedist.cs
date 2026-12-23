using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Cache;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>
    /// Microsoft の部品（Visual C++ ランタイム）を、Microsoft の公式の場所から取って、署名を確かめてから入れる。
    /// 画面のある Setup で、使う人が「はい」を押したときだけ呼ぶ。このソースは Setup の exe にだけ入るので、
    /// 自動更新（pptXepsUpdate.exe）は、取りに行く処理そのものを持っていない。
    /// </summary>
    static class VcRedist
    {
        const string Arguments = "/install /quiet /norestart";
        /// <summary>大きさの上限（本物は 30 MB に満たない）と、取るのにかけてよい時間、入れるのを待つ時間。</summary>
        const long MaxBytes = 100L * 1024 * 1024;
        const int DownloadSec = 900, InstallMs = 30 * 60 * 1000;
        const int Cancelled = 1223, RestartNeeded = 3010; // ERROR_CANCELLED（管理者の確認を断った）、ERROR_SUCCESS_REBOOT_REQUIRED

        /// <summary>取って、確かめて、入れる。Windows の再起動が要るなら true。だめなら、理由を書いた SetupException。</summary>
        public static bool Install()
        {
            // 管理者として実行するものなので、ほかのアカウントが書ける %TEMP% には逃げず、作れなければ失敗させる（更新と同じ）
            using (TempDir t = NewFolder())
            {
                string path = t.File("vc_redist.x64.exe");
                try
                {
                    using (FileStream w = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        Download(new Uri(VcRedistSource.Start), w);
                        w.Flush(true);
                    }
                }
                catch (Exception ex) { throw Fail("Microsoft の公式の場所から取れませんでした。", ex); }

                int code;
                // ここから実行が終わるまで、ほかから書き換え・置き換えができない形で開いておく。
                // 書き込み用に開いたままだと Windows が実行できないので、読み取り用に開き直し、開き直したあとのものを確かめる
                using (FileStream f = OpenLocked(path))
                {
                    Authenticode a;
                    try { a = Authenticode.Read(f, VcRedistSource.OnlineRevocation); }
                    catch (Exception ex) { throw Fail("取ったファイルの署名を確かめられなかったので、実行していません。", ex); }
                    string why = a.WhyNotMicrosoft;
                    if (why != null) throw Fail("取ったファイルに Microsoft の正しい署名がなかったので、実行せずに消しました。", new InvalidDataException(why));
                    Log.Write("Visual C++ ランタイム: 署名を確かめた" + (a.RevocationChecked ? "" : "（失効の情報は取れなかった）") + "。実行する");
                    try { code = VcRedistSource.Run(path, Arguments, InstallMs); }
                    catch (Win32Exception ex)
                    {
                        throw Fail(ex.NativeErrorCode == Cancelled ? "管理者の確認が取り消されたので、入れていません。" : "Microsoft のインストーラを動かせませんでした。", ex);
                    }
                    catch (TimeoutException ex) { throw Fail("Microsoft のインストーラが、まだ終わっていません。終わるのを待って「再試行」を押してください。", ex); }
                }
                Log.Write("Visual C++ ランタイム: 終了コード " + code);
                if (code != 0 && code != RestartNeeded) throw Fail("Microsoft のインストーラが失敗しました（終了コード " + code + "）。", null);
                if (VcRuntime.Missing().Count > 0)
                    throw Fail(code == RestartNeeded ? "入れ終えるには、Windows の再起動が必要です。再起動してから、もう一度この Setup を動かしてください。" : "Microsoft のインストーラは終わりましたが、部品が見つかりません。", null);
                return code == RestartNeeded;
            }
        }

        static TempDir NewFolder()
        {
            try { return new TempDir("vc", Path.Combine(AppInfo.DataDir, "tmp")); }
            catch (Exception ex) { throw Fail("取ったファイルを置くフォルダを作れませんでした。", ex); }
        }

        static FileStream OpenLocked(string path)
        {
            try { return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read); }
            catch (Exception ex) { throw Fail("取ったファイルを開けませんでした。", ex); }
        }

        static SetupException Fail(string message, Exception inner)
        {
            Log.Write("Visual C++ ランタイム: " + message + (inner == null ? "" : " " + inner.GetType().Name + ": " + inner.Message));
            return new SetupException(ExitCodes.NoVcRuntime, message, inner);
        }

        /// <summary>転送は自分でたどり、行き先を 1 つずつ確かめる（.NET に任せると、https でない場所へも転送されうる）。</summary>
        static void Download(Uri u, Stream to)
        {
            // OS の既定（SystemDefault）に任せる。そうなっていない古い環境でだけ、TLS 1.2 を足す
            if (ServicePointManager.SecurityProtocol != 0) ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            DateTime limit = DateTime.UtcNow.AddSeconds(DownloadSec);
            for (int hop = 0; hop <= 5; hop++)
            {
                if (!VcRedistSource.Allowed(u)) throw new InvalidDataException("Microsoft の場所ではない所へ案内された: " + u.Host);
                HttpWebRequest r = (HttpWebRequest)WebRequest.Create(u);
                r.UserAgent = AppInfo.DisplayName + "/" + AppInfo.Version;
                r.Timeout = r.ReadWriteTimeout = 30000;
                r.AllowAutoRedirect = false;
                r.KeepAlive = false;
                r.CachePolicy = new RequestCachePolicy(RequestCacheLevel.NoCacheNoStore);
                using (HttpWebResponse res = (HttpWebResponse)r.GetResponse())
                {
                    int code = (int)res.StatusCode;
                    if (code == 301 || code == 302 || code == 303 || code == 307 || code == 308)
                    {
                        u = new Uri(u, res.Headers[HttpResponseHeader.Location] ?? "");
                        continue;
                    }
                    if (code != 200) throw new InvalidDataException("返事がおかしい: " + code);
                    Copy(res, to, limit);
                    return;
                }
            }
            throw new InvalidDataException("転送が多すぎる");
        }

        static void Copy(HttpWebResponse res, Stream to, DateTime limit)
        {
            if (res.ContentLength > MaxBytes) throw new InvalidDataException("大きすぎる: " + res.ContentLength);
            using (Stream s = res.GetResponseStream())
            {
                byte[] buf = new byte[65536];
                long total = 0;
                int n;
                while ((n = s.Read(buf, 0, buf.Length)) > 0)
                {
                    total += n;
                    if (total > MaxBytes) throw new InvalidDataException("大きすぎる");
                    to.Write(buf, 0, n);
                    if (DateTime.UtcNow > limit) throw new TimeoutException("時間がかかりすぎる");
                }
                if (res.ContentLength >= 0 && total != res.ContentLength) throw new EndOfStreamException("途中で切れた（" + total + " / " + res.ContentLength + "）");
            }
        }
    }

    /// <summary>どこから取り、どう実行するか。試験用の組み立て（build.ps1 -TestUpdate）でだけ、中身が丸ごと替わる。</summary>
    static class VcRedistSource
    {
#if TEST_UPDATE
        // この PC の中の試験サーバーからだけ取り、実行のかわりに記録だけをする。Microsoft にもつながず、管理者の確認も出さない
        public static string Start { get { return Environment.GetEnvironmentVariable("PPTXEPS_TEST_VCURL") ?? "about:blank"; } }
        public static bool Allowed(Uri u) { return Places.Redirected && u.Scheme == "http" && u.Host == "127.0.0.1"; }
        public const bool OnlineRevocation = false;

        /// <summary>PPTXEPS_TEST_VCRUN の終了コードを返す。0 と 3010 なら、部品が入ったことにする（:still を付けると、入らなかったことにする）。</summary>
        public static int Run(string path, string arguments, int waitMs)
        {
            Func<Action, bool> blocked = a => { try { a(); return false; } catch (Exception) { return true; } };
            string dir = Path.GetDirectoryName(path);
            bool locked = blocked(() => new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete).Dispose())
                & blocked(() => File.Move(path, path + ".x")) & blocked(() => File.Delete(path)) & blocked(() => Directory.Move(dir, dir + "x"));
            File.AppendAllText(Path.Combine(Places.LocalAppData, "vcrun.txt"), path + "|" + arguments + "|" + Hash.OfFile(path) + "|" + (locked ? "locked" : "open") + "\n");
            string[] want = (Environment.GetEnvironmentVariable("PPTXEPS_TEST_VCRUN") ?? "").Split(':');
            int code = int.Parse(want[0]);
            if (code == 1223) throw new Win32Exception(code);
            if ((code == 0 || code == 3010) && want.Length == 1) Environment.SetEnvironmentVariable("PPTXEPS_TEST_NOVC", null);
            return code;
        }
#else
        public const string Start = VcRuntime.Url;

        /// <summary>aka.ms は、Microsoft の配布サーバー（今は download.visualstudio.microsoft.com）へ転送する。Microsoft の外へは行かない。</summary>
        public static bool Allowed(Uri u)
        {
            return u.Scheme == "https" && u.IsDefaultPort
                && (u.Host == "aka.ms" || u.Host.EndsWith(".microsoft.com", StringComparison.OrdinalIgnoreCase));
        }

        public const bool OnlineRevocation = true;

        /// <summary>管理者として実行し（Windows の確認が出る）、終わるのを待って、終了コードを返す。</summary>
        public static int Run(string path, string arguments, int waitMs)
        {
            ProcessStartInfo psi = new ProcessStartInfo(path, arguments);
            psi.UseShellExecute = true;
            psi.Verb = "runas";
            psi.WorkingDirectory = Environment.SystemDirectory;
            using (Process p = Process.Start(psi))
            {
                if (p == null) throw new Win32Exception("プロセスが始まらなかった");
                // 管理者として動いているので、こちらからは止められない
                if (!p.WaitForExit(waitMs)) throw new TimeoutException("終わらない");
                return p.ExitCode;
            }
        }
#endif
    }
}
