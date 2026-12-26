using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Win32;

namespace PptxEps.Core
{
    public static class AppInfo
    {
        /// <summary>画面に出す名前。</summary>
        public const string DisplayName = "pptXeps";
        /// <summary>機械が使う名前（フォルダ、レジストリなど）。</summary>
        public const string Id = "pptxeps";

        /// <summary>
        /// 版（1.0.0 の形）。AssemblyFileVersion から読む。AssemblyVersion は 1.0.0.0 のまま変えない
        /// （COM の登録に版が入らないので、更新のときに書き換えるのが DLL の場所だけで済む）。
        /// </summary>
        public static string Version
        {
            get
            {
                object[] a = typeof(AppInfo).Assembly.GetCustomAttributes(typeof(AssemblyFileVersionAttribute), false);
                Version v = a.Length == 0 ? new Version(0, 0, 0) : new Version(((AssemblyFileVersionAttribute)a[0]).Version);
                return v.Major + "." + v.Minor + "." + v.Build;
            }
        }

        /// <summary>
        /// 画面に出す、ライセンスとソースの場所。場所は build.ps1 が UpdateConfig.Owner と版から作る
        /// （持ち主が決まっていない練習の組み立てでは空なので、出さない）。
        /// </summary>
        public static string LicenseText
        {
            get { return "ライセンス：AGPL-3.0（無保証）" + (string.IsNullOrEmpty(BuildInfo.SourceUrl) ? "" : "　ソース：" + BuildInfo.SourceUrl); }
        }

        /// <summary>このプログラム（dll / exe）が置かれているフォルダ。</summary>
        public static string InstallDir
        {
            get
            {
                Assembly a = typeof(AppInfo).Assembly;
                string loc = a.Location;
                if (string.IsNullOrEmpty(loc))
                {
                    try { loc = new Uri(a.CodeBase).LocalPath; } catch (Exception) { loc = ""; }
                }
                return Path.GetDirectoryName(loc);
            }
        }

        public static string DataDir
        {
            get
            {
                string d = Path.Combine(Places.LocalAppData, Id);
                Directory.CreateDirectory(d);
                return d;
            }
        }
    }

    /// <summary>設定（HKCU\Software\pptxeps）。読めなくても既定値で動く。</summary>
    public static class Settings
    {
        static string KeyPath { get { return Places.Reg(@"Software\" + AppInfo.Id); } }

        static string GetString(string name, string def)
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(KeyPath))
                {
                    if (k == null) return def;
                    object v = k.GetValue(name);
                    return v == null ? def : Convert.ToString(v, CultureInfo.InvariantCulture);
                }
            }
            catch (Exception) { return def; }
        }

        static void SetString(string name, string value)
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.CreateSubKey(KeyPath))
                {
                    if (value == null) k.DeleteValue(name, false);
                    else k.SetValue(name, value, RegistryValueKind.String);
                }
            }
            catch (Exception ex) { Log.Write("設定を保存できませんでした: " + name + ": " + ex.Message); }
        }

        public static FrameMode Mode
        {
            get { return GetString("FrameMode", "Slide") == "Figure" ? FrameMode.Figure : FrameMode.Slide; }
            set { SetString("FrameMode", value == FrameMode.Figure ? "Figure" : "Slide"); }
        }

        public const double MaxMarginMm = 50;

        /// <summary>図基準のときの余白（mm）。0〜50。</summary>
        public static double MarginMm
        {
            get
            {
                double v;
                if (double.TryParse(GetString("MarginMm", "0"), NumberStyles.Float, CultureInfo.InvariantCulture, out v)
                    && !double.IsNaN(v) && !double.IsInfinity(v) && v >= 0 && v <= MaxMarginMm) return v;
                return 0;
            }
            set { SetString("MarginMm", value.ToString("0.###", CultureInfo.InvariantCulture)); }
        }

        public static string LastFolder
        {
            get { return GetString("LastFolder", ""); }
            set { SetString("LastFolder", value); }
        }


        /// <summary>書き出したあとにすること。「次回から表示しない」で Ask 以外になり、リボンの「書き出し後」で変えられる。</summary>
        public static AfterExport AfterExport
        {
            get
            {
                string v = GetString("AfterExport", "Ask");
                return v == "Open" ? AfterExport.Open : v == "Nothing" ? AfterExport.Nothing : AfterExport.Ask;
            }
            set { SetString("AfterExport", value.ToString()); }
        }

        /// <summary>新しい版が出たら自動で入れる（既定は入れる）。</summary>
        public static bool AutoUpdate
        {
            get { return GetString("AutoUpdate", "1") != "0"; }
            set { SetString("AutoUpdate", value ? "1" : "0"); }
        }

        public static string GetRaw(string name, string def) { return GetString(name, def); }
        public static void SetRaw(string name, string value) { SetString(name, value); }
    }

    /// <summary>Ask：ビューアで確認するか聞く　Open：聞かずにビューアで開く　Nothing：何もしない</summary>
    public enum AfterExport { Ask, Open, Nothing }

    /// <summary>記録（%LOCALAPPDATA%\pptxeps\log.txt）。失敗しても本体は止めない。</summary>
    public static class Log
    {
        static readonly object Gate = new object();
        public static string Component = "core";

        public static string FilePath
        {
            get
            {
                // 誤りを知らせる文の中でも使うので、フォルダを作れないときも例外を出さない
                try { return Path.Combine(AppInfo.DataDir, "log.txt"); }
                catch (Exception) { return @"%LOCALAPPDATA%\" + AppInfo.Id + @"\log.txt（このフォルダを作れないため、記録はありません）"; }
            }
        }

        public static void Write(string message)
        {
            try
            {
                lock (Gate)
                {
                    // Ghostscript や EPS から来た文も入る。改行を残すと、にせの記録の行を作れてしまう
                    message = (message ?? "").Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ');
                    string p = FilePath;
                    FileInfo fi = new FileInfo(p);
                    if (fi.Exists && fi.Length > 1024 * 1024)
                    {
                        string old = p + ".old";
                        if (File.Exists(old)) File.Delete(old);
                        File.Move(p, old);
                    }
                    string line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture)
                        + " [" + Component + " " + System.Diagnostics.Process.GetCurrentProcess().Id + "] " + message + Environment.NewLine;
                    // 別のプロセス（PowerPoint とビューア）が同時に書いても壊れないように、少し待って再試行する
                    for (int i = 0; i < 5; i++)
                    {
                        try
                        {
                            using (FileStream fs = new FileStream(p, FileMode.Append, FileAccess.Write, FileShare.ReadWrite))
                            {
                                byte[] b = Encoding.UTF8.GetBytes(line);
                                fs.Write(b, 0, b.Length);
                            }
                            break;
                        }
                        catch (IOException) { Thread.Sleep(20); }
                    }
                }
            }
            catch (Exception) { }
        }

        public static void Error(string where, Exception ex)
        {
            Write("エラー（" + where + "）: " + ex);
        }
    }

    /// <summary>
    /// 作業用の一時フォルダ。Dispose で中身ごと消す。
    /// 置き場所は %LOCALAPPDATA%\pptxeps\tmp。%TEMP% には、ほかのアカウント（開発ツールの隔離用など）が書き込めることがあり、
    /// 中のファイルや、フォルダそのものを差し替えられるおそれがあるため。
    /// Ghostscript には、このフォルダを作業フォルダにして、ASCII の短い名前だけを渡す。だから、利用者名が日本語などで
    /// このフォルダのパスが ASCII でなくても困らない（CoreTests で確かめている）。
    /// </summary>
    public sealed class TempDir : IDisposable
    {
        public readonly string Path;

        // pptXeps が作る名前（conv：変換、ppt：PowerPoint の書き出し、view：ビューア、setup：外す、upd：更新、vc：Microsoft の部品）。これ以外は消さない
        static readonly Regex OurName = new Regex("^(conv|ppt|view|setup|upd|vc)-[0-9a-f]{12}$", RegexOptions.CultureInvariant);
        static int spareCleaned;

        /// <summary>ふだんの場所に作れないときだけ使う。</summary>
        static string SparePlace
        {
            // %TEMP% の値がおかしい PC でも、ふだんの場所が使えるなら動くように、ここでは失敗させない
            get { try { return System.IO.Path.Combine(System.IO.Path.GetTempPath(), AppInfo.Id); } catch (Exception) { return null; } }
        }

        public TempDir(string prefix) : this(prefix, LocalPlace(), SparePlace)
        {
            // 前に予備の場所を使ったときの残りも片付ける（1 回だけ）
            if (Interlocked.Exchange(ref spareCleaned, 1) == 0) CleanupOld(SparePlace);
        }

        static string LocalPlace()
        {
            try { return System.IO.Path.Combine(AppInfo.DataDir, "tmp"); } catch (Exception) { return null; }
        }

        /// <summary>places を順に試し、作れた所を使う。</summary>
        internal TempDir(string prefix, params string[] places)
        {
            string name = prefix + "-" + Guid.NewGuid().ToString("N").Substring(0, 12);
            Exception last = null;
            foreach (string root in places)
            {
                if (string.IsNullOrEmpty(root)) continue;
                try
                {
                    Directory.CreateDirectory(root);
                    if (IsLink(root)) throw new IOException("ほかの場所へのリンクになっている");
                    CleanupOld(root);
                    string p = System.IO.Path.Combine(root, name);
                    Directory.CreateDirectory(p);
                    Path = p;
                    return;
                }
                catch (Exception ex)
                {
                    last = ex;
                    Log.Write("一時フォルダをここには作れない: " + root + ": " + ex.Message);
                }
            }
            throw new IOException("作業用の一時フォルダを作れませんでした。ディスクの空きと、次の場所に書き込めるかを確かめてください。\n"
                + string.Join("\n", Array.FindAll(places, x => !string.IsNullOrEmpty(x))) + (last == null ? "" : "\n（" + last.Message + "）"), last);
        }

        public string File(string name) { return System.IO.Path.Combine(Path, name); }

        public void Dispose()
        {
            for (int i = 0; i < 3; i++)
            {
                try
                {
                    if (Directory.Exists(Path)) Directory.Delete(Path, true);
                    return;
                }
                catch (Exception) { Thread.Sleep(100); }
            }
        }

        /// <summary>ジャンクションなど、ほかの場所を指すものか（たどると、先にある無関係のものを消してしまう）。</summary>
        static bool IsLink(string dir) { return (System.IO.File.GetAttributes(dir) & FileAttributes.ReparsePoint) != 0; }

        /// <summary>前に異常終了して残った、1 日以上前の一時フォルダを消す。自分が作る名前の、本物のフォルダだけ。</summary>
        internal static void CleanupOld(string root)
        {
            try
            {
                if (!Directory.Exists(root) || IsLink(root)) return;
                foreach (string d in Directory.GetDirectories(root))
                {
                    try
                    {
                        if (OurName.IsMatch(System.IO.Path.GetFileName(d)) && !IsLink(d)
                            && Directory.GetLastWriteTimeUtc(d) < DateTime.UtcNow.AddDays(-1)) Directory.Delete(d, true);
                    }
                    catch (Exception) { }
                }
            }
            catch (Exception) { }
        }
    }
    public static class FileUtil
    {
        /// <summary>r の中に what があるか。少しずつ読むので、長くてもメモリを使わない。</summary>
        public static bool Contains(TextReader r, string what)
        {
            char[] buf = new char[32 * 1024];
            string rest = "";
            int n;
            while ((n = r.Read(buf, 0, buf.Length)) > 0)
            {
                string s = rest + new string(buf, 0, n); // 読んだ区切りをまたぐこともあるので、前の終わりをつなぐ
                if (s.IndexOf(what, StringComparison.Ordinal) >= 0) return true;
                rest = s.Substring(Math.Max(0, s.Length - (what.Length - 1)));
            }
            return false;
        }

        /// <summary>Windows のふつうの API で使えるパスの長さ（終わりの印を除く）。</summary>
        const int MaxPathChars = 259;

        /// <summary>EPS を保存する。失敗したら、次に何をすればよいかを書いた ExportException にする。</summary>
        public static void SaveEps(string dest, byte[] data)
        {
            try { WriteAtomically(dest, data); }
            catch (Exception ex)
            {
                if (!(ex is IOException || ex is UnauthorizedAccessException || ex is ArgumentException || ex is NotSupportedException || ex is System.Security.SecurityException)) throw;
                Log.Error("保存 " + dest, ex);
                throw new ExportException(SaveTrouble(dest, ex) + "\n\n保存先: " + dest, ex);
            }
        }

        /// <summary>保存できなかった理由と、直し方。Windows や .NET の文は、英語のことも、理由と合わないこともあるので、わかるものは自分の文にする。</summary>
        internal static string SaveTrouble(string dest, Exception ex)
        {
            const string head = "保存できませんでした。";
            if (ex is PathTooLongException || dest.Length > MaxPathChars && !dest.StartsWith(@"\\?\", StringComparison.Ordinal))
                return head + "保存先のパスが長すぎます（" + dest.Length + " 文字。Windows の上限は " + MaxPathChars + " 文字）。浅いフォルダを選ぶか、ファイル名を短くしてください。";
            if (ex is DirectoryNotFoundException)
                return head + "保存先のフォルダが見つかりません。ネットワークや USB のドライブなら、つながっているかを確かめてください。";
            if (Directory.Exists(dest)) return head + "同じ名前のフォルダがあります。別の名前にしてください。";
            if (ex is UnauthorizedAccessException)
                return head + (IsReadOnly(dest) ? "同じ名前のファイルが「読み取り専用」になっています。ファイルのプロパティで「読み取り専用」を外すか、別の名前にしてください。"
                    : "このフォルダに書き込む権限がありません。「ドキュメント」など、ほかのフォルダを選んでください。");
            if (ex is IOException)
                switch (System.Runtime.InteropServices.Marshal.GetHRForException(ex) & 0xFFFF)
                {
                    case 32: case 33: return head + "同じ名前のファイルを、ほかのソフトが開いています。そのソフトで閉じるか、別の名前にしてください。";
                    case 39: case 112: return head + "保存先のディスクがいっぱいです。空きを作るか、ほかの場所を選んでください。";
                    case 19: return head + "保存先のドライブは、書き込み禁止になっています。ほかの場所を選んでください。";
                }
            else return head + "ファイル名かフォルダに、使えない文字が入っています。別の名前にしてください。\n（" + ex.Message + "）";
            return head + "もう一度試すか、ほかの場所を選んでください。\n（" + ex.Message + "）";
        }

        static bool IsReadOnly(string path)
        {
            try { return File.Exists(path) && (File.GetAttributes(path) & FileAttributes.ReadOnly) != 0; } catch (Exception) { return false; }
        }

        /// <summary>
        /// 一時ファイルに書いてから置き換える。途中で失敗しても、前のファイルが半端に壊れない。
        /// </summary>
        public static void WriteAtomically(string dest, byte[] data)
        {
            string full = Path.GetFullPath(dest), dir = Path.GetDirectoryName(full), name = Path.GetFileName(full);
            if (string.IsNullOrEmpty(dir) || name.Length == 0) throw new ArgumentException("ファイルの名前がありません: " + dest);
            if (!Directory.Exists(dir)) throw new DirectoryNotFoundException("保存先のフォルダがありません: " + dir);
            if (Directory.Exists(full)) throw new IOException("同じ名前のフォルダがあります: " + full);
            string tmp = Path.Combine(dir, SideName(dir, name));
            try
            {
                using (FileStream fs = new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.Write(data, 0, data.Length);
                    fs.Flush(true);
                }
                for (int i = 0; ; i++)
                {
                    try { Put(tmp, full); break; }
                    // 同期のソフトやウイルス対策ソフトが一瞬だけ開いていることや、同じ名前にもう 1 つ書き出していることがあるので、少し待ってやり直す
                    catch (IOException) { if (i >= 3 || !File.Exists(tmp)) throw; Thread.Sleep(100); }
                }
            }
            catch (Exception)
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch (Exception) { }
                throw;
            }
        }

        static void Put(string tmp, string dest)
        {
            if (!File.Exists(dest)) { File.Move(tmp, dest); return; }
            try { File.Replace(tmp, dest, null, true); return; }
            catch (IOException ex) { Log.Write("置き換えられないので、入れ替える: " + ex.Message); }
            catch (PlatformNotSupportedException) { }
            Swap(tmp, dest);
        }

        /// <summary>
        /// 置き換え（File.Replace）に対応しない場所（Google ドライブなど）で使う。前のファイルをよけてから移し、
        /// 移せなければ元に戻す（先に消すと、移せなかったときに、前のファイルも新しいファイルもなくなる）。
        /// </summary>
        internal static void Swap(string tmp, string dest)
        {
            string old = null;
            if (File.Exists(dest))
            {
                string dir = Path.GetDirectoryName(dest);
                old = Path.Combine(dir, SideName(dir, Path.GetFileName(dest)));
                File.Move(dest, old);
            }
            try { File.Move(tmp, dest); }
            catch (Exception)
            {
                if (old != null)
                {
                    try { File.Move(old, dest); }
                    catch (IOException)
                    {
                        // よけている間に、別の書き出しが同じ名前で保存し終えたなら、前のファイルはもう要らない
                        if (File.Exists(dest)) DeleteOld(old); else throw;
                    }
                }
                throw;
            }
            if (old != null) DeleteOld(old);
        }

        static void DeleteOld(string old)
        {
            try { File.Delete(old); } catch (Exception ex) { Log.Write("前のファイルを消せない: " + old + ": " + ex.Message); }
        }

        /// <summary>
        /// 同じフォルダに作る一時ファイルの名前。もとの名前に足す形にすると、保存先は上限に収まるのに一時ファイルだけがはみ出すので、
        /// 短い決まった長さにして、それでも入らなければ、もとの名前と同じ長さまで縮める。
        /// </summary>
        static string SideName(string dir, string name)
        {
            string id = Guid.NewGuid().ToString("N");
            string n = "." + id.Substring(0, 8) + ".tmp";
            return dir.Length + 1 + n.Length <= MaxPathChars ? n : "." + id.Substring(0, Math.Max(4, Math.Min(12, name.Length - 1)));
        }

        static readonly Regex PresentationExt = new Regex(@"\.(pptx|pptm|ppt|ppsx|ppsm|pps|potx|potm|pot|odp|xml)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>プレゼンテーションの名前から拡張子を取る。「図 ver1.2」の「.2」のような、拡張子でないものは残す。</summary>
        public static string WithoutPresentationExt(string name) { return PresentationExt.Replace(name ?? "", ""); }

        /// <summary>保存先の画面に、はじめに出す名前。使えない文字を _ に替え、パスの上限に入るように縮める。</summary>
        public static string DefaultEpsName(string presentation, int slideIndex, string dir)
        {
            string s = presentation ?? "", tail = "_" + slideIndex.ToString(CultureInfo.InvariantCulture) + ".eps";
            foreach (char c in Path.GetInvalidFileNameChars()) s = s.Replace(c, '_');
            s = s.Trim();
            int max = Math.Max(8, Math.Min(100, MaxPathChars - (dir ?? "").Length - 1 - tail.Length));
            if (s.Length > max) s = Names.Cut(s, max).TrimEnd(); // 2 つで 1 字の文字（𠮷など）や、濁点・異体字の印の手前で割らない
            return (s.Length == 0 ? "figure" : s) + tail;
        }

        /// <summary>LaTeX で問題になりやすいファイル名か（空白、記号、ASCII 以外の文字、大文字の拡張子）。</summary>
        public static string LatexNameWarning(string path)
        {
            string name = Path.GetFileName(path);
            List<string> has = new List<string>();
            if (name.IndexOf(' ') >= 0 || name.IndexOf('　') >= 0) has.Add("「空白」");
            foreach (char c in name) if (c > 126 && c != '　') { has.Add("「日本語など、英数字でない文字」"); break; }
            // ' は、uplatex は通っても dvipdfmx で止まる（2026-12-26 に確かめた）
            if (name.IndexOfAny(new[] { '#', '%', '&', '$', '~', '^', '{', '}', '\'', '`' }) >= 0) has.Add("「# % & $ ~ ^ { } ' ` のような記号」");
            if (name.IndexOf('.') != name.LastIndexOf('.')) has.Add("「2 つ以上の .」");
            string ext = Path.GetExtension(name);
            if (has.Count == 0 && ext == ext.ToLowerInvariant()) return null;
            string s = has.Count == 0 ? "" : "ファイル名に" + string.Join("", has.ToArray()) + "が入っています。";
            if (ext != ext.ToLowerInvariant()) s += "拡張子が大文字（" + ext + "）です。";
            return s + "LaTeX の \\includegraphics で読めないことがあります。英数字と - _ だけの名前と、小文字の .eps が安全です。";
        }
    }
}
