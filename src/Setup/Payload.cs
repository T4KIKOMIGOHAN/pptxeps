using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using PptxEps.Core;

namespace PptxEps.Setup
{
    /// <summary>
    /// 配るファイルの一覧（files.sha256）。1 行目が「# pptxeps 版」、残りが「sha256  名前」。
    /// 名前は半角の英数字と . _ - だけで、フォルダの区切りは /。これ以外の形（..、C: など）は、一覧ごと受け付けない。
    /// </summary>
    public sealed class Manifest
    {
        public const string FileName = "files.sha256";
        public const int MaxBytes = 64 * 1024;
        public readonly string Text;
        public readonly string Version;
        public readonly Dictionary<string, string> Files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        static readonly Regex Line = new Regex(@"^([0-9a-f]{64})  ([A-Za-z0-9_-][A-Za-z0-9._-]*(?:/[A-Za-z0-9_-][A-Za-z0-9._-]*)*)\z", RegexOptions.CultureInvariant);
        static readonly Regex Device = new Regex(@"^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|\z)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        static readonly string[] Required = { Registered.AddInDll, Registered.ViewerExe, Registered.UpdateExe, "gs/bin/gswin64c.exe", "gs/bin/gsdll64.dll",
            Layout.LauncherDir + "/" + Registered.ViewerExe, Layout.LauncherDir + "/" + Registered.UninstallExe };

        public Manifest(string text)
        {
            Text = text;
            string[] lines = text.Split('\n');
            string head = "# " + AppInfo.Id + " ";
            if (!lines[0].StartsWith(head, StringComparison.Ordinal) || VersionText.Parse(lines[0].Substring(head.Length)) == null) throw Bad("1 行目");
            Version = lines[0].Substring(head.Length);
            for (int i = 1; i < lines.Length; i++)
            {
                if (lines[i].Length == 0 && i == lines.Length - 1) break;
                Match m = Line.Match(lines[i]);
                if (!m.Success) throw Bad((i + 1) + " 行目");
                string name = m.Groups[2].Value;
                foreach (string part in name.Split('/')) if (part.EndsWith(".", StringComparison.Ordinal) || Device.IsMatch(part)) throw Bad("名前 " + name);
                if (Files.ContainsKey(name) || string.Equals(name, FileName, StringComparison.OrdinalIgnoreCase)) throw Bad("重なった名前 " + name);
                Files[name] = m.Groups[1].Value;
            }
            foreach (string r in Required) if (!Files.ContainsKey(r)) throw Bad("足りない: " + r);
        }

        static SetupException Bad(string what) { return new SetupException(ExitCodes.Failed, "配布物の一覧がおかしい（" + what + "）。ダウンロードし直してください。"); }

        public static Manifest FromDirectory(string dir)
        {
            string p = Path.Combine(dir, FileName);
            if (new FileInfo(p).Length > MaxBytes) throw Bad("大きすぎる");
            return new Manifest(File.ReadAllText(p, new UTF8Encoding(false, true)));
        }

        /// <summary>フォルダの中身が一覧と同じか（足りない・違うものがあれば、その名前。同じなら null）。</summary>
        public string FindMismatch(string dir)
        {
            foreach (KeyValuePair<string, string> f in Files)
            {
                string p = Path.Combine(dir, f.Key.Replace('/', '\\'));
                if (!File.Exists(p) || Hash.OfFile(p) != f.Value) return f.Key;
            }
            return null;
        }
    }

    /// <summary>配布物の zip。</summary>
    public sealed class Payload : IDisposable
    {
        /// <summary>展開したあとの大きさの上限（細工された zip で、ディスクを使い切らないように）。</summary>
        public const long MaxTotal = 400L * 1024 * 1024;

        readonly ZipArchive zip;
        readonly Dictionary<string, ZipArchiveEntry> entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        public readonly Manifest Manifest;
        public readonly long TotalSize;

        public Payload(Stream s)
        {
            try
            {
                zip = new ZipArchive(s, ZipArchiveMode.Read, true);
                ZipArchiveEntry list = null;
                foreach (ZipArchiveEntry e in zip.Entries)
                {
                    if (e.FullName == Manifest.FileName) { if (list != null) throw Bad("一覧が 2 つある"); list = e; continue; }
                    if (entries.ContainsKey(e.FullName)) throw Bad("重なった名前");
                    entries[e.FullName] = e;
                    TotalSize += e.Length;
                }
                if (list == null || list.Length > Manifest.MaxBytes) throw Bad("一覧がない");
                using (MemoryStream m = new MemoryStream())
                {
                    using (Stream i = list.Open()) CopyLimited(i, m, Manifest.MaxBytes, null);
                    Manifest = new Manifest(new UTF8Encoding(false, true).GetString(m.ToArray()));
                }
                // 一覧にないものが 1 つでも入っていれば、全体を受け付けない（.. などの名前は、一覧に書けない）
                foreach (string n in entries.Keys) if (!Manifest.Files.ContainsKey(n)) throw Bad("一覧にないもの: " + n);
                foreach (string n in Manifest.Files.Keys) if (!entries.ContainsKey(n)) throw Bad("入っていない: " + n);
                if (TotalSize > MaxTotal) throw Bad("大きすぎる");
            }
            catch (InvalidDataException ex) { throw Bad(ex.Message); }
            catch (DecoderFallbackException ex) { throw Bad(ex.Message); }
        }

        static SetupException Bad(string what) { return new SetupException(ExitCodes.Failed, "配布物が壊れています（" + what + "）。ダウンロードし直してください。"); }

        static long CopyLimited(Stream i, Stream o, long max, HashAlgorithm h, Action<int> wrote = null)
        {
            byte[] buf = new byte[81920];
            long total = 0;
            int n;
            while ((n = i.Read(buf, 0, buf.Length)) > 0)
            {
                total += n;
                if (total > max) throw Bad("書いてある大きさより大きい");
                o.Write(buf, 0, n);
                if (h != null) h.TransformBlock(buf, 0, n, null, 0);
                if (wrote != null) wrote(n);
            }
            return total;
        }

        /// <summary>dir（まだない）に展開する。1 つずつ sha256 を確かめ、ディスクに書き終わるまで待つ。written には、そこまでに書いた大きさを知らせる。</summary>
        public void Extract(string dir, Action<long> written = null)
        {
            if (Directory.Exists(dir)) throw new IOException("展開先がもうある: " + dir);
            Directory.CreateDirectory(dir);
            int done = 0;
            long total = 0;
            Action<int> wrote = n => { total += n; if (written != null) written(total); };
            try
            {
                foreach (KeyValuePair<string, string> f in Manifest.Files)
                {
                    string p = Path.Combine(dir, f.Key.Replace('/', '\\'));
                    Directory.CreateDirectory(Path.GetDirectoryName(p));
                    using (SHA256 h = SHA256.Create())
                    using (FileStream o = new FileStream(p, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        using (Stream i = entries[f.Key].Open()) CopyLimited(i, o, entries[f.Key].Length, h, wrote);
                        o.Flush(true);
                        if (Hash.Finish(h) != f.Value) throw Bad("sha256 が違う: " + f.Key);
                    }
                    if (++done == 3) Fault.Point("extracting");
                }
            }
            catch (InvalidDataException ex) { throw Bad(ex.Message); }
            using (FileStream o = new FileStream(Path.Combine(dir, Manifest.FileName), FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                byte[] b = new UTF8Encoding(false).GetBytes(Manifest.Text);
                o.Write(b, 0, b.Length);
                o.Flush(true);
            }
        }

        /// <summary>中の小さな文のファイルを読む（インストーラの画面に出すライセンス）。</summary>
        public string ReadText(string name)
        {
            const int max = 256 * 1024;
            try
            {
                using (MemoryStream m = new MemoryStream())
                {
                    if (!entries.ContainsKey(name)) throw Bad("入っていない: " + name);
                    using (Stream i = entries[name].Open()) CopyLimited(i, m, max, null);
                    if (Hash.Hex(m.ToArray()) != Manifest.Files[name]) throw Bad("sha256 が違う: " + name);
                    return new UTF8Encoding(false).GetString(m.ToArray()).TrimStart('\uFEFF');
                }
            }
            catch (InvalidDataException ex) { throw Bad(ex.Message); }
        }

        public void Dispose() { zip.Dispose(); }
    }
}
