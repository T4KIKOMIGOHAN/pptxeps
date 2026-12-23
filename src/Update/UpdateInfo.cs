using System;
using System.Collections.Generic;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using PptxEps.Core;
using PptxEps.Setup;

namespace PptxEps.Update
{
    /// <summary>署名や中身がおかしい更新の情報。</summary>
    public sealed class BadUpdateException : Exception
    {
        public BadUpdateException(string message) : base(message) { }
    }

    /// <summary>
    /// 更新の情報（update.txt）。1 行目が署名（base64）、2 行目から最後までが本文で、署名は本文のバイトそのものに付く。
    /// 署名が合うまで、本文の中身は一切読まない。
    /// </summary>
    public sealed class UpdateInfo
    {
        public const int MaxBytes = 64 * 1024;
        public const long MaxZip = 200L * 1024 * 1024;
        public const int KeyBits = 3072;

        public string Version;
        public string Sha256;
        public long Size;

        public static UpdateInfo Read(byte[] file, IEnumerable<string> publicKeys)
        {
            int nl = Array.IndexOf(file, (byte)'\n');
            if (file.Length > MaxBytes || nl < 1 || nl > 2048) throw new BadUpdateException("形がおかしい");
            byte[] sig;
            try { sig = Convert.FromBase64String(Encoding.ASCII.GetString(file, 0, nl).Trim()); }
            catch (FormatException) { throw new BadUpdateException("署名の形がおかしい"); }
            byte[] body = new byte[file.Length - nl - 1];
            Buffer.BlockCopy(file, nl + 1, body, 0, body.Length);

            foreach (string key in publicKeys)
                if (Verify(body, sig, key)) return Parse(Encoding.ASCII.GetString(body), KeyId(key));
            throw new BadUpdateException("署名が合わない");
        }

        static bool Verify(byte[] body, byte[] sig, string publicKey)
        {
            using (RSACryptoServiceProvider rsa = new RSACryptoServiceProvider())
            {
                rsa.PersistKeyInCsp = false;
                rsa.FromXmlString(publicKey);
                if (rsa.KeySize < KeyBits) throw new BadUpdateException("公開鍵が短い");
                try { return rsa.VerifyData(body, CryptoConfig.MapNameToOID("SHA256"), sig); }
                catch (CryptographicException) { return false; }
            }
        }

        /// <summary>鍵の名前（公開鍵の法の SHA-256 の先頭 16 字）。どの鍵で署名したかの確かめに使う。tools\sign_update.ps1 と同じ計算。</summary>
        public static string KeyId(string publicKey)
        {
            using (RSACryptoServiceProvider rsa = new RSACryptoServiceProvider())
            {
                rsa.PersistKeyInCsp = false;
                rsa.FromXmlString(publicKey);
                return Hash.Hex(rsa.ExportParameters(false).Modulus).Substring(0, 16);
            }
        }

        static UpdateInfo Parse(string body, string keyId)
        {
            Dictionary<string, string> v = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (string line in body.Split('\n'))
            {
                if (line.Length == 0) continue;
                int eq = line.IndexOf('=');
                if (eq < 1 || v.ContainsKey(line.Substring(0, eq))) throw new BadUpdateException("本文の形がおかしい");
                v[line.Substring(0, eq)] = line.Substring(eq + 1);
            }
            foreach (string need in new[] { "product", "version", "zip", "size", "sha256", "keyId" })
                if (!v.ContainsKey(need)) throw new BadUpdateException(need + " がない");
            if (v["product"] != AppInfo.Id) throw new BadUpdateException("別のソフトの情報");
            if (v["keyId"] != keyId) throw new BadUpdateException("鍵の名前が違う");
            UpdateInfo u = new UpdateInfo();
            u.Version = v["version"];
            u.Sha256 = v["sha256"];
            if (VersionText.Parse(u.Version) == null) throw new BadUpdateException("版の形がおかしい");
            if (v["zip"] != UpdateConfig.ZipName(u.Version)) throw new BadUpdateException("zip の名前がおかしい");
            if (!Regex.IsMatch(u.Sha256, @"^[0-9a-f]{64}\z")) throw new BadUpdateException("sha256 の形がおかしい");
            if (!Regex.IsMatch(v["size"], @"^[1-9][0-9]{0,9}\z") || !long.TryParse(v["size"], out u.Size) || u.Size > MaxZip) throw new BadUpdateException("大きさがおかしい");
            return u;
        }
    }
}
