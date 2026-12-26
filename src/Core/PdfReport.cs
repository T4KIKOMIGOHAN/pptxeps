using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace PptxEps.Core
{
    /// <summary>
    /// 変換する PDF に困ったことがないかを調べる。
    /// Ghostscript は、空の PDF・途中で切れた PDF・パスワード付きの PDF・書体の入っていない PDF でも、終了コード 0（成功）で終わり、
    /// 白紙や、字の形の違う EPS を作る（10.08.1 で 2026-12-26 に確かめた）。黙って違う図を渡さないために、ここで見つける。
    /// </summary>
    public sealed class PdfReport
    {
        /// <summary>1 ページも描かなかった。</summary>
        public bool NoPages;
        public bool Password;
        /// <summary>PDF に書体が入っておらず、Ghostscript の持つ別の書体で描いたもの（書体の名前）。</summary>
        public readonly List<string> Substituted = new List<string>();
        /// <summary>PDF に読めない所があり、直すか飛ばすかした。</summary>
        public bool Damaged;
        public readonly List<string> Warnings = new List<string>();

        // 例: Loading font Calibri (or substitute) from %rom%Resource/Font/NimbusSans-Regular
        //     Loading CIDFont BCDEEE+BIZ-UDGothic substitute from %rom%Resource/CIDFSubst/DroidSansFallback.ttf
        // %rom% は Ghostscript の中の書体。PC の書体のファイルから読んだものは、本物なので数えない
        static readonly Regex Substitute = new Regex(@"^Loading (?:CIDFont|font) (?:[A-Z]{6}\+)?(.+?) (?:\(or substitute\)|substitute) from %rom%", RegexOptions.Multiline | RegexOptions.CultureInvariant);

        /// <summary>ファイルの形（先頭の印と終わりの印）だけを見る。おかしければ ExportException。</summary>
        public static void CheckFile(string path)
        {
            const string again = "\nディスクの空きを確かめてから、もう一度書き出してください。";
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (fs.Length == 0) throw new ExportException("PowerPoint が作った PDF が空です。" + again);
                if (Block(fs, 0).IndexOf("%PDF-", StringComparison.Ordinal) < 0) throw new ExportException("PowerPoint が作ったファイルが、PDF ではありません。" + again);
                if (Block(fs, Math.Max(0, fs.Length - 2048)).IndexOf("%%EOF", StringComparison.Ordinal) < 0) throw new ExportException("PowerPoint が作った PDF が、途中で切れています。" + again);
            }
        }

        static string Block(FileStream fs, long at)
        {
            byte[] b = new byte[2048];
            fs.Position = at;
            int n = 0, k;
            while (n < b.Length && (k = fs.Read(b, n, b.Length - n)) > 0) n += k;
            return Encoding.ASCII.GetString(b, 0, n);
        }

        /// <summary>-q を付けずに動かした Ghostscript の出力から読む。</summary>
        internal static PdfReport Read(GsResult r)
        {
            PdfReport p = new PdfReport();
            string said = (r.StdOut + "\n" + r.StdErr).Replace("\r\n", "\n");
            p.Password = said.IndexOf("requires a password", StringComparison.Ordinal) >= 0;
            p.NoPages = p.Password || said.IndexOf("No pages will be processed", StringComparison.Ordinal) >= 0;
            // 「The following errors（warnings）were encountered …:」のあとに、タブで始まる行で並ぶ。
            // 中身の場所の一覧（xref、trailer）だけなら、Ghostscript が作り直しており、図は欠けない
            if (said.IndexOf("encountered at least once while processing this file", StringComparison.Ordinal) >= 0)
                foreach (string line in said.Split('\n'))
                    if (line.StartsWith("\t", StringComparison.Ordinal) && line.IndexOf("xref", StringComparison.Ordinal) < 0 && line.IndexOf("trailer", StringComparison.Ordinal) < 0) p.Damaged = true;
            for (Match m = Substitute.Match(said); m.Success; m = m.NextMatch())
            {
                string name = m.Groups[1].Value;
                if (name.IndexOf('\uFFFD') >= 0) name = "名前を読めない書体";
                if (name.Length > 40) name = name.Substring(0, 40) + "…";
                if (!p.Substituted.Contains(name)) p.Substituted.Add(name);
            }
            if (p.Substituted.Count > 0)
            {
                Log.Write("PDF に入っていない書体を、別の書体で描いた: " + string.Join(" ", p.Substituted.ToArray()));
                p.Warnings.Add("PowerPoint の PDF に入っていない書体があったので、別の書体で描きました: " + PdfToEps.FormatNames(p.Substituted)
                    + "。字の形が画面と違うことがあります。ビューアで確かめて、違うときは、ほかの書体に替えてください。");
            }
            if (p.Damaged)
            {
                Log.Write("注意: PDF に読めない所があった: " + said.Trim());
                p.Warnings.Add("PowerPoint の PDF に読めない所がありました。図の一部が欠けているかもしれないので、ビューアで確かめてください。");
            }
            return p;
        }
    }
}