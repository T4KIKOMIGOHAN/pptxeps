using System.IO;

namespace PptxEps.Core
{
    /// <summary>利用者が付けた名前（プレゼンテーション、図形）を、ファイル名や注意の文に入れる形にする。</summary>
    public static class Names
    {
        /// <summary>
        /// 先頭から max 字まで。2 つで 1 字の文字（𠮷、絵文字など）の途中と、前の字に付く濁点・異体字の印の手前では切らない
        /// （途中で切ると、読めない字が残るため）。
        /// </summary>
        public static string Cut(string s, int max)
        {
            if (s == null || s.Length <= max) return s ?? "";
            int n = max;
            while (n > 0 && IsTail(s, n)) n--;
            return s.Substring(0, n > 0 ? n : max);
        }

        // s[i] が、前の字の続きか
        static bool IsTail(string s, int i)
        {
            int c = s[i], before = s[i - 1];
            if (char.IsLowSurrogate(s[i]) && char.IsHighSurrogate(s[i - 1])) return true;
            // 結合用の濁点・半濁点、字の形を選ぶ印、絵文字をつなぐ印
            if (c == 0x3099 || c == 0x309A || (c >= 0xFE00 && c <= 0xFE0F) || c == 0x200D || before == 0x200D) return true;
            // 異体字セレクタ（U+E0100〜U+E01EF）
            return c == 0xDB40 && i + 1 < s.Length && s[i + 1] >= 0xDD00 && s[i + 1] <= 0xDDEF;
        }
    }
}
