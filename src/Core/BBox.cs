using System;
using System.Globalization;

namespace PptxEps.Core
{
    /// <summary>
    /// PostScript の座標（単位は pt = 1/72 inch、原点は左下）での長方形。
    /// </summary>
    public struct BBox
    {
        public readonly double Llx;
        public readonly double Lly;
        public readonly double Urx;
        public readonly double Ury;

        public BBox(double llx, double lly, double urx, double ury)
        {
            if (double.IsNaN(llx) || double.IsNaN(lly) || double.IsNaN(urx) || double.IsNaN(ury) ||
                double.IsInfinity(llx) || double.IsInfinity(lly) || double.IsInfinity(urx) || double.IsInfinity(ury))
                throw new ArgumentException("BBox に数でない値が入っています。");
            Llx = Math.Min(llx, urx);
            Lly = Math.Min(lly, ury);
            Urx = Math.Max(llx, urx);
            Ury = Math.Max(lly, ury);
        }

        public double Width { get { return Urx - Llx; } }
        public double Height { get { return Ury - Lly; } }

        /// <summary>幅か高さがほぼ 0（何も描かれていない）。</summary>
        public bool IsEmpty { get { return Width <= 1e-6 || Height <= 1e-6; } }

        public BBox Union(BBox o)
        {
            return new BBox(Math.Min(Llx, o.Llx), Math.Min(Lly, o.Lly), Math.Max(Urx, o.Urx), Math.Max(Ury, o.Ury));
        }

        /// <summary>2 つの長方形の重なり。重ならなければ IsEmpty になる。</summary>
        public BBox Intersect(BBox o)
        {
            double l = Math.Max(Llx, o.Llx), b = Math.Max(Lly, o.Lly);
            double r = Math.Min(Urx, o.Urx), t = Math.Min(Ury, o.Ury);
            if (r < l) r = l;
            if (t < b) t = b;
            return new BBox(l, b, r, t);
        }

        public BBox Expand(double d)
        {
            return new BBox(Llx - d, Lly - d, Urx + d, Ury + d);
        }

        public BBox Offset(double dx, double dy)
        {
            return new BBox(Llx + dx, Lly + dy, Urx + dx, Ury + dy);
        }

        /// <summary>o が（許容差 tol の範囲で）この長方形の中に収まるか。</summary>
        public bool Contains(BBox o, double tol)
        {
            return o.Llx >= Llx - tol && o.Lly >= Lly - tol && o.Urx <= Urx + tol && o.Ury <= Ury + tol;
        }

        /// <summary>
        /// 外向きに整数へ丸める（中身が切れないようにするため）。
        /// 浮動小数の誤差で 283.0000001 のようになった値を 284 にしないよう、ごく小さい差は整数に寄せる。
        /// </summary>
        public BBox RoundOutward()
        {
            return new BBox(FloorTol(Llx), FloorTol(Lly), CeilTol(Urx), CeilTol(Ury));
        }

        static double FloorTol(double v)
        {
            double r = Math.Round(v);
            if (Math.Abs(v - r) < 1e-4) return r;
            return Math.Floor(v);
        }

        static double CeilTol(double v)
        {
            double r = Math.Round(v);
            if (Math.Abs(v - r) < 1e-4) return r;
            return Math.Ceiling(v);
        }

        public string ToIntegerString()
        {
            BBox r = RoundOutward();
            return string.Format(CultureInfo.InvariantCulture, "{0} {1} {2} {3}",
                (long)r.Llx, (long)r.Lly, (long)r.Urx, (long)r.Ury);
        }

        public string ToHiResString()
        {
            return Num(Llx) + " " + Num(Lly) + " " + Num(Urx) + " " + Num(Ury);
        }

        public static string Num(double v)
        {
            if (Math.Abs(v) < 5e-5) v = 0; // "-0" を出さない
            return v.ToString("0.####", CultureInfo.InvariantCulture);
        }

        public const double PtPerMm = 72.0 / 25.4;

        public static double PtToMm(double pt) { return pt / PtPerMm; }
        public static double MmToPt(double mm) { return mm * PtPerMm; }

        public override string ToString()
        {
            return "[" + ToHiResString() + "]";
        }

        /// <summary>"0 0 283.5 170.1" のような 4 つの数を読む。読めなければ false。</summary>
        public static bool TryParse(string s, out BBox box)
        {
            box = new BBox();
            if (s == null) return false;
            string[] parts = s.Trim().Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 4) return false;
            double[] v = new double[4];
            for (int i = 0; i < 4; i++)
            {
                if (!double.TryParse(parts[i], NumberStyles.Float, CultureInfo.InvariantCulture, out v[i])) return false;
                if (double.IsNaN(v[i]) || double.IsInfinity(v[i])) return false;
            }
            box = new BBox(v[0], v[1], v[2], v[3]);
            return true;
        }
    }
}
