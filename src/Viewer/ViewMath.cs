using System;
using PptxEps.Core;

namespace PptxEps.Viewer
{
    /// <summary>
    /// 表示の位置と倍率（画面の部品から切り離した計算だけ。試験しやすくするため）。
    /// 図の座標は pt（y は上向き）、画面の座標は DIP（1/96 inch、y は下向き）。
    /// 画面の点 = (OffsetX + x × Scale, OffsetY − y × Scale)
    /// </summary>
    public sealed class ViewState
    {
        /// <summary>倍率 100%（実寸）のときの Scale。1 pt = 1/72 inch、1 DIP = 1/96 inch。</summary>
        public const double ActualSize = 96.0 / 72.0;
        public const double MinZoom = 0.02;   // 2%
        public const double MaxZoom = 64.0;   // 6400%

        public double Scale = ActualSize;
        public double OffsetX;
        public double OffsetY;

        public double Zoom { get { return Scale / ActualSize; } }

        public double ToScreenX(double x) { return OffsetX + x * Scale; }
        public double ToScreenY(double y) { return OffsetY - y * Scale; }
        public double ToDocX(double sx) { return (sx - OffsetX) / Scale; }
        public double ToDocY(double sy) { return (OffsetY - sy) / Scale; }

        /// <summary>図の範囲 r が、余白 pad を残して画面 (vw × vh) に収まるようにする。</summary>
        public void Fit(BBox r, double vw, double vh, double pad)
        {
            if (r.IsEmpty || vw <= 1 || vh <= 1) return;
            double aw = Math.Max(1, vw - 2 * pad);
            double ah = Math.Max(1, vh - 2 * pad);
            double s = Math.Min(aw / r.Width, ah / r.Height);
            Scale = ClampScale(s);
            CenterOn((r.Llx + r.Urx) / 2, (r.Lly + r.Ury) / 2, vw, vh);
        }

        /// <summary>図の点 (x, y) を画面の真ん中にする。</summary>
        public void CenterOn(double x, double y, double vw, double vh)
        {
            OffsetX = vw / 2 - x * Scale;
            OffsetY = vh / 2 + y * Scale;
        }

        /// <summary>画面の点 (sx, sy) の下にある図の点を動かさずに、倍率を factor 倍にする。</summary>
        public void ZoomAt(double factor, double sx, double sy)
        {
            if (factor <= 0 || double.IsNaN(factor) || double.IsInfinity(factor)) return;
            SetScaleAt(Scale * factor, sx, sy);
        }

        public void SetScaleAt(double newScale, double sx, double sy)
        {
            double x = ToDocX(sx), y = ToDocY(sy);
            Scale = ClampScale(newScale);
            OffsetX = sx - x * Scale;
            OffsetY = sy + y * Scale;
        }

        public void Pan(double dx, double dy)
        {
            OffsetX += dx;
            OffsetY += dy;
        }

        public static double ClampScale(double s)
        {
            if (double.IsNaN(s) || double.IsInfinity(s) || s <= 0) return ActualSize;
            return Math.Max(MinZoom * ActualSize, Math.Min(MaxZoom * ActualSize, s));
        }

        /// <summary>
        /// 図が画面の外へ行ってしまわないよう、図の範囲 r の少なくとも keep DIP が画面に残るようにする。
        /// 図が画面より小さいときは、そのまま（自由に動かせる）で、端から外へ出すぎないようにだけする。
        /// </summary>
        public void Clamp(BBox r, double vw, double vh, double keep)
        {
            if (r.IsEmpty || vw <= 1 || vh <= 1) return;
            double left = ToScreenX(r.Llx), right = ToScreenX(r.Urx);
            double top = ToScreenY(r.Ury), bottom = ToScreenY(r.Lly);
            double kx = Math.Min(keep, (right - left) / 2);
            double ky = Math.Min(keep, (bottom - top) / 2);
            if (right < kx) OffsetX += kx - right;
            if (left > vw - kx) OffsetX -= left - (vw - kx);
            if (bottom < ky) OffsetY += ky - bottom;
            if (top > vh - ky) OffsetY -= top - (vh - ky);
        }

        /// <summary>今の画面に見えている図の範囲（pt）。</summary>
        public BBox Visible(double vw, double vh)
        {
            return new BBox(ToDocX(0), ToDocY(vh), ToDocX(vw), ToDocY(0));
        }

        /// <summary>2 つの範囲の重なり。重ならなければ false。</summary>
        public static bool Intersect(BBox a, BBox b, out BBox r)
        {
            double l = Math.Max(a.Llx, b.Llx), bo = Math.Max(a.Lly, b.Lly);
            double ri = Math.Min(a.Urx, b.Urx), t = Math.Min(a.Ury, b.Ury);
            if (ri - l <= 1e-9 || t - bo <= 1e-9) { r = new BBox(); return false; }
            r = new BBox(l, bo, ri, t);
            return true;
        }

        /// <summary>倍率を「きりのよい」段に進める（ボタンの拡大・縮小用）。</summary>
        public static double NextZoomStep(double zoom, bool up)
        {
            double[] steps = { 0.02, 0.05, 0.1, 0.25, 0.5, 0.75, 1, 1.5, 2, 3, 4, 6, 8, 12, 16, 24, 32, 48, 64 };
            if (up)
            {
                foreach (double s in steps) if (s > zoom * 1.001) return s;
                return steps[steps.Length - 1];
            }
            for (int i = steps.Length - 1; i >= 0; i--) if (steps[i] < zoom * 0.999) return steps[i];
            return steps[0];
        }
    }
}
