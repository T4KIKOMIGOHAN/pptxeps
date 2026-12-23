using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace PptxEps.AddIn
{
    /// <summary>リボンのボタンの絵を描く（画像ファイルを持たないで済むように、その場で描く）。</summary>
    public static class Icons
    {
        static readonly Color Blue = Color.FromArgb(31, 94, 140);
        static readonly Color Frame = Color.FromArgb(214, 66, 120);
        static readonly Color Gray = Color.FromArgb(96, 96, 96);

        public static Bitmap Create(string id, int size)
        {
            Bitmap bmp = new Bitmap(size, size, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                float s = size / 32f;
                g.ScaleTransform(s, s);
                switch (id)
                {
                    case "export": DrawExport(g); break;
                    case "slide": DrawSlideMode(g); break;
                    case "figure": DrawFigureMode(g); break;
                    case "viewer": DrawViewer(g); break;
                    default: DrawInfo(g); break;
                }
            }
            return bmp;
        }

        static void DrawExport(Graphics g)
        {
            // 紙（右上が折れたページ）
            using (GraphicsPath p = new GraphicsPath())
            {
                p.AddLines(new[] { new PointF(5, 2), new PointF(20, 2), new PointF(27, 9), new PointF(27, 30), new PointF(5, 30) });
                p.CloseFigure();
                using (Brush b = new SolidBrush(Color.White)) g.FillPath(b, p);
                using (Pen pen = new Pen(Gray, 1.5f)) g.DrawPath(pen, p);
            }
            using (Pen pen = new Pen(Gray, 1.2f)) g.DrawLines(pen, new[] { new PointF(20, 2), new PointF(20, 9), new PointF(27, 9) });
            // EPS の帯
            using (Brush b = new SolidBrush(Blue)) g.FillRectangle(b, 1, 15, 22, 11);
            using (Font f = new Font("Segoe UI", 8.5f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat sf = new StringFormat())
            {
                sf.Alignment = StringAlignment.Center; sf.LineAlignment = StringAlignment.Center;
                g.DrawString("EPS", f, Brushes.White, new RectangleF(1, 15.5f, 22, 11), sf);
            }
        }

        static void DashedFrame(Graphics g, RectangleF r)
        {
            using (Pen pen = new Pen(Frame, 2f))
            {
                pen.DashStyle = DashStyle.Dash;
                g.DrawRectangle(pen, r.X, r.Y, r.Width, r.Height);
            }
        }

        static void SmallFigure(Graphics g, float x, float y)
        {
            using (Pen pen = new Pen(Blue, 2f))
            {
                g.DrawRectangle(pen, x, y, 8, 6);
                g.DrawLine(pen, x + 8, y + 3, x + 13, y + 3);
                g.DrawEllipse(pen, x + 13, y, 6, 6);
            }
        }

        static void DrawSlideMode(Graphics g)
        {
            using (Brush b = new SolidBrush(Color.White)) g.FillRectangle(b, 2, 6, 28, 20);
            using (Pen pen = new Pen(Gray, 1f)) g.DrawRectangle(pen, 2, 6, 28, 20);
            SmallFigure(g, 7, 13);
            DashedFrame(g, new RectangleF(3, 7, 26, 18));
        }

        static void DrawFigureMode(Graphics g)
        {
            using (Brush b = new SolidBrush(Color.White)) g.FillRectangle(b, 2, 6, 28, 20);
            using (Pen pen = new Pen(Gray, 1f)) g.DrawRectangle(pen, 2, 6, 28, 20);
            SmallFigure(g, 7, 13);
            DashedFrame(g, new RectangleF(4.5f, 10.5f, 21, 11));
        }

        static void DrawViewer(Graphics g)
        {
            using (Brush b = new SolidBrush(Color.White)) g.FillRectangle(b, 3, 3, 20, 24);
            using (Pen pen = new Pen(Gray, 1.5f)) g.DrawRectangle(pen, 3, 3, 20, 24);
            using (Pen pen = new Pen(Blue, 3f))
            {
                g.DrawEllipse(pen, 11, 11, 12, 12);
                pen.StartCap = LineCap.Round; pen.EndCap = LineCap.Round;
                g.DrawLine(pen, 21.5f, 21.5f, 28, 28);
            }
        }

        static void DrawInfo(Graphics g)
        {
            using (Brush b = new SolidBrush(Blue)) g.FillEllipse(b, 3, 3, 26, 26);
            using (Font f = new Font("Georgia", 18f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat sf = new StringFormat())
            {
                sf.Alignment = StringAlignment.Center; sf.LineAlignment = StringAlignment.Center;
                g.DrawString("i", f, Brushes.White, new RectangleF(3, 4, 26, 26), sf);
            }
        }
    }

    /// <summary>画像を Office に渡せる形（IPictureDisp）にする。</summary>
    internal sealed class PictureConverter : AxHost
    {
        PictureConverter() : base("") { }

        public static object ToPictureDisp(Image image)
        {
            return GetIPictureDispFromPicture(image);
        }
    }
}
