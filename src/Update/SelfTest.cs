using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Xml;
using PptxEps.Core;

namespace PptxEps.Update
{
    /// <summary>
    /// 自分と同じフォルダにあるもの一式が、この PC で動くかを確かめる（pptXepsUpdate.exe --selftest）。
    /// 登録を切り替える前に、新しい版のものを動かす。レジストリには触らない。
    /// </summary>
    static class SelfTest
    {
        public static int Run()
        {
            try
            {
                CheckAddIn();
                CheckViewer();
                CheckGhostscript();
                Log.Write("自己試験: 問題なし（" + AppInfo.Version + "）");
                return 0;
            }
            catch (Exception ex) { Log.Error("自己試験", ex); return 1; }
        }

        static void Must(bool ok, string what) { if (!ok) throw new InvalidOperationException(what); }

        static Assembly LoadSameVersion(string name)
        {
            Assembly a = Assembly.LoadFrom(Path.Combine(AppInfo.InstallDir, name));
            string v = ((AssemblyFileVersionAttribute)a.GetCustomAttributes(typeof(AssemblyFileVersionAttribute), false)[0]).Version;
            Must(v == AppInfo.Version + ".0", name + " の版が違う: " + v);
            return a;
        }

        static void CheckAddIn()
        {
            Type t = LoadSameVersion(Registered.AddInDll).GetType(Registered.ClassName, true);
            Must(t.GUID == new Guid(Registered.Clsid), "アドインの GUID が違う");
            Must(t.Assembly.GetName().Version == new Version(1, 0, 0, 0), "AssemblyVersion は 1.0.0.0 のまま変えない");
            object o = Activator.CreateInstance(t);
            string xml = (string)t.GetMethod("GetCustomUI").Invoke(o, new object[] { "Microsoft.PowerPoint.Presentation" });
            XmlDocument d = new XmlDocument();
            d.LoadXml(xml);
            // リボンから名前で呼ばれるものが、全部あるか（ないと、そのボタンだけが動かない）
            int calls = 0;
            foreach (XmlAttribute a in d.SelectNodes("//@*"))
            {
                if (!a.Name.StartsWith("on", StringComparison.Ordinal) && !a.Name.StartsWith("get", StringComparison.Ordinal)) continue;
                Must(t.GetMethod(a.Value) != null, "リボンの " + a.Value + " がない");
                calls++;
            }
            Must(calls > 5, "リボンの中身がおかしい");
        }

        static void CheckViewer()
        {
            LoadSameVersion(Registered.ViewerExe);
        }

        static void CheckGhostscript()
        {
            GhostscriptInfo gs = Ghostscript.Find();
            using (TempDir t = new TempDir("conv"))
            {
                File.WriteAllBytes(t.File("a.eps"), Encoding.ASCII.GetBytes("%!PS-Adobe-3.0 EPSF-3.0\n%%BoundingBox: 0 0 60 40\n%%EndComments\n10 10 30 20 rectfill\nshowpage\n%%EOF\n"));
                GsResult r = Ghostscript.Run(gs, new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bbox", "-dEPSCrop", "a.eps" }, t.Path, 60000, CancellationToken.None);
                BBox b;
                Must(r.Ok && Ghostscript.TryParseBBoxOutput(r.StdErr, out b) && Math.Abs(b.Llx - 10) < 0.1 && Math.Abs(b.Urx - 40) < 0.1, "bbox: " + r.Describe());
                r = Ghostscript.Run(gs, new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=bmp16m", "-dEPSCrop", "-r72", "-sOutputFile=a.bmp", "a.eps" }, t.Path, 60000, CancellationToken.None);
                Must(r.Ok, "bmp: " + r.Describe());
                using (Bitmap m = new Bitmap(t.File("a.bmp")))
                    Must(m.Width == 60 && m.Height == 40 && m.GetPixel(25, 20).R == 0 && m.GetPixel(2, 2).R == 255, "描いた絵がおかしい");
                // 書き出しで使う、EPS を作る処理
                r = Ghostscript.Run(gs, new[] { "-q", "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=eps2write", "-dEPSCrop", "-sOutputFile=b.eps", "a.eps" }, t.Path, 60000, CancellationToken.None);
                Must(r.Ok && File.ReadAllText(t.File("b.eps"), Encoding.ASCII).StartsWith("%!PS-Adobe-3.0 EPSF", StringComparison.Ordinal), "eps: " + r.Describe());
            }
        }
    }
}
