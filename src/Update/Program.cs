using System;
using System.Collections.Generic;
using System.Reflection;
using PptxEps.Core;
using PptxEps.Setup;

namespace PptxEps.Update
{
    /// <summary>窓を出さない小さなプログラム。引数 --auto：自動更新、--selftest：自己試験。</summary>
    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            SafeStart.Begin(true);
            Log.Component = "update";
            try
            {
                List<string> a = Cli.Init(args);
                if (a.Contains("--selftest")) return SelfTest.Run();
                if (a.Contains("--auto")) return Updater.Run();
                return 2;
            }
            catch (Exception ex) { Log.Error("Main", ex); return 1; }
        }
    }
}
