using System.Reflection;
using System.Runtime.InteropServices;

[assembly: AssemblyDescription("PowerPoint のスライドを EPS で書き出し、EPS を見るためのソフト")]
[assembly: AssemblyProduct("pptXeps")]
// 1.0.0.0 のまま変えない（AppInfo.Version を参照）。
// 版（version.txt）、作者（author.txt）、題（exe ごと）は、build.ps1 が書き足す
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: ComVisible(false)]
// Windows の DLL は System32 からだけ読む（Setup を落としたフォルダなどに、同じ名前の DLL が置いてあっても使わない）
[assembly: DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
