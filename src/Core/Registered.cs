namespace PptxEps.Core
{
    /// <summary>
    /// Windows に登録する名前。アドイン本体、インストーラ、起動役、更新、試験が同じものを使う。
    /// 変えると、前に入れたものの登録が残ってしまうので、変えないこと。
    /// </summary>
    public static class Registered
    {
        public const string Clsid = "B7E4D2F1-93A6-4C5D-8E27-5F10A9C46D38";
        public const string ProgId = "pptxeps.Connect";
        public const string ClassName = "PptxEps.AddIn.Connect";
        public const string EpsFile = "pptxeps.EpsFile";

        public const string AddInDll = "pptxeps.AddIn.dll";
        public const string ViewerExe = "pptXepsViewer.exe";
        public const string UpdateExe = "pptXepsUpdate.exe";
        public const string UninstallExe = "pptXepsUninstall.exe";
    }
}
