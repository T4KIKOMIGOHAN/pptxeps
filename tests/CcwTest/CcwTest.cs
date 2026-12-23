using System;
using System.Reflection;
using System.Runtime.InteropServices;
using PptxEps.Core;

// Office と同じく、ネイティブの COM のインターフェース（vtable）経由でアドインの OnConnection を呼ぶ試験。
// 使い方: CcwTest-x64.exe [null|empty]（32 ビット版の Office の分は CcwTest-x86.exe）
// 試験用の場所（PPTXEPS_TEST_ROOT と PPTXEPS_TEST_REG）が指定されていれば、このプロセスの中だけ HKCR をそこに向けて、
// mscoree.dll に直接頼んで作る（登録の Assembly・Class・CodeBase を読んで DLL を読み込むのは mscoree.dll なので、そこは本物と同じ道を通る。
// COM 本体は、向きを変えた HKCR を見てくれない）。指定がなければ、CoCreateInstance で本物の登録から作る。
static class CcwTest
{
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    delegate int OnConnectionFn(IntPtr self, IntPtr app, int mode, IntPtr addin, IntPtr ppsa);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    delegate int OnDisconnectionFn(IntPtr self, int mode, IntPtr ppsa);

    [DllImport("oleaut32.dll")]
    static extern IntPtr SafeArrayCreateVector(ushort vt, int lowerBound, uint elements);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)]
    static extern int RegOpenKeyExW(IntPtr h, string sub, int opt, int sam, out IntPtr k);
    [DllImport("advapi32.dll")]
    static extern int RegOverridePredefKey(IntPtr h, IntPtr k);
    [DllImport("ole32.dll")]
    static extern int CoCreateInstance(ref Guid clsid, IntPtr outer, int ctx, ref Guid iid, out IntPtr p);

    [DllImport("mscoree.dll")]
    static extern int DllGetClassObject(ref Guid clsid, ref Guid iid, out IntPtr p);
    [ComImport, Guid("00000001-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IClassFactory { [PreserveSig] int CreateInstance(IntPtr outer, ref Guid iid, out IntPtr p); [PreserveSig] int LockServer(bool l); }

    static readonly IntPtr HKCR = new IntPtr(unchecked((int)0x80000000)), HKCU = new IntPtr(unchecked((int)0x80000001));

    static int Main(string[] args)
    {
        string kind = args.Length > 0 ? args[0] : "empty";
        // COM の部品を先に読み込んでおく（向きを変えたあとだと、見つからないものがある）
        object dummy = Activator.CreateInstance(Type.GetTypeFromProgID("Scripting.Dictionary"));
        if (Places.Redirected)
        {
            IntPtr k;
            // 32 ビットのプロセスが見るのは Wow6432Node の下。本物の HKCR では Windows がすり替えるが、向きを変えた先ではすり替わらない
            string classes = Places.Reg(@"Software\Classes") + (IntPtr.Size == 4 ? @"\Wow6432Node" : "");
            int rc = RegOpenKeyExW(HKCU, classes, 0, 0x20019, out k);
            if (rc == 0) rc = RegOverridePredefKey(HKCR, k);
            Console.WriteLine("HKCR -> test root rc=" + rc);
            if (rc != 0) return 2;
        }
        Guid clsid = new Guid(Registered.Clsid), iunk = new Guid("00000000-0000-0000-C000-000000000046");
        IntPtr unk;
        int hr;
        if (Places.Redirected)
        {
            Guid icf = new Guid("00000001-0000-0000-C000-000000000046");
            IntPtr f;
            hr = DllGetClassObject(ref clsid, ref icf, out f);
            unk = IntPtr.Zero;
            if (hr == 0) hr = ((IClassFactory)Marshal.GetObjectForIUnknown(f)).CreateInstance(IntPtr.Zero, ref iunk, out unk);
        }
        else hr = CoCreateInstance(ref clsid, IntPtr.Zero, 1, ref iunk, out unk);
        Console.WriteLine("create hr=0x" + hr.ToString("X8") + " (" + IntPtr.Size * 8 + " bit)");
        if (hr != 0) return 1;
        object o = Marshal.GetObjectForIUnknown(unk);
        Console.WriteLine("created: " + o.GetType().FullName + " from " + o.GetType().Assembly.Location);
        Type itfType = o.GetType().Assembly.GetType("PptxEps.AddIn.IDTExtensibility2");
        IntPtr itf = Marshal.GetComInterfaceForObject(o, itfType);
        IntPtr vtbl = Marshal.ReadIntPtr(itf);
        OnConnectionFn onConn = (OnConnectionFn)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(vtbl, 7 * IntPtr.Size), typeof(OnConnectionFn));
        OnDisconnectionFn onDisc = (OnDisconnectionFn)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(vtbl, 8 * IntPtr.Size), typeof(OnDisconnectionFn));

        IntPtr disp = Marshal.GetIDispatchForObject(dummy);
        IntPtr sa = kind == "null" ? IntPtr.Zero : SafeArrayCreateVector(12 /* VT_VARIANT */, 0, 0);
        IntPtr ppsa = Marshal.AllocHGlobal(IntPtr.Size);
        Marshal.WriteIntPtr(ppsa, sa);
        Console.WriteLine("calling OnConnection (" + kind + ")");
        hr = onConn(itf, disp, 1, disp, ppsa);
        Console.WriteLine("OnConnection hr=0x" + hr.ToString("X8"));
        int hr2 = onDisc(itf, 0, ppsa);
        Console.WriteLine("OnDisconnection hr=0x" + hr2.ToString("X8"));
        return hr == 0 && hr2 == 0 ? 0 : 1;
    }
}
