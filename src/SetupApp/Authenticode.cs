using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace PptxEps.Setup
{
    /// <summary>
    /// 実行ファイルに付いている署名（Authenticode）を調べる。取ってきた Microsoft のインストーラを、実行する前に確かめるのに使う。
    /// 調べるのは、開いているファイルそのもの（名前で開き直さない）。呼ぶ側が書き込めない形で開いたままにしておけば、
    /// 調べたものと実行するものが同じになる。
    /// </summary>
    sealed class Authenticode
    {
        /// <summary>WinVerifyTrust の結果。0 なら、署名は有効で、信頼されている証明書につながっている。</summary>
        public int Error;
        /// <summary>署名した人の証明書の、組織の名前（O）。</summary>
        public string Organization = "";
        /// <summary>証明書の鎖の根が、Microsoft の根か。Windows が持っている根の公開鍵と比べるので、名前だけまねても通らない。</summary>
        public bool MicrosoftRoot;
        /// <summary>失効しているかを調べられたか（つながらないなどで調べられないことがある）。</summary>
        public bool RevocationChecked;

        const string Microsoft = "Microsoft Corporation";

        /// <summary>Microsoft の署名として受け付けられない理由。受け付けるなら null。</summary>
        public string WhyNotMicrosoft
        {
            get
            {
                if (Error != 0) return "署名が有効ではない（0x" + Error.ToString("X8") + "）";
                if (Organization != Microsoft) return "署名した組織が違う（" + Organization + "）";
                if (!MicrosoftRoot) return "証明書の根が Microsoft のものではない";
                return null;
            }
        }

        /// <summary>online：失効の情報を取りに行ってよい（false なら、この PC にもうある情報だけで調べる）。</summary>
        public static Authenticode Read(FileStream file, bool online)
        {
            Authenticode a = Verify(file, true, online);
            // 失効の情報が取れなかっただけのときは、失効のほかを確かめる。失効しているとわかったとき（CERT_E_REVOKED）は、ここに来ない
            if (a.Error == RevocationFailure || a.Error == NoRevocationCheck || a.Error == RevocationOffline) a = Verify(file, false, online);
            return a;
        }

        const int RevocationFailure = unchecked((int)0x800B010E), NoRevocationCheck = unchecked((int)0x80092012), RevocationOffline = unchecked((int)0x80092013);

        static Authenticode Verify(FileStream file, bool revocation, bool online)
        {
            Authenticode a = new Authenticode();
            FileInfoW fi = new FileInfoW();
            fi.cbStruct = Marshal.SizeOf(typeof(FileInfoW));
            fi.pcwszFilePath = file.Name;
            fi.hFile = file.SafeFileHandle.DangerousGetHandle();
            IntPtr p = Marshal.AllocHGlobal(fi.cbStruct);
            try
            {
                Marshal.StructureToPtr(fi, p, false);
                TrustData d = new TrustData();
                d.cbStruct = Marshal.SizeOf(typeof(TrustData));
                d.dwUIChoice = 2;                         // WTD_UI_NONE
                d.fdwRevocationChecks = revocation ? 1 : 0; // WTD_REVOKE_WHOLECHAIN
                d.dwUnionChoice = 1;                      // WTD_CHOICE_FILE
                d.pFile = p;
                d.dwStateAction = 1;                      // WTD_STATEACTION_VERIFY
                d.dwProvFlags = 0x2000                    // WTD_DISABLE_MD2_MD4
                    | (revocation ? 0x80 : 0x10)          // WTD_REVOCATION_CHECK_CHAIN_EXCLUDE_ROOT / WTD_REVOCATION_CHECK_NONE
                    | (online ? 0 : 0x1000);              // WTD_CACHE_ONLY_URL_RETRIEVAL
                Guid action = new Guid("00AAC56B-CD44-11d0-8CC2-00C04FC295EE"); // WINTRUST_ACTION_GENERIC_VERIFY_V2
                IntPtr noWindow = new IntPtr(-1);
                try
                {
                    a.Error = WinVerifyTrust(noWindow, ref action, ref d);
                    a.RevocationChecked = revocation && a.Error == 0;
                    if (a.Error == 0) a.ReadSigner(d.hWVTStateData);
                }
                finally
                {
                    d.dwStateAction = 2;                  // WTD_STATEACTION_CLOSE
                    WinVerifyTrust(noWindow, ref action, ref d);
                }
            }
            finally
            {
                Marshal.DestroyStructure(p, typeof(FileInfoW));
                Marshal.FreeHGlobal(p);
                GC.KeepAlive(file);
            }
            return a;
        }

        /// <summary>WinVerifyTrust が実際に使った証明書と鎖から読む（自分で鎖を作り直すと、別のものを見てしまうおそれがある）。</summary>
        void ReadSigner(IntPtr state)
        {
            IntPtr prov = WTHelperProvDataFromStateData(state);
            IntPtr sgnr = prov == IntPtr.Zero ? IntPtr.Zero : WTHelperGetProvSignerFromChain(prov, 0, false, 0);
            IntPtr cert = sgnr == IntPtr.Zero ? IntPtr.Zero : WTHelperGetProvCertFromChain(sgnr, 0);
            if (cert == IntPtr.Zero) return; // 組織も根も空のままなので、受け付けない
            IntPtr context = ((ProviderCert)Marshal.PtrToStructure(cert, typeof(ProviderCert))).pCert;
            StringBuilder sb = new StringBuilder(512);
            CertGetNameStringW(context, 3, 0, "2.5.4.10", sb, sb.Capacity); // CERT_NAME_ATTR_TYPE、szOID_ORGANIZATION_NAME
            Organization = sb.ToString();
            IntPtr chain = ((ProviderSigner)Marshal.PtrToStructure(sgnr, typeof(ProviderSigner))).pChainContext;
            // CHECK_APPLICATION_ROOT を付けると、2011 年の根（今の vc_redist の根）を調べる。付けないと、それより前の根を調べる
            MicrosoftRoot = chain != IntPtr.Zero && (RootPolicy(chain, 0) || RootPolicy(chain, 0x20000));
        }

        static bool RootPolicy(IntPtr chain, int flags)
        {
            PolicyPara para = new PolicyPara();
            para.cbSize = Marshal.SizeOf(typeof(PolicyPara));
            para.dwFlags = flags;
            PolicyStatus status = new PolicyStatus();
            status.cbSize = Marshal.SizeOf(typeof(PolicyStatus));
            return CertVerifyCertificateChainPolicy(new IntPtr(7), chain, ref para, ref status) && status.dwError == 0; // CERT_CHAIN_POLICY_MICROSOFT_ROOT
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct FileInfoW
        {
            public int cbStruct;
            [MarshalAs(UnmanagedType.LPWStr)] public string pcwszFilePath;
            public IntPtr hFile, pgKnownSubject;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct TrustData
        {
            public int cbStruct;
            public IntPtr pPolicyCallbackData, pSIPClientData;
            public int dwUIChoice, fdwRevocationChecks, dwUnionChoice;
            public IntPtr pFile;
            public int dwStateAction;
            public IntPtr hWVTStateData, pwszURLReference;
            public int dwProvFlags, dwUIContext;
            public IntPtr pSignatureSettings;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct ProviderCert { public int cbStruct; public IntPtr pCert; }

        [StructLayout(LayoutKind.Sequential)]
        struct ProviderSigner
        {
            public int cbStruct, verifyAsOfLow, verifyAsOfHigh, csCertChain;
            public IntPtr pasCertChain;
            public int dwSignerType;
            public IntPtr psSigner;
            public int dwError, csCounterSigners;
            public IntPtr pasCounterSigners, pChainContext;
        }

        [StructLayout(LayoutKind.Sequential)]
        struct PolicyPara { public int cbSize, dwFlags; public IntPtr pvExtra; }

        [StructLayout(LayoutKind.Sequential)]
        struct PolicyStatus { public int cbSize, dwError, lChainIndex, lElementIndex; public IntPtr pvExtra; }

        [DllImport("wintrust.dll")]
        static extern int WinVerifyTrust(IntPtr hwnd, ref Guid action, ref TrustData data);
        [DllImport("wintrust.dll")]
        static extern IntPtr WTHelperProvDataFromStateData(IntPtr state);
        [DllImport("wintrust.dll")]
        static extern IntPtr WTHelperGetProvSignerFromChain(IntPtr prov, int signer, bool counterSigner, int counterIndex);
        [DllImport("wintrust.dll")]
        static extern IntPtr WTHelperGetProvCertFromChain(IntPtr signer, int index);
        [DllImport("crypt32.dll")]
        static extern bool CertVerifyCertificateChainPolicy(IntPtr policy, IntPtr chain, ref PolicyPara para, ref PolicyStatus status);
        [DllImport("crypt32.dll", CharSet = CharSet.Unicode)]
        static extern int CertGetNameStringW(IntPtr cert, int type, int flags, [MarshalAs(UnmanagedType.LPStr)] string oid, StringBuilder name, int size);
    }
}
