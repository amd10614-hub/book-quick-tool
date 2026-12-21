using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("SG Book填表工具")]
[assembly: System.Reflection.AssemblyProduct("SG Book填表工具")]
[assembly: System.Reflection.AssemblyVersion(SGFill.MainForm.VersionNumber + ".0")]
[assembly: System.Reflection.AssemblyFileVersion(SGFill.MainForm.VersionNumber + ".0")]
[assembly: System.Reflection.AssemblyInformationalVersion(SGFill.MainForm.VersionNumber)]
[assembly: System.Reflection.AssemblyDescription("SG Book填表工具")]
[assembly: System.Reflection.AssemblyCompany("")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.5", FrameworkDisplayName = ".NET Framework 4.5")]
[assembly: System.Reflection.AssemblyCopyright("Copyright © 2026")]

namespace SGFill
{
    static class Program
    {
        [DllImport("user32.dll")]
        static extern bool SetProcessDPIAware();

        [STAThread]
        static void Main(string[] args)
        {
            try { if (Environment.OSVersion.Platform == PlatformID.Win32NT && Environment.OSVersion.Version.Major >= 6) SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += (s, e) => MessageBox.Show("發生錯誤：\n" + e.Exception.Message, MainForm.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            Application.Run(new MainForm(args));
        }
    }
}
