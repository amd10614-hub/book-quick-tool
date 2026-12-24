using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace SGFill
{
    /// <summary>
    /// 自動更新：從 GitHub (book-quick-tool 的 sg-book-tool 分支) 讀 versionSG.txt
    ///   第 1 行 = 版本號 (例如 1.5.4)
    ///   另一行 sha256: 新版 exe 的 SHA-256 (下載後核對，不符就不更新)
    /// 換檔方式：執行中的 exe 可以改名 → 舊檔改名成 .old，新檔放回原檔名，重新開啟；不用 bat 檔。
    /// </summary>
    static class Updater
    {
        const string Base = "https://raw.githubusercontent.com/amd10614-hub/book-quick-tool/sg-book-tool/";
        const string VersionUrl = Base + "versionSG.txt";
        static readonly string ExeUrl = Base + "releases/" + Uri.EscapeDataString("SG Book填表工具") + "/" + Uri.EscapeDataString("SG Book填表工具.exe");
        public const string Page = "https://github.com/amd10614-hub/book-quick-tool/tree/sg-book-tool/releases";

        public class Info { public string Version = ""; public string Sha = ""; }

        static WebClient Client()
        {
            try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { }   // TLS 1.2 (.NET 4.5)
            var wc = new WebClient { Encoding = Encoding.UTF8 };
            wc.Headers[HttpRequestHeader.UserAgent] = "SG-Book-Tool/" + MainForm.VersionNumber;
            wc.Headers[HttpRequestHeader.CacheControl] = "no-cache";
            try { wc.Proxy = WebRequest.GetSystemWebProxy(); wc.Proxy.Credentials = CredentialCache.DefaultCredentials; } catch { }
            return wc;
        }

        public static Info Check()
        {
            using (var wc = Client())
            {
                string txt = wc.DownloadString(VersionUrl + "?t=" + DateTime.Now.Ticks);
                var lines = txt.Replace("\r", "").Split('\n');
                var i = new Info { Version = lines[0].Trim() };
                foreach (var l in lines)
                {
                    string t = l.Trim().ToLowerInvariant();
                    if (t.StartsWith("sha256:")) t = t.Substring(7).Trim();
                    if (System.Text.RegularExpressions.Regex.IsMatch(t, "^[0-9a-f]{64}$")) i.Sha = t;
                }
                return i;
            }
        }

        /// <summary>a &gt; b ?</summary>
        public static bool Newer(string a, string b)
        {
            Version va, vb;
            if (!System.Version.TryParse(Fix(a), out va) || !System.Version.TryParse(Fix(b), out vb)) return false;
            return va > vb;
        }
        static string Fix(string v) { v = (v ?? "").Trim().TrimStart('v', 'V'); return v.Contains(".") ? v : v + ".0"; }

        public static string ExePath { get { return Application.ExecutablePath; } }

        /// <summary>下載並換檔。成功回傳 "" ；失敗回傳原因。</summary>
        public static string Install(Info info)
        {
            string exe = ExePath, dir = Path.GetDirectoryName(exe);
            string tmp = exe + ".download", old = exe + ".old";
            try
            {
                using (var wc = Client()) wc.DownloadFile(ExeUrl + "?t=" + DateTime.Now.Ticks, tmp);
                byte[] head = new byte[2];
                using (var fs = File.OpenRead(tmp)) { if (fs.Length < 50000 || fs.Read(head, 0, 2) != 2 || head[0] != 'M' || head[1] != 'Z') throw new Exception("下載的檔案不是程式檔"); }
                if (info.Sha.Length != 64) throw new Exception("版本檔沒有 SHA-256，無法核對檔案，已停止更新");
                {
                    string got;
                    using (var sha = SHA256.Create()) using (var fs = File.OpenRead(tmp)) got = BitConverter.ToString(sha.ComputeHash(fs)).Replace("-", "").ToLowerInvariant();
                    if (got != info.Sha) throw new Exception("檔案核對 (SHA-256) 不符，已停止更新");
                }
                if (File.Exists(old)) File.Delete(old);
                File.Move(exe, old);
                try { File.Move(tmp, exe); }
                catch { File.Move(old, exe); throw; }
                return "";
            }
            catch (UnauthorizedAccessException) { Clean(tmp); return "沒有權限改寫程式所在資料夾：\n" + dir; }
            catch (Exception ex) { Clean(tmp); return ex.Message; }
        }

        static void Clean(string f) { try { if (File.Exists(f)) File.Delete(f); } catch { } }

        /// <summary>啟動時刪掉上次更新留下的 .old / .download</summary>
        public static void CleanupOld()
        {
            ThreadPool.QueueUserWorkItem(_ =>
            {
                for (int i = 0; i < 10; i++)
                {
                    try
                    {
                        Clean(ExePath + ".download");
                        if (File.Exists(ExePath + ".old")) File.Delete(ExePath + ".old");
                        return;
                    }
                    catch { Thread.Sleep(1000); }   // 舊程式可能還在關閉
                }
            });
        }

        public static void Restart(string[] args)
        {
            var psi = new ProcessStartInfo(ExePath) { UseShellExecute = false, WorkingDirectory = Path.GetDirectoryName(ExePath) };
            var sb = new StringBuilder();
            foreach (var a in args ?? new string[0]) sb.Append('"').Append(a).Append("\" ");
            psi.Arguments = sb.ToString().Trim();
            Process.Start(psi);
        }
    }
}
