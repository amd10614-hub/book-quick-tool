// SG Book填表工具 - Mail (收件者 / CC / 標題 / 內文) 與 使用率圖片
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SGFill
{
    public enum MailKind { Pre, Modify, Confirm }

    public class MailInput
    {
        public MailKind Kind;
        public BookKind BookKind;
        public string BookPath = "", Dept = "", Area2 = "", Micap = "", Tool = "", Col = "", Bay = "", Odd = "", VDate = "";
    }

    public class MailResult
    {
        public string Subject = "", Body = "";
        public List<string> Missing = new List<string>();
    }

    public static class Mail
    {
        public const string RecipientFile = "Mail收件者.txt";
        public const string RuleText = "排點規則說明";

        static string Miss(MailResult r, string name)
        {
            if (!r.Missing.Contains(name)) r.Missing.Add(name);
            return "【" + name + "】";
        }

        /// <summary>A3-SG_TAKE_OFF_BOOK_20261014 → A3-SG TAKE OFF BOOK_20261014</summary>
        public static string BookTitle(string bookPath, string vdate, out bool hasDate)
        {
            string n = Path.GetFileNameWithoutExtension(bookPath ?? "");
            // 去掉最前面 8 碼英數字前綴 (例如 8e51132d-)
            n = Regex.Replace(n, @"^[0-9A-Za-z]{8}[-_ ](?=.)", m => Regex.IsMatch(m.Value, @"\d") && Regex.IsMatch(m.Value, "[A-Za-z]") ? "" : m.Value);
            // 底線換成空白，日期 (8 碼) 前面的底線保留
            n = Regex.Replace(n, @"_(?!\d{8}(?!\d))", " ").Trim();
            hasDate = Regex.IsMatch(n, @"(?<!\d)\d{8}(?!\d)");
            if (!hasDate)
            {
                DateTime d;
                if (Rules.TryParseDate(vdate, out d)) { n = n + "_" + d.ToString("yyyyMMdd", CultureInfo.InvariantCulture); hasDate = true; }
            }
            return n;
        }

        public static MailResult Build(MailInput i)
        {
            var r = new MailResult();
            // ---- 標題
            string bookName;
            if (string.IsNullOrWhiteSpace(i.BookPath)) bookName = Miss(r, "Book");
            else
            {
                bool hasDate;
                bookName = BookTitle(i.BookPath, i.VDate, out hasDate);
                if (!hasDate) bookName += "_" + Miss(r, "日期");
            }
            var subj = new StringBuilder(bookName);
            if (i.Kind != MailKind.Confirm && i.BookKind != BookKind.A1A2)
            {
                string dept = string.IsNullOrWhiteSpace(i.Dept) ? Miss(r, "AREA/DEPT") : i.Dept.Trim();
                subj.Append(" " + RuleText + "_" + dept + "*1");
                if (i.BookKind == BookKind.A3_2)
                {
                    string a = string.IsNullOrWhiteSpace(i.Area2) ? Miss(r, "區域 2A/2B") : i.Area2;
                    subj.Append(" 預排確認(" + a + ")");
                }
            }
            r.Subject = subj.ToString();

            // ---- 內文
            string micap = string.IsNullOrWhiteSpace(i.Micap) ? Miss(r, "Micap No.") : i.Micap.Trim();
            string tool = string.IsNullOrWhiteSpace(i.Tool) ? Miss(r, "機台") : i.Tool.Trim();
            string col = string.IsNullOrWhiteSpace(i.Col) ? Miss(r, "柱位") : i.Col.Trim();
            string bay = string.IsNullOrWhiteSpace(i.Bay) ? Miss(r, "Bay位") : i.Bay.Trim();
            string odd = string.IsNullOrWhiteSpace(i.Odd) ? Miss(r, "ODD") : i.Odd.Trim();
            string verb = i.Kind == MailKind.Pre ? "預排如下" : i.Kind == MailKind.Modify ? "修改如下" : "確認如下";
            var b = new StringBuilder();
            b.Append("Dear sir:\r\n");
            b.Append("TAKE OFF BOOK 更新\r\n");
            b.Append("使用率更新如下\r\n");
            b.Append("\r\n");
            b.Append(micap + " " + tool + " 柱位" + col + "(" + bay + ") ODD " + odd + "\r\n");
            b.Append("\r\n");
            b.Append(micap + " " + tool + " " + verb + "\r\n");
            r.Body = b.ToString();
            return r;
        }

        /// <summary>A3-2B / A3-2b L20-S → 2B</summary>
        public static string Area2(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            var m = Regex.Match(text.Trim(), @"A3-2\s*([AaBb])");
            return m.Success ? "2" + m.Groups[1].Value.ToUpperInvariant() : "";
        }

        // ---------------------------------------------------------------- 收件者
        public static string FindRecipientFile(string exeDir, string bookPath)
        {
            var cands = new List<string> { Path.Combine(exeDir, RecipientFile) };
            if (!string.IsNullOrEmpty(bookPath)) cands.Add(Path.Combine(Path.GetDirectoryName(bookPath), RecipientFile));
            return cands.FirstOrDefault(File.Exists);
        }

        /// <summary>讀「Mail收件者.txt」：[收件者] / [CC] 兩段，每行 名稱 &lt;信箱&gt;，去掉 1. 與結尾頓號</summary>
        public static List<string> ReadList(string file, string section)
        {
            var list = new List<string>();
            string cur = null;
            foreach (var raw in ReadText(file).Split('\n'))
            {
                string line = raw.Trim().TrimStart('﻿');
                if (line == "" || line.StartsWith("#")) continue;
                var sm = Regex.Match(line, @"^\[(.+)\]$");
                if (sm.Success) { cur = sm.Groups[1].Value.Trim(); continue; }
                if (cur == null || !Same(cur, section)) continue;
                line = Regex.Replace(line, @"^\d+\s*[\.、．)]\s*", "");
                line = line.TrimEnd('、', ',', '，', ';', '；', ' ');
                if (line != "") list.Add(line);
            }
            return list;
        }

        static bool Same(string a, string b)
        {
            Func<string, string> n = s => Regex.Replace(s, @"\s+", "").ToUpperInvariant();
            return n(a) == n(b);
        }

        static string ReadText(string file)
        {
            var bytes = File.ReadAllBytes(file);
            try { return new UTF8Encoding(false, true).GetString(bytes); }
            catch (DecoderFallbackException) { return Encoding.GetEncoding(950).GetString(bytes); } // Big5
        }

        // ---------------------------------------------------------------- 使用率圖片
        /// <summary>使用率檔 (變更說明 / Log 分頁) 裡這台機台的紀錄</summary>
        public static Bitmap RenderUsageLog(string usagePath, string tool, out int count)
        {
            count = 0;
            var rd = Xlsx.Reader.Open(usagePath);
            var sr = rd.Sheets.FirstOrDefault(s => s.Name.Contains("變更說明")) ?? rd.Sheets.FirstOrDefault(s => s.Name.ToUpperInvariant().Contains("LOG"));
            if (sr == null) throw new Exception("使用率檔找不到 變更說明 (Log) 分頁。");
            var sh = rd.ReadSheet(sr.Name);
            int hr = 0, tc = 0;
            for (int r = 1; r <= Math.Min(sh.MaxRow, 10) && hr == 0; r++)
            {
                var x = sh.Row(r); if (x == null) continue;
                for (int c = 1; c < x.V.Length; c++)
                {
                    string n = Rules.Norm(x.Get(c));
                    if (n.StartsWith("toolcode") && !n.Contains("old")) { hr = r; tc = c; break; }
                }
            }
            if (hr == 0) throw new Exception("使用率的 " + sr.Name + " 分頁找不到 Tool Code 欄。");
            var hx = sh.Row(hr);
            int c0 = 0, c1 = 0;
            for (int c = 1; c < hx.V.Length; c++) if (hx.Get(c).Trim() != "") { if (c0 == 0) c0 = c; c1 = c; }
            var rows = new List<int>();
            for (int r = hr + 1; r <= sh.MaxRow; r++)
            {
                var x = sh.Row(r);
                if (x != null && string.Equals(x.Get(tc).Trim(), tool.Trim(), StringComparison.OrdinalIgnoreCase)) rows.Add(r);
            }
            count = rows.Count;
            if (rows.Count == 0) return null;
            return Ops.RenderSheet(sh, rd.Styles, hr, rows, c0, c1, null);
        }
    }
}
