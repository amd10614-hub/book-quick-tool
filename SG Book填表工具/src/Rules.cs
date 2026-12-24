// SG Book填表工具 - 換算與對照規則
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace SGFill
{
    public struct ColPos
    {
        public bool Valid;
        public bool HasNum;   // false = 只有英文 (單獨氣源點)
        public int Num;       // 已 x10
        public char Letter;   // 小寫
        public override string ToString() { return !Valid ? "" : HasNum ? Num.ToString() + Letter : Letter.ToString(); }
    }

    public enum BookKind { Unknown, A1A2, A3, A3_2 }

    public static class Rules
    {
        static readonly Regex SlashRx = new Regex(@"(\d+(?:\.\d+)?)\s*/\s*([A-Za-z])");
        static readonly Regex PlainRx = new Regex(@"(\d+)\s*([A-Za-z])");
        static readonly Regex ParenRx = new Regex(@"\((\d+)([A-Za-z])\d*\)");
        static readonly Regex UnderRx = new Regex(@"[_\s](\d+)([A-Za-z])");
        static readonly Regex TokNumRx = new Regex(@"^(\d+)([A-Za-z])\d*$");
        static readonly Regex TokLetterRx = new Regex(@"^([A-Za-z])(\.\d+)?$");

        static ColPos Make(int num, char letter) { return new ColPos { Valid = true, HasNum = true, Num = num, Letter = char.ToLowerInvariant(letter) }; }

        /// <summary>機台柱位：6/t = 60t、6.5/f = 65f、21/F = 210f、65f0 = 65f、(65f0) = 65f</summary>
        public static ColPos ParseMachine(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return new ColPos();
            s = s.Trim();
            var m = SlashRx.Match(s);
            if (m.Success)
            {
                double d = double.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                return Make((int)Math.Round(d * 10, MidpointRounding.AwayFromZero), m.Groups[2].Value[0]);
            }
            m = PlainRx.Match(s);
            if (m.Success) return Make(int.Parse(m.Groups[1].Value), m.Groups[2].Value[0]);
            return new ColPos();
        }

        /// <summary>氣源點代碼 → 柱位</summary>
        public static ColPos ParseSource(string code)
        {
            if (string.IsNullOrWhiteSpace(code)) return new ColPos();
            code = code.Trim();
            var m = ParenRx.Match(code);
            if (m.Success) return Make(int.Parse(m.Groups[1].Value), m.Groups[2].Value[0]);
            m = UnderRx.Match(code);
            if (m.Success) return Make(int.Parse(m.Groups[1].Value), m.Groups[2].Value[0]);
            string core = Regex.Replace(code, @"\(.*?\)", "");
            var toks = core.Split('-');
            foreach (var t in toks)
            {
                var tm = TokNumRx.Match(t.Trim());
                if (tm.Success) return Make(int.Parse(tm.Groups[1].Value), tm.Groups[2].Value[0]);
            }
            for (int i = 1; i < toks.Length; i++)
            {
                var tm = TokLetterRx.Match(toks[i].Trim());
                if (tm.Success) return new ColPos { Valid = true, HasNum = false, Letter = char.ToLowerInvariant(tm.Groups[1].Value[0]) };
            }
            return new ColPos();
        }

        /// <summary>差值 = |柱號差| + 10 x 字母差；只有英文的氣源點 = 10 x 字母差</summary>
        public static int? Distance(ColPos machine, ColPos source)
        {
            if (!machine.Valid || !machine.HasNum || !source.Valid) return null;
            int ld = Math.Abs(machine.Letter - source.Letter) * 10;
            if (!source.HasNum) return ld;
            return Math.Abs(machine.Num - source.Num) + ld;
        }

        /// <summary>管線長度 = 差值 + 12~16 取 4 的倍數，兩個選擇時取 +16</summary>
        public static int PipeLength(int diff)
        {
            int best = -1;
            for (int v = diff + 12; v <= diff + 16; v++) if (v % 4 == 0) best = v;
            return best;
        }

        public static int? PipeLengthFor(string machineCol, string sourceCode)
        {
            var src = ParseSource(sourceCode);
            if (!src.Valid || !src.HasNum) return null;
            var d = Distance(ParseMachine(machineCol), src);
            if (!d.HasValue) return null;
            return PipeLength(d.Value);
        }

        /// <summary>機台碼第六位 = 區域 + 樓層</summary>
        public static string ToolArea(string toolCode)
        {
            if (string.IsNullOrEmpty(toolCode) || toolCode.Trim().Length < 6) return "";
            char c = char.ToUpperInvariant(toolCode.Trim()[5]);
            switch (c)
            {
                case '1': case '2': return "A1 3F";
                case '3': return "A1 5F";
                case '4': case '5': return "A2 3F";
                case '6': return "A2 5F";
                case 'L': return "A3 3F";
                case 'M': return "A3 5F";
                case 'P': return "A3-2 3F";
                case 'Q': return "A3-2 5F";
                default: return "其他";
            }
        }

        public static BookKind KindFromFileName(string path)
        {
            string n = System.IO.Path.GetFileName(path ?? "").ToUpperInvariant();
            if (n.Contains("A3-2")) return BookKind.A3_2;
            if (n.Contains("A1A2") || n.Contains("A1-A2")) return BookKind.A1A2;
            if (n.Contains("A3")) return BookKind.A3;
            return BookKind.Unknown;
        }

        public static string KindName(BookKind k)
        {
            switch (k) { case BookKind.A1A2: return "A1A2 Book"; case BookKind.A3: return "A3 Book"; case BookKind.A3_2: return "A3-2 Book"; default: return "Book"; }
        }

        public static bool ToolMatchesKind(string toolCode, BookKind k)
        {
            if (string.IsNullOrEmpty(toolCode) || toolCode.Trim().Length < 6) return false;
            char c = char.ToUpperInvariant(toolCode.Trim()[5]);
            switch (k)
            {
                case BookKind.A3_2: return c == 'P' || c == 'Q';
                case BookKind.A1A2: return c >= '1' && c <= '6';
                case BookKind.A3: return c == 'L' || c == 'M';
                default: return true;
            }
        }

        /// <summary>A3/A3-2 Book 的機台碼寫紅字</summary>
        public static bool ToolCodeRed(BookKind k) { return k == BookKind.A3 || k == BookKind.A3_2; }

        /// <summary>VMB Area「A3-2b L20-S」→ A3-2</summary>
        public static string ScadaFromArea(string area)
        {
            if (string.IsNullOrWhiteSpace(area)) return "";
            var m = Regex.Match(area.Trim(), @"^[A-Za-z]+\d+(?:-\d+)?");
            return m.Success ? m.Value.ToUpperInvariant() : "";
        }

        /// <summary>261011 → 2026/10/11</summary>
        public static string NormalizeDate(string s)
        {
            if (s == null) return "";
            string t = s.Trim();
            if (Regex.IsMatch(t, @"^\d{6}$"))
            {
                DateTime d;
                if (DateTime.TryParseExact(t, "yyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
                    return d.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
            }
            if (Regex.IsMatch(t, @"^\d{8}$"))
            {
                DateTime d;
                if (DateTime.TryParseExact(t, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
                    return d.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
            }
            DateTime dt;
            if (TryParseDate(t, out dt)) return dt.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
            return t;
        }

        public static bool TryParseDate(string s, out DateTime d)
        {
            d = DateTime.MinValue;
            if (string.IsNullOrWhiteSpace(s)) return false;
            string t = s.Trim();
            string[] fmts = { "yyyy/M/d", "yyyy-M-d", "yyyy.M.d", "yyyy/MM/dd", "yyyy-MM-dd", "yyyy/M/d H:mm", "yyyy/M/d H:mm:ss", "yyyy-MM-dd HH:mm:ss", "yyMMdd" };
            return DateTime.TryParseExact(t, fmts, CultureInfo.InvariantCulture, DateTimeStyles.None, out d);
        }

        public static string Norm(string s)
        {
            if (s == null) return "";
            return Regex.Replace(s, @"\s+", "").ToLowerInvariant();
        }

        public static string NormGas(string s)
        {
            if (s == null) return "";
            s = s.Normalize(System.Text.NormalizationForm.FormKC);
            return Regex.Replace(s, @"\s+", "").ToLowerInvariant();
        }

        /// <summary>GAS 篩選：book 氣體 = 篩選字，或 篩選字(xxx)</summary>
        /// <summary>比對用的氣體鍵：NormGas，再把別名換成同一個 (AH2 = PH2)</summary>
        public static string GasKey(string s)
        {
            string n = NormGas(s);
            if (n == "ah2" || n.StartsWith("ah2(") || n.StartsWith("ah2*")) n = "ph2" + n.Substring(3);
            return n;
        }

        public static bool GasMatch(string bookGas, string token)
        {
            string g = GasKey(bookGas), t = GasKey(token);
            if (t == "") return true;
            return g == t || g.StartsWith(t + "(");
        }

        public static bool TryParseNumber(string s)
        {
            double d;
            return s != null && Regex.IsMatch(s.Trim(), @"^-?\d+(\.\d+)?$") && double.TryParse(s.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d);
        }

        /// <summary>機台樓層 → VMB 所在樓層：L30 → L20、L50 → L40</summary>
        public static string VmbFloorFor(string floor)
        {
            if (string.IsNullOrWhiteSpace(floor)) return "";
            var m = Regex.Match(floor.Trim(), @"^L(\d)0$", RegexOptions.IgnoreCase);
            if (!m.Success) return "";
            int n = int.Parse(m.Groups[1].Value);
            return n >= 2 ? "L" + (n - 1) + "0" : "";
        }

        /// <summary>從各種寫法找出機台樓層：「L30」「A3-2B L30」「L30F」「3F」→ L30</summary>
        public static string FindFloor(params string[] texts)
        {
            foreach (var t in texts)
            {
                if (string.IsNullOrWhiteSpace(t)) continue;
                var m = Regex.Match(t, @"(?<![A-Za-z0-9])L\s?(\d)0(?!\d)", RegexOptions.IgnoreCase);
                if (m.Success) return "L" + m.Groups[1].Value + "0";
                m = Regex.Match(t, @"(?<![A-Za-z0-9-])(\d)\s?F(?![A-Za-z0-9])", RegexOptions.IgnoreCase);
                if (m.Success) return "L" + m.Groups[1].Value + "0";
            }
            return "";
        }

        /// <summary>機台碼第六位推樓層 (P = A3-2 3F → L30)</summary>
        public static string FloorFromToolCode(string tool)
        {
            return FindFloor(ToolArea(tool).Replace("其他", ""));
        }

        /// <summary>「A3-2B」「A3-2b L20」→ A3-2B；A3-1 / A1-1 這類 (沒有 a/b) 回傳空</summary>
        public static string SubArea(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            var m = Regex.Match(text, @"A\d-\d[AaBb](?![A-Za-z])");
            return m.Success ? m.Value.ToUpperInvariant() : "";
        }

        public static bool AreaOnFloor(string area, string vmbFloor)
        {
            return vmbFloor != "" && Regex.IsMatch(area ?? "", @"(^|[\s_])" + vmbFloor + @"(?![0-9])", RegexOptions.IgnoreCase);
        }

        /// <summary>特殊混氣：名稱帶 (Gas A)、(Gas B)… 或以 Gas A 開頭 → 不加點</summary>
        public static bool IsSpecialMix(string gas)
        {
            return Regex.IsMatch(gas ?? "", @"\(\s*Gas\s*[A-Z]\s*\)|^\s*Gas\s*[A-Z]\b", RegexOptions.IgnoreCase);
        }

        /// <summary>氣體主名：去掉括號備註與「*n」，例如 HF(5N) → hf、WF6(GC) → wf6、10%B2H6/H2 (DRACO)*3 → 10%b2h6/h2</summary>
        static string GasCore(string g)
        {
            string x = Regex.Replace(GasKey(g), @"\*\d+$", "");
            x = Regex.Replace(x, @"\(.*?\)", "");
            return x.Trim();
        }

        /// <summary>同一種氣體：忽略空白、大小寫、結尾「*n」；括號內容要相同 (CO2 ≠ CO2 (白光)(VMB))</summary>
        public static bool GasSame(string a, string b)
        {
            string x = Regex.Replace(GasKey(a), @"\*\d+$", ""), y = Regex.Replace(GasKey(b), @"\*\d+$", "");
            return x != "" && x == y;
        }

        /// <summary>只當「提示」用 (不會自動對)：主名相同、只差括號。不用「包含」：CO2 ≠ CO、CO2 ≠ O2</summary>
        public static bool GasNear(string a, string b)
        {
            string x = GasCore(a), y = GasCore(b);
            return x != "" && x == y;
        }

        /// <summary>圖面 (TUMs) 氣體名稱 = Book 氣體名稱：圖面的 PH2 = Book 的 AH2，其他照原樣</summary>
        static readonly string[][] GasAlias = { new[] { "ph2", "ah2" } };

        public static bool GasEq(string a, string b)
        {
            string x = NormGas(a), y = NormGas(b);
            if (GasKey(a) == GasKey(b) || GasMatch(a, b) || GasMatch(b, a)) return true;
            foreach (var al in GasAlias) if (al.Contains(x) && al.Contains(y)) return true;
            return false;
        }

        /// <summary>TUMs 的氣體名稱換成這本 Book 用的名稱 (PH2 → AH2，只有 Book 有 AH2、沒有 PH2 時)</summary>
        public static string BookGasName(string tumsGas, ICollection<string> bookGases)
        {
            string x = NormGas(tumsGas);
            if (bookGases.Any(g => NormGas(g) == x)) return tumsGas;
            foreach (var al in GasAlias)
                if (al.Contains(x))
                    foreach (var o in al)
                    {
                        var hit = bookGases.FirstOrDefault(g => NormGas(g) == o);
                        if (hit != null) return hit;
                    }
            return tumsGas;
        }

        /// <summary>多個腔體合併成一格：CH-A、CH-B → CH-A,B；PM1、PM2 → PM1,2；CH-A-H、CH-B-H → CH-A,B-H；對不上 → 逗號連起來</summary>
        public static string MergeChambers(IEnumerable<string> names)
        {
            var list = new List<string>();
            foreach (var n0 in names)
            {
                string n = (n0 ?? "").Trim();
                if (n != "" && !list.Contains(n)) list.Add(n);
            }
            if (list.Count == 0) return "";
            if (list.Count == 1) return list[0];
            int pre = list.Min(x => x.Length);
            for (int i = 0; i < pre; i++) if (list.Any(x => x[i] != list[0][i])) { pre = i; break; }
            // 前綴不能切在同一段英文 / 數字中間
            while (pre > 0 && list.Any(x => x.Length > pre && SameClass(x[pre - 1], x[pre]))) pre--;
            int suf = list.Min(x => x.Length) - pre;
            int k;
            for (k = 0; k < suf; k++) if (list.Any(x => x[x.Length - 1 - k] != list[0][list[0].Length - 1 - k])) break;
            suf = k;
            while (suf > 0 && list.Any(x => x.Length - suf - 1 >= pre && SameClass(x[x.Length - suf - 1], x[x.Length - suf]))) suf--;
            var mids = list.Select(x => x.Substring(pre, x.Length - pre - suf)).ToList();
            if (pre == 0 && suf == 0 || mids.Any(m => m == "")) return string.Join(",", list);
            if (pre > 0 && !(char.IsLetter(list[0][pre - 1]) && mids.All(m => char.IsDigit(m[0]))) && "- ".IndexOf(list[0][pre - 1]) < 0 && suf == 0)
                return string.Join(",", list);
            return list[0].Substring(0, pre) + string.Join(",", mids) + list[0].Substring(list[0].Length - suf);
        }

        static bool SameClass(char a, char b)
        {
            return (char.IsDigit(a) && char.IsDigit(b)) || (char.IsLetter(a) && char.IsLetter(b));
        }

        public static string FloorToToolLocation(string floor)
        {
            if (string.IsNullOrWhiteSpace(floor)) return "";
            var m = Regex.Match(floor.Trim(), @"^L(\d)\d$", RegexOptions.IgnoreCase);
            return m.Success ? m.Groups[1].Value + "F" : "";
        }
    }
}
