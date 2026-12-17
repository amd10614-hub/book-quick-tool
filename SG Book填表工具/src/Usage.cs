// SG Book填表工具 - 使用率：讀檔、加點 / 扣點規劃、寫入
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace SGFill
{
    public class UsageEntry
    {
        public string Sheet;
        public int Row, ColUsed;
        public string Area = "", Gas = "";
        public double Used;
        public bool IsFormula;
        public override string ToString() { return Sheet + " " + Xlsx.ColName(ColUsed) + Row + " " + Area + " " + Gas; }
    }

    public class UsageLog { public int Row; public string Tool = "", Gas = "", Loc = "", Desc = "", Date = ""; }

    public class UsageFile
    {
        public string Path;
        public BookKind Kind = BookKind.Unknown;
        public List<string> SheetNames = new List<string>();
        public List<UsageEntry> Entries = new List<UsageEntry>();
        public string LogSheet;
        public int LogHeader, LogDate, LogTool, LogGas, LogLoc, LogDesc, LogLastRow;
        public Dictionary<int, int> LogStyles = new Dictionary<int, int>();
        public List<UsageLog> Logs = new List<UsageLog>();

        public static UsageFile Load(string path)
        {
            var rd = Xlsx.Reader.Open(path);
            var u = new UsageFile { Path = path };
            foreach (var s in rd.Sheets)
            {
                var sh = rd.ReadSheet(s.Name);
                if (sh == null) continue;
                u.SheetNames.Add(s.Name);
                if (s.Name.Contains("變更說明"))
                {
                    if (u.LogSheet == null) { ReadLog(sh, u); u.Kind = KindFromLogSheet(s.Name); }
                    continue;
                }
                // 第一輪：找表頭 (區域 / 氣體名稱 / 已使用)。有的區塊表頭沒寫「已使用」，沿用同分頁其他區塊的欄位
                var headers = new List<int[]>(); // row, area, gas, used
                int sheetUsed = 0;
                foreach (var x in sh.Rows.Values.OrderBy(r => r.R))
                {
                    int cArea = 0, cGas = 0, cUsed = 0;
                    for (int c = 1; c < x.V.Length; c++)
                    {
                        string n = Rules.Norm(x.Get(c));
                        if (n == "區域" && cArea == 0) cArea = c;
                        else if (n == "氣體名稱" && cGas == 0) cGas = c;
                        else if (n == "已使用" && cUsed == 0) cUsed = c;
                    }
                    if (cArea > 0 && cGas > 0) { headers.Add(new[] { x.R, cArea, cGas, cUsed }); if (cUsed > 0 && sheetUsed == 0) sheetUsed = cUsed; }
                }
                if (headers.Count == 0 || sheetUsed == 0) continue;
                for (int h = 0; h < headers.Count; h++)
                {
                    int start = headers[h][0] + 1, end = h + 1 < headers.Count ? headers[h + 1][0] - 1 : sh.MaxRow;
                    int cArea = headers[h][1], cGas = headers[h][2], cUsed = headers[h][3] > 0 ? headers[h][3] : sheetUsed;
                    for (int r = start; r <= end; r++)
                    {
                        var x = sh.Row(r); if (x == null) continue;
                        string area = x.Get(cArea).Trim(), gas = x.Get(cGas).Trim();
                        if (area == "" || gas == "") continue;
                        double used; double.TryParse(x.Get(cUsed), NumberStyles.Float, CultureInfo.InvariantCulture, out used);
                        u.Entries.Add(new UsageEntry { Sheet = s.Name, Row = r, ColUsed = cUsed, Area = area, Gas = gas, Used = used, IsFormula = cUsed < x.F.Length && x.F[cUsed] });
                    }
                }
            }
            if (u.Kind == BookKind.Unknown) u.Kind = Rules.KindFromFileName(path);
            if (u.Entries.Count == 0) throw new Exception("這個檔案找不到使用率表 (區域 / 氣體名稱 / 已使用)。");
            return u;
        }

        public static BookKind KindFromLogSheet(string name)
        {
            string n = name.Replace(" ", "");
            if (n.Contains("A3-2")) return BookKind.A3_2;
            if (n.Contains("(A3)")) return BookKind.A3;
            if (n.StartsWith("使用率變更說明")) return BookKind.A1A2;
            return BookKind.Unknown;
        }

        static void ReadLog(XSheet sh, UsageFile u)
        {
            for (int r = 1; r <= Math.Min(sh.MaxRow, 10); r++)
            {
                var x = sh.Row(r); if (x == null) continue;
                int d = 0, t = 0, g = 0, l = 0, de = 0;
                for (int c = 1; c < x.V.Length; c++)
                {
                    string n = Rules.Norm(x.Get(c));
                    if (n.StartsWith("date") && d == 0) d = c;
                    else if (n.StartsWith("toolcode") && !n.Contains("(old)") && !n.EndsWith("old") && t == 0) t = c;
                    else if (n == "gastype") g = c;
                    else if (n == "location" || n == "area") l = c;
                    else if (n.StartsWith("description")) de = c;
                }
                if (d > 0 && t > 0)
                {
                    u.LogSheet = sh.Name; u.LogHeader = r; u.LogDate = d; u.LogTool = t; u.LogGas = g; u.LogLoc = l; u.LogDesc = de;
                    break;
                }
            }
            if (u.LogSheet == null) return;
            int last = u.LogHeader;
            for (int r = u.LogHeader + 1; r <= sh.MaxRow; r++)
            {
                var x = sh.Row(r); if (x == null) continue;
                bool any = false;
                for (int c = 1; c < x.V.Length; c++) if (x.Get(c).Trim() != "") { any = true; break; }
                if (!any) continue;
                last = r;
                u.Logs.Add(new UsageLog
                {
                    Row = r, Tool = x.Get(u.LogTool).Trim(), Gas = u.LogGas > 0 ? x.Get(u.LogGas).Trim() : "",
                    Loc = u.LogLoc > 0 ? x.Get(u.LogLoc).Trim() : "", Desc = u.LogDesc > 0 ? x.Get(u.LogDesc).Trim() : "", Date = x.Get(u.LogDate).Trim()
                });
            }
            u.LogLastRow = last;
            var lr = sh.Row(last);
            if (lr != null) for (int c = 1; c < lr.S.Length; c++) u.LogStyles[c] = lr.S[c];
        }

        public UsageLog ToolLog(string tool)
        {
            string t = Regex.Replace(tool ?? "", @"\s+", "");
            return Logs.FirstOrDefault(l => string.Equals(Regex.Replace(l.Tool, @"\s+", ""), t, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>「NH3,NF3,HF(5N),SiH4*2」→ 每種氣體幾個 port</summary>
        public static List<KeyValuePair<string, int>> ParseGasList(string text)
        {
            var list = new List<KeyValuePair<string, int>>();
            foreach (var t0 in (text ?? "").Split(new[] { ',', '，', '、', ';', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string t = t0.Trim();
                if (t == "") continue;
                int n = 1;
                var m = Regex.Match(t, @"^(.*?)\s*[*xX×]\s*(\d+)$");
                if (m.Success) { t = m.Groups[1].Value.Trim(); n = int.Parse(m.Groups[2].Value); }
                int idx = list.FindIndex(k => Rules.NormGas(k.Key) == Rules.NormGas(t));
                if (idx >= 0) list[idx] = new KeyValuePair<string, int>(list[idx].Key, list[idx].Value + n);
                else list.Add(new KeyValuePair<string, int>(t, n));
            }
            return list;
        }

        public static string GasListText(List<KeyValuePair<string, int>> gases)
        {
            return string.Join(",", gases.Where(g => g.Value > 0).Select(g => g.Value > 1 ? g.Key + "*" + g.Value : g.Key));
        }

        // ------------------------------------------------ 區域 → 分頁 / 區域
        /// <summary>這個 VMB Area 該去哪些分頁找；回傳 null 並給 reason = 不加點</summary>
        public List<string> TargetSheets(string bookArea, out string reason)
        {
            reason = "";
            string a = (bookArea ?? "").Trim();
            string up = a.ToUpperInvariant();
            Func<Func<string, bool>, List<string>> pick = f => SheetNames.Where(n => n != LogSheet && f(n)).ToList();
            List<string> list = null;
            if (Kind == BookKind.A3_2 || Rules.SubArea(a) != "")
            {
                string sub = Rules.SubArea(a);
                if (sub == "") { reason = "區域「" + a + "」不是 A3-2a / A3-2b"; return null; }
                bool north = Regex.IsMatch(up, @"-N\b|-N$");
                string sheetHead = "A3-2" + sub.Substring(3, 1).ToLowerInvariant();   // A3-2a
                list = pick(n => n.Replace(" ", "").StartsWith(sheetHead, StringComparison.OrdinalIgnoreCase) && n.Contains(north ? "北" : "南"));
            }
            else if (Kind == BookKind.A3)
            {
                if (up.Contains("EUV")) { reason = "使用率檔沒有 EUV 分頁，只記在變更說明，不加點"; return null; }
                bool north = Regex.IsMatch(up, @"-N\b|-N$");
                list = pick(n => n.Contains(north ? "9柱以北" : "9柱以南"));
            }
            else if (Kind == BookKind.A1A2)
            {
                var m = Regex.Match(up, @"^A([12])");
                if (!m.Success) { reason = "區域「" + a + "」不是 A1 / A2"; return null; }
                list = pick(n => n.Contains("(A" + m.Groups[1].Value + ")"));
            }
            if (list == null || list.Count == 0) list = pick(n => true);
            return list;
        }

        /// <summary>找「區域 + 氣體」那一列：完全相同 → 用；只有一列近似 → 用；多列近似 → null (請手動)</summary>
        public UsageEntry Find(string bookArea, string gas, out string reason)
        {
            reason = "";
            if (Rules.IsSpecialMix(gas)) { reason = "特殊混氣不加點"; return null; }
            string r0;
            var sheets = TargetSheets(bookArea, out r0);
            if (sheets == null) { reason = r0; return null; }
            var inSheets = Entries.Where(e => sheets.Contains(e.Sheet)).ToList();
            int best = -1;
            foreach (var e in inSheets) best = Math.Max(best, UsageAreaScore(bookArea, e.Area));
            if (best < 0) { reason = "使用率找不到區域「" + bookArea + "」(" + string.Join("、", sheets) + ")"; return null; }
            var inArea = inSheets.Where(e => UsageAreaScore(bookArea, e.Area) == best).ToList();
            var exact = inArea.Where(e => Rules.NormGas(e.Gas) == Rules.NormGas(gas)).ToList();
            if (exact.Count >= 1) return exact[0];
            var near = inArea.Where(e => Rules.GasNear(e.Gas, gas)).ToList();
            if (near.Count == 1) return near[0];
            if (near.Count > 1) { reason = "氣體「" + gas + "」有多列近似 (" + string.Join("、", near.Select(e => e.Gas)) + ")，請手動填"; return null; }
            reason = "使用率「" + inArea[0].Area + "」找不到氣體「" + gas + "」，請手動填";
            return null;
        }

        /// <summary>變更說明的 Location：A3-2 寫「A3-2-L20」、A3 寫「A3-1 L20」、A1A2 寫使用率區域</summary>
        public string LocationText(string bookArea, UsageEntry e)
        {
            var fm = Regex.Match(bookArea ?? "", @"L\d\d", RegexOptions.IgnoreCase);
            string floor = fm.Success ? fm.Value.ToUpperInvariant() : "";
            if (Kind == BookKind.A3_2) return floor != "" ? "A3-2-" + floor : bookArea;
            if (Kind == BookKind.A3) return floor != "" ? "A3-1 " + floor : bookArea;
            return e != null ? e.Area : bookArea;
        }

        // 區域比對：Book「A3 L20 P1-N」「A3-1 FAB L20-N」↔ 使用率「A3-1 L20-N」、「A1 L20 P2」↔「A1-2 L20」、「A2 L40 80%」↔「A2-1 L40(80%)」
        class AreaKey { public string Pre = "", Floor = "", Side = "", Part = ""; public HashSet<string> Extra = new HashSet<string>(); }

        static AreaKey Key(string s)
        {
            var k = new AreaKey();
            s = (s ?? "").Trim().ToUpperInvariant().Replace("(", " ").Replace(")", " ");
            var m = Regex.Match(s, @"^(A\d)(?:-(\d)([AB]?))?");
            if (!m.Success) { k.Pre = s; return k; }
            k.Pre = m.Groups[1].Value;
            if (m.Groups[2].Success && m.Groups[2].Value != "")
            {
                if (m.Groups[3].Value != "" || (k.Pre == "A3" && m.Groups[2].Value == "2")) k.Pre = k.Pre + "-" + m.Groups[2].Value + m.Groups[3].Value;
                else k.Part = m.Groups[2].Value;
            }
            string rest = s.Substring(m.Length);
            foreach (var tok0 in Regex.Split(rest, @"\s+"))
            {
                string tok = tok0.Trim();
                if (tok == "") continue;
                var fm = Regex.Match(tok, @"^(L\d\d)(?:-(N|S|EUV))?$");
                if (fm.Success) { k.Floor = fm.Groups[1].Value; if (fm.Groups[2].Success) k.Side = fm.Groups[2].Value; continue; }
                var pm = Regex.Match(tok, @"^P(\d)(?:-(N|S|EUV))?$");
                if (pm.Success) { k.Part = pm.Groups[1].Value; if (pm.Groups[2].Success) k.Side = pm.Groups[2].Value; continue; }
                k.Extra.Add(tok);
            }
            return k;
        }

        public static int UsageAreaScore(string bookArea, string usageArea)
        {
            if (string.Equals(bookArea.Trim(), usageArea.Trim(), StringComparison.OrdinalIgnoreCase)) return 100;
            var b = Key(bookArea); var u = Key(usageArea);
            if (b.Pre != u.Pre || b.Floor != u.Floor) return -1;
            if (u.Side != "" && u.Side != b.Side) return -1;
            if (u.Side == "" && b.Side != "" && b.Side != "EUV") { /* 使用率沒分南北 (例如 HPM) → 允許但分數低 */ }
            if (u.Part != "" && b.Part != "" && u.Part != b.Part) return -1;
            foreach (var e in u.Extra) if (!b.Extra.Contains(e)) return -1;
            int score = 10 + u.Extra.Count * 3;
            if (u.Side == b.Side) score += 4;
            if (u.Part == b.Part) score += 2;
            if (b.Extra.Count == u.Extra.Count) score += 1;
            return score;
        }

        public static int AreaScore(string bookArea, string usageArea) { return UsageAreaScore(bookArea, usageArea); }
    }

    // ================================================================ 寫入使用率 規劃
    public class UsagePoint { public string CodeStick = "", Gas = "", Area = ""; }

    public class UsageChange
    {
        public UsageEntry Entry;
        public string Gas = "", Area = "", Why = "";
        public int Delta;
        public double NewValue;
    }

    public class UsagePlan
    {
        public string Tool = "", VDate = "", Odd = "";
        public List<UsagePoint> Points = new List<UsagePoint>();       // 這台機台目前在 Book 的點位 (每個 Code-Stick 一個 port)
        public List<UsageChange> Changes = new List<UsageChange>();     // 已使用 加 / 扣
        public List<string> Notes = new List<string>();                 // 未寫入 / 注意
        public Dictionary<string, string> PointStatus = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); // CodeStick → 說明
        public Dictionary<string, UsageEntry> PointEntry = new Dictionary<string, UsageEntry>(StringComparer.OrdinalIgnoreCase);
        public UsageLog OldLog;
        public bool LogIsNew;
        public string LogDate = "", LogGas = "", LogLoc = "", LogDesc = "";
        public bool LogChanged;
        public List<TumsPoint> TumsClears = new List<TumsPoint>();
        public string TumsNote = "";
        public string Error = "";
        public bool HasWork { get { return Error == "" && (LogChanged || Changes.Count > 0 || TumsClears.Count > 0); } }
    }

    public static class UsageOps
    {
        static readonly Dictionary<string, BookModel> backupCache = new Dictionary<string, BookModel>();

        /// <summary>備份資料夾裡的原始 Book (扣點時用來找舊的點位 / 區域)</summary>
        public static BookModel BackupBook(BookModel b)
        {
            try
            {
                string dir = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(System.IO.Path.GetFullPath(b.Path)), Backup.Folder);
                string f = System.IO.Path.Combine(dir, System.IO.Path.GetFileNameWithoutExtension(b.Path) + "_原始檔" + System.IO.Path.GetExtension(b.Path));
                if (!File.Exists(f)) return null;
                string key = f + "|" + File.GetLastWriteTimeUtc(f).Ticks;
                BookModel m;
                if (!backupCache.TryGetValue(key, out m)) { m = BookModel.Load(f); backupCache.Clear(); backupCache[key] = m; }
                return m;
            }
            catch { return null; }
        }

        public static List<UsagePoint> ToolPoints(BookModel b, string tool)
        {
            string t = Regex.Replace(tool ?? "", @"\s+", "");
            var list = new List<UsagePoint>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in b.Rows)
            {
                if (!string.Equals(Regex.Replace(r.Tool, @"\s+", ""), t, StringComparison.OrdinalIgnoreCase)) continue;
                if (r.Gas.Trim() == "" || r.EmptyStatus) continue;
                if (!seen.Add(r.CodeStick)) continue;   // 開 Tee 的多列 = 同一個 port
                list.Add(new UsagePoint { CodeStick = r.CodeStick, Gas = r.Gas, Area = r.Area });
            }
            return list;
        }

        public static string Desc(BookModel b, UsageFile u, string tool, string vdate)
        {
            if (u.Kind == BookKind.A1A2) return "新增機台";
            DateTime d = DateTime.MinValue; bool ok = false;
            foreach (var r in b.Rows.Where(r => string.Equals(r.Tool.Trim(), tool, StringComparison.OrdinalIgnoreCase)))
                if (Rules.TryParseDate(r.Odd, out d)) { ok = true; break; }
            if (!ok) ok = Rules.TryParseDate(vdate, out d);
            return "(預排)" + (ok ? "(" + d.Year + "/" + d.Month + "月)" : "") + "新增機台";
        }

        public static UsagePlan Plan(BookModel b, UsageFile u, TumsInfo t, string tool, string vdate)
        {
            var p = new UsagePlan { Tool = (tool ?? "").Trim(), VDate = Rules.NormalizeDate(vdate) };
            if (b == null || u == null || p.Tool == "") { p.Error = "請先拖入 Book、使用率，並填機台碼。"; return p; }
            p.Points = ToolPoints(b, p.Tool);
            p.OldLog = u.ToolLog(p.Tool);
            var prev = UsageFile.ParseGasList(p.OldLog != null ? p.OldLog.Gas : "");
            var oldBook = BackupBook(b);
            var oldPts = oldBook != null ? ToolPoints(oldBook, p.Tool) : new List<UsagePoint>();
            var curSet = new HashSet<string>(p.Points.Select(x => x.CodeStick), StringComparer.OrdinalIgnoreCase);
            var acc = new Dictionary<UsageEntry, UsageChange>();
            Action<UsageEntry, string, string, int, string> add = (e, gas, area, delta, why) =>
            {
                UsageChange c;
                if (!acc.TryGetValue(e, out c)) { c = new UsageChange { Entry = e, Gas = gas, Area = area, Why = why }; acc[e] = c; }
                c.Delta += delta;
            };

            var gasKeys = p.Points.Select(x => Rules.NormGas(x.Gas)).Distinct().ToList();
            foreach (var pv in prev) if (!gasKeys.Contains(Rules.NormGas(pv.Key))) gasKeys.Add(Rules.NormGas(pv.Key));
            foreach (var gk in gasKeys)
            {
                var cur = p.Points.Where(x => Rules.NormGas(x.Gas) == gk).ToList();
                var pvk = prev.FirstOrDefault(k => Rules.NormGas(k.Key) == gk);
                int had = pvk.Key != null ? pvk.Value : 0;
                string gasName = cur.Count > 0 ? cur[0].Gas : pvk.Key;
                if (Rules.IsSpecialMix(gasName)) { p.Notes.Add("特殊混氣 " + gasName + "：不加點"); foreach (var x in cur) p.PointStatus[x.CodeStick] = "特殊混氣不加點"; continue; }
                int d = cur.Count - had;
                // 每個點位對到的使用率列
                foreach (var x in cur)
                {
                    string why; var e = u.Find(x.Area, x.Gas, out why);
                    if (e != null) p.PointEntry[x.CodeStick] = e;
                    p.PointStatus[x.CodeStick] = e == null ? why : "已計入";
                }
                if (d > 0)
                {
                    // 新增的點位：備份 Book 裡沒有的優先，不夠再取最後面的
                    var oldSet = new HashSet<string>(oldPts.Where(x => Rules.NormGas(x.Gas) == gk).Select(x => x.CodeStick), StringComparer.OrdinalIgnoreCase);
                    var news = cur.Where(x => !oldSet.Contains(x.CodeStick)).ToList();
                    var pick = news.Count >= d ? news.Take(d).ToList() : cur.Skip(cur.Count - d).ToList();
                    foreach (var x in pick)
                    {
                        UsageEntry e; p.PointEntry.TryGetValue(x.CodeStick, out e);
                        if (e == null) { p.Notes.Add(gasName + " " + x.CodeStick + "：" + p.PointStatus[x.CodeStick] + " (未加點)"); continue; }
                        add(e, gasName, x.Area, 1, "加點");
                        p.PointStatus[x.CodeStick] = "已使用 +1";
                    }
                }
                else if (d < 0)
                {
                    int need = -d;
                    // 1. 備份 Book 裡有、現在 Book 沒有的點位 → 扣那個點位的區域
                    foreach (var x in oldPts.Where(x => Rules.NormGas(x.Gas) == gk && !curSet.Contains(x.CodeStick)))
                    {
                        if (need == 0) break;
                        string why; var e = u.Find(x.Area, x.Gas, out why);
                        if (e == null) continue;
                        add(e, gasName, x.Area, -1, "扣點 (原 " + x.CodeStick + ")"); need--;
                    }
                    // 2. TUMs 的 Take_Off_No 還指著舊點位
                    if (need > 0 && t != null)
                        foreach (var tp in t.Points.Where(z => z.TakeOffNo != "" && Rules.GasEq(z.Gas, gasName) && !curSet.Contains(z.TakeOffNo)))
                        {
                            if (need == 0) break;
                            var old = b.Find(tp.TakeOffNo);
                            if (old == null) continue;
                            string why; var e = u.Find(old.Area, old.Gas, out why);
                            if (e == null) continue;
                            add(e, gasName, old.Area, -1, "扣點 (原 " + tp.TakeOffNo + ")"); need--;
                        }
                    // 3. 還留著的同氣體點位都在同一個區域 → 扣那裡
                    if (need > 0 && cur.Count > 0)
                    {
                        var es = cur.Select(x => { UsageEntry e; p.PointEntry.TryGetValue(x.CodeStick, out e); return e; }).Where(e => e != null).Distinct().ToList();
                        if (es.Count == 1) { add(es[0], gasName, cur[0].Area, -need, "扣點"); need = 0; }
                    }
                    // 4. 舊紀錄的 Location 只對到一個區域
                    if (need > 0 && p.OldLog != null && p.OldLog.Loc != "")
                    {
                        var cands = new List<UsageEntry>();
                        foreach (var loc in p.OldLog.Loc.Split(new[] { '\n', ',', '，' }, StringSplitOptions.RemoveEmptyEntries))
                            cands.AddRange(u.Entries.Where(e => Rules.NormGas(e.Gas) == gk && LocMatches(u, loc.Trim(), e)));
                        cands = cands.Distinct().ToList();
                        if (cands.Count == 1) { add(cands[0], gasName, cands[0].Area, -need, "扣點 (舊紀錄 Location)"); need = 0; }
                    }
                    if (need > 0) p.Notes.Add(gasName + " " + need + " 個 port 已不在 Book，但無法判斷要從哪個區域扣除，請自行確認");
                }
            }
            // 最低扣到 0
            foreach (var c in acc.Values)
            {
                c.NewValue = c.Entry.Used + c.Delta;
                if (c.NewValue < 0) { p.Notes.Add(c.Entry.Sheet + " " + c.Entry.Area + " " + c.Gas + "：已使用只有 " + Xlsx.FormatNum(c.Entry.Used) + "，只能扣到 0"); c.Delta = -(int)c.Entry.Used; c.NewValue = 0; }
                if (c.Delta != 0) p.Changes.Add(c);
            }

            // 變更說明那一列
            var gasCount = new List<KeyValuePair<string, int>>();
            foreach (var x in p.Points)
            {
                int i = gasCount.FindIndex(k => Rules.NormGas(k.Key) == Rules.NormGas(x.Gas));
                if (i >= 0) gasCount[i] = new KeyValuePair<string, int>(gasCount[i].Key, gasCount[i].Value + 1);
                else gasCount.Add(new KeyValuePair<string, int>(x.Gas, 1));
            }
            p.LogGas = UsageFile.GasListText(gasCount);
            var locs = new List<string>();
            foreach (var x in p.Points)
            {
                UsageEntry e; p.PointEntry.TryGetValue(x.CodeStick, out e);
                string l = u.LocationText(x.Area, e);
                if (l != "" && !locs.Contains(l)) locs.Add(l);
            }
            p.LogLoc = string.Join("\n", locs);
            p.LogDesc = Desc(b, u, p.Tool, p.VDate);
            if (p.OldLog == null)
            {
                if (p.Points.Count == 0) { p.Error = "Book 裡沒有機台 " + p.Tool + " 的點位 (Supply Status 不是空的列)。"; return p; }
                if (p.VDate == "") { p.Error = "第一次新增這台機台，一定要填「排點日期」。"; return p; }
                p.LogIsNew = true; p.LogChanged = true; p.LogDate = p.VDate;
            }
            else
            {
                p.LogDate = p.OldLog.Date;   // 沿用舊的日期
                string od = p.OldLog.Desc;
                if (!(od == "" || od.StartsWith("(預排)") || od.StartsWith("(取消)") || od == "新增機台")) p.LogDesc = od;
                if (p.Points.Count == 0) p.LogDesc = "(取消)" + Regex.Replace(od, @"^\((預排|取消)\)", "");
                p.LogChanged = p.OldLog.Gas != p.LogGas || (u.LogLoc > 0 && p.OldLog.Loc.Replace("\r", "") != p.LogLoc) || p.OldLog.Desc != p.LogDesc;
            }
            // TUMs：被扣掉的點位，清除 Take_Off_No
            if (t == null) p.TumsNote = "尚未匯入 TUMs 表單，沒有清除任何 port";
            else if (!string.Equals(t.ToolCode.Trim(), p.Tool, StringComparison.OrdinalIgnoreCase)) p.TumsNote = "TUMs 表單的機台 (" + t.ToolCode + ") 和這次不同，沒有清除";
            else
            {
                foreach (var tp in t.Points)
                    if (tp.ColTakeOffNo > 0 && tp.TakeOffNo != "" && !curSet.Contains(tp.TakeOffNo) && prev.Any(k => Rules.GasEq(k.Key, tp.Gas)) && !p.Points.Any(x => Rules.GasEq(x.Gas, tp.Gas) && false))
                    {
                        var still = b.Find(tp.TakeOffNo);
                        if (still != null && string.Equals(still.Tool.Trim(), p.Tool, StringComparison.OrdinalIgnoreCase)) continue;
                        p.TumsClears.Add(tp);
                    }
                if (p.TumsClears.Count == 0) p.TumsNote = "TUMs 表單裡沒有要清除的 Take_Off_No";
            }
            return p;
        }

        static bool LocMatches(UsageFile u, string loc, UsageEntry e)
        {
            var fm = Regex.Match(loc, @"L\d\d", RegexOptions.IgnoreCase);
            if (!fm.Success) return false;
            return e.Area.ToUpperInvariant().Contains(fm.Value.ToUpperInvariant()) && (u.Kind != BookKind.A3_2 || true);
        }

        public static string Describe(UsagePlan p)
        {
            var l = new List<string>();
            l.Add("機台：" + p.Tool + "    排點日期：" + (p.LogIsNew ? p.VDate : "沿用舊的排點日期 (" + p.LogDate + ")"));
            if (p.LogChanged)
                l.Add((p.LogIsNew ? "變更說明 新增一列：" : "變更說明 第 " + p.OldLog.Row + " 列更新：") + p.LogGas + "　" + p.LogLoc.Replace("\n", "、") + "　" + p.LogDesc);
            if (p.Changes.Count > 0)
            {
                l.Add("");
                l.Add("已使用：");
                foreach (var c in p.Changes) l.Add("  「" + c.Entry.Sheet + "」" + Xlsx.ColName(c.Entry.ColUsed) + c.Entry.Row + " " + c.Entry.Area + " " + c.Gas + "：" + Xlsx.FormatNum(c.Entry.Used) + " → " + Xlsx.FormatNum(c.NewValue) + (c.Entry.IsFormula ? " (公式後面接 " + (c.Delta > 0 ? "+" : "") + c.Delta + ")" : "") + (c.Delta < 0 ? "  [扣點]" : ""));
            }
            if (p.Notes.Count > 0) { l.Add(""); l.Add("未寫入 / 注意："); foreach (var n in p.Notes) l.Add("  - " + n); }
            if (p.TumsClears.Count > 0) { l.Add(""); l.Add("取消排點，會清除 TUMs 表單的 Take_Off_No："); foreach (var tp in p.TumsClears) l.Add("  " + tp.Sheet + " 第 " + tp.Row + " 列 " + tp.Gas + "：" + tp.TakeOffNo); }
            else if (p.TumsNote != "" && p.Changes.Any(c => c.Delta < 0)) l.Add("TUMs：" + p.TumsNote);
            return string.Join("\n", l);
        }

        public static string Apply(UsageFile u, TumsInfo t, UsagePlan p)
        {
            var msg = new List<string>();
            int cells = 0;
            foreach (var g in p.Changes.GroupBy(c => c.Entry.Sheet))
            {
                var edits = new List<Xlsx.CellEdit>();
                foreach (var c in g)
                {
                    var e = new Xlsx.CellEdit { Row = c.Entry.Row, Col = c.Entry.ColUsed, Kind = 3, Num = c.NewValue, Text = (c.Delta > 0 ? "+" : "") + c.Delta };
                    edits.Add(e);
                }
                var r = Xlsx.Apply(u.Path, g.Key, edits, true);
                cells += r.Written;
                if (r.SkippedFormula.Count > 0) msg.Add("「" + g.Key + "」" + string.Join(", ", r.SkippedFormula) + " 是共用公式，沒有改，請手動加減");
                foreach (var c in g) c.Entry.Used = c.NewValue;
            }
            if (p.LogChanged && u.LogSheet != null)
            {
                int row = p.LogIsNew ? u.LogLastRow + 1 : p.OldLog.Row;
                var edits = new List<Xlsx.CellEdit>();
                Func<int, int?> sty = col => { int s; return p.LogIsNew && u.LogStyles.TryGetValue(col, out s) ? (int?)s : null; };
                if (p.LogIsNew)
                {
                    DateTime d; Rules.TryParseDate(p.LogDate, out d);
                    var dc = Xlsx.CellEdit.Date(row, u.LogDate, d); dc.BaseStyle = sty(u.LogDate);
                    if (u.Kind == BookKind.A1A2) dc.DateFormat = "yyyy-mm-dd";
                    edits.Add(dc);
                    var tc = Xlsx.CellEdit.Str(row, u.LogTool, p.Tool); tc.BaseStyle = sty(u.LogTool); edits.Add(tc);
                }
                if (u.LogGas > 0) { var c = Xlsx.CellEdit.Str(row, u.LogGas, p.LogGas); c.BaseStyle = sty(u.LogGas); if (p.LogGas == "") c = Xlsx.CellEdit.Blank(row, u.LogGas); edits.Add(c); }
                if (u.LogLoc > 0) { var c = Xlsx.CellEdit.Str(row, u.LogLoc, p.LogLoc); c.BaseStyle = sty(u.LogLoc); if (p.LogLoc == "") c = Xlsx.CellEdit.Blank(row, u.LogLoc); edits.Add(c); }
                if (u.LogDesc > 0) { var c = Xlsx.CellEdit.Str(row, u.LogDesc, p.LogDesc); c.BaseStyle = sty(u.LogDesc); edits.Add(c); }
                Xlsx.Apply(u.Path, u.LogSheet, edits, true);
                if (p.LogIsNew) { u.Logs.Add(new UsageLog { Row = row, Tool = p.Tool, Gas = p.LogGas, Loc = p.LogLoc, Desc = p.LogDesc, Date = p.LogDate }); u.LogLastRow = row; }
                else { p.OldLog.Gas = p.LogGas; p.OldLog.Loc = p.LogLoc; p.OldLog.Desc = p.LogDesc; }
                msg.Insert(0, (p.LogIsNew ? "變更說明：新增這台機台 (第 " + row + " 列)" : "變更說明：更新第 " + row + " 列") + "　" + p.LogGas);
            }
            msg.Add("已使用：更新 " + cells + " 格" + (p.Changes.Any(c => c.Delta < 0) ? " (含扣點 " + p.Changes.Count(c => c.Delta < 0) + " 格)" : ""));
            if (p.Notes.Count > 0) msg.Add("未寫入 / 注意：" + p.Notes.Count + " 項 (" + string.Join("；", p.Notes) + ")");
            if (t != null && p.TumsClears.Count > 0)
            {
                foreach (var g in p.TumsClears.GroupBy(x => x.Sheet))
                {
                    var edits = new List<Xlsx.CellEdit>();
                    foreach (var tp in g) { edits.Add(Xlsx.CellEdit.Blank(tp.Row, tp.ColTakeOffNo)); if (tp.ColTakeOffSize > 0) edits.Add(Xlsx.CellEdit.Blank(tp.Row, tp.ColTakeOffSize)); }
                    Xlsx.Apply(t.Path, g.Key, edits);
                    foreach (var tp in g) { tp.TakeOffNo = ""; tp.TakeOffSize = ""; }
                }
                msg.Add("TUMs：已清除 " + p.TumsClears.Count + " 列 Take_Off_No");
            }
            return string.Join("\n", msg);
        }
    }
}
