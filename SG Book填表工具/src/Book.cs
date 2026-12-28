// SG Book填表工具 - Book / TUMs / 使用率 / 已供氣機台 資料模型
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace SGFill
{
    public class BookCols
    {
        public int HeaderRow;
        public int GcCode;   // 「GC Code」(WF6 這類接在 GC 的點位，VMB Code 是 NA)
        public int GasType, Gas, Code, Stick, Port, Area, Scada, Dept, Tool, ToolOld, Chamber, Col, Pipe, Status, SupplyDate,
                   Pressure, Flow, EqK, VDate, Odd, Vendor, ToolLoc;
        public List<int> PipeCols = new List<int>();   // 所有管線長度欄 (表頭含 Stick→Tool)
    }

    public class BookRow
    {
        public int R;
        public string GasType = "", Gas = "", Code = "", Stick = "", Port = "", Area = "", Scada = "", Dept = "", Tool = "", Chamber = "", Col = "",
                      Pipe = "", Status = "", SupplyDate = "", Pressure = "", Flow = "", EqK = "", VDate = "", Odd = "", Vendor = "", ToolLoc = "";
        public Color CodeColor = Color.Black;
        public string CodeStick { get { return Stick == "" ? Code : Code + "-" + Stick; } }
        /// <summary>這列是 GC 的點位 (Code 取自 GC Code 欄)，不列入閥箱篩選</summary>
        public bool IsGc;
        /// <summary>V 開頭的 port 禁止當作搬入目標</summary>
        public bool BannedTarget { get { return VPort; } }
        /// <summary>V 開頭的 port (V、VE、VE1、V1…) 不能用</summary>
        public bool VPort { get { return Stick.Trim().StartsWith("V", StringComparison.OrdinalIgnoreCase); } }
        public bool EmptyStatus { get { return Status.Trim() == "" || Status.Trim() == "空"; } }
        public bool Available { get { return EmptyStatus && Tool.Trim() == "" && !VPort; } }
        public BookRow Clone() { return (BookRow)MemberwiseClone(); }
    }

    public class VmbGroup
    {
        public string Code;
        public BookKind Kind;
        public List<BookRow> Rows = new List<BookRow>();
        public ColPos Pos;
        public int? Diff;
        public BookRow First { get { return Rows[0]; } }
        /// <summary>
        /// S1~S10 的 Source/Tool Code 有「請勿排點」(含「請勿排點(萊恩)」這類) → 回傳那段文字；
        /// 空白格 1~3 個當作 Book 誤刪，忽略；空白超過 3 個或沒有「請勿排點」→ ""
        /// </summary>
        public string NoPlanText
        {
            get
            {
                var s = Rows.Where(r => System.Text.RegularExpressions.Regex.IsMatch(r.Stick.Trim(), @"^[Ss](10|[1-9])$")).ToList();
                var no = s.Where(r => r.Tool.Contains("請勿排點")).ToList();
                if (no.Count == 0) return "";
                int blank = s.Count(r => r.Tool.Trim() == "");
                if (blank > 3) return "";
                return no.GroupBy(r => r.Tool.Trim()).OrderByDescending(x => x.Count()).First().Key;
            }
        }

        /// <summary>空的點位，依選點優先順序：A1A2 從 S1 往 S10；A3、A3-2 從 S10 往 S1</summary>
        public List<BookRow> Free { get { return StickOrder(Rows.Where(r => r.Available), Kind != BookKind.A1A2); } }

        public static List<BookRow> StickOrder(IEnumerable<BookRow> rows, bool desc)
        {
            var list = rows.Select((r, i) => new { r, i, k = StickNums(r.Stick) }).ToList();
            list.Sort((a, b) =>
            {
                if ((a.k == null) != (b.k == null)) return a.k == null ? 1 : -1;     // 沒有編號的放後面
                if (a.k != null)
                    for (int j = 0; j < 2; j++)
                    {
                        int c = a.k[j].CompareTo(b.k[j]);
                        if (c != 0) return desc ? -c : c;
                    }
                return a.i.CompareTo(b.i);
            });
            return list.Select(x => x.r).ToList();
        }

        /// <summary>S10 → [10,0]、S3-2 → [3,2]、5 → [5,0]；其他 → null</summary>
        static int[] StickNums(string stick)
        {
            var m = System.Text.RegularExpressions.Regex.Match((stick ?? "").Trim(), @"^[Ss]?(\d+)(?:-(\d+))?$");
            if (!m.Success) return null;
            return new[] { int.Parse(m.Groups[1].Value), m.Groups[2].Success ? int.Parse(m.Groups[2].Value) : 0 };
        }
        public int Used { get { return Rows.Count(r => !r.Available); } }
        public string FreeText
        {
            get
            {
                var f = StickOrder(Rows.Where(r => r.Available), false);
                if (f.Count == 0) return "剩 0 個";
                string list = f.Count == 1 ? f[0].Stick : f.Count == 2 ? f[0].Stick + "、" + f[1].Stick : f[0].Stick + "~" + f[f.Count - 1].Stick;
                if (list.Trim() == "" || list == "~") return "剩 " + f.Count + " 個";
                return "剩 " + f.Count + " 個 (" + list + ")";
            }
        }
    }

    public class BookModel
    {
        public string Path;
        public BookKind Kind;
        public string SheetName;
        public BookCols C = new BookCols();
        public List<BookRow> Rows = new List<BookRow>();
        public XSheet Sheet;
        public XStyles Styles;
        public Dictionary<string, BookRow> ByCodeStick = new Dictionary<string, BookRow>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, Color> ColorOverride = new Dictionary<string, Color>(); // "row,col" → 寫入後的字色
        /// <summary>拖入當下的內容 (寫入前)，扣點時找舊點位用；不再去讀備份資料夾的檔案</summary>
        public BookModel Original;

        public BookModel Snapshot()
        {
            return new BookModel { Path = Path, Kind = Kind, SheetName = SheetName, C = C, Styles = Styles, Rows = Rows.Select(r => r.Clone()).ToList() };
        }

        public static BookModel Load(string path)
        {
            var rd = Xlsx.Reader.Open(path);
            var b = new BookModel { Path = path, Kind = Rules.KindFromFileName(path), Styles = rd.Styles };
            // 找到有 GAS Name + Tool Code + VMB Stick 表頭的工作表
            SheetRef best = null; BookCols bestCols = null; XSheet bestSheet = null;
            foreach (var s in rd.Sheets)
            {
                var head = rd.ReadSheet(s.Name, 12);
                if (head == null) continue;
                var cols = FindCols(head);
                if (cols == null) continue;
                best = s; bestCols = cols;
                bestSheet = rd.ReadSheet(s.Name);
                break;
            }
            if (best == null) throw new Exception("這個檔案找不到 Book 表頭 (GAS Name / VMB Code / VMB Stick / Tool Code)。");
            b.SheetName = best.Name; b.C = bestCols; b.Sheet = bestSheet;
            var C = b.C;
            for (int r = C.HeaderRow + 1; r <= bestSheet.MaxRow; r++)
            {
                var x = bestSheet.Row(r);
                if (x == null) continue;
                string code = x.Get(C.Code).Trim();
                bool gc = false;
                if (code == "" || code.ToUpperInvariant() == "NA")
                {
                    // VMB Code 是 NA：看 GC Code (WF6 這類)，點位一樣寫在 VMB Stick 欄 (V0 / VE)
                    string g = C.GcCode > 0 ? x.Get(C.GcCode).Trim() : "";
                    if (g == "" || g.ToUpperInvariant() == "NA") continue;
                    code = g; gc = true;
                }
                var br = new BookRow
                {
                    R = r,
                    GasType = G(x, C.GasType), Gas = G(x, C.Gas), Code = code, Stick = G(x, C.Stick), Port = G(x, C.Port),
                    Area = G(x, C.Area), Scada = G(x, C.Scada), Dept = G(x, C.Dept), Tool = G(x, C.Tool), Chamber = G(x, C.Chamber),
                    Col = G(x, C.Col), Pipe = G(x, C.Pipe), Status = G(x, C.Status), SupplyDate = G(x, C.SupplyDate), Pressure = G(x, C.Pressure),
                    Flow = G(x, C.Flow), EqK = G(x, C.EqK), VDate = G(x, C.VDate), Odd = G(x, C.Odd), Vendor = G(x, C.Vendor), ToolLoc = G(x, C.ToolLoc)
                };
                br.IsGc = gc;
                br.CodeColor = rd.Styles.Font(x.Style(gc ? C.GcCode : C.Code)).Color;
                b.Rows.Add(br);
                if (!b.ByCodeStick.ContainsKey(br.CodeStick)) b.ByCodeStick[br.CodeStick] = br;
            }
            b.Original = b.Snapshot();
            return b;
        }

        static string G(XRow x, int c) { return c > 0 ? x.Get(c).Trim() : ""; }

        static BookCols FindCols(XSheet sh)
        {
            for (int r = 1; r <= Math.Min(sh.MaxRow, 12); r++)
            {
                var x = sh.Row(r);
                if (x == null) continue;
                var c = new BookCols { HeaderRow = r };
                for (int i = 1; i < x.V.Length; i++)
                {
                    string n = Rules.Norm(x.Get(i));
                    if (n == "") continue;
                    if (n == "gastype" && c.GasType == 0) c.GasType = i;
                    else if (n == "gasname" && c.Gas == 0) c.Gas = i;
                    else if (n.Contains("vmb") && n.EndsWith("code") && !n.Contains("vdb") && !n.Contains("stick") && c.Code == 0) c.Code = i;
                    else if (n.EndsWith("gccode") && !n.Contains("n+1") && c.GcCode == 0) c.GcCode = i;
                    else if (n == "vmbstick" && c.Stick == 0) c.Stick = i;
                    else if (n.Contains("portsize") && c.Port == 0) c.Port = i;
                    else if (n == "vmbarea") c.Area = i;
                    else if (n == "vmbscadastatus") c.Scada = i;
                    else if (n == "dept") c.Dept = i;
                    else if ((n == "toolcode" || n == "source/toolcode") && c.Tool == 0) c.Tool = i;
                    else if (n.StartsWith("toolcode(") || n.StartsWith("source/toolcode(")) c.ToolOld = i;
                    else if (n == "toolchamber") c.Chamber = i;
                    else if (n == "機台柱位") c.Col = i;
                    else if (n.Contains("stick→tool")) { if (c.Pipe == 0) c.Pipe = i; c.PipeCols.Add(i); }
                    else if (n == "supplystatus") c.Status = i;
                    else if (n == "supplydate") c.SupplyDate = i;
                    else if (n.StartsWith("toolpressure")) c.Pressure = i;
                    else if (n.StartsWith("toolmaxflow")) c.Flow = i;
                    else if (n == "eq(k)") c.EqK = i;
                    else if (n == "承商排點日期") c.VDate = i;
                    else if (n == "odddate") c.Odd = i;
                    else if (n == "排點廠商") c.Vendor = i;
                    else if (n == "toollocation") c.ToolLoc = i;
                }
                if (c.Gas > 0 && c.Code > 0 && c.Stick > 0 && c.Tool > 0 && c.Status > 0) return c;
            }
            return null;
        }

        public List<VmbGroup> Groups()
        {
            var d = new Dictionary<string, VmbGroup>();
            var list = new List<VmbGroup>();
            foreach (var r in Rows.Where(x => !x.IsGc))
            {
                VmbGroup g;
                if (!d.TryGetValue(r.Code, out g))
                {
                    g = new VmbGroup { Code = r.Code, Kind = Kind, Pos = Rules.ParseSource(r.Code) };
                    d[r.Code] = g; list.Add(g);
                }
                g.Rows.Add(r);
            }
            return list;
        }

        public BookRow Find(string codeStick)
        {
            if (string.IsNullOrWhiteSpace(codeStick)) return null;
            BookRow r;
            string k = codeStick.Trim();
            if (ByCodeStick.TryGetValue(k, out r)) return r;
            var same = Rows.Where(x => string.Equals(x.CodeStick, k, StringComparison.OrdinalIgnoreCase)).ToList();
            if (same.Count > 0) return same[0];
            // 只輸入 GC Code (例如 FF0833A_10m0)：寫 V0
            var gc = Rows.Where(x => x.IsGc && string.Equals(x.Code, k, StringComparison.OrdinalIgnoreCase)).ToList();
            if (gc.Count == 0) return null;
            // 只挑 V0 (或沒寫點位的列)；VE 這類不自動挑，要用 GC Code-點位 指定
            var main = gc.Where(x => x.Stick.Trim() == "" || x.Stick.Trim().ToUpperInvariant() == "V0").ToList();
            if (main.Count == 0) return null;
            return main.FirstOrDefault(x => x.Tool.Trim() == "") ?? main[0];
        }

        /// <summary>下拉選單的值：大小寫不同 (3f / 3F) 當同一個，用出現最多的寫法</summary>
        static List<string> Values(IEnumerable<string> src)
        {
            return src.Where(v => v != "" && !string.Equals(v, "NA", StringComparison.OrdinalIgnoreCase))
                      .GroupBy(v => v, StringComparer.OrdinalIgnoreCase)
                      .Select(g => g.GroupBy(v => v).OrderByDescending(x => x.Count()).First().Key)
                      .OrderBy(v => v, StringComparer.OrdinalIgnoreCase).ToList();
        }
        public List<string> ScadaValues() { return Values(Rows.Select(r => r.Scada)); }
        public List<string> ToolLocValues() { return C.ToolLoc > 0 ? Values(Rows.Select(r => r.ToolLoc)) : new List<string>(); }
        public List<string> AreaValues(string scada)
        {
            return Values(Rows.Where(r => scada == "" || string.Equals(r.Scada, scada, StringComparison.OrdinalIgnoreCase)).Select(r => r.Area));
        }

        // ---- 寫入欄位 (自動填寫會填的欄位)
        public class Fill
        {
            public string Dept = "", Tool = "", Chamber = "", Col = "", Pressure = "", Flow = "", EqK = "", VDate = "", Vendor = "", Odd = "", Pipe = "", Status = "";
        }

        public static readonly string[] FillNames = { "DEPT", "Source /Tool Code", "Tool Chamber", "機台柱位", "壓力", "流量", "EQ(K)", "承商排點日期", "排點廠商", "ODD Date", "管線長度", "Supply Status" };

        public string[] Current(BookRow r)
        {
            return new[] { r.Dept, r.Tool, r.Chamber, r.Col, r.Pressure, r.Flow, r.EqK, r.VDate, r.Vendor, r.Odd, r.Pipe, r.Status };
        }

        public static string[] Values(Fill f)
        {
            return new[] { f.Dept, f.Tool, f.Chamber, f.Col, f.Pressure, f.Flow, f.EqK, f.VDate, f.Vendor, f.Odd, f.Pipe, f.Status };
        }

        int[] FillCols() { return new[] { C.Dept, C.Tool, C.Chamber, C.Col, C.Pressure, C.Flow, C.EqK, C.VDate, C.Vendor, C.Odd, C.Pipe, C.Status }; }

        public List<Xlsx.CellEdit> EditsFor(BookRow r, Fill f)
        {
            var e = new List<Xlsx.CellEdit>();
            var cols = FillCols();
            var vals = Values(f);
            for (int i = 0; i < cols.Length; i++)
            {
                if (cols[i] <= 0) continue;
                bool isDate = i == 7 || i == 9;
                bool isNum = i == 4 || i == 5 || i == 10;
                Xlsx.CellEdit ce;
                string v = vals[i] ?? "";
                if (isDate) ce = Xlsx.CellEdit.Auto(r.R, cols[i], v, true);
                else if (isNum) ce = Xlsx.CellEdit.Auto(r.R, cols[i], v, false);
                else ce = v.Trim() == "" ? Xlsx.CellEdit.Blank(r.R, cols[i]) : Xlsx.CellEdit.Str(r.R, cols[i], v);
                if (i == 1 && v.Trim() != "" && Rules.ToolCodeRed(Kind)) ce.FontArgb = "FFFF0000";
                e.Add(ce);
            }
            return e;
        }

        public void ApplyInMemory(BookRow r, Fill f)
        {
            r.Dept = f.Dept; r.Tool = f.Tool; r.Chamber = f.Chamber; r.Col = f.Col; r.Pressure = f.Pressure; r.Flow = f.Flow; r.EqK = f.EqK;
            r.VDate = f.VDate; r.Vendor = f.Vendor; r.Odd = f.Odd; r.Pipe = f.Pipe; r.Status = f.Status;
            var cols = FillCols(); var vals = Values(f);
            var x = Sheet.Row(r.R);
            if (x != null)
                for (int i = 0; i < cols.Length; i++) if (cols[i] > 0) x.Set(cols[i], vals[i]);
            if (Rules.ToolCodeRed(Kind) && f.Tool.Trim() != "" && C.Tool > 0) ColorOverride[r.R + "," + C.Tool] = Color.Red;
            ByCodeStick[r.CodeStick] = r;
        }

        public Fill FillOf(BookRow r)
        {
            return new Fill { Dept = r.Dept, Tool = r.Tool, Chamber = r.Chamber, Col = r.Col, Pressure = r.Pressure, Flow = r.Flow, EqK = r.EqK, VDate = r.VDate, Vendor = r.Vendor, Odd = r.Odd, Pipe = r.Pipe, Status = r.Status };
        }

        public static Fill Cleared() { return new Fill { Status = "空" }; }

        public void SetStatusInMemory(BookRow r, string status, string date)
        {
            r.Status = status; r.SupplyDate = date;
            var x = Sheet.Row(r.R);
            if (x != null) { if (C.Status > 0) x.Set(C.Status, status); if (C.SupplyDate > 0) x.Set(C.SupplyDate, date); }
        }

        public Xlsx.WriteResult Write(List<Xlsx.CellEdit> edits)
        {
            return Xlsx.Apply(Path, SheetName, edits, false, Sheet.ColStyle);
        }
    }

    // ------------------------------------------------------------------ TUMs
    public class TumsPoint
    {
        public string Sheet;
        public int Row;
        public string Gas = "", Component = "", TPOC = "", TakeOffNo = "", TakeOffSize = "", Pressure = "", Flow = "";
        public int ColTakeOffNo, ColTakeOffSize;
        public override string ToString() { return Gas + "  " + Component + (TPOC != "" ? "  (" + TPOC + ")" : ""); }
    }

    /// <summary>一組 TPOC：同一種氣體、同一個 Take_Off_No 的幾列 (腔體合併成一個寫法)</summary>
    public class TumsGroup
    {
        public string Gas = "", TakeOffNo = "", Pressure = "", Flow = "", TPOC = "";
        public List<TumsPoint> Points = new List<TumsPoint>();
        public List<string> Chambers = new List<string>();
        public string Chamber { get { return Rules.MergeChambers(Chambers); } }
        public int IndexInGas, CountInGas;
    }

    public class TumsInfo
    {
        public List<TumsGroup> Groups = new List<TumsGroup>();

        /// <summary>依氣體分組 (氣體照第一次出現的順序)；同氣體 + 同 Take_Off_No 合成一組</summary>
        public void BuildGroups()
        {
            Groups.Clear();
            var gasOrder = new List<string>();
            foreach (var p in Points) { string k = Rules.NormGas(p.Gas); if (!gasOrder.Contains(k)) gasOrder.Add(k); }
            foreach (var gk in gasOrder)
            {
                var mine = new List<TumsGroup>();
                foreach (var p in Points.Where(x => Rules.NormGas(x.Gas) == gk))
                {
                    TumsGroup g = p.TakeOffNo != "" ? mine.FirstOrDefault(x => string.Equals(x.TakeOffNo, p.TakeOffNo, StringComparison.OrdinalIgnoreCase)) : null;
                    if (g == null) { g = new TumsGroup { Gas = p.Gas, TakeOffNo = p.TakeOffNo, TPOC = p.TPOC }; mine.Add(g); }
                    g.Points.Add(p);
                    if (p.Component != "" && !g.Chambers.Contains(p.Component)) g.Chambers.Add(p.Component);
                    if (g.Pressure == "") g.Pressure = p.Pressure;
                    if (g.Flow == "") g.Flow = p.Flow;
                }
                for (int i = 0; i < mine.Count; i++) { mine[i].IndexInGas = i + 1; mine[i].CountInGas = mine.Count; }
                Groups.AddRange(mine);
            }
        }

        public string Path;
        public string ToolCode = "", Dept = "", EqK = "", Odd = "", Location = "", Floor = "", BayId = "", Micap = "", AreaRaw = "", Phase = "", Col = "";
        public List<TumsPoint> Points = new List<TumsPoint>();

        public static TumsInfo Load(string path)
        {
            var rd = Xlsx.Reader.Open(path);
            var t = new TumsInfo { Path = path };
            var comp = rd.Sheets.FirstOrDefault(s => s.Name.Trim().Equals("Component", StringComparison.OrdinalIgnoreCase));
            var kv = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (comp != null)
            {
                var sh = rd.ReadSheet(comp.Name, 6);
                for (int r = 1; r <= 5; r++)
                {
                    var x = sh.Row(r); if (x == null) continue;
                    for (int c = 1; c < x.V.Length - 1; c++)
                    {
                        string k = x.Get(c).Trim();
                        if (k != "" && !kv.ContainsKey(k)) kv[k] = x.Get(c + 1).Trim();
                    }
                }
            }
            Func<string, string> K = k => { string v; return kv.TryGetValue(k, out v) ? v : ""; };
            t.ToolCode = K("EQ Name");
            t.AreaRaw = K("Area");
            t.Dept = Regex.Replace(t.AreaRaw, @"^F\d+\s+", "", RegexOptions.IgnoreCase).Trim();
            t.Phase = K("Phase");
            t.EqK = Regex.Replace(t.Phase, @"^[A-Za-z](?=\d)", "");
            t.Odd = Rules.NormalizeDate(K("MiCAP ODD"));
            t.Location = K("Location");
            t.Floor = K("Floor");
            t.BayId = K("Bay ID");
            t.Micap = K("Micap_id");

            // 圖框分頁：A 欄標籤、B 欄內容 (柱位、區域/樓層、區域、Micap No.、BAY位)
            var frame = rd.Sheets.FirstOrDefault(s => s.Name.Trim() == "圖框");
            if (frame != null)
            {
                var fs = rd.ReadSheet(frame.Name, 80);
                var fk = new Dictionary<string, string>();
                foreach (var x in fs.Rows.Values)
                {
                    string k = Rules.Norm(x.Get(1));
                    if (k != "" && !fk.ContainsKey(k)) fk[k] = x.Get(2).Trim();
                }
                Func<string, string> F = k => { string v; return fk.TryGetValue(Rules.Norm(k), out v) ? v : ""; };
                t.Col = F("柱位");
                if (F("區域/樓層") != "") t.Floor = F("區域/樓層");
                if (t.Location == "") t.Location = F("區域");
                if (t.Micap == "") t.Micap = F("Micap No.");
                if (t.BayId == "") t.BayId = F("BAY位");
                if (t.ToolCode == "") t.ToolCode = F("TOOL_ID");
                if (t.Odd == "") t.Odd = Rules.NormalizeDate(F("會勘日期"));
                if (t.AreaRaw == "") { t.AreaRaw = F("AREA/DEPT"); t.Dept = Regex.Replace(t.AreaRaw, @"^F\d+\s+", "", RegexOptions.IgnoreCase).Trim(); }
                if (t.Phase == "") { t.Phase = F("PHASE"); t.EqK = Regex.Replace(t.Phase, @"^[A-Za-z](?=\d)", ""); }
            }

            var sg = rd.Sheets.FirstOrDefault(s => s.Name.Trim().Equals("SG", StringComparison.OrdinalIgnoreCase));
            if (sg != null) ReadSG(rd.ReadSheet(sg.Name), t);
            var lds = rd.Sheets.FirstOrDefault(s => s.Name.Trim().Equals("LDS", StringComparison.OrdinalIgnoreCase));
            if (lds != null) ReadLDS(rd.ReadSheet(lds.Name), t);
            if (t.ToolCode == "" && t.Points.Count == 0) throw new Exception("這個檔案不像 TUMs (找不到 Component / SG / LDS 分頁資料)。");
            t.BuildGroups();
            return t;
        }

        static void ReadSG(XSheet sh, TumsInfo t)
        {
            var h = sh.Row(1); if (h == null) return;
            int cNo = 0, cSize = 0, cComp = 0, cGas = 0, cP = 0, cF = 0, cT = 0;
            for (int c = 1; c < h.V.Length; c++)
            {
                string n = Rules.Norm(h.Get(c));
                if (n == "take_off_no") cNo = c;
                else if (n == "take_off_size") cSize = c;
                else if (n == "component") cComp = c;
                else if (n == "gas_category") cGas = c;
                else if (n == "pressure") cP = c;
                else if (n == "flow") cF = c;
                else if (n == "tpocnumber") cT = c;
            }
            if (cGas == 0) return;
            for (int r = 3; r <= sh.MaxRow; r++)
            {
                var x = sh.Row(r); if (x == null) continue;
                string gas = x.Get(cGas).Trim();
                if (gas == "") continue;
                var p = new TumsPoint
                {
                    Sheet = sh.Name, Row = r, Gas = gas, Component = cComp > 0 ? x.Get(cComp).Trim() : "",
                    TPOC = cT > 0 ? x.Get(cT).Trim() : "", TakeOffNo = cNo > 0 ? x.Get(cNo).Trim() : "", TakeOffSize = cSize > 0 ? x.Get(cSize).Trim() : "",
                    ColTakeOffNo = cNo, ColTakeOffSize = cSize
                };
                if (cP > 0) p.Pressure = ToKg(x.Get(cP), x.Get(cP + 2));
                if (cF > 0) p.Flow = ToLpm(x.Get(cF), x.Get(cF + 2));
                t.Points.Add(p);
            }
        }

        static void ReadLDS(XSheet sh, TumsInfo t)
        {
            var h = sh.Row(2); if (h == null) return;
            int cGas = 0, cComp1 = 0, cComp2 = 0, cPm = 0, cPu = 0, cFp = 0, cFu = 0, cT2 = 0, compSeen = 0, tSeen = 0;
            for (int c = 1; c < h.V.Length; c++)
            {
                string n = Rules.Norm(h.Get(c));
                if (n == "gas_category" && cGas == 0) cGas = c;
                else if (n == "component") { compSeen++; if (compSeen == 1) cComp1 = c; if (compSeen == 2) cComp2 = c; }
                else if (n == "pressure_max") cPm = c;
                else if (n == "pressure_unit") cPu = c;
                else if (n == "flow_peak") cFp = c;
                else if (n == "flow_unit") cFu = c;
                else if (n == "tpoc_number") { tSeen++; if (tSeen == 2) cT2 = c; }
            }
            if (cGas == 0) return;
            for (int r = 3; r <= sh.MaxRow; r++)
            {
                var x = sh.Row(r); if (x == null) continue;
                string gas = x.Get(cGas).Trim();
                if (gas == "") continue;
                t.Points.Add(new TumsPoint
                {
                    // 有 Mainframe (右半邊) 的 Component 就用它，沒有才用左邊的
                    Sheet = sh.Name, Row = r, Gas = gas, Component = cComp2 > 0 && x.Get(cComp2).Trim() != "" ? x.Get(cComp2).Trim() : (cComp1 > 0 ? x.Get(cComp1).Trim() : ""),
                    TPOC = cT2 > 0 ? x.Get(cT2).Trim() : "",
                    Pressure = cPm > 0 ? ToKg(x.Get(cPm), cPu > 0 ? x.Get(cPu) : "") : "",
                    Flow = cFp > 0 ? ToLpm(x.Get(cFp), cFu > 0 ? x.Get(cFu) : "") : ""
                });
            }
        }

        /// <summary>壓力換算成 kg/cm2 (Book 的 Tool Pressure 單位)</summary>
        public static string ToKg(string v, string unit)
        {
            double d;
            if (!double.TryParse((v ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return (v ?? "").Trim();
            string u = Rules.Norm(unit);
            if (u == "mpa") d *= 10.1972;
            else if (u == "kpa") d *= 0.0101972;
            else if (u == "psi" || u == "psig") d *= 0.070307;
            else if (u == "bar") d *= 1.01972;
            return Math.Round(d, 2).ToString("0.##", CultureInfo.InvariantCulture);
        }

        public static string ToLpm(string v, string unit)
        {
            double d;
            if (!double.TryParse((v ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return (v ?? "").Trim();
            string u = Rules.Norm(unit);
            if (u == "sccm" || u == "ccm") d /= 1000.0;
            return Math.Round(d, 3).ToString("0.###", CultureInfo.InvariantCulture);
        }

        public string ScadaGuess() { return Rules.ScadaFromArea(Location); }
    }

    // ------------------------------------------------------------------ 已供氣機台 (GD大表)
    public class SuppliedList
    {
        public string Path;
        public Dictionary<string, string> Tools = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); // 機台碼 → 供氣日期

        public static SuppliedList Load(string path)
        {
            var rd = Xlsx.Reader.Open(path);
            var s = new SuppliedList { Path = path };
            var rx = new Regex(@"^[A-Z0-9]{10}$");
            foreach (var sr in rd.Sheets)
            {
                var sh = rd.ReadSheet(sr.Name);
                if (sh == null) continue;
                foreach (var x in sh.Rows.Values)
                {
                    string date = "";
                    var codes = new List<string>();
                    for (int c = 1; c < x.V.Length; c++)
                    {
                        string v = x.Get(c).Trim();
                        if (v == "") continue;
                        if (rx.IsMatch(v.ToUpperInvariant()) && Regex.IsMatch(v, "[A-Za-z]") && Regex.IsMatch(v, @"\d")) codes.Add(v.ToUpperInvariant());
                        else if (date == "") { DateTime d; if (Rules.TryParseDate(v, out d)) date = d.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture); }
                    }
                    foreach (var c in codes)
                        if (!s.Tools.ContainsKey(c) || (s.Tools[c] == "" && date != "")) s.Tools[c] = date;
                }
            }
            if (s.Tools.Count == 0) throw new Exception("這個檔案找不到機台碼。");
            return s;
        }
    }
}
