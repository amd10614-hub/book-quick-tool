// SG Book填表工具 - 寫入 / 清除 / 移動 / 寫回 使用率與 TUMs / 檢查 / 圖片
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace SGFill
{
    public class FormItem
    {
        public BookRow Row;              // null = 只是使用率的提醒列
        public string Gas = "", CodeStick = "", Area = "";
        public UsageEntry Usage;
        public string UsageText = "";
        public TumsGroup Group;
        public bool TumsWrite;
        public string TumsText = "", MatchNote = "";
    }

    public class AutoFilter
    {
        public string Scada = "", ToolLoc = "", Floor = "", VmbFloor = "", Sub = "", Note = "";
        public List<string> Areas = new List<string>();
        public bool Warn;
    }

    public static class Ops
    {
        /// <summary>拖入 TUMs 後自動選：VMB Scada Status、Tool Location、VMB Area (依 a/b 區與樓層)</summary>
        public static AutoFilter AutoSelect(BookModel b, TumsInfo t)
        {
            var a = new AutoFilter();
            var scadas = b.ScadaValues();
            // Scada：機台碼第六位 (P → A3-2、L → A3、1 → A1)，判斷不了才用 TUMs Location
            string ta0 = Rules.ToolArea(t.ToolCode);
            string sc = ta0.Contains(" ") ? ta0.Split(' ')[0] : "";
            if (!scadas.Contains(sc)) sc = t.ScadaGuess();
            if (!scadas.Contains(sc)) sc = scadas.FirstOrDefault(x => x != "" && sc != "" && x.StartsWith(sc.Split('-')[0])) ?? "";
            a.Scada = scadas.Contains(sc) ? sc : "";
            // 樓層：機台碼第六位最準 (P = A3-2 3F → L30)；機台碼判斷不了才用 TUMs 的 Floor / 圖框 區域/樓層 / Location
            string toolFloor = Rules.FloorFromToolCode(t.ToolCode);
            string tumsFloor = Rules.FindFloor(t.Floor, t.Location);
            string floor = toolFloor != "" ? toolFloor : tumsFloor;
            bool fromTool = toolFloor != "";
            string conflict = toolFloor != "" && tumsFloor != "" && tumsFloor != toolFloor
                ? "；TUMs 寫 " + tumsFloor + "，但機台碼是 " + Rules.ToolArea(t.ToolCode) + "，以機台碼為準" : "";
            a.Floor = floor;
            string loc = Rules.FloorToToolLocation(floor);
            if (b.ToolLocValues().Contains(loc)) a.ToolLoc = loc;
            // VMB Area：先看 a/b 區，再看樓層 (L30 → L20、L50 → L40)
            var areas = b.AreaValues(a.Scada);
            a.Sub = Rules.SubArea(t.Location);
            var byLoc = a.Sub == "" ? new List<string>() : areas.Where(x => Rules.SubArea(x) == a.Sub).ToList();
            if (byLoc.Count > 0) areas = byLoc;
            a.VmbFloor = Rules.VmbFloorFor(floor);
            var byFloor = areas.Where(x => Rules.AreaOnFloor(x, a.VmbFloor)).ToList();
            if (byFloor.Count > 0) areas = byFloor;
            if (byLoc.Count > 0 || byFloor.Count > 0) a.Areas = areas;
            if (a.VmbFloor == "") { a.Warn = true; a.Note = "VMB Area 沒有自動選：TUMs 讀不到樓層 (Floor=「" + t.Floor + "」、Location=「" + t.Location + "」)，請手動選"; }
            else if (byFloor.Count == 0) { a.Warn = true; a.Note = "VMB Area 沒有自動選：機台 " + floor + "，但 Book" + (a.Scada != "" ? " 的 " + a.Scada : "") + " 找不到 " + a.VmbFloor + " 的區域，請手動選"; }
            else a.Note = "VMB Area 自動選 " + a.Areas.Count + " 個 (機台 " + floor + (fromTool ? " 依機台碼" : " 依 TUMs") + " → " + a.VmbFloor + (a.Sub != "" && byLoc.Count > 0 ? "、" + a.Sub : "") + ")";
            if (conflict != "") { a.Note += conflict; a.Warn = true; }
            return a;
        }

        public static string Today { get { return DateTime.Today.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture); } }

        // ------------------------------------------------ Book 寫入 / 清除
        public static Xlsx.WriteResult WriteRow(BookModel b, BookRow r, BookModel.Fill f)
        {
            var res = b.Write(b.EditsFor(r, f));
            b.ApplyInMemory(r, f);
            return res;
        }

        public static Xlsx.WriteResult ClearRows(BookModel b, List<BookRow> rows)
        {
            var edits = new List<Xlsx.CellEdit>();
            var f = BookModel.Cleared();
            foreach (var r in rows) edits.AddRange(b.EditsFor(r, f));
            var res = b.Write(edits);
            foreach (var r in rows) b.ApplyInMemory(r, BookModel.Cleared());
            return res;
        }

        /// <summary>更新點位：管線長度要寫成什麼 (各管線長度欄)；note = 無法重算時的提醒</summary>
        public static Dictionary<int, string> MovePipes(BookModel b, BookRow src, BookRow dst, bool recalc, out string note)
        {
            note = "";
            var x = b.Sheet.Row(src.R);
            var vals = new Dictionary<int, string>();
            foreach (var pc in b.C.PipeCols) vals[pc] = x != null ? x.Get(pc).Trim() : "";
            if (recalc && vals.Values.Any(v => v != ""))
            {
                var p = Rules.PipeLengthFor(src.Col, dst.Code);
                if (p.HasValue) { foreach (var pc in vals.Keys.ToList()) if (vals[pc] != "") vals[pc] = p.Value.ToString(); }
                else note = "無法重新計算管線長度，已照原值移動";
            }
            return vals;
        }

        /// <summary>更新點位：來源 (搬出) 的填寫內容搬到目標 (搬入)，來源清空</summary>
        public static string Move(BookModel b, BookRow src, BookRow dst, bool recalcPipe)
        {
            // 清單選好之後 Book 被改過 → 擋住
            var fresh = Xlsx.Reader.Open(b.Path).ReadSheet(b.SheetName);
            Func<BookRow, bool> same = r => fresh.Get(r.R, b.C.Code).Trim() == r.Code && (b.C.Stick <= 0 || fresh.Get(r.R, b.C.Stick).Trim() == r.Stick);
            if (!same(src) || !same(dst)) throw new Exception("資料列已變動，請按『重新讀取清單』後再選一次。");
            string note;
            var pipes = MovePipes(b, src, dst, recalcPipe, out note);
            var f = b.FillOf(src);
            if (b.C.Pipe > 0) f.Pipe = pipes.ContainsKey(b.C.Pipe) ? pipes[b.C.Pipe] : f.Pipe;
            var pipeSet = new HashSet<int>(b.C.PipeCols);
            var edits = b.EditsFor(dst, f).Where(e => !pipeSet.Contains(e.Col)).ToList();
            foreach (var kv in pipes) edits.Add(Xlsx.CellEdit.Auto(dst.R, kv.Key, kv.Value, false));
            edits.AddRange(b.EditsFor(src, BookModel.Cleared()).Where(e => !pipeSet.Contains(e.Col)));
            foreach (var pc in b.C.PipeCols) edits.Add(Xlsx.CellEdit.Blank(src.R, pc));
            b.Write(edits);
            b.ApplyInMemory(dst, f);
            b.ApplyInMemory(src, BookModel.Cleared());
            var dx = b.Sheet.Row(dst.R); var sx = b.Sheet.Row(src.R);
            foreach (var kv in pipes) { if (dx != null) dx.Set(kv.Key, kv.Value); if (sx != null) sx.Set(kv.Key, ""); }
            return note;
        }

        // ------------------------------------------------ 檢查
        public static List<BookRow> AreaMismatch(BookModel b)
        {
            return b.Rows.Where(r =>
            {
                if (r.IsGc || r.Area == "" || r.Area.ToUpperInvariant() == "NA") return false;
                string exp = Rules.ScadaFromArea(r.Area);
                return exp != "" && !string.Equals(exp, r.Scada, StringComparison.OrdinalIgnoreCase);
            }).ToList();
        }

        public static Xlsx.WriteResult FixArea(BookModel b, List<BookRow> rows)
        {
            var edits = rows.Select(r => Xlsx.CellEdit.Str(r.R, b.C.Scada, Rules.ScadaFromArea(r.Area))).ToList();
            var res = b.Write(edits);
            foreach (var r in rows)
            {
                r.Scada = Rules.ScadaFromArea(r.Area);
                var x = b.Sheet.Row(r.R); if (x != null) x.Set(b.C.Scada, r.Scada);
            }
            return res;
        }

        public static List<BookRow> RemovedTools(BookModel b)
        {
            return b.Rows.Where(r => r.Tool.Trim() == "" && r.Status.Trim() == "預排").ToList();
        }

        // ------------------------------------------------ 已供氣 → 供氣中
        public static Xlsx.WriteResult SupplyUpdate(BookModel b, Dictionary<BookRow, string> rowsDate)
        {
            var edits = new List<Xlsx.CellEdit>();
            foreach (var kv in rowsDate)
            {
                edits.Add(Xlsx.CellEdit.Str(kv.Key.R, b.C.Status, "供氣中"));
                if (b.C.SupplyDate > 0)
                {
                    DateTime d;
                    if (!Rules.TryParseDate(kv.Value, out d)) d = DateTime.Today;
                    edits.Add(Xlsx.CellEdit.Date(kv.Key.R, b.C.SupplyDate, d));
                }
            }
            var res = b.Write(edits);
            foreach (var kv in rowsDate)
            {
                DateTime d; if (!Rules.TryParseDate(kv.Value, out d)) d = DateTime.Today;
                b.SetStatusInMemory(kv.Key, "供氣中", d.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture));
            }
            return res;
        }

        // ------------------------------------------------ 點位 / 表單：比對 Book ↔ 使用率 ↔ TUMs 表單
        public static List<FormItem> PlanWriteBack(BookModel b, string tool, UsagePlan up, TumsInfo t)
        {
            var items = new List<FormItem>();
            if (b == null || string.IsNullOrWhiteSpace(tool)) return items;
            foreach (var pt in UsageOps.ToolPoints(b, tool.Trim()))
            {
                var row = b.Find(pt.CodeStick);
                var it = new FormItem { Row = row, Gas = pt.Gas, CodeStick = pt.CodeStick, Area = pt.Area };
                if (up != null)
                {
                    UsageEntry e; up.PointEntry.TryGetValue(pt.CodeStick, out e);
                    it.Usage = e;
                    string st; it.UsageText = up.PointStatus.TryGetValue(pt.CodeStick, out st) ? st : "";
                }
                items.Add(it);
            }
            if (up != null)
                foreach (var c in up.Changes.Where(c => c.Delta < 0))
                    items.Add(new FormItem { Gas = c.Gas, Area = c.Area, Usage = c.Entry, UsageText = c.Why + " 已使用 " + c.Delta });
            if (up != null)
                foreach (var n in up.Notes.Where(n => n.Contains("無法判斷")))
                    items.Add(new FormItem { UsageText = n });
            if (t != null && string.Equals(t.ToolCode.Trim(), tool.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                // 每一組 TPOC 挑一個 Book 點位：Take_Off_No 已經一樣 > Tool Chamber > 壓力 > 流量
                var used = new HashSet<FormItem>();
                foreach (var g in t.Groups)
                {
                    FormItem best = null; int bs = -1; string why = "";
                    foreach (var i in items.Where(x => x.Row != null && !used.Contains(x) && Rules.GasEq(x.Gas, g.Gas)))
                    {
                        int sc = 0; var w = new List<string>();
                        if (string.Equals(i.CodeStick, g.TakeOffNo, StringComparison.OrdinalIgnoreCase)) { sc += 100; w.Add("Take_Off_No"); }
                        string ch = Rules.Norm(i.Row.Chamber), gc = Rules.Norm(g.Chamber);
                        if (ch != "" && (ch == gc || g.Chambers.Any(c => Rules.Norm(c) == ch))) { sc += 20; w.Add("Tool Chamber"); }
                        if (Same(i.Row.Pressure, g.Pressure)) { sc += 5; w.Add("壓力"); }
                        if (Same(i.Row.Flow, g.Flow)) { sc += 5; w.Add("流量"); }
                        if (sc > bs) { bs = sc; best = i; why = string.Join("、", w); }
                    }
                    if (best == null) continue;
                    used.Add(best);
                    best.Group = g;
                    best.MatchNote = "Book 填入資料：Tool Chamber " + best.Row.Chamber + (why != "" ? " (相同：" + why + ")" : "");
                    var need = g.Points.Where(p => p.ColTakeOffNo > 0 && !string.Equals(p.TakeOffNo, best.CodeStick, StringComparison.OrdinalIgnoreCase)).ToList();
                    if (g.Points.All(p => p.ColTakeOffNo <= 0)) best.TumsText = "LDS 分頁 (沒有 Take_Off_No 欄)";
                    else if (need.Count == 0) best.TumsText = "TUMs 已一致";
                    else
                    {
                        best.TumsWrite = true;
                        string old = need[0].TakeOffNo;
                        best.TumsText = (old == "" ? "寫入 Take_Off_No" : "Take_Off_No " + old + " → " + best.CodeStick) + (g.Points.Count > 1 ? " (" + g.Points.Count + " 列：" + g.Chamber + ")" : "");
                    }
                }
                foreach (var i in items.Where(i => i.Row != null && i.Group == null)) i.TumsText = "TUMs 沒有這個氣體 (或組數不夠)";
            }
            else if (t != null) foreach (var i in items.Where(i => i.Row != null)) i.TumsText = "TUMs 表單的機台是 " + t.ToolCode;
            return items;
        }

        static bool Same(string a, string b)
        {
            double x, y;
            if (double.TryParse((a ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out x) && double.TryParse((b ?? "").Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out y))
                return Math.Abs(x - y) < 0.011;
            return (a ?? "").Trim() != "" && string.Equals((a ?? "").Trim(), (b ?? "").Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>寫入表單：把 Book 的 Code-Stick 寫進 TUMs 表單的 Take_Off_No (同一組的每一列都寫)</summary>
        public static string ApplyTumsForm(TumsInfo t, List<FormItem> items)
        {
            var tw = items.Where(i => i.TumsWrite && i.Group != null).ToList();
            var rows = new List<KeyValuePair<TumsPoint, FormItem>>();
            foreach (var i in tw) foreach (var p in i.Group.Points.Where(p => p.ColTakeOffNo > 0)) rows.Add(new KeyValuePair<TumsPoint, FormItem>(p, i));
            foreach (var g in rows.GroupBy(k => k.Key.Sheet))
            {
                var edits = new List<Xlsx.CellEdit>();
                foreach (var k in g)
                {
                    edits.Add(Xlsx.CellEdit.Str(k.Key.Row, k.Key.ColTakeOffNo, k.Value.CodeStick));
                    if (k.Key.ColTakeOffSize > 0 && k.Value.Row != null && k.Value.Row.Port != "") edits.Add(Xlsx.CellEdit.Str(k.Key.Row, k.Key.ColTakeOffSize, k.Value.Row.Port));
                }
                Xlsx.Apply(t.Path, g.Key, edits);
                foreach (var k in g) { k.Key.TakeOffNo = k.Value.CodeStick; if (k.Value.Row != null) k.Key.TakeOffSize = k.Value.Row.Port; }
            }
            foreach (var i in tw) i.Group.TakeOffNo = i.CodeStick;
            return rows.Count > 0 ? "TUMs 表單：已寫入 " + rows.Count + " 列 Take_Off_No (" + tw.Count + " 個點位)" : "TUMs 表單：沒有需要更新的點位";
        }

        // ------------------------------------------------ 輸出機台點位圖片
        public static Bitmap RenderRows(BookModel b, List<BookRow> rows)
        {
            int c0 = b.C.GasType > 0 ? b.C.GasType : 1;
            int c1 = b.C.SupplyDate > 0 ? b.C.SupplyDate : b.C.Status;
            return RenderSheet(b.Sheet, b.Styles, b.C.HeaderRow, rows.Select(r => r.R).ToList(), c0, c1, b.ColorOverride);
        }

        /// <summary>照 Excel 樣式把工作表的 標題列 + 指定列 畫成圖片</summary>
        public static Bitmap RenderSheet(XSheet sh, XStyles st, int headerRow, List<int> rowNums, int c0, int c1, Dictionary<string, Color> ov)
        {
            if (ov == null) ov = new Dictionary<string, Color>();
            var cols = Enumerable.Range(c0, c1 - c0 + 1).Where(c => !sh.HiddenCols.Contains(c)).ToList();
            Func<int, int> excelPx = c =>
            {
                double w; if (!sh.ColWidth.TryGetValue(c, out w)) w = sh.DefaultColWidth;
                return Math.Max(8, (int)Math.Round(w * 7 + 5));
            };
            // 欄寬：照 Book，但資料放不下時自動加寬 (例如 VMB Area 被裁掉)
            var widths = new Dictionary<int, int>();
            using (var tmp = new Bitmap(1, 1))
            using (var mg = Graphics.FromImage(tmp))
            {
                foreach (var c in cols)
                {
                    int need = excelPx(c);
                    foreach (var rn in rowNums)
                    {
                        var x = sh.Row(rn); if (x == null) continue;
                        string v = x.Get(c); if (v == "") continue;
                        var fnt = st.Font(x.Style(c));
                        var fs = fnt.Bold ? FontStyle.Bold : FontStyle.Regular;
                        using (var f = MakeFont(fnt.Name, Math.Max(6f, fnt.Size), fs))
                            foreach (var line in v.Split('\n'))
                                need = Math.Max(need, (int)Math.Ceiling(mg.MeasureString(line, f).Width) + 10);
                    }
                    widths[c] = need;
                }
            }
            Func<int, int> colPx = c => widths[c];
            var hdr = sh.Row(headerRow);
            var rowList = new List<XRow>();
            if (hdr != null) rowList.Add(hdr);
            foreach (var rn in rowNums) { var x = sh.Row(rn); if (x != null) rowList.Add(x); }
            Func<XRow, int> rowPx = x =>
            {
                double h = x.Ht > 0 ? x.Ht : sh.DefaultRowHeight;
                if (x == hdr && h < 30 && x.V.Any(v => v != null && v.Contains("\n"))) h = 90;
                return Math.Max(22, (int)Math.Round(h * 96 / 72.0) + 2);
            };
            int W = cols.Sum(colPx) + 1, H = rowList.Sum(rowPx) + 1;
            var bmp = new Bitmap(Math.Max(W, 10), Math.Max(H, 10));
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                var grid = new Pen(Color.FromArgb(160, 160, 160));
                int y = 0;
                foreach (var x in rowList)
                {
                    int h = rowPx(x), xx = 0;
                    foreach (var c in cols)
                    {
                        int w = colPx(c);
                        var rect = new Rectangle(xx, y, w, h);
                        int s = x.Style(c);
                        var fill = s >= 0 ? st.Fill(s) : null;
                        if (fill.HasValue) using (var br = new SolidBrush(fill.Value)) g.FillRectangle(br, rect);
                        string v = x.Get(c);
                        if (v != "")
                        {
                            var fnt = s >= 0 ? st.Font(s) : new XFont();
                            Color col = fnt.Color;
                            Color oc; if (ov.TryGetValue(x.R + "," + c, out oc)) col = oc;
                            var xf = st.Xf(s);
                            var fs = FontStyle.Regular; if (fnt.Bold) fs |= FontStyle.Bold; if (fnt.Italic) fs |= FontStyle.Italic;
                            using (var f = MakeFont(fnt.Name, Math.Max(6f, fnt.Size), fs))
                            using (var br = new SolidBrush(col))
                            using (var sf = new StringFormat())
                            {
                                bool num = Rules.TryParseNumber(v);
                                sf.Alignment = xf.HAlign == "center" || xf.HAlign == "centerContinuous" ? StringAlignment.Center : xf.HAlign == "right" ? StringAlignment.Far : xf.HAlign == "left" ? StringAlignment.Near : (num ? StringAlignment.Far : StringAlignment.Near);
                                sf.LineAlignment = xf.VAlign == "top" ? StringAlignment.Near : xf.VAlign == "center" ? StringAlignment.Center : (x == hdr ? StringAlignment.Center : StringAlignment.Far);
                                if (!(xf.Wrap || x == hdr || v.Contains("\n"))) sf.FormatFlags |= StringFormatFlags.NoWrap;
                                sf.Trimming = StringTrimming.None;
                                var tr = new RectangleF(rect.X + 2, rect.Y + 1, rect.Width - 4, rect.Height - 2);
                                g.DrawString(v, f, br, tr, sf);
                            }
                        }
                        g.DrawRectangle(grid, rect);
                        xx += w;
                    }
                    y += h;
                }
            }
            return bmp;
        }

        static Font MakeFont(string name, float size, FontStyle fs)
        {
            try
            {
                var f = new Font(name, size, fs, GraphicsUnit.Point);
                if (f.Name != name && (name.Contains("新細明體") || name.Contains("PMingLiU"))) { }
                return f;
            }
            catch { return new Font(FontFamily.GenericSansSerif, size, fs, GraphicsUnit.Point); }
        }
    }
}

